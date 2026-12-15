/* Kobling til Unimicro via API (innlogging med PKCE, appen «Toddum ordrebok» i Unimicros utviklerportal).
   Innloggingen skjer på unimicro.html, som legger token i sessionStorage og sender brukeren tilbake.
   Miljø: test (test.unimicro.no) til appen er godkjent av Unimicro; deretter prod (app.unimicro.no). */
const Um = (() => {
  /* Prod-klienten ble godkjent av Unimicro 01.12.2026 (sak PSD-4089) og har egen ClientID og scopes. */
  const ENV = {
    test: { auth: "https://test-login.unimicro.no", api: "https://test.unimicro.no", navn: "testselskapet", clientId: "46b68e78-3649-4386-99fa-e5e05d41677c", scope: "openid profile AppFramework" },
    prod: { auth: "https://login.unimicro.no", api: "https://app.unimicro.no", navn: "Unimicro", clientId: "82ce009c-d484-4708-be63-891e3dacd47e", scope: "openid profile AppFramework Sales.Admin" } };
  const KONTO = "3040", MVA = "31";
  const ss = { get: k => { try { return sessionStorage.getItem(k); } catch (e) { return null; } }, set: (k, v) => { try { sessionStorage.setItem(k, v); } catch (e) {} }, del: k => { try { sessionStorage.removeItem(k); } catch (e) {} } };
  const env = () => ss.get("um_env") || "test";
  const company = () => ss.get("um_company") || "";
  const token = () => { const t = ss.get("um_token"), e = Number(ss.get("um_exp") || 0); return t && e > Date.now() + 60000 ? t : null; };
  const b64u = buf => btoa(String.fromCharCode(...new Uint8Array(buf))).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
  const tilfeldig = n => b64u(crypto.getRandomValues(new Uint8Array(n)));
  /* Test skal aldri sette spor i ordreboka: i testmiljøet lagres koblingen ordre → Unimicro bare lokalt i denne nettleseren,
     og status endres ikke. Bare produksjon skriver til ordrene i SharePoint. */
  const ls = { get: k => { try { return localStorage.getItem(k); } catch (e) { return null; } }, set: (k, v) => { try { localStorage.setItem(k, v); } catch (e) {} } };
  const testLogg = () => { try { return JSON.parse(ls.get("um_test_ordre") || "{}"); } catch (e) { return {}; } };
  const info = o => env() === "test" ? testLogg()[o.id] : (o.unimicro && o.unimicro.env === "prod" ? o.unimicro : null);
  async function lagreInfo(o, i) { if (env() === "test") { const l = testLogg(); l[o.id] = i; ls.set("um_test_ordre", JSON.stringify(l)); } else await lagreOrdre({ ...o, unimicro: i }); }
  const callbackUrl = () => new URL("unimicro.html", location.href).href.split("?")[0].split("#")[0];

  async function loggInn() {
    const e = env(), d = await fetch(ENV[e].auth + "/.well-known/openid-configuration").then(r => r.json());
    const verifier = tilfeldig(48), state = tilfeldig(16);
    const challenge = b64u(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(verifier)));
    ss.set("um_verifier", verifier); ss.set("um_state", state); ss.set("um_env", e); ss.set("um_scope", ENV[e].scope);
    ss.set("um_return", location.pathname + location.search);
    location.href = d.authorization_endpoint + "?" + new URLSearchParams({ client_id: ENV[e].clientId, redirect_uri: callbackUrl(), response_type: "code", scope: ENV[e].scope, state, code_challenge: challenge, code_challenge_method: "S256" });
  }
  async function req(method, path, body) {
    const t = token(); if (!t) throw Object.assign(new Error("Ikke logget inn i Unimicro"), { login: true });
    const h = { Authorization: "Bearer " + t, Accept: "application/json" }; if (company()) h.CompanyKey = company(); if (body) h["Content-Type"] = "application/json";
    const r = await fetch(ENV[env()].api + path, { method, headers: h, body: body ? JSON.stringify(body) : undefined });
    const txt = await r.text(); let j; try { j = JSON.parse(txt); } catch (e) { j = txt; }
    if (r.status === 401) { ss.del("um_token"); throw Object.assign(new Error("Innloggingen i Unimicro har gått ut"), { login: true }); }
    if (!r.ok) { const m = (j && (j.Message || j.message || (j.Messages && j.Messages[0] && j.Messages[0].Message))) || txt.slice(0, 200); throw Object.assign(new Error(`Unimicro svarte ${r.status}: ${m}`), { svar: j }); }
    return j;
  }
  const get = p => req("GET", p), post = (p, b) => req("POST", p, b);
  const q = s => encodeURIComponent(s);

  async function velgSelskap() {
    const c = await get("/api/init/companies"); const liste = Array.isArray(c) ? c : [];
    if (!liste.length) throw new Error("Brukeren har ikke tilgang til noe selskap i Unimicro.");
    const toddum = liste.find(x => (x.OrganizationNumber || "").replace(/\s/g, "") === AVSENDER.orgnr) || liste[0];
    ss.set("um_company", toddum.Key); ss.set("um_companyName", toddum.Name); return toddum;
  }
  async function klar() {
    if (!token()) { await loggInn(); return false; }
    if (!company()) await velgSelskap();
    return true;
  }

  /* Oppslag: konto 3040, mva-kode 31, produkter per varenummer, kunder per kundenummer. */
  async function oppslag() {
    const [konto, mva, prod, kunder] = await Promise.all([
      get(`/api/biz/accounts?filter=${q("AccountNumber eq " + KONTO)}&select=ID`),
      get(`/api/biz/vattypes?filter=${q("VatCode eq '" + MVA + "'")}&select=ID`),
      get(`/api/biz/products?select=ID,PartName,Name,PriceExVat&top=1000`),
      get(`/api/biz/customers?select=ID,CustomerNumber,CreditDays&top=5000`)]);
    /* Standard kredittid fra firmainnstillingene, ellers 14 dager. Kundens egen kredittid går foran. */
    let kreditt = 14; try { const cs = await get(`/api/biz/companysettings?select=CustomerCreditDays`); const v = (Array.isArray(cs) ? cs[0] : cs)?.CustomerCreditDays; if (v > 0) kreditt = v; } catch (e) {}
    return { kontoId: konto[0]?.ID, mvaId: mva[0]?.ID, kreditt, prod: new Map(prod.map(p => [String(p.PartName), p])), kunder: new Map(kunder.map(k => [String(k.CustomerNumber), k])) };
  }
  async function lagProdukt(o, p) {
    const n = await post("/api/biz/products", { PartName: p.varenr, Name: p.navn || p.kort, PriceExVat: Number(p.pris) || 0, AccountID: o.kontoId, VatTypeID: o.mvaId, Unit: p.enhet || "stk" });
    o.prod.set(String(p.varenr), n); return n;
  }
  async function lagKunde(o, k) {
    const n = await post("/api/biz/customers", { CustomerNumber: Number(k.kundenr), Info: { Name: k.navn, InvoiceAddress: { AddressLine1: k.adresse || "", PostalCode: k.postnr || "", City: k.poststed || "", CountryCode: "NO" } } });
    o.kunder.set(String(k.kundenr), n); return n;
  }

  const harKobling = o => { const i = info(o); return !!(i && (i.id || i.fakturaId)); };
  const plussDager = (iso, n) => { const d = new Date(iso + "T12:00:00"); d.setDate(d.getDate() + n); return d.toISOString().slice(0, 10); };
  /* Sender ukas ordre (samme utvalg og regler som Excel-fila) til Unimicro.
     som = "ordre": salgsordre, som Silje gjør om til faktura i Unimicro.
     som = "kladd": fakturakladd (ikke fakturert, ikke bokført, ikke sendt). Silje ser over, fakturerer og sender i Unimicro.
     Ordre som allerede er sendt til samme miljø (som ordre eller kladd), hoppes over. */
  async function sendUke(grunnlag, som = "ordre") {
    if (!(await klar())) return;
    const e = env(), o = await oppslag();
    if (!o.kontoId || !o.mvaId) throw new Error("Fant ikke konto 3040 eller mva-kode 31 i Unimicro.");
    const nye = grunnlag.filter(g => !harKobling(g.o));
    const mangler = { prod: new Set(), kunder: new Set() };
    nye.forEach(g => { if (!o.kunder.has(String(g.b.kundenr))) mangler.kunder.add(g.b); g.linjer.forEach(l => { if (!o.prod.has(String(l.varenr))) mangler.prod.add(l.p || { varenr: l.varenr }); }); });
    if (mangler.prod.size || mangler.kunder.size) {
      if (e !== "test") throw new Error(`Mangler i Unimicro: ${[...mangler.kunder].map(k => k.navn).concat([...mangler.prod].map(p => "vare " + p.varenr)).join(", ")}. Legg dem inn i Unimicro først.`);
      for (const p of mangler.prod) await lagProdukt(o, p);
      for (const k of mangler.kunder) await lagKunde(o, k);
    }
    const res = { sendt: [], feil: [], hoppet: grunnlag.length - nye.length };
    for (const g of nye) {
      try {
        const kunde = o.kunder.get(String(g.b.kundenr));
        const body = { CustomerID: kunde.ID, DeliveryDate: g.levDato, OurReference: g.varRef, YourReference: g.deresRef, Requisition: g.rekv,
          Items: g.linjer.map(l => ({ ProductID: o.prod.get(String(l.varenr)).ID, ItemText: l.navn, NumberOfItems: l.antall, PriceExVat: l.pris, DiscountPercent: l.rabatt || 0, VatTypeID: o.mvaId, AccountID: o.kontoId })) };
        if (g.levAdr) Object.assign(body, { ShippingAddressLine1: g.levAdr, ShippingPostalCode: g.levPnr, ShippingCity: g.levSted });
        const tid = new Date().toISOString(), av = S.bruker?.navn || "";
        if (som === "kladd") {
          const dato = iDag(), dager = kunde.CreditDays > 0 ? kunde.CreditDays : o.kreditt;
          const n = await post("/api/biz/invoices", { ...body, InvoiceDate: dato, PaymentDueDate: plussDager(dato, dager) });
          await lagreInfo(g.o, { env: e, kladd: true, fakturaId: n.ID, sum: n.TaxExclusiveAmount, tid, av });
          res.sendt.push({ navn: g.o.kundeNavn, nr: "", sum: n.TaxExclusiveAmount });
        } else {
          const n = await post("/api/biz/orders", { ...body, OrderDate: iDag() });
          await lagreInfo(g.o, { env: e, id: n.ID, nr: n.OrderNumber, sum: n.TaxExclusiveAmount, tid, av });
          res.sendt.push({ navn: g.o.kundeNavn, nr: n.OrderNumber, sum: n.TaxExclusiveAmount });
        }
      } catch (err) { res.feil.push(`${g.o.kundeNavn}: ${err.message}`); }
    }
    return res;
  }
  /* Henter status for sendte ordre. En ordre regnes som fakturert først når fakturaen den er overført til, er fakturert
     (faktura-status 42002 eller høyere, ikke kladd 42001). Koblingen går via fakturalinjenes OrderItemId. */
  async function hentStatus(ordre) {
    if (!(await klar())) return;
    const sendt = ordre.filter(o => harKobling(o) && (o.status || "ny") !== "fakturert" && !info(o).fakturaNr);
    const res = { fakturert: [], kladd: [], slettet: [], ikkeOverfort: 0, feil: [] };
    for (const o of sendt) {
      try {
        let invId;
        if (info(o).kladd) {
          invId = info(o).fakturaId;
          try { await get(`/api/biz/invoices/${invId}?select=ID`); }
          catch (err) { if (err.svar === undefined || !/ 404/.test(err.message)) throw err;
            /* Kladden er slettet i Unimicro: fjern koblingen, så ordren kan sendes på nytt. */
            await lagreInfo(o, null); res.slettet.push(o.kundeNavn); continue; }
        } else {
        const u = await get(`/api/biz/orders/${info(o).id}?expand=Items&select=ID,StatusCode`);
        const linje = (u.Items || [])[0];
        if (!linje || u.StatusCode < 41003) { res.ikkeOverfort++; continue; }
        const fl = await get(`/api/biz/invoiceitems?filter=${q("OrderItemId eq " + linje.ID)}&select=ID,CustomerInvoiceID`);
        invId = fl[0]?.CustomerInvoiceID; if (!invId) { res.ikkeOverfort++; continue; }
        }
        const inv = await get(`/api/biz/invoices/${invId}?select=ID,InvoiceNumber,StatusCode,TaxExclusiveAmount,InvoiceDate`);
        if (inv.StatusCode >= 42002 && inv.InvoiceNumber) {
          await settFakturert(o, inv, info(o));
          res.fakturert.push(`${o.kundeNavn} (faktura ${inv.InvoiceNumber})`);
        } else res.kladd.push(o.kundeNavn);
      } catch (err) { res.feil.push(`${o.kundeNavn}: ${err.message}`); }
    }
    return res;
  }
  async function settFakturert(o, inv, fra) {
    const ny = { ...(fra || { env: env() }), fakturaId: inv.ID, fakturaNr: inv.InvoiceNumber, fakturaSum: inv.TaxExclusiveAmount, fakturaDato: inv.InvoiceDate };
    if (env() === "test") await lagreInfo(o, ny); else await lagreOrdre({ ...o, status: "fakturert", unimicro: ny });
  }
  /* Kobler fakturaer som er laget direkte i Unimicro (ikke fra ordreboka) mot ukas ordre.
     kand: [{ o, kundenr, sum }] for ordre som faktureres i Unimicro og ikke er koblet. Ser på fakturerte fakturaer (ikke kladd, ikke kreditnota)
     med fakturadato fra fra til til. Per kunde: én ordre og én faktura med beløp innenfor 5 % kobles automatisk, ellers kobles den med
     samme beløp (±1 kr) hvis den er alene om det. Resten blir forslag som brukeren godkjenner. */
  async function kobleDirekte(kand, fra, til, opptatt) {
    const res = { koblet: [], forslag: [] };
    const aktuelle = kand.filter(k => !harKobling(k.o) && (k.o.status || "ny") !== "fakturert");
    if (!aktuelle.length) return res;
    const [kunder, inv] = await Promise.all([
      get(`/api/biz/customers?select=ID,CustomerNumber&top=5000`),
      get(`/api/biz/invoices?filter=${q(`InvoiceDate ge '${fra}' and InvoiceDate le '${til}' and StatusCode ge 42002`)}&select=ID,InvoiceNumber,CustomerID,TaxExclusiveAmount,InvoiceDate,StatusCode&orderby=InvoiceDate&top=1000`)]);
    const kundeId = new Map(kunder.map(k => [String(k.CustomerNumber), k.ID]));
    const brukt = new Set(opptatt.map(String));
    const ledig = inv.filter(f => f.InvoiceNumber && Number(f.TaxExclusiveAmount) > 0 && !brukt.has(String(f.ID)));
    const perKunde = new Map(), ferdig = new Set();
    for (const k of aktuelle) { const id = kundeId.get(String(k.kundenr)); if (!id) continue; if (!perKunde.has(id)) perKunde.set(id, []); perKunde.get(id).push(k); }
    for (const [id, ord] of perKunde) {
      let fakt = ledig.filter(f => f.CustomerID === id);
      const likt = (a, b) => Math.abs(Number(a) - Number(b)) <= 1;
      for (const k of ord) {
        if (!fakt.length) break;
        let treff = null;
        if (ord.length === 1 && fakt.length === 1 && Math.abs(fakt[0].TaxExclusiveAmount - k.sum) <= Math.max(1, k.sum * 0.05)) treff = fakt[0];
        else { const s = fakt.filter(f => likt(f.TaxExclusiveAmount, k.sum)); if (s.length === 1 && ord.filter(x => likt(x.sum, k.sum)).length === 1) treff = s[0]; }
        if (treff) { await settFakturert(k.o, treff, { env: env(), koblet: "auto" }); fakt = fakt.filter(f => f !== treff); brukt.add(String(treff.ID)); ferdig.add(k.o.id); res.koblet.push(`${k.o.kundeNavn} (faktura ${treff.InvoiceNumber})`); }
      }
      for (const k of ord) if (!ferdig.has(k.o.id) && fakt.length) res.forslag.push({ id: k.o.id, kundeNavn: k.o.kundeNavn, sum: k.sum, kandidater: fakt.map(f => ({ ID: f.ID, nr: f.InvoiceNumber, sum: f.TaxExclusiveAmount, dato: f.InvoiceDate })) });
    }
    return res;
  }
  async function koble(o, f) { await settFakturert(o, { ID: f.ID, InvoiceNumber: f.nr, TaxExclusiveAmount: f.sum, InvoiceDate: f.dato }, { env: env(), koblet: "manuell" }); }
  /* Rester fra testing før v31: ordre der testkoblingen ble lagret i SharePoint. */
  const testRester = ordre => ordre.filter(o => o.unimicro && o.unimicro.env === "test");
  async function fjernTestRester(ordre) {
    const liste = testRester(ordre);
    for (const o of liste) {
      const n = { ...o, unimicro: null };
      if (o.status === "fakturert" && o.unimicro.fakturaNr) n.status = o.sendtInfo && Object.keys(o.sendtInfo).length ? "sendt" : "ny";
      await lagreOrdre(n);
    }
    return liste.length;
  }
  const visKnapper = () => env() === "prod" || ls.get("um_tester") === "1";
  return { kobleDirekte, koble, harKobling, fakturaIder: ordre => ordre.map(o => info(o) && info(o).fakturaId).filter(Boolean), testRester, fjernTestRester, visKnapper, loggInn, klar, sendUke, hentStatus, env, envNavn: () => ENV[env()].navn, settEnv: v => { if (ENV[v] && v !== env()) { ss.set("um_env", v); ss.del("um_token"); ss.del("um_company"); } }, innlogget: () => !!token(), selskap: () => ss.get("um_companyName") || "" };
})();
window.Um = Um;
