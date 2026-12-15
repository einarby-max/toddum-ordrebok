/* Likviditet: banksaldo, kassekreditt, kundefakturaer, kommende betalinger og 8 ukers prognose per selskap.
   Bare for medlemmer av det private SharePoint-området CONFIG.okonomi.sitePath (Einar og Silje). Andre ser ikke fanen,
   og SharePoint gir dem ikke dataene. Ingen tall ligger i koden.
   Filer i områdets dokumentbibliotek, mappe CONFIG.okonomi.mappe:
   - ysteri.json  Øyeblikksbilde fra Unimicro (bank, kunder, leverandører, skatter). Oppdateres av Claude.
   - poster.json  Faste og planlagte poster og saldoer som føres for hånd (enk-en til Duett er koblet). Redigeres her. */
const Liq = (() => {
  const SELSKAP = { as: "Toddum Gårdsysteri AS", enk: "Siljes enk (gård og Gårdsbutikken)", privat: "Privat" };
  const GJENTAK = [["ingen", "Én gang"], ["uke", "Hver uke"], ["mnd", "Hver måned"], ["kvartal", "Hvert kvartal"], ["aar", "Hvert år"]];
  const UKER = 8;
  const L = () => S.liq || (S.liq = { status: "ny", feil: "", site: null, snap: null, poster: null, etag: null, skjema: null, saldoSkjema: null, vis: {} });
  const C = () => (window.CONFIG || {}).okonomi || {};
  const tall = v => { const n = Number(String(v ?? "").replace(/\s/g, "").replace(",", ".")); return isFinite(n) ? n : 0; };
  const kr = n => (n < 0 ? "−" : "") + Math.round(Math.abs(n)).toLocaleString("nb-NO") + " kr";
  const krK = n => (n < 0 ? "−" : "") + Math.round(Math.abs(n)).toLocaleString("nb-NO");
  const isoD = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  const fraIso = s => { const [y, m, d] = String(s).slice(0, 10).split("-").map(Number); return new Date(y, m - 1, d); };
  const iDagD = () => { const d = new Date(); return new Date(d.getFullYear(), d.getMonth(), d.getDate()); };
  const nyId = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
  const tidTekst = iso => { if (!iso) return ""; const d = new Date(iso); return `${pad(d.getDate())}.${pad(d.getMonth() + 1)}.${d.getFullYear()} kl. ${pad(d.getHours())}.${pad(d.getMinutes())}`; };

  /* Tilgangen styres av medlemskapet i økonomiområdet i SharePoint, ikke av en liste i koden (repoet er offentlig).
     Ved oppstart spør appen bare om området finnes for brukeren. Får brukeren «ingen tilgang», vises ikke fanen. */
  let tilgang = null;
  function harTilgang() { return tilgang === true; }
  async function sjekkTilgang() {
    if (tilgang !== null || !C().sitePath) return tilgang;
    try { L().site = await Store.annetOmrade(C().sitePath); tilgang = true; }
    catch (e) { tilgang = false; }
    planRender(); return tilgang;
  }
  const sti = f => `${C().mappe || "Likviditet"}/${f}`;

  async function last(tving) {
    const l = L();
    if (!harTilgang() || (l.status === "laster") || (l.status === "klar" && !tving)) return;
    l.status = "laster"; planRender();
    try {
      if (!l.site) l.site = await Store.annetOmrade(C().sitePath);
      tilgang = true;
      const [snap, poster] = await Promise.all([Store.hentJson(l.site.id, sti("ysteri.json")), Store.hentJson(l.site.id, sti("poster.json"))]);
      l.snap = snap ? snap.data : null;
      l.poster = poster ? normPoster(poster.data) : normPoster({});
      l.etag = poster ? poster.etag : null;
      l.status = "klar";
    } catch (e) {
      console.warn("Likviditet", e);
      l.status = "feil";
      l.feil = `Klarte ikke å hente tallene fra økonomiområdet (${esc(C().sitePath)}): ${esc(e.message || String(e))}${e.status ? ` (kode ${e.status}${e.code ? ", " + esc(e.code) : ""})` : ""}.`;
    }
    planRender();
  }
  function normPoster(d) { return { versjon: 1, poster: Array.isArray(d.poster) ? d.poster : [], saldo: Array.isArray(d.saldo) ? d.saldo : [], innst: { forfalteInn: false, interne: true, ...(d.innst || {}) } }; }

  async function lagre(endring) {
    const l = L(); const før = JSON.stringify(l.poster);
    endring(l.poster); planRender();
    try { const r = await Store.skrivJson(l.site.id, sti("poster.json"), l.poster, l.etag); l.etag = r.etag; toast("✓ Lagret."); }
    catch (e) {
      l.poster = JSON.parse(før);
      if (e.status === 412) { toast("Noen andre har lagret i mellomtiden. Henter på nytt, prøv igjen."); last(true); }
      else toast("Klarte ikke å lagre: " + (e.message || e));
      planRender();
    }
  }

  /* ---------- beregning ---------- */
  function ukerFra(idag) {
    const m = mandag(idag); const ut = [];
    for (let i = 0; i < UKER; i++) { const fra = new Date(m); fra.setDate(m.getDate() + 7 * i); const til = new Date(fra); til.setDate(fra.getDate() + 6); ut.push({ fra, til, w: isoUke(fra).w }); }
    return ut;
  }
  /* Alle datoer en fast post faller på mellom fra og til. */
  function forekomster(p, fra, til) {
    const ut = []; if (!p.dato) return ut;
    let d = fraIso(p.dato); const slutt = p.til ? fraIso(p.til) : null;
    const steg = { uke: x => x.setDate(x.getDate() + 7), mnd: x => x.setMonth(x.getMonth() + 1), kvartal: x => x.setMonth(x.getMonth() + 3), aar: x => x.setFullYear(x.getFullYear() + 1) }[p.gjentak];
    for (let i = 0; i < 600 && d <= til; i++) {
      if (slutt && d > slutt) break;
      if (d >= fra) ut.push(new Date(d));
      if (!steg) break; steg(d);
    }
    return ut;
  }
  const nyeste = (a, b) => (!a ? b : !b ? a : (a.tid >= b.tid ? a : b));

  /* Bank og kassekreditt per selskap: nyeste av Unimicro-bildet og det som er ført for hånd. */
  function utgangspunkt(sel) {
    const l = L(), snap = sel === "as" ? l.snap : null;
    const hand = l.poster.saldo.filter(s => s.selskap === sel);
    const bank = {}, kreditt = {};
    for (const s of hand) { const mål = s.type === "kreditt" ? kreditt : bank; mål[s.konto] = nyeste(mål[s.konto], { ...s, tid: s.dato }); }
    let kontoer = Object.values(bank).map(s => ({ konto: s.konto, saldo: tall(s.saldo), dato: s.dato, kilde: "ført inn" }));
    let kred = Object.values(kreditt).map(s => ({ konto: s.konto, trukket: tall(s.saldo), ramme: tall(s.ramme), dato: s.dato, kilde: "ført inn" }));
    if (snap) {
      const st = (snap.hentet || "").slice(0, 10);
      const handNyere = kontoer.length && kontoer.every(k => k.dato > st);
      if (!handNyere) kontoer = (snap.bank || []).map(b => ({ konto: b.konto, saldo: tall(b.saldo), dato: st, kilde: "Unimicro", type: b.type }));
      if (snap.kassekreditt && !(kred.length && kred.every(k => k.dato > st))) kred = [{ konto: snap.kassekreditt.konto || "Kassekreditt", trukket: tall(snap.kassekreditt.trukket), ramme: tall(snap.kassekreditt.ramme), dato: st, kilde: "Unimicro" }];
    }
    const saldo = kontoer.reduce((s, k) => s + k.saldo, 0);
    const ledig = kred.reduce((s, k) => s + Math.max(0, k.ramme - k.trukket), 0);
    return { kontoer, kred, saldo, ledig };
  }

  /* Alle inn- og utbetalinger de neste 8 ukene for ett selskap, med kilde. */
  function bevegelser(sel, uker) {
    const l = L(), inn = l.poster.innst, fra = uker[0].fra, til = uker[UKER - 1].til, ut = [];
    const leggTil = (dato, belop, tekst, kilde, x = {}) => { const d = dato < fra ? fra : dato; if (d <= til) ut.push({ dato: d, belop, tekst, kilde, forfalt: dato < fra, ...x }); };
    const snap = l.snap;
    if (snap) {
      for (const k of snap.kunder || []) {
        const d = fraIso(k.forfall), b = tall(k.belop);
        if (d < fra && !inn.forfalteInn) continue;
        if (k.internt && !inn.interne) continue;
        if (sel === "as") leggTil(d, b, `${k.navn} (faktura ${k.nr})`, "kunde", { internt: !!k.internt });
        if (sel === "enk" && k.internt) leggTil(d, -b, `Til ysteriet (faktura ${k.nr})`, "internt", { internt: true });
      }
      if (sel === "as") {
        for (const f of snap.leverandorer || []) leggTil(fraIso(f.forfall), -tall(f.belop), `${f.navn}${f.status ? ` (${f.status.toLowerCase()})` : ""}`, "leverandør");
        for (const s of snap.skatter || []) if (s.forfall) leggTil(fraIso(s.forfall), -tall(s.belop), s.tekst + (s.anslag ? " (anslått forfall)" : ""), "skatt");
      }
    }
    for (const p of l.poster.poster) {
      if (p.aktiv === false) continue;
      const fortegn = p.retning === "inn" ? 1 : -1;
      const gjelder = p.selskap === sel ? fortegn : (p.motpart === sel ? -fortegn : 0);
      if (!gjelder) continue;
      if (p.motpart && !inn.interne) continue;
      for (const d of forekomster(p, fra, til)) leggTil(d, gjelder * tall(p.belop), p.tekst, p.motpart ? "internt" : "fast", { post: p.id, internt: !!p.motpart });
    }
    return ut.sort((a, b) => a.dato - b.dato || a.belop - b.belop);
  }

  function prognose(sel) {
    const uker = ukerFra(new Date()), u0 = utgangspunkt(sel), bev = bevegelser(sel, uker);
    let saldo = u0.saldo; const rader = [];
    for (const u of uker) {
      const her = bev.filter(b => b.dato >= u.fra && b.dato <= u.til);
      const inn = her.filter(b => b.belop > 0).reduce((s, b) => s + b.belop, 0), ut = her.filter(b => b.belop < 0).reduce((s, b) => s - b.belop, 0);
      saldo += inn - ut;
      const disp = saldo + u0.ledig;
      rader.push({ ...u, inn, ut, saldo, disp, niva: disp < 0 ? "rod" : saldo < 0 ? "gul" : "ok", her });
    }
    return { u0, rader, bev };
  }

  /* ---------- visning ---------- */
  function vis() {
    if (!harTilgang()) return `<div class="empty"><h3>Ingen tilgang</h3>Likviditet er bare tilgjengelig for Einar og Silje.</div>`;
    const l = L();
    if (l.status === "ny") { last(); return `<div class="empty"><h3>Henter likviditet …</h3></div>`; }
    if (l.status === "laster" && !l.poster) return `<div class="empty"><h3>Henter likviditet …</h3></div>`;
    if (l.status === "feil" && l.site) return `<div class="card form" style="max-width:680px;margin:0 auto"><h3>Likviditet fikk ikke hentet tallene</h3><p>${l.feil}</p><p class="hint">Send gjerne et skjermbilde av denne meldingen til Claude.</p><div class="actions"><button class="btn primary" data-act="liqLast">Prøv igjen</button></div></div>`;
    if (l.status === "feil") return `<div class="card form" style="max-width:680px;margin:0 auto"><h3>Likviditet er ikke satt opp ennå</h3>
      <p>${l.feil}</p>
      <p class="hint">Tallene skal ligge i et eget SharePoint-område som bare Einar og Silje har tilgang til, ikke i Toddum-området der de ansatte er gjester.</p>
      <h4>Slik lages området (én gang, ca. 2 minutter)</h4>
      <ol><li>Gå til SharePoint og velg <b>Opprett område</b> → <b>Teamområde</b>.</li>
      <li>Navn: <b>Toddum Økonomi</b>, adresse: <code>${esc(C().sitePath)}</code>, personvern: <b>Privat</b>.</li>
      <li>Legg til bare Einar og Silje som medlemmer (eiere). Ingen gjester.</li>
      <li>Kom tilbake hit og trykk «Prøv igjen».</li></ol>
      <div class="actions"><button class="btn primary" data-act="liqLast">Prøv igjen</button></div></div>`;
    const sel = ["as", "enk"].map(s => ({ s, p: prognose(s) }));
    return `<div class="toolbar"><h2 style="margin:0;margin-right:auto">Likviditet</h2>
      <label class="chk"><input type="checkbox" data-liq="forfalteInn" ${l.poster.innst.forfalteInn ? "checked" : ""}> Regn med at forfalte kundefakturaer betales denne uka</label>
      <label class="chk"><input type="checkbox" data-liq="interne" ${l.poster.innst.interne ? "checked" : ""}> Ta med betalinger mellom ysteriet og enk-en</label>
      <button class="btn sm" data-act="liqLast">Oppdater</button></div>
      ${kilde()}
      <div class="liqgrid">${sel.map(x => kort(x.s, x.p)).join("")}</div>
      ${visPoster()}
      <p class="hint">Saldo er bokført saldo i regnskapet eller det som er ført inn for hånd, ikke nødvendigvis det nettbanken viser akkurat nå. Prognosen er et anslag: den regner med at kunder betaler på forfall og at alle regninger betales på forfall. Forfalte regninger legges i inneværende uke.</p>`;
  }
  function kilde() {
    const s = L().snap;
    if (!s) return `<p class="notice">Ingen tall fra Unimicro ennå. Ysteriet vises bare med det som er ført inn for hånd.</p>`;
    const gammel = (Date.now() - new Date(s.hentet).getTime()) / 864e5 > 8;
    return `<p class="${gammel ? "notice" : "hint"}">Ysteriet: tall fra Unimicro hentet ${esc(tidTekst(s.hentet))}${gammel ? ". <b>Tallene er mer enn en uke gamle.</b>" : "."}${(s.merknader || []).length ? ` ${s.merknader.map(esc).join(" ")}` : ""}</p>`;
  }

  function kort(sel, p) {
    const l = L(), u = p.u0, åpen = l.vis[sel];
    const kunderForfalt = sel === "as" && l.snap ? (l.snap.kunder || []).filter(k => fraIso(k.forfall) < iDagD()) : [];
    const forfaltSum = kunderForfalt.reduce((s, k) => s + tall(k.belop), 0);
    const levForfalt = sel === "as" && l.snap ? (l.snap.leverandorer || []).filter(f => fraIso(f.forfall) < iDagD()) : [];
    const levSum = levForfalt.reduce((s, f) => s + tall(f.belop), 0);
    const verst = p.rader.reduce((m, r) => r.disp < m.disp ? r : m, p.rader[0]);
    const manglerSaldo = !u.kontoer.length;
    return `<div class="card liqkort">
      <div class="liqhode"><h3>${esc(SELSKAP[sel])}</h3>${manglerSaldo ? `<span class="pill lg-snart">Mangler saldo</span>` : verst.disp < 0 ? `<span class="pill lg-bestill">Går ikke opp uke ${verst.w}</span>` : verst.saldo < 0 ? `<span class="pill lg-snart">Trenger kassekreditt uke ${verst.w}</span>` : `<span class="pill lg-ok">Går opp 8 uker</span>`}</div>
      <div class="liqtall">
        <div><span>På konto</span><b class="${u.saldo < 0 ? "neg" : ""}">${kr(u.saldo)}</b></div>
        <div><span>Ledig kassekreditt</span><b>${u.kred.length ? kr(u.ledig) : "–"}</b></div>
        <div><span>Disponibelt nå</span><b class="${u.saldo + u.ledig < 0 ? "neg" : ""}">${kr(u.saldo + u.ledig)}</b></div>
        ${sel === "as" ? `<div><span>Kunder forfalt</span><b>${kr(forfaltSum)}</b><small>${kunderForfalt.length} fakturaer</small></div>
        <div><span>Regninger forfalt</span><b class="${levSum > 0 ? "neg" : ""}">${kr(levSum)}</b><small>${levForfalt.length} fakturaer</small></div>` : ""}
      </div>
      ${u.kontoer.length ? `<div class="hint">${u.kontoer.map(k => `${esc(k.konto)}: ${kr(k.saldo)}`).join(" · ")}${u.kred.map(k => ` · ${esc(k.konto)}: trukket ${kr(k.trukket)} av ${kr(k.ramme)}`).join("")} <span>(${esc(u.kontoer[0].kilde)} ${esc(dmyLang(u.kontoer[0].dato))})</span></div>` : `<p class="notice">Før inn banksaldo og kassekreditt under «Før inn saldo» nedenfor.</p>`}
      <div class="tablewrap"><table class="grid"><thead><tr><th>Uke</th><th class="n">Inn</th><th class="n">Ut</th><th class="n">Saldo ved ukeslutt</th><th class="n">Med kassekreditt</th></tr></thead><tbody>
      ${p.rader.map(r => `<tr class="liq-${r.niva}"><td>Uke ${r.w} <span class="hint">${fmtD(r.fra)}–${fmtD(r.til)}</span></td><td class="n">${r.inn ? krK(r.inn) : "–"}</td><td class="n">${r.ut ? krK(r.ut) : "–"}</td><td class="n">${krK(r.saldo)}</td><td class="n"><b>${krK(r.disp)}</b></td></tr>`).join("")}
      </tbody></table></div>
      <div class="actions"><button class="btn sm" data-act="liqDetalj" data-s="${sel}">${åpen ? "Skjul detaljer" : `Vis alle ${p.bev.length} betalinger`}</button>${sel === "as" && l.snap && l.snap.gamle ? `<span class="hint">${esc(l.snap.gamle.tekst || "")}</span>` : ""}</div>
      ${åpen ? `<div class="tablewrap"><table class="grid"><thead><tr><th>Dato</th><th>Hva</th><th>Kilde</th><th class="n">Beløp</th></tr></thead><tbody>
        ${p.bev.map(b => `<tr><td>${b.forfalt ? `<span class="neg">Forfalt</span>` : esc(dmyLang(isoD(b.dato)))}</td><td>${esc(b.tekst)}</td><td>${esc(b.kilde)}</td><td class="n ${b.belop < 0 ? "neg" : ""}">${krK(b.belop)}</td></tr>`).join("") || `<tr><td colspan="4" class="hint">Ingen kjente betalinger de neste 8 ukene.</td></tr>`}
      </tbody></table></div>` : ""}
    </div>`;
  }

  function visPoster() {
    const l = L(), ps = [...l.poster.poster].sort((a, b) => (a.selskap || "").localeCompare(b.selskap || "") || (a.tekst || "").localeCompare(b.tekst || "", "nb"));
    const saldo = [...l.poster.saldo].sort((a, b) => (b.dato || "").localeCompare(a.dato || "")).slice(0, 12);
    const sk = l.skjema, ss = l.saldoSkjema;
    const selValg = v => Object.entries(SELSKAP).map(([k, n]) => `<option value="${k}" ${v === k ? "selected" : ""}>${esc(n)}</option>`).join("");
    return `<div class="two" style="margin-top:20px">
    <div class="card form"><h3>Faste og planlagte poster</h3>
      <p class="hint">Husleie, lån, leasing, Tine-oppgjør, tilskudd og annet som ikke ligger som faktura i Unimicro. Betalinger mellom ysteriet og enk-en føres én gang med motpart.</p>
      <div class="tablewrap"><table class="grid"><thead><tr><th>Post</th><th>Når</th><th class="n">Beløp</th><th></th></tr></thead><tbody>
      ${ps.map(p => `<tr class="${p.aktiv === false ? "hint" : ""}"><td>${esc(p.tekst)}<div class="hint">${esc(SELSKAP[p.selskap] || p.selskap)}${p.motpart ? ` → ${esc(SELSKAP[p.motpart])}` : ""}${p.merknad ? ` · ${esc(p.merknad)}` : ""}</div></td><td>${esc((GJENTAK.find(g => g[0] === p.gjentak) || [, ""])[1])}<div class="hint">fra ${esc(dmyLang(p.dato))}${p.til ? ` til ${esc(dmyLang(p.til))}` : ""}</div></td><td class="n ${p.retning === "inn" ? "" : "neg"}">${p.retning === "inn" ? "+" : "−"}${krK(tall(p.belop))}</td><td><button class="btn sm" data-act="liqPost" data-id="${esc(p.id)}">Endre</button></td></tr>`).join("") || `<tr><td colspan="4" class="hint">Ingen poster ennå.</td></tr>`}
      </tbody></table></div>
      ${sk ? `<form id="liqPostForm" class="form" style="padding:0" data-bevar data-id="${esc(sk.id || "")}">
        <div class="row">
          <label class="f">Hva<input class="txt" id="lp-tekst" value="${esc(sk.tekst || "")}" required></label>
          <label class="f">Selskap<select class="txt" id="lp-selskap">${selValg(sk.selskap || "as")}</select></label>
          <label class="f">Inn eller ut<select class="txt" id="lp-retning"><option value="ut" ${sk.retning !== "inn" ? "selected" : ""}>Ut (betaling)</option><option value="inn" ${sk.retning === "inn" ? "selected" : ""}>Inn (innbetaling)</option></select></label>
          <label class="f">Beløp (kr)<input class="txt" id="lp-belop" inputmode="decimal" value="${esc(sk.belop ?? "")}" required></label>
          <label class="f">Første dato<input class="txt" type="date" id="lp-dato" value="${esc(sk.dato || iDag())}" required></label>
          <label class="f">Gjentas<select class="txt" id="lp-gjentak">${GJENTAK.map(([k, n]) => `<option value="${k}" ${(sk.gjentak || "mnd") === k ? "selected" : ""}>${n}</option>`).join("")}</select></label>
          <label class="f">Til og med (valgfritt)<input class="txt" type="date" id="lp-til" value="${esc(sk.til || "")}"></label>
          <label class="f">Motpart (internt)<select class="txt" id="lp-motpart"><option value="">Ingen</option>${selValg(sk.motpart)}</select></label>
          <label class="f wide">Merknad<input class="txt" id="lp-merknad" value="${esc(sk.merknad || "")}"></label>
        </div>
        <label class="chk"><input type="checkbox" id="lp-aktiv" ${sk.aktiv !== false ? "checked" : ""}> Aktiv</label>
        <div class="actions"><button class="btn primary" type="submit">Lagre</button><button class="btn" type="button" data-act="liqAvbryt">Avbryt</button>${sk.id ? `<span class="sp"></span><button class="btn danger" type="button" data-act="liqSlettPost" data-id="${esc(sk.id)}">Slett</button>` : ""}</div>
      </form>` : `<div class="actions"><button class="btn" data-act="liqPost">Ny post</button></div>`}
    </div>
    <div class="card form"><h3>Før inn saldo</h3>
      <p class="hint">For enk-en (til Duett er koblet) og når nettbanken viser noe annet enn Unimicro. Det nyeste tallet per konto brukes.</p>
      ${ss ? `<form id="liqSaldoForm" class="form" style="padding:0" data-bevar>
        <div class="row">
          <label class="f">Selskap<select class="txt" id="ls-selskap">${selValg(ss.selskap || "enk")}</select></label>
          <label class="f">Type<select class="txt" id="ls-type"><option value="bank">Bankkonto</option><option value="kreditt" ${ss.type === "kreditt" ? "selected" : ""}>Kassekreditt / driftskreditt</option></select></label>
          <label class="f">Konto<input class="txt" id="ls-konto" value="${esc(ss.konto || "")}" placeholder="F.eks. Driftskonto" required></label>
          <label class="f">Saldo / trukket (kr)<input class="txt" id="ls-saldo" inputmode="decimal" required></label>
          <label class="f">Ramme (kreditt)<input class="txt" id="ls-ramme" inputmode="decimal"></label>
          <label class="f">Dato<input class="txt" type="date" id="ls-dato" value="${iDag()}" required></label>
        </div>
        <div class="actions"><button class="btn primary" type="submit">Lagre saldo</button><button class="btn" type="button" data-act="liqAvbrytSaldo">Avbryt</button></div>
      </form>` : `<div class="actions"><button class="btn primary" data-act="liqNySaldo">Før inn saldo</button></div>`}
      <div class="tablewrap"><table class="grid"><thead><tr><th>Dato</th><th>Konto</th><th class="n">Saldo</th><th></th></tr></thead><tbody>
      ${saldo.map(s => `<tr><td>${esc(dmyLang(s.dato))}</td><td>${esc(s.konto)}<div class="hint">${esc(SELSKAP[s.selskap] || s.selskap)}${s.type === "kreditt" ? ` · ramme ${krK(tall(s.ramme))}` : ""}${s.av ? ` · ${esc(s.av)}` : ""}</div></td><td class="n">${krK(tall(s.saldo))}</td><td><button class="btn sm ghost" data-act="liqSlettSaldo" data-id="${esc(s.id)}" title="Slett">✕</button></td></tr>`).join("") || `<tr><td colspan="4" class="hint">Ingenting ført inn ennå.</td></tr>`}
      </tbody></table></div>
    </div></div>`;
  }

  /* ---------- hendelser ---------- */
  function klikk(el) {
    const a = el.dataset.act; if (!a || !a.startsWith("liq")) return false;
    const l = L();
    if (a === "liqLast") { l.status = "ny"; last(true); }
    else if (a === "liqDetalj") { l.vis[el.dataset.s] = !l.vis[el.dataset.s]; render(); }
    else if (a === "liqPost") { l.skjema = el.dataset.id ? { ...l.poster.poster.find(p => p.id === el.dataset.id) } : {}; render(); }
    else if (a === "liqAvbryt") { S.utkast.delete("liqPostForm|" + (l.skjema?.id || "")); l.skjema = null; render(); }
    else if (a === "liqSlettPost") { if (l.bekreft !== el.dataset.id) { l.bekreft = el.dataset.id; toast("Trykk «Slett» igjen for å bekrefte."); setTimeout(() => { if (l.bekreft === el.dataset.id) l.bekreft = null; }, 4000); return true; } const id = el.dataset.id; l.bekreft = null; l.skjema = null; lagre(p => { p.poster = p.poster.filter(x => x.id !== id); }); }
    else if (a === "liqNySaldo") { l.saldoSkjema = {}; render(); }
    else if (a === "liqAvbrytSaldo") { S.utkast.delete("liqSaldoForm|"); l.saldoSkjema = null; render(); }
    else if (a === "liqSlettSaldo") { const id = el.dataset.id; lagre(p => { p.saldo = p.saldo.filter(x => x.id !== id); }); }
    return true;
  }
  function endring(e) {
    const k = e.target.dataset && e.target.dataset.liq; if (!k) return false;
    const v = e.target.checked; lagre(p => { p.innst[k] = v; }); return true;
  }
  function submit(f) {
    const l = L(), v = id => (document.getElementById(id) || {}).value || "";
    if (f.id === "liqPostForm") {
      const motpart = v("lp-motpart"), selskap = v("lp-selskap");
      if (motpart === selskap) { toast("Motparten kan ikke være samme selskap."); return true; }
      const p = { id: l.skjema.id || nyId(), tekst: v("lp-tekst").trim(), selskap, retning: v("lp-retning"), belop: tall(v("lp-belop")), dato: v("lp-dato"), gjentak: v("lp-gjentak"), til: v("lp-til"), motpart, merknad: v("lp-merknad").trim(), aktiv: document.getElementById("lp-aktiv").checked };
      S.utkast.delete("liqPostForm|" + (l.skjema.id || "")); l.skjema = null;
      lagre(d => { const i = d.poster.findIndex(x => x.id === p.id); if (i >= 0) d.poster[i] = p; else d.poster.push(p); });
      return true;
    }
    if (f.id === "liqSaldoForm") {
      const s = { id: nyId(), selskap: v("ls-selskap"), type: v("ls-type"), konto: v("ls-konto").trim(), saldo: tall(v("ls-saldo")), ramme: tall(v("ls-ramme")), dato: v("ls-dato"), av: (S.bruker && S.bruker.navn) || "" };
      S.utkast.delete("liqSaldoForm|"); l.saldoSkjema = null;
      lagre(d => { d.saldo.push(s); });
      return true;
    }
    return false;
  }

  return { harTilgang, sjekkTilgang, last, vis, klikk, endring, submit, _prognose: prognose, _forekomster: forekomster };
})();
window.Liq = Liq;
