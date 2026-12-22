/* Etiketter til Gårdsbutikken: kjøtt, gårdsmelk, pizza, Lillelunden og Oste-VM, på Brother QL-1110NWB.
   Design og mål er de samme som i det gamle etikettprogrammet «Toddum etiketter.html»; stilene ligger i etikett.css.
   Varer, priser og tekster ligger i SharePoint (Toddum › Etiketter/etiketter.json), så alle PC-er bruker det samme
   og ingenting av det ligger i det offentlige repoet. Bare melketeksten har en reserve her. */
const Etikett = (() => {
  const FIL = "Etiketter/etiketter.json", LOGG = "ordrebok_etikett_logg_v1", FERSK = 5 * 60 * 1000;
  const TYPER = {
    kjott: { navn: "Kjøtt", rull: "DK-22212", papir: "62 × 100 mm", maks: 50 },
    melk: { navn: "Gårdsmelk", rull: "DK-22246", papir: "102 × 152 mm", maks: 100 },
    pizza: { navn: "Pizza", rull: "DK-22205", papir: "62 × 100 mm", maks: 100 },
    lille: { navn: "Lillelunden", rull: "DK-22205", papir: "62 × 29 mm", maks: 200 },
    vm: { navn: "Oste-VM", rull: "DK-22205", papir: "62 × 40 mm", maks: 20 },
  };
  const STR = { "1": { volum: "1 liter", pakning: "pose" }, "3": { volum: "3 liter", pakning: "bøtte" } };
  const MELK = {
    varenavn: "Pasteurisert melk", ingred: "Ingredienser: <b>Kumelk</b>. Fett: 4,45 %, Protein: 3,67 %", allergen: "Allergener: Melk",
    oppbevaring: "Vendes før bruk. Kjølevare 0–4 grader.", holdtekst: "Holdbar til, men ofte god etter:", dager: 7,
    strekkode1: "10111206", strekkode3: "2010324000004",   /* 3 liter: 20 + Susoft-ID 10324 + 00000 + kontrollsiffer */
  };

  const E = () => S.et || (S.et = { type: "melk", visning: "skriv", vare: {}, antall: {}, vekt: "", vk: "prod", str: "1", dato: "", data: null, etag: "", hentet: 0, henter: false, feil: "", meld: null });
  const D = t => { const d = E().data; return d && d[t]; };
  const melk = () => ({ ...MELK, ...((D("melk") || {}).felles || {}) });
  const varer = t => (t === "vm" ? (D("vm") || {}).oster : (D(t) || {}).varer) || [];
  const valgt = t => varer(t)[E().vare[t] || 0];
  const antall = t => E().antall[t] || 1;
  const klem = (t, v) => Math.max(1, Math.min(TYPER[t].maks, parseInt(v, 10) || 1));
  function hent() {
    const e = E();
    if (e.henter || (e.hentet && Date.now() - e.hentet < FERSK) || !S.db || e.visning === "priser" && e.data) return;
    e.henter = true;
    Store.hentJson(null, FIL).then(r => { if (r && !e.data && !e.rort) e.type = "kjott"; e.data = r ? r.data : null; e.etag = r ? r.etag : ""; e.feil = r ? "" : `Fant ikke ${FIL} i SharePoint-området Toddum.`; })
      .catch(x => { e.feil = x.status === 0 ? "Sjekk nettforbindelsen." : x.status === 403 ? "Kontoen din mangler tilgang til mappen Etiketter i SharePoint." : "SharePoint svarte ikke som ventet."; })
      .finally(() => { e.henter = false; e.hentet = Date.now(); if (S.tab === "etikett") render(); });
  }

  /* ---------- Små hjelpere ---------- */
  const kr = n => Number(n || 0).toLocaleString("nb-NO", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const kg = n => Number(n || 0).toLocaleString("nb-NO", { minimumFractionDigits: 3 });
  const fet = s => esc(s || "").replace(/&lt;(\/?)b&gt;/g, "<$1b>");   /* bare fet skrift slipper gjennom */
  const gram = v => { const n = parseInt(String(v || "").replace(/\D/g, ""), 10); return n ? n + " g" : "–"; };
  const tall = v => parseFloat(String(v).replace(/\s/g, "").replace(",", "."));
  function forslagDato() { const d = new Date(); d.setDate(d.getDate() + (parseInt(melk().dager, 10) || 7)); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; }
  const melkDato = () => E().dato || forslagDato();
  const visDato = d => { if (!d) return ""; const [å, m, dd] = d.split("-"); return `${dd}.${m}.${å.slice(2)}`; };
  /* 0,724 er kilo. Hele tall fra 20 og opp uten komma tolkes som gram. */
  function parseVekt(s) {
    s = String(s || "").trim().replace(/\s/g, "").replace(",", ".");
    if (!s) return null;
    let v = Number(s);
    if (!(v > 0)) return NaN;
    if (v >= 20 && !s.includes(".")) v /= 1000;
    return Math.round(v * 1000) / 1000;
  }
  const kontroll = d12 => (10 - [...d12].reduce((s, c, i) => s + c * (i % 2 ? 3 : 1), 0) % 10) % 10;
  /* Butikkens koder: prefiks (2) + Susoft-ID (5) + 5 sifre (vekt i gram for kjøtt, ellers 00000) + kontrollsiffer. */
  const lagEan = (prefiks, id, siste = "00000") => { const d = prefiks + String(id).padStart(5, "0") + siste; return d + kontroll(d); };

  /* Code 128: tegnsett C for et likt antall siffer, ellers tegnsett B. */
  const C128 = ["11011001100","11001101100","11001100110","10010011000","10010001100","10001001100","10011001000","10011000100","10001100100","11001001000","11001000100","11000100100","10110011100","10011011100","10011001110","10111001100","10011101100","10011100110","11001110010","11001011100","11001001110","11011100100","11001110100","11101101110","11101001100","11100101100","11100100110","11101100100","11100110100","11100110010","11011011000","11011000110","11000110110","10100011000","10001011000","10001000110","10110001000","10001101000","10001100010","11010001000","11000101000","11000100010","10110111000","10110001110","10001101110","10111011000","10111000110","10001110110","11101110110","11010001110","11000101110","11011101000","11011100010","11011101110","11101011000","11101000110","11100010110","11101101000","11101100010","11100011010","11101111010","11001000010","11110001010","10100110000","10100001100","10010110000","10010000110","10000101100","10000100110","10110010000","10110000100","10011010000","10011000010","10000110100","10000110010","11000010010","11001010000","11110111010","11000010100","10001111010","10100111100","10010111100","10010011110","10111100100","10011110100","10011110010","11110100100","11110010100","11110010010","11011011110","11011110110","11110110110","10101111000","10100011110","10001011110","10111101000","10111100010","11110101000","11110100010","10111011110","10111101110","11101011110","11110101110","11010000100","11010010000","11010011100","11000111010"];
  /* EAN-13 med hjelpestreker og stille soner. Målene er litt ulike på melk og på 62 mm-rullen. */
  const EAN_MELK = { q: 11, h: 7, H: 62, tall0: 5, tallY: 10, bunn: 12, skrift: "Arial" };
  const EAN_RULL = { q: 9, h: 5, H: 60, tall0: 4, tallY: 11, bunn: 13, skrift: "Etikett Sans,Arial" };
  const VENSTRE = ["0001101", "0011001", "0010011", "0111101", "0100011", "0110001", "0101111", "0111011", "0110111", "0001011"];
  const PARITET = ["LLLLLL", "LLGLGG", "LLGGLG", "LLGGGL", "LGLLGG", "LGGLLG", "LGGGLL", "LGLGLG", "LGLGGL", "LGGLGL"];
  const omvendt = s => [...s].map(b => b === "1" ? "0" : "1").join("");
  function eanSVG(kode, m = EAN_RULL) {
    const s = [...kode].map(Number), høyre = n => omvendt(VENSTRE[n]), G = n => [...høyre(n)].reverse().join("");
    const bits = "101" + s.slice(1, 7).map((n, i) => PARITET[s[0]][i] === "L" ? VENSTRE[n] : G(n)).join("") + "01010" + s.slice(7).map(høyre).join("") + "101";
    const { q, H } = m, W = q + bits.length + m.h, hjelp = i => i < 3 || (i > 44 && i < 50) || i > 91;
    const r = [...bits].map((b, i) => b === "1" ? `<rect x="${q + i}" y="0" width="1" height="${hjelp(i) ? H + 5 : H}"/>` : "").join("");
    const tall = (x, n) => `<text x="${x}" y="${H + m.tallY}" font-size="10" font-family="${m.skrift}" text-anchor="middle">${n}</text>`;
    const tekst = tall(q - m.tall0, s[0]) + s.slice(1, 7).map((n, i) => tall(q + 6.5 + 7 * i, n)).join("") + s.slice(7).map((n, i) => tall(q + 53.5 + 7 * i, n)).join("");
    return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${W} ${H + m.bunn}" shape-rendering="crispEdges">${r}${tekst}</svg>`;
  }
  function strekkodeSVG(txt) {
    if (/^\d{13}$/.test(txt)) return eanSVG(txt, EAN_MELK);
    const v = /^(\d\d)+$/.test(txt) ? [105, ...txt.match(/\d\d/g).map(Number)] : [104, ...[...txt].map(c => c.charCodeAt(0) - 32)];
    v.push(v.reduce((s, x, i) => s + x * (i || 1), 0) % 103);
    const bits = v.map(x => C128[x]).join("") + C128[106] + "11", q = 10, W = bits.length + 2 * q, H = 50;
    const r = [...bits].map((b, i) => b === "1" ? `<rect x="${q + i}" y="0" width="1" height="${H}"/>` : "").join("");
    return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${W} ${H + 13}" preserveAspectRatio="none" shape-rendering="crispEdges">${r}<text x="${W / 2}" y="${H + 11}" font-size="10" font-family="Arial" text-anchor="middle">${esc(txt)}</text></svg>`;
  }
  /* ---------- Stripen: hvit tekst bakes inn i bildet, ellers gjør utskriften den grå ---------- */
  const striper = {};
  let stripeBilde = null, stripeLaster = null;
  function klargjorStripe() {
    if (!stripeLaster) {
      const b = new Image(); b.src = "assets/etikett-stripe.png";
      stripeLaster = Promise.all([b.decode(), document.fonts.load('100px "Etikett Serif"'), document.fonts.load('12px "Etikett Sans"'), document.fonts.load('700 12px "Etikett Sans"')])
        .then(() => { stripeBilde = b; if (S.tab === "etikett") render(); }).catch(() => { stripeLaster = null; });
    }
    return stripeLaster;
  }
  function stripe(txt) {
    if (!stripeBilde) return `<img src="assets/etikett-stripe.png" alt=""><span>${esc(txt)}</span>`;
    if (!striper[txt]) {
      const W = 1320, H = Math.round(W * 9 / 56), c = document.createElement("canvas"); c.width = W; c.height = H;
      const x = c.getContext("2d"); x.drawImage(stripeBilde, 0, 0, W, H);
      let fs = Math.round(H * .72); x.font = `${fs}px "Etikett Serif"`;
      while (x.measureText(txt).width > W * .86 && fs > 10) { fs -= 2; x.font = `${fs}px "Etikett Serif"`; }
      x.fillStyle = "#fff"; x.textAlign = "center"; x.textBaseline = "middle";
      const m = x.measureText(txt);
      x.fillText(txt, W / 2, H / 2 + (m.actualBoundingBoxAscent - m.actualBoundingBoxDescent) / 2);
      const d = x.getImageData(0, 0, W, H);
      for (let i = 0; i < d.data.length; i += 4) { d.data[i] = d.data[i + 1] = d.data[i + 2] = d.data[i] > 127 ? 255 : 0; d.data[i + 3] = 255; }
      x.putImageData(d, 0, 0); striper[txt] = c.toDataURL("image/png");
    }
    return `<img src="${striper[txt]}" alt="${esc(txt)}">`;
  }

  /* ---------- Etikettene ---------- */
  function beregn(t, p) {
    if (t === "melk") return { ean: melk()["strekkode" + E().str] || "", feil: "" };
    if (!p) return { feil: "Ingen varer er lagt inn. Se «Varer og priser»." };
    if (t === "vm") return { feil: "" };
    const F = D(t).felles, id = String(p.id || "");
    if (!/^\d{2}$/.test(F.prefiks || "")) return { feil: "Strekkodeprefikset må være 2 sifre. Se «Varer og priser»." };
    if (!(t === "lille" ? /^\d{1,5}$/ : /^\d{5}$/).test(id)) return { feil: `${p.kort} mangler Susoft-ID. Legg den inn under «Varer og priser».` };
    if (t === "lille") return { ean: lagEan(F.prefiks, id), feil: "" };
    if (t === "pizza") return +p.pris > 0 ? { ean: lagEan(F.prefiks, id), feil: "" } : { feil: `${p.kort} mangler pris.` };
    const v = parseVekt(p.fast || E().vekt);
    if (v === null) return { v, feil: "", tom: true };
    if (isNaN(v)) return { v, feil: "Vekten må være et tall, for eksempel 0,724." };
    if (v > 9.999) return { v, feil: "Vekten må være under 10 kg." };
    if (!(+p.kgpris > 0)) return { v, feil: `${p.kort} mangler kilopris.` };
    return { v, pris: Math.round(v * p.kgpris * 100) / 100, ean: lagEan(F.prefiks, id, String(Math.round(v * 1000)).padStart(5, "0")), feil: "" };
  }
  function kjottLapp(p, r) {
    const F = D("kjott").felles;
    return `<div class="etk ek"><img class="ek-logo" src="assets/etikett-logo.png" alt="">
      <div class="ek-stripe">${stripe(p.kort)}</div>
      <div class="ek-navn">${esc(p.varenavn)}</div>
      <div class="ek-ing">Ingredienser: ${esc(p.ingred)}.${p.notat ? ` ${esc(p.notat)}.` : ""}</div>
      <div class="ek-opph"><span>Født i: ${esc(F.fodt)}</span><span>Oppalt i: ${esc(F.oppalt)}</span><span>Ref.nr: ${esc(F.ref)}</span><span>Slaktet i: ${esc(F.slaktet)}</span><span>Skåret ned i: ${esc(F.skaaret)}</span></div>
      <div class="ek-strek"></div>
      <div class="ek-tall"><div><i>NETTOVEKT</i><b>${r.v ? kg(r.v) + " kg" : "–"}</b></div><div><i>KR/KG</i><b>${kr(p.kgpris)}</b></div><div class="ek-sum"><i>Å BETALE</i><b>${r.ean ? kr(r.pris) + " kr" : "–"}</b></div></div>
      <div class="ek-strek"></div>
      <div class="ek-koder"><div class="ek-ean">${r.ean ? eanSVG(r.ean) : ""}</div><div class="ek-id"><small>NORGE</small><b>${esc(F.idmerke)}</b><small>EFTA</small></div></div>
      <div class="ek-bunn"><img class="ek-segl" src="assets/etikett-seal.png" alt=""><img class="ek-ku" src="assets/etikett-cow.png" alt="">
        <div class="ek-dato">Pakket: ${esc(p.pakket)}<br>Fryst: ${esc(p.fryst)}<br>Best før: ${esc(p.bestfor)}<br><b>FRYSEVARE -18 °C</b></div></div>
      <div class="ek-pakker">${esc(F.pakker)} for ${esc(F.ansvarlig)}</div></div>`;
  }
  const PIZZA_IKON = `<svg class="ep-ikon" viewBox="0 0 100 100" xmlns="http://www.w3.org/2000/svg"><path d="M50 95 L7.5 21.4 A85 85 0 0 1 92.5 21.4 Z" fill="none" stroke="#000" stroke-width="6" stroke-linejoin="round"/><path d="M13.5 31.8 A73 73 0 0 1 86.5 31.8" fill="none" stroke="#000" stroke-width="7"/><circle cx="37" cy="44" r="5.5"/><circle cx="63" cy="44" r="5.5"/><circle cx="50" cy="57" r="5.5"/><circle cx="43" cy="71" r="5"/><circle cx="56" cy="78" r="4"/></svg>`;
  function pizzaLapp(p, r) {
    const F = D("pizza").felles;
    let fs = 8.5; while (fs > 5 && p.kort.length * fs * .52 > 56) fs -= .5;
    return `<div class="etk ek ep"><div class="ep-topp"><img class="ek-logo" src="assets/etikett-logo.png" alt="">
        <div class="ek-stripe">${stripe(p.kort)}</div>
        <div class="ep-fra">Pizza fra <b>${esc(F.fra)}</b></div>
        <div class="ep-under">${esc(F.undertekst)}</div>
        <div class="ek-strek"></div>
        <div class="ep-ing"><b>Ingredienser:</b> ${fet(p.ingred)}</div>
        <div class="ep-info">Allergener i fet skrift. ${esc(F.oppbevaring)}</div>
        <div class="ep-bunn"><div class="ep-tall"><div><i>NETTOVEKT</i>${gram(p.vekt)}</div><div><i>BEST FØR</i>${esc(p.bestfor)}</div><div class="ep-pris">${+p.pris > 0 ? esc(p.pris) + ",-" : "–"}</div></div><img class="ep-segl" src="assets/etikett-seal.png" alt="">${PIZZA_IKON}<div class="ep-ean">${r.ean ? eanSVG(r.ean) : ""}</div></div>
        <div class="ek-pakker">${esc(F.ansvarlig)}</div></div>
      <div class="ep-klipp"><span>✂</span></div>
      <div class="ep-side"><div class="st">${esc(F.fra)} PIZZA</div><div class="sn" style="font-size:${fs}mm">${esc(p.kort)}</div><div class="ss">${esc(String(F.undertekst || "").replace(" Gårdsysteri", ""))} · ${gram(p.vekt)}</div></div></div>`;
  }
  function lilleLapp(p, r) {
    const F = D("lille").felles;
    return `<div class="etk el"><div class="el-topp"><div class="el-navn">${esc(p.kort)}</div>${/^j/i.test(F.visPris || "") && +p.pris > 0 ? `<div class="el-pris">${esc(p.pris)},-</div>` : ""}</div>
      <div class="el-fra">${esc(F.avsender)}</div><div class="el-ean">${r.ean ? eanSVG(r.ean) : ""}</div></div>`;
  }
  function vmLapp(o) {
    const V = D("vm");
    return `<div class="etk ev"><div><div class="ev-kode">${esc(o.kode)}</div><div class="ev-dato">${esc(V.ref)} ${esc(V.dato)}</div></div><div class="ev-bilde"><img src="${esc(o.bc)}" alt=""></div><div class="ev-bord">${esc(o.bord)}</div></div>`;
  }
  function kolliLapp(i, n) {
    const V = D("vm"), K = V.kolli;
    return `<div class="etk eo"><div class="eo-til">DELIVERY TO HERE:</div>
      <div class="eo-adr">${K.adresse.map(esc).join("<br>")}<br><span>${esc(K.telefon)}</span></div>
      <div class="eo-midt"><div class="eo-bilde"><img src="${esc(K.strekkode)}" alt=""></div><div class="eo-dato">Delivery date:<br><b>${esc(V.dato)}</b><br>${esc(V.ref)}</div></div>
      <div class="eo-slutt"><b>${esc(K.sluttTittel)}</b> ${esc(K.slutt)}</div>
      <div class="eo-bunn"><div class="eo-fra">FROM:<br><b>${esc(K.fra)}</b></div><div class="eo-nr">Parcel ${i} of ${n}</div></div></div>`;
  }
  function melkLapp(r) {
    const M = melk();
    return `<div class="mlabel"><img class="bg" src="assets/etikett-gardsmelk.png" alt="">
      <div class="t navn">${esc(M.varenavn)} <span class="vol">${esc(STR[E().str].volum)}</span></div>
      <div class="t ing">${fet(M.ingred)}<br>${esc(M.allergen)}</div>
      <div class="t hold">${esc(M.oppbevaring)}<br>${esc(M.holdtekst)} <b>${esc(visDato(melkDato()))}</b></div>
      <div class="cb">${r.ean ? strekkodeSVG(r.ean) : ""}</div></div>`;
  }
  const erKolli = t => t === "vm" && E().vk === "kolli";
  function lapp(t, p, r) {
    if (t === "melk") return melkLapp(r);
    if (erKolli(t)) return kolliLapp(1, antall("vm"));
    if (!p) return "";
    return { kjott: kjottLapp, pizza: pizzaLapp, lille: lilleLapp, vm: vmLapp }[t](p, r);
  }

  /* ---------- Siden ---------- */
  function vis() {
    const e = E(); hent(); klargjorStripe();
    if (!D(e.type) && e.type !== "melk") e.type = "melk";
    if (e.visning === "priser" && !D(e.type)) e.visning = "skriv";
    const vk = (id, navn) => `<label class="seg"><input type="radio" name="et-visning" id="et-v-${id}" value="${id}" data-keep="0" ${e.visning === id ? "checked" : ""}><span>${navn}</span></label>`;
    const typer = Object.entries(TYPER).filter(([t]) => t === "melk" || D(t));
    return `<h2>Etiketter</h2><p class="sub">Alle etiketter til Gårdsbutikken. Skrives ut på Brother-skriveren.</p>
      ${e.feil ? `<div class="notice">${e.data ? "Fikk ikke hentet siste varer og priser, så siden viser de forrige." : "Fikk ikke hentet varer og priser, så bare melkeetiketten kan skrives ut nå."} ${esc(e.feil)} <button class="btn sm" data-act="etHent">Prøv igjen</button></div>` : ""}
      ${e.henter && !e.data ? `<p class="hint">Henter varer og priser …</p>` : ""}
      <div class="modus" role="radiogroup" aria-label="Visning" style="margin-bottom:12px">${vk("skriv", "Skriv ut")}${D(e.type) ? vk("priser", "Varer og priser") : ""}${vk("logg", "Utskrevet")}</div>
      ${e.visning === "logg" ? visLogg() : `<div class="modus" role="radiogroup" aria-label="Etikettype" style="margin-bottom:14px">${typer.map(([t, x]) => `<label class="seg"><input type="radio" name="et-type" id="et-t-${t}" value="${t}" data-keep="0" ${t === e.type ? "checked" : ""}><span>${esc(x.navn)}</span></label>`).join("")}</div>
      ${e.visning === "priser" ? visPriser() : visSkriv()}`}`;
  }
  const segm = (navn, valg, na) => `<div class="modus" role="radiogroup">${valg.map(([v, l]) => `<label class="seg"><input type="radio" name="${navn}" id="${navn}-${v}" value="${v}" data-keep="0" ${v === na ? "checked" : ""}><span>${esc(l)}</span></label>`).join("")}</div>`;
  function visSkriv() {
    const e = E(), t = e.type, T = TYPER[t], p = valgt(t), r = beregn(t, p), kolli = erKolli(t);
    const pris = v => t === "kjott" ? kr(v.kgpris) + " kr/kg" : t === "vm" ? v.kode : +v.pris > 0 ? v.pris + ",-" : "";
    const valg = varer(t).length && !kolli ? `<div class="etvalg">${varer(t).map((v, i) => `<button type="button" class="etvare" data-act="etVare" data-i="${i}" aria-pressed="${i === (e.vare[t] || 0)}">${esc(v.kort || v.navn)}<small>${esc(pris(v))}</small></button>`).join("")}</div>` : "";
    const ant = navn => `<label class="f">${navn}<input class="txt" type="number" id="et-antall" data-keep="0" min="1" max="${T.maks}" value="${antall(t)}"></label>`;
    const knapp = tekst => `<button class="btn primary big" id="et-skriv" data-act="etSkriv" ${klar(r) ? "" : "disabled"}>${tekst}</button>`;
    const alle = tekst => `<button class="btn" data-act="etAlle">${tekst}</button>`;
    const M = {
      kjott: () => `<div class="row"><label class="f etvekt">Nettovekt (kg)<input class="txt" id="et-vekt" data-keep="0" inputmode="decimal" autocomplete="off" placeholder="0,000" value="${esc(p && p.fast || e.vekt)}" ${p && p.fast ? "disabled" : ""}></label>${ant("Antall")}<div class="etsum" id="et-sum">${sum(r)}</div></div>`,
      melk: () => `${segm("et-str", Object.entries(STR).map(([k, x]) => [k, `${x.volum} ${x.pakning}`]), e.str)}
        <div class="row"><label class="f">Holdbar til<input class="txt" type="date" id="et-dato" data-keep="0" value="${esc(melkDato())}"></label>${ant("Antall etiketter")}</div>
        ${r.ean ? "" : `<div class="notice" style="margin:0">Etiketten for ${esc(STR[e.str].volum)} har ingen strekkode. Den må slås inn for hånd i kassa.</div>`}`,
      pizza: () => `<div class="row">${ant("Antall esker")}</div>`,
      lille: () => `<div class="row">${ant("Antall lapper")}</div>`,
      vm: () => `<div class="row">${ant(kolli ? "Antall esker totalt" : "Antall etiketter")}</div>`,
    }[t]();
    const hint = {
      kjott: "Velg stykningsdel, tast vekten fra Vilteksperten-etiketten og trykk Enter.",
      melk: `Datoen foreslås ${parseInt(melk().dager, 10) || 7} dager fram.`,
      pizza: "Hver eske får én lapp med topp og side. Klipp langs den stiplede linjen: den store delen på lokket, den smale på siden av esken.",
      lille: "Klistres på Lillelunden-etiketten. Sjekk at navnet på lappen stemmer med varen.",
      vm: kolli ? "Én etikett per eske, nummerert «1 of 2», «2 of 2» osv. Fest den på toppen av esken." : "Én etikett på hver ost. Navnet vises bare her og skal ikke stå på osten. Dekk til all merking med Toddum-navn, logo eller strekkode.",
    }[t];
    return `<div class="etgrid"><div style="display:grid;gap:14px;min-width:0">
        ${t === "vm" ? `<div><b>${esc(D("vm").tittel)}</b></div>${segm("et-vk", [["prod", "Produktetikett (på hver ost)"], ["kolli", "Kolli-etikett (utenpå esken)"]], e.vk)}` : ""}${valg}
        <div class="card form">${M}
          <div class="actions">${knapp("Skriv ut")}${t === "lille" ? alle("Skriv ut én av hver vare") : t === "vm" && !kolli ? alle("Skriv ut én av hver ost") : ""}</div>
          <p class="etmeld ${meld(r).kl}" id="et-meld" role="status">${esc(meld(r).tekst)}</p>
          <p class="hint" style="margin:0">${hint}<br>Rull ${T.rull}. Velg papirstørrelse ${kolli ? "62 × 100 mm" : T.papir} i utskriftsdialogen.</p></div>
      </div><div class="etvis" id="et-vis">${lapp(t, p, r)}</div></div>`;
  }
  const klar = r => !r.feil && !r.tom;
  const sum = r => r.pris ? `Å betale<b>${kr(r.pris)} kr</b>` : "";
  const meld = r => r.feil ? { kl: "feil", tekst: r.feil } : { kl: "ok", tekst: E().meld || "" };
  /* Mens vekten tastes, oppdateres bare forhåndsvisningen, ikke feltet det skrives i. */
  function oppdater() {
    const t = E().type, p = valgt(t), r = beregn(t, p), m = meld(r);
    $("#et-vis").innerHTML = lapp(t, p, r);
    if ($("#et-sum")) $("#et-sum").innerHTML = sum(r);
    $("#et-skriv").disabled = !klar(r);
    $("#et-meld").className = "etmeld " + m.kl; $("#et-meld").textContent = m.tekst;
  }

  /* ---------- Utskrift ---------- */
  let skriver = false;
  function skriv(html, ferdig) {
    if (skriver) return;
    skriver = true;
    let ut = document.getElementById("printArea");
    if (!ut) { ut = document.createElement("div"); ut.id = "printArea"; document.body.append(ut); }
    /* Skrift og bilder må være ferdig lastet før utskriften åpnes. */
    Promise.resolve(klargjorStripe()).then(() => { ut.innerHTML = html(); return Promise.all([...ut.querySelectorAll("img")].map(i => i.decode())); })
      .then(() => { window.print(); ferdig(); render(); if (E().type === "kjott" && $("#et-vekt")) $("#et-vekt").focus(); })
      .catch(x => { console.warn(x); ut.innerHTML = ""; toast("Fikk ikke hentet etikettbildene. Sjekk nettet og prøv igjen."); })
      .finally(() => { skriver = false; });
  }
  /* Tømmes etter utskrift, så vanlig utskrift av ordreboka ikke påvirkes. */
  window.addEventListener("afterprint", () => { const ut = document.getElementById("printArea"); if (ut) ut.innerHTML = ""; });
  function skrivValgt() {
    const e = E(), t = e.type, p = valgt(t), r = beregn(t, p), n = antall(t), kolli = erKolli(t);
    if (!klar(r)) { render(); return; }
    skriv(() => kolli ? Array.from({ length: n }, (_, i) => kolliLapp(i + 1, n)).join("") : lapp(t, p, r).repeat(n), () => {
      const L = {
        kjott: () => [{ produkt: p.kort, id: p.id, vekt: r.v, kgpris: +p.kgpris, pris: r.pris, ean: r.ean }, `${n} × ${p.kort}, ${kg(r.v)} kg, ${kr(r.pris)} kr.`],
        melk: () => [{ produkt: `Gårdsmelk ${STR[e.str].volum} (${visDato(melkDato())})`, id: "", ean: r.ean }, `${n} melkeetiketter for ${STR[e.str].volum}, holdbar til ${visDato(melkDato())}.`],
        pizza: () => [{ produkt: "Pizza " + p.kort, id: p.id, vekt: (parseInt(p.vekt, 10) || 0) / 1000, pris: +p.pris, ean: r.ean }, `${n} × ${p.kort} (topp og side).`],
        lille: () => [null, `${n} strekkodelapper for ${p.kort}.`],
        vm: () => kolli ? [{ produkt: "Oste-VM kolli-etikett" }, `${n} kolli-etiketter.`] : [{ produkt: "Oste-VM " + p.kode }, `${n} × ${p.kode} (${p.navn}).`],
      }[t]();
      if (L[0]) loggfor(Array(n).fill(L[0]));
      e.meld = "Sendt til skriver: " + L[1];
      if (t === "kjott") e.vekt = "";
      if (["kjott", "lille"].includes(t) || t === "vm" && !kolli) e.antall[t] = 1;
    });
  }
  function skrivAlle() {
    const e = E(), t = e.type, L = varer(t).map(p => [p, beregn(t, p)]).filter(([, r]) => klar(r));
    if (!L.length) return;
    skriv(() => L.map(([p, r]) => lapp(t, p, r)).join(""), () => {
      if (t === "vm") loggfor(L.map(() => ({ produkt: "Oste-VM én av hver" })));
      e.meld = `Sendt til skriver: ${L.length} etiketter, én av hver.`;
    });
  }

  /* ---------- Utskrevet: loggen ligger i nettleseren på PC-en det skrives ut fra ---------- */
  function logg() { try { return JSON.parse(localStorage.getItem(LOGG)) || []; } catch (_) { return []; } }
  function lagreLogg(L) { try { localStorage.setItem(LOGG, JSON.stringify(L)); } catch (_) { toast("Loggen kunne ikke lagres i nettleseren."); } }
  function loggfor(rader) { const tid = new Date().toISOString(); lagreLogg(logg().concat(rader.map(r => ({ tid, id: "", vekt: 0, kgpris: 0, pris: 0, ean: "", ...r })))); }
  function visLogg() {
    const L = logg(), tot = new Map();
    for (const l of L) { const x = tot.get(l.produkt) || { n: 0, kg: 0, kr: 0 }; x.n++; x.kg += l.vekt; x.kr += l.pris; tot.set(l.produkt, x); }
    const s = k => L.reduce((a, l) => a + l[k], 0);
    if (!L.length) return `<div class="notice">Ingen etiketter er skrevet ut fra denne PC-en ennå.</div>`;
    return `<p><b>${L.length}</b> etiketter · <b>${s("vekt").toLocaleString("nb-NO", { maximumFractionDigits: 3 })}</b> kg · <b>${kr(s("pris"))}</b> kr i salgsverdi</p>
      <p class="hint">Gjelder utskrifter fra denne PC-en. Lillelunden-lapper telles ikke.</p>
      <div class="actions" style="margin-bottom:12px"><button class="btn" data-act="etCsv">Last ned som CSV</button><button class="btn" data-act="etAngre">Fjern siste linje</button><button class="btn danger" data-act="etTom">Tøm loggen</button></div>
      <div class="tablewrap" style="margin-bottom:14px"><table class="grid"><thead><tr><th>Produkt</th><th class="n">Antall</th><th class="n">Kg</th><th class="n">Kr</th></tr></thead><tbody>
      ${[...tot].map(([k, v]) => `<tr><td>${esc(k)}</td><td class="n">${v.n}</td><td class="n">${kg(v.kg)}</td><td class="n">${kr(v.kr)}</td></tr>`).join("")}</tbody></table></div>
      <h4>Siste utskrifter</h4><div class="tablewrap"><table class="grid"><thead><tr><th>Tid</th><th>Produkt</th><th>Strekkode</th><th class="n">Kg</th><th class="n">Kr</th></tr></thead><tbody>
      ${L.slice(-30).reverse().map(l => `<tr><td>${esc(new Date(l.tid).toLocaleString("nb-NO"))}</td><td>${esc(l.produkt)}</td><td>${esc(l.ean)}</td><td class="n">${kg(l.vekt)}</td><td class="n">${kr(l.pris)}</td></tr>`).join("")}</tbody></table></div>`;
  }
  function lastNedCsv() {
    const k = v => String(v).replace(".", ",");
    const rader = [["Tidspunkt", "Produkt", "Susoft-ID", "Vekt kg", "Kr/kg", "Pris", "EAN-13"]].concat(logg().map(l => [new Date(l.tid).toLocaleString("nb-NO"), l.produkt, l.id, k(l.vekt), k(l.kgpris), k(l.pris), l.ean]));
    const csv = "\ufeff" + rader.map(r => r.map(c => `"${String(c).replace(/"/g, '""')}"`).join(";")).join("\r\n");
    const a = document.createElement("a"), url = URL.createObjectURL(new Blob([csv], { type: "text/csv" }));
    a.href = url; a.download = "toddum-etiketter.csv"; a.click(); setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  /* ---------- Varer og priser: lagres i SharePoint og gjelder alle PC-er ---------- */
  const FELT = {
    kjott: [["kort", "Navn i stripe", "bred"], ["varenavn", "Varenavn", "bred"], ["id", "Susoft-ID"], ["kgpris", "Kr/kg"], ["pakket", "Pakket"], ["fryst", "Fryst"], ["bestfor", "Best før"], ["ingred", "Ingredienser", "bred"], ["fast", "Fast vekt (kg)"], ["notat", "Tilleggstekst", "lang"]],
    pizza: [["kort", "Navn", "bred"], ["id", "Susoft-ID"], ["pris", "Pris (kr)"], ["vekt", "Nettovekt (g)"], ["bestfor", "Best før"], ["ingred", "Ingredienser", "lang"], ["varenavn", "Varenavn i Susoft", "bred"]],
    lille: [["kort", "Navn på lapp", "bred"], ["id", "Susoft-ID"], ["pris", "Pris (kr)"]],
  };
  const FELLES = {
    kjott: [["ref", "Referansenr. (dyr)"], ["fodt", "Født i"], ["oppalt", "Oppalt i"], ["slaktet", "Slaktet i (land og nr.)"], ["skaaret", "Skåret ned i (land og nr.)"], ["idmerke", "ID-merke (anleggsnr.)"], ["pakker", "Pakket av"], ["ansvarlig", "Ansvarlig virksomhet"], ["prefiks", "Strekkodeprefiks"]],
    melk: [["varenavn", "Varenavn"], ["ingred", "Ingredienser"], ["allergen", "Allergener"], ["oppbevaring", "Oppbevaring"], ["holdtekst", "Holdbarhetstekst"], ["dager", "Holdbarhet (dager)"], ["strekkode1", "Strekkode 1 liter"], ["strekkode3", "Strekkode 3 liter"]],
    pizza: [["fra", "Produsent (stor tekst)"], ["undertekst", "Undertekst"], ["oppbevaring", "Oppbevaring"], ["ansvarlig", "Bunntekst"], ["prefiks", "Strekkodeprefiks"]],
    lille: [["avsender", "Liten tekst under navnet"], ["visPris", "Vis pris på lappen (ja/nei)"], ["prefiks", "Strekkodeprefiks"]],
  };
  function visPriser() {
    const t = E().type;
    if (t === "vm") return `<div class="notice">Oste-VM-etikettene er laget ferdig for ${esc(D("vm").dato)} og kan ikke endres her.</div>`;
    const F = t === "melk" ? melk() : D(t).felles, felt = FELT[t];
    const hint = {
      kjott: "Kilopris må være lik prisen i Susoft. Fast vekt brukes for pakker som alltid veier det samme (kjøttdeig).",
      melk: "Strekkodene må ligge på varen i Susoft.",
      pizza: "Prisen må være lik prisen i Susoft.", lille: "Prisen må være lik prisen i Susoft.",
    }[t];
    const fetHint = t === "pizza" || t === "melk" ? " Allergener skrives i fet skrift slik: &lt;b&gt;melk&lt;/b&gt;." : "";
    const rad = (v, i) => `<tr>${felt.map(([k, l, kl]) => `<td><input class="txt ${kl || ""}" id="etp-${i}-${k}" data-i="${i}" data-k="${k}" aria-label="${esc(l)}" value="${esc(v[k] ?? "")}"></td>`).join("")}</tr>`;
    return `<form id="etPrisForm" data-id="${t}" data-bevar="1"><p class="hint">${hint}${fetHint} Endringer gjelder på alle PC-er.</p>
      ${felt ? `<div class="tablewrap" style="margin-bottom:6px"><table class="grid etpris"><thead><tr>${felt.map(([, l]) => `<th>${esc(l)}</th>`).join("")}</tr></thead><tbody>${varer(t).concat([{}]).map(rad).join("")}</tbody></table></div>
        <p class="hint">Ny vare: fyll ut den tomme raden nederst. Fjern en vare ved å tømme navnet.</p>` : ""}
      <div class="card form"><h4>${t === "kjott" ? "Felles for hele dyret" : "Felles tekster"}</h4><div class="row">${FELLES[t].map(([k, l]) => `<label class="f">${esc(l)}<input class="txt" id="etf-${k}" data-f="${k}" value="${esc(F[k] ?? "")}"></label>`).join("")}</div>
      <div class="actions"><button class="btn primary lagre" type="submit" ${S.kunLes ? "disabled" : ""}>Lagre endringer</button></div><p class="etmeld feil" id="et-prisfeil" role="alert"></p></div></form>`;
  }
  function submit(form) {
    if (form.id !== "etPrisForm") return false;
    const e = E(), t = form.dataset.id, feil = [], felles = { ...(D(t).felles || {}) }, rader = [];
    form.querySelectorAll("[data-f]").forEach(i => { felles[i.dataset.f] = i.value.trim(); });
    form.querySelectorAll("[data-i]").forEach(i => { const r = rader[+i.dataset.i] || (rader[+i.dataset.i] = { ...(varer(t)[+i.dataset.i] || {}) }); r[i.dataset.k] = i.value.trim(); });
    const nye = rader.filter(r => r.kort);
    if (rader.length && !nye.length) feil.push("Minst én vare må stå igjen");
    for (const r of nye) {
      if (r.id && !(t === "lille" ? /^\d{1,5}$/ : /^\d{5}$/).test(r.id)) feil.push(`Susoft-ID for ${r.kort} må være ${t === "lille" ? "1–5" : "5"} sifre`);
      const k = t === "kjott" ? "kgpris" : "pris";
      r[k] = r[k] === "" ? 0 : tall(r[k]);
      if (!(r[k] >= 0) || t === "kjott" && !r[k]) feil.push(`Prisen for ${r.kort} må være et tall`);
      if (r.fast && !(parseVekt(r.fast) > 0)) feil.push(`Fast vekt for ${r.kort} må være et tall`);
    }
    if (t === "melk") {
      if (!(parseInt(felles.dager, 10) > 0)) feil.push("Holdbarhet må være et antall dager");
      for (const k of ["1", "3"]) { const s = felles["strekkode" + k]; if (/[^\x20-\x7e]/.test(s) || /^\d{13}$/.test(s) && kontroll(s.slice(0, 12)) !== +s[12]) feil.push(`Strekkoden for ${STR[k].volum} er ikke gyldig`); }
    } else if (!/^\d{2}$/.test(felles.prefiks)) feil.push("Strekkodeprefikset må være 2 sifre");
    if (feil.length) { $("#et-prisfeil").textContent = "Ikke lagret: " + feil.join("; ") + "."; return true; }
    const ny = { ...e.data, [t]: { ...D(t), felles, ...(rader.length ? { varer: nye } : {}) } };
    const knapp = form.querySelector("[type=submit]"); knapp.disabled = true;
    Store.skrivJson(null, FIL, ny, e.etag).then(r => {
      e.data = ny; e.etag = r.etag; e.vare[t] = 0; e.dato = "";
      if (document.activeElement) document.activeElement.blur();
      form.remove(); S.utkast.delete("etPrisForm|" + t);
      toast("✓ Lagret. Gjelder på alle PC-er."); render();
    }).catch(x => {
      knapp.disabled = false;
      toast(x.status === 412 ? "Noen andre har endret prisene i mellomtiden. Last siden på nytt og prøv igjen." : errMsg(x));
    });
    return true;
  }

  /* ---------- Hendelser ---------- */
  function klikk(el) {
    const e = E();
    switch (el.dataset.act) {
      case "etSkriv": skrivValgt(); return true;
      case "etAlle": skrivAlle(); return true;
      case "etHent": e.hentet = 0; render(); return true;
      case "etVare": if ((valgt(e.type) || {}).fast) e.vekt = ""; e.vare[e.type] = +el.dataset.i; e.meld = null; render(); if (e.type === "kjott") $("#et-vekt").focus(); return true;
      case "etCsv": lastNedCsv(); return true;
      case "etAngre": if (confirm("Fjerne siste linje fra loggen?")) { lagreLogg(logg().slice(0, -1)); render(); } return true;
      case "etTom": if (confirm("Tømme hele loggen? Dette kan ikke angres.")) { lagreLogg([]); render(); } return true;
    }
    return false;
  }
  function endring(ev) {
    const t = ev.target, e = E();
    if (t.name === "et-type") { e.rort = true; e.type = t.value; e.meld = null; }
    else if (t.name === "et-visning") e.visning = t.value;
    else if (t.name === "et-str") { e.str = t.value; e.meld = null; }
    else if (t.name === "et-vk") { e.vk = t.value; e.meld = null; }
    /* Tegnes ikke på nytt her: da ville et klikk rett fra feltet til «Skriv ut» gått tapt. */
    else if (t.id === "et-dato") { e.dato = t.value; oppdater(); return true; }
    else if (t.id === "et-antall") { t.value = e.antall[e.type] = klem(e.type, t.value); oppdater(); return true; }
    else return false;
    render(); return true;
  }
  function inndata(ev) {
    const t = ev.target, e = E();
    if (t.id === "et-vekt") { e.vekt = t.value; e.meld = null; }
    else if (t.id === "et-antall") e.antall[e.type] = klem(e.type, t.value);
    else return false;
    oppdater(); return true;
  }
  function tast(ev) {
    if (ev.key !== "Enter" || !["et-vekt", "et-antall"].includes(ev.target.id)) return false;
    ev.preventDefault(); skrivValgt(); return true;
  }
  return { vis, klikk, endring, inndata, tast, submit };
})();
window.Etikett = Etikett;
