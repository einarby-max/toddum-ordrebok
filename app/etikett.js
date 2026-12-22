/* Etiketter: gårdsmelk på Brother QL-1110NWB med DK-22246-rullen (103,6 mm bred).
   Design, mål og tekster er de samme som i etikettprogrammet «Toddum etiketter.html» (Etiketter i SharePoint-området Toddum).
   Hver størrelse har sin egen strekkode. Tom strekkode gir etikett uten strekkode, og siden sier fra. */
const Etikett = (() => {
  const STR = {
    "1": { volum: "1 liter", pakning: "pose", strekkode: "10111206" },
    "3": { volum: "3 liter", pakning: "bøtte", strekkode: "2010324000004" },   /* 20 + Susoft-ID 10324 + 00000 + kontrollsiffer */
  };
  const MELK = {
    varenavn: "Pasteurisert melk", ingred: "Ingredienser: <b>Kumelk</b>. Fett: 4,45 %, Protein: 3,67 %", allergen: "Allergener: Melk",
    oppbevaring: "Vendes før bruk. Kjølevare 0–4 grader.", holdtekst: "Holdbar til, men ofte god etter:", dager: 7,
  };
  const MAKS = 100;
  const E = () => S.et || (S.et = { str: "1", dato: forslagDato(), antall: 1 });
  function forslagDato() { const d = new Date(); d.setDate(d.getDate() + MELK.dager); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; }
  const visDato = d => { if (!d) return ""; const [å, m, dd] = d.split("-"); return `${dd}.${m}.${å.slice(2)}`; };

  /* Code 128: tegnsett C for et likt antall siffer, ellers tegnsett B. */
  const C128 = ["11011001100","11001101100","11001100110","10010011000","10010001100","10001001100","10011001000","10011000100","10001100100","11001001000","11001000100","11000100100","10110011100","10011011100","10011001110","10111001100","10011101100","10011100110","11001110010","11001011100","11001001110","11011100100","11001110100","11101101110","11101001100","11100101100","11100100110","11101100100","11100110100","11100110010","11011011000","11011000110","11000110110","10100011000","10001011000","10001000110","10110001000","10001101000","10001100010","11010001000","11000101000","11000100010","10110111000","10110001110","10001101110","10111011000","10111000110","10001110110","11101110110","11010001110","11000101110","11011101000","11011100010","11011101110","11101011000","11101000110","11100010110","11101101000","11101100010","11100011010","11101111010","11001000010","11110001010","10100110000","10100001100","10010110000","10010000110","10000101100","10000100110","10110010000","10110000100","10011010000","10011000010","10000110100","10000110010","11000010010","11001010000","11110111010","11000010100","10001111010","10100111100","10010111100","10010011110","10111100100","10011110100","10011110010","11110100100","11110010100","11110010010","11011011110","11011110110","11110110110","10101111000","10100011110","10001011110","10111101000","10111100010","11110101000","11110100010","10111011110","10111101110","11101011110","11110101110","11010000100","11010010000","11010011100","11000111010"];
  /* EAN-13 med hjelpestreker og stille soner. */
  const VENSTRE = ["0001101", "0011001", "0010011", "0111101", "0100011", "0110001", "0101111", "0111011", "0110111", "0001011"];
  const PARITET = ["LLLLLL", "LLGLGG", "LLGGLG", "LLGGGL", "LGLLGG", "LGGLLG", "LGGGLL", "LGLGLG", "LGLGGL", "LGGLGL"];
  const omvendt = s => [...s].map(b => b === "1" ? "0" : "1").join("");
  function eanSVG(kode) {
    const s = [...kode].map(Number), høyre = n => omvendt(VENSTRE[n]), G = n => [...høyre(n)].reverse().join("");
    const bits = "101" + s.slice(1, 7).map((n, i) => PARITET[s[0]][i] === "L" ? VENSTRE[n] : G(n)).join("") + "01010" + s.slice(7).map(høyre).join("") + "101";
    const q = 11, W = q + bits.length + 7, H = 62, hjelp = i => i < 3 || (i > 44 && i < 50) || i > 91;
    const r = [...bits].map((b, i) => b === "1" ? `<rect x="${q + i}" y="0" width="1" height="${hjelp(i) ? H + 5 : H}"/>` : "").join("");
    const tall = (x, n) => `<text x="${x}" y="${H + 10}" font-size="10" font-family="Arial" text-anchor="middle">${n}</text>`;
    const tekst = tall(q - 5, s[0]) + s.slice(1, 7).map((n, i) => tall(q + 6.5 + 7 * i, n)).join("") + s.slice(7).map((n, i) => tall(q + 53.5 + 7 * i, n)).join("");
    return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${W} ${H + 12}" shape-rendering="crispEdges">${r}${tekst}</svg>`;
  }
  function strekkodeSVG(txt) {
    if (/^\d{13}$/.test(txt)) return eanSVG(txt);
    const v = /^(\d\d)+$/.test(txt) ? [105, ...txt.match(/\d\d/g).map(Number)] : [104, ...[...txt].map(c => c.charCodeAt(0) - 32)];
    v.push(v.reduce((s, x, i) => s + x * (i || 1), 0) % 103);
    const bits = v.map(x => C128[x]).join("") + C128[106] + "11", q = 10, W = bits.length + 2 * q, H = 50;
    const r = [...bits].map((b, i) => b === "1" ? `<rect x="${q + i}" y="0" width="1" height="${H}"/>` : "").join("");
    return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${W} ${H + 13}" preserveAspectRatio="none" shape-rendering="crispEdges">${r}<text x="${W / 2}" y="${H + 11}" font-size="10" font-family="Arial" text-anchor="middle">${esc(txt)}</text></svg>`;
  }
  function etikett() {
    const e = E(), s = STR[e.str];
    return `<div class="mlabel"><img class="bg" src="assets/etikett-gardsmelk.png" alt="">
      <div class="t navn">${esc(MELK.varenavn)} <span class="vol">${esc(s.volum)}</span></div>
      <div class="t ing">${MELK.ingred}<br>${esc(MELK.allergen)}</div>
      <div class="t hold">${esc(MELK.oppbevaring)}<br>${esc(MELK.holdtekst)} <b>${esc(visDato(e.dato))}</b></div>
      <div class="cb">${s.strekkode ? strekkodeSVG(s.strekkode) : ""}</div></div>`;
  }

  function vis() {
    const e = E(), s = STR[e.str];
    return `<h2>Melkeetiketter</h2><p class="sub">Gårdsmelk til Gårdsbutikken. Skrives ut på Brother-skriveren med DK-22246-rullen.</p>
      <div class="etgrid"><div class="card form">
        <div class="modus" role="radiogroup" aria-label="Størrelse">${Object.entries(STR).map(([k, x]) => `<label class="seg"><input type="radio" name="et-str" id="et-str-${k}" value="${k}" data-keep="0" ${k === e.str ? "checked" : ""}><span>${esc(x.volum)} ${esc(x.pakning)}</span></label>`).join("")}</div>
        <div class="row">
          <label class="f">Holdbar til<input class="txt" type="date" id="et-dato" value="${esc(e.dato)}"></label>
          <label class="f">Antall etiketter<input class="txt" type="number" id="et-antall" min="1" max="${MAKS}" value="${e.antall}"></label>
        </div>
        ${s.strekkode ? "" : `<div class="notice" style="margin:0">Etiketten for ${esc(s.volum)} har ingen strekkode ennå. Den må slås inn for hånd i kassa.</div>`}
        <div class="actions"><button class="btn primary big" data-act="etSkriv" ${e.dato ? "" : "disabled"}>Skriv ut</button></div>
        <p class="hint" style="margin:0">Datoen foreslås ${MELK.dager} dager fram. Velg etikettstørrelse 102 × 152 mm i utskriftsdialogen.</p>
      </div><div class="etvis">${etikett()}</div></div>`;
  }

  function skrivUt() {
    let ut = document.getElementById("printArea");
    if (!ut) { ut = document.createElement("div"); ut.id = "printArea"; document.body.append(ut); }
    ut.innerHTML = etikett().repeat(E().antall);
    /* Bildet må være ferdig lastet før utskriften åpnes. */
    Promise.all([...ut.querySelectorAll("img")].map(i => i.decode())).then(() => window.print())
      .catch(() => { ut.innerHTML = ""; toast("Fikk ikke hentet etikettbildet. Sjekk nettet og prøv igjen."); });
  }
  /* Tømmes etter utskrift, så vanlig utskrift av ordreboka ikke påvirkes. */
  window.addEventListener("afterprint", () => { const ut = document.getElementById("printArea"); if (ut) ut.innerHTML = ""; });

  function klikk(el) { if (el.dataset.act !== "etSkriv") return false; skrivUt(); return true; }
  function endring(ev) {
    const t = ev.target, e = E();
    if (t.name === "et-str") e.str = t.value;
    else if (t.id === "et-dato") e.dato = t.value;
    else if (t.id === "et-antall") { e.antall = Math.max(1, Math.min(MAKS, parseInt(t.value, 10) || 1)); t.value = e.antall; }
    else return false;
    render(); return true;
  }
  return { vis, klikk, endring };
})();
window.Etikett = Etikett;
