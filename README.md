# Toddum ordrebok

Med ordreboka legger Toddum Gårdsysteri AS inn ukeordre. Fra ordrene lager den ysteriliste, pakkseddel, CMR og fakturagrunnlag. Brukerne logger inn med Toddum-kontoen i Microsoft 365, og alle data lagres i tre SharePoint-lister i området Toddum (`toddum.sharepoint.com/sites/team`):

- **Ordrebok Produkter**: varenummer er nøkkelen (kolonnen Tittel). Fasiten for varenummer er *Produktregister Toddum.xlsx*.
- **Ordrebok Kunder**: kunde-ID er nøkkelen, vanligvis kundenummeret.
- **Ordrebok Ordre**: én rad per kunde per uke. Varelinjene ligger som JSON i kolonnen `linjer`.

Appen er en ren nettside uten server. Den publiseres til GitHub Pages hver gang det kommer en endring på `main`, til adressen `https://ordre.toddum.com/`. Den gamle adressen `https://einarby-max.github.io/toddum-ordrebok/` sender videre dit. Kodelageret er offentlig. Det inneholder bare kode og det tomme CMR-skjemaet, ingen kunde- eller ordredata.

## Struktur

| Fil | Innhold |
|---|---|
| `app/index.html` | Oppsett og stil |
| `app/app.js` | Ukeordre, ysteriliste, kunder, produkter og PDF-er (pdf-lib) |
| `app/store.js` | Innlogging (MSAL) og lagring i SharePoint via Microsoft Graph |
| `app/config.js` | Klient-ID, tenant og SharePoint-område |
| `app/assets/cmr.pdf` | Tomt CMR-skjema som fylles ut |
| `app/sw.js`, `app/manifest.webmanifest` | Gjør appen installerbar på telefon |
| `.github/workflows/pages.yml` | Publiserer mappen `app` til GitHub Pages |

## Oppsett (gjøres én gang)

1. **GitHub Pages.** Gå til Settings › Pages og sett Source til «GitHub Actions».
2. **Entra.** Opprett appregistreringen «Toddum ordrebok» som Single-page application:
   - Redirect-URI er `https://einarby-max.github.io/toddum-ordrebok/`.
   - Legg til den delegerte Graph-tillatelsen `Sites.Manage.All` og gi administratorsamtykke.
3. **Konfigurasjon.** Skriv klient-ID-en inn i `app/config.js`.
4. **Første start.** Åpne appen og logg inn. Oppsettsiden oppretter listene og importerer startdata fra en JSON-eksport.
5. **Eget domene (gjort 23.10.2026).** CNAME-oppføringen `ordre.toddum.com` peker til `einarby-max.github.io` (DNS hos Dedia). Domenet er lagt inn under Settings › Pages med «Enforce HTTPS», og `https://ordre.toddum.com/` er lagt til som redirect-URI i Entra. Domeneinnstillingen ligger i GitHub, ikke i en CNAME-fil, fordi siden publiseres med GitHub Actions.

## Bruk på telefon

- **iPhone:** Åpne adressen i Safari, trykk Del og velg «Legg til på Hjem-skjerm».
- **Android:** Åpne adressen i Chrome, trykk menyen og velg «Installer app».

## Regler i appen

- **Batch:** Produksjonsdatoen skrives som DDMMÅÅ og ganges med 2. Eksempel: 17.02.26 gir 340452. Batch kan overstyres per varelinje.
- **Antall:** Oppgis i salgsenheten, det vil si beger, spann, kg eller liter. Skriver man «4dp», blir det fire detaljistpakninger.
- **Faste ordre:** Kan settes til hver uke, partallsuker eller oddetallsuker. De lagres på kunden.

## Etiketter

Fanen **Etiketter** skriver ut alle etikettene til Gårdsbutikken på Brother QL-1110NWB: kjøtt, gårdsmelk (1 og 3 liter), pizza, Lillelunden og Oste-VM.

- Varer, priser, tekster og strekkoder ligger i `Etiketter/etiketter.json` i SharePoint-området Toddum og endres under «Varer og priser». De gjelder på alle PC-er. Gamle versjoner finnes i versjonsloggen i SharePoint. **Legg dem ikke i repoet**, det er offentlig.
- Uten filen kan bare melkeetiketten skrives ut (reservetekst i `app/etikett.js`).
- Mål og utseende ligger i `app/etikett.css`. Hver etikettype har sin egen papirstørrelse (`@page`).
- Loggen «Utskrevet» ligger i nettleseren på PC-en det skrives ut fra.
- Skriftene Young Serif og Outfit har åpen lisens (SIL OFL 1.1).

## Likviditet (bare Einar og Silje)

Fanen **Likviditet** viser banksaldo, kassekreditt, kundefakturaer, regninger, skatter og en prognose for de neste 8 ukene for ysteriet og Siljes enk.

- Fanen vises bare for medlemmer av økonomiområdet. Ved oppstart spør appen SharePoint om området; får brukeren «ingen tilgang», vises ikke fanen. Det ligger ingen liste over brukere i koden.
- Tallene ligger **ikke** i Toddum-området der de ansatte er gjester, men i et eget privat område (`CONFIG.okonomi.sitePath`, `/sites/toddumokonomi`) som bare Einar og Silje er medlemmer av. Det er SharePoint som stenger andre ute, ikke bare appen.
- Filer i mappa `Likviditet` i områdets dokumentbibliotek: `ysteri.json` (øyeblikksbilde fra Unimicro, oppdateres av Claude) og `poster.json` (faste poster og saldoer som føres i appen).
- Ingen økonomitall ligger i dette kodelageret, som er offentlig.

## Sikkerhetskopi

Gå til `https://<adresse>/#oppsett` og velg «Last ned sikkerhetskopi (JSON)». Ingen kundedata ligger i dette kodelageret.
