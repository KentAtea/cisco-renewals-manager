# Temapakker – sådan laver du et nyt sæsontema (#275)

Et sæsontema (fx jul, nytår, påske) lægges ind i programmet som en **temapakke** under
Indstillinger → System → Sæsontema. Det kræver ikke en ny version af programmet. Programmet kontrollerer
pakken, før noget gemmes. En pakke, der ikke følger reglerne herunder, bliver afvist med en forklaring.

Programmet har temaet **Jul** med fra start (mappen `assets/temaer/jul/`). Det kommer af sig selv fra 1-12 til og med 26-12,
og administratoren kan rette perioden, slå "Automatisk" fra eller stoppe det. Jul-mappen er også et godt eksempel på en
temapakke: læg filerne i en .zip, skift navn, version og tegninger – og upload den.

## Pakken

- Én **.zip-fil** på højst **5 MB**.
- Alle filer ligger direkte i zip-filen – **ingen mapper**.
- Højst **10 filer**: beskrivelsen `tema.json` og billederne.
- Andre filer (programkode, skrifttyper, dokumenter …) er ikke tilladt.
- Hvert billede må højst fylde **1 MB** udpakket, og alt i alt højst 5 MB udpakket.

## Billederne

Alle billeder er valgfri, men der skal være mindst ét. Filnavnet afgør, hvor billedet vises.

| Filnavn | Hvor | Mål (bredde × højde) |
|---|---|---|
| `menu-top` | Menu øverst (under logoerne) | 232 × 46 |
| `menu-bund` | Menu nederst (over versionsnummeret) | 232 × 120 |
| `baand-bred` | Båndet øverst på Min uge og EA – Min side | 670 × 150 |
| `baand-smal` | Båndet på mobil (375 px) – kræver også `baand-bred` | 150 × 116 |
| `figur` | Figur på kanten af en kasse (kun computer) | 70 × 62 |
| `hue` | Hue på profilbilledet i toplinjen | 30 × 22 |

- Endelsen er `.svg` eller `.png`, fx `figur.svg`. Indholdet skal passe til endelsen. WebP kan ikke bruges, fordi
  programmet ikke kan kontrollere, at en WebP-fil er hel (ejerens beslutning 12-11-2026).
- **SVG** (anbefales): `viewBox` skal have samme forhold mellem bredde og højde som målet (højst 2 % forskel).
- **PNG**: samme forhold og mellem 1 og 4 gange målet (fx 60 × 44 til huen). Billedet må ikke være animeret og skal
  være en hel, ubeskadiget fil gemt direkte fra tegneprogrammet (en afkortet eller ødelagt fil bliver afvist).
  Ud over selve billedet må filen kun have almindelige oplysninger (gennemsigtighed, baggrundsfarve, gamma, opløsning,
  tidspunkt og almindelig tekst). En indlejret farveprofil, komprimeret tekst eller programmets egne ekstra oplysninger
  bliver afvist – vælg "gem uden farveprofil"/"eksportér til web" i tegneprogrammet.
- Ingen bevægelse og **ingen tekst** i billederne. Al tekst står i beskrivelsen.
- Billederne må have egne farver inde i tegningen, men intet, der ligner et statusmærke.
- Egne, generiske tegninger – ingen kendte figurer, maskotter eller mærker.

### Regler for SVG (sikkerhed)

En SVG bliver afvist (ikke rettet), hvis den indeholder noget af dette:

- `<!DOCTYPE>`, `<!ENTITY>` eller `<![CDATA[`.
- Behandlingsinstruktioner som `<?xml-stylesheet …?>`. Kun den almindelige `<?xml version="1.0"?>` øverst er tilladt.
- `script`, `foreignObject`, `style`-elementer, `image`, links (`a`).
- Tekst: `text`, `tspan` eller `textPath`.
- Attributter, der starter med `on` (fx `onload`).
- Henvisninger, der ikke peger inde i filen. Kun `href="#…"` og en hel `url(#…)` er tilladt – også `url(` uden
  slutparentes bliver afvist.
- `data:`, internetadresser (`https://…`) eller `javascript:`.

Tilladte elementer er kun tegneelementer: `svg`, `g`, `path`, `rect`, `circle`, `ellipse`, `line`, `polyline`,
`polygon`, `defs`, `linearGradient`, `radialGradient`, `stop`, `clipPath`, `mask`, `use` og `symbol`.

Tilladte attributter er de almindelige tegneattributter (fx `d`, `x`, `y`, `width`, `height`, `fill`, `stroke`,
`opacity`, `transform`, `viewBox`, `id`). `style="…"` må kun indeholde de samme tegneegenskaber.

Tip: gem fra tegneprogrammet som "almindelig/optimeret SVG" uden programmets egne felter, fx Inkscapes
`sodipodi:`- og `inkscape:`-felter.

## Beskrivelsen `tema.json`

```json
{
  "format": 1,
  "navn": "Nytår",
  "version": "1.0",
  "beskrivelse": "Fyrværkeri og stjerner",
  "programversion": "1.60.0",
  "baandfarve": "blaa-700",
  "overskrift": "Godt nytår, {fornavn}",
  "undertekst": "Tak for i år",
  "nedtaelling": { "dato": "31-12", "tekst": "{dage} dage til nytårsaften" },
  "periode": { "fra": "27-12", "til": "2-1" },
  "sne": false
}
```

| Felt | Krav |
|---|---|
| `format` | Altid `1`. |
| `navn` | Højst 30 tegn: bogstaver, tal, mellemrum, bindestreg og apostrof. Samme navn som et eksisterende tema = en ny version af det. |
| `version` | Tal med punktum, fx `1.0` eller `1.2`. En ny pakke til et eksisterende tema skal have en **højere** version. |
| `beskrivelse` | Valgfri. Højst 120 tegn. |
| `programversion` | Den laveste programversion, temaet virker med, fx `1.60.0`. |
| `baandfarve` | Kræves, når der er et båndbillede: `blaa-700`, `graa-800`, `teal-700`, `groen-700` eller `roed-700`. |
| `overskrift` | Kræves, når der er et båndbillede. Højst 40 tegn. Må indeholde `{fornavn}` (medarbejderens fornavn). |
| `undertekst` | Valgfri. Højst 60 tegn. |
| `nedtaelling` | Valgfri. `dato` som dag-måned og `tekst` (højst 60 tegn) med `{dage}`. Vises kun før datoen. |
| `periode` | Valgfri forslag: `{"fra": "dag-måned", "til": "dag-måned"}` eller `"påske"` (palmesøndag – 2. påskedag). Perioden må gå over nytår. 29-02 kan ikke vælges. Administratoren kan rette den. |
| `sne` | Valgfri. `true` giver mulighed for en snekant på kasserne. |

Teksterne må ikke indeholde `<`, `>` eller styretegn. Andre felter end dem i tabellen er ikke tilladt.

## Efter upload

1. Programmet viser en kontrol med billederne, teksterne og resultatet af hver kontrol. Intet er gemt endnu.
2. "Gem tema" lægger temaet i listen. Har pakken en foreslået periode, som ikke overlapper et andet tema med
   flueben i "Automatisk", får temaet også fluebenet. Så vises det første gang på periodens første dag.
3. Temaet gemmes i programmets database. Det overlever opdateringer, kommer med i sikkerhedskopien og gælder kun
   denne installation.
