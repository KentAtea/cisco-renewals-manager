# Afprøvning af Navision-journalen i v1.39.2 (#137)

Formål: at bekræfte i Navisions **testmiljø**, at journalen fra v1.39.2 giver de rigtige datoer og beløb, og at
afklare, hvordan Navision læser **kostprisen**. Tag ca. 15 minutter. Brug en kopi af programmappen og testdatabasen.
Læg aldrig kundedata, tilbud eller journalfiler på GitHub – skriv kun resultatet med anonymiserede tal (skabelon nederst).

## 1. Forbered et testtilbud
1. Installér v1.39.2 i kopien (Indstillinger → Opdatér programmet).
2. Opret et Renewal-tilbud ud fra en CCW-R-tilbudsfil, der har **mindst én linje med antal 2** og **én linje med antal 1**.
   Gem tilbuddet.
3. Skriv for de to linjer ned (fra tilbuddet og CCW-R-filen):

| | Linje A (antal 2) | Linje B (antal 1) |
|---|---|---|
| Startdato / slutdato i tilbuddet | | |
| Linjetotal i kundetilbuddet (DKK) | | |
| Extended Net Price i CCW-R-filen (USD, kolonne Z) | | |

## 2. Kontrollér journalfilen, før den importeres
Hent **Navision-journal** og åbn den i Excel.

| Kolonne | Forventet for linje A (antal 2) | Forventet for linje B (antal 1) |
|---|---|---|
| E Antal | 2 | 1 |
| H Fradato | Startdatoen – vist som **dato**, højrestillet (ikke tekst) | Startdatoen |
| I Tildato | Slutdatoen – vist som **dato**, højrestillet | Slutdatoen |
| J Kostpris i Leverandør Valuta | Extended Net Price **÷ 2** (pris pr. enhed, USD) | Extended Net Price |
| L Salgspris i kundens valuta | **Hele linjetotalen** fra kundetilbuddet (DKK) | Linjetotalen |

Eksempel fra #137 (anonymiseret): antal 2, periode 23-11-2026 – 23-11-2027, 23.978,42 DKK pr. enhed →
kolonne L = **47.956,84**.

Står en dato som tekst, eller stopper eksporten med "Fra-/Tildato kan ikke læses entydigt", så notér beskeden og stop.

## 3. Importér i Navisions testmiljø
Importér journalen som I plejer, og åbn de to serviceaftalelinjer. Notér:

| Felt i Navision | Linje A (antal 2) | Linje B (antal 1) |
|---|---|---|
| Fradato | | |
| Tildato | | |
| Salgspris perioden | | |
| Totalbeløb | | |
| Kostpris (pr. enhed, hvis Navision viser den) | | |
| Kostpris i alt / kostbeløb (hvis Navision viser det) | | |

## 4. Sådan læses resultatet
- **Datoer:** Fra- og Tildato i Navision = tilbuddets start/slut. → Datodelen er bestået.
- **Salg:** Totalbeløb for linje A = linjetotalen (fx 47.956,84). Linje B uændret. → Salgsdelen er bestået.
  Bliver linje A's totalbeløb i stedet **dobbelt** så stort (fx 95.913,68), ganger Navision alligevel med antal, og
  rettelsen skal ændres – meld det på #137.
- **Kostpris (afklaring – intet er ændret endnu):**
  - Viser Navision samlet kostpris for linje A = kolonne J **× 2** (dvs. hele Extended Net Price omregnet), forventer
    Navision **pris pr. enhed** → kostprisen er rigtig, og intet skal ændres.
  - Viser Navision samlet kostpris for linje A = kolonne J (kun **én** enheds kostpris), behandler Navision kolonne J
    som **linjebeløb** → kostprisen er for lav ved antal over 1 og skal rettes i en ny version (som salgsprisen).
  - Kan det ikke afgøres, så notér, hvilke kostfelter Navision viser, og hvad der står i dem.

## 5. Skabelon til resultat på #137 (anonymiserede tal, ingen kundenavne)
```
Navision-test v1.39.2 (#137) – dato:
Linje A (antal 2): Fradato OK/FEJL · Tildato OK/FEJL · Totalbeløb = <beløb> (forventet <linjetotal>) OK/FEJL
Linje B (antal 1): Fradato OK/FEJL · Tildato OK/FEJL · Totalbeløb = <beløb> (forventet <linjetotal>) OK/FEJL
Kostpris linje A: kolonne J = <beløb>; Navision viser <felt> = <beløb> → pr. enhed / linjebeløb / uklart
Bemærkninger:
```
