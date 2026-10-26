---
name: fejlrapport
description: Fejlrapport i Cisco Renewals Manager – reproduktion, forventet/faktisk, logudtræk uden kundedata og alvorsgrad. Brug den, når en fejl undersøges eller rettes.
---

# Fejlrapport

## Formål

En fejl beskrives, så den kan genskabes og rettes uden gæt – og uden kundedata.
Kilder: grundlagsdokumentet afsnit 4 og 7 (Chef for fejlretning & support), `AGENTS.md` ("Kundedata og hemmeligheder",
"Samarbejde og roller", "Tests").

## Hvornår

Når fejlretteren starter på et issue med `fejl` + `godkendt`, og når en fejl skal registreres i et issue.

## Trin

1. **Reproduktion:** trin for trin, med opdigtede data (fx en syntetisk fil i `testdata/` med "TESTKUNDE ALFA A/S").
2. **Forventet / faktisk:** hvad burde ske, og hvad sker der.
3. **Logudtræk uden kundedata:** kun de relevante linjer. Fjern kundenavne, kontaktpersoner, e-mails og beløb fra
   rigtige data. Gengiv aldrig tokens, adgangskoder eller nøgler.
4. **Alvorsgrad:** brug samme prioriteter som review: P1 (fejl eller datatab), P2 (risiko eller manglende test),
   P3 (forbedring).
5. **Test først:** skriv en test, der fejler på grund af fejlen, før rettelsen (regressionstest).
6. **I PR'en:** årsag, rettelse og risiko.

## Skabelon

```
Fejl: <kort titel>
Version: <fx v1.39.2>
Reproduktion:
1. ...
Forventet:
Faktisk:
Logudtræk (uden kundedata):
Alvorsgrad: P1 / P2 / P3
Test, der viser fejlen:
```

## Tjekliste

- [ ] Fejlen kan genskabes med opdigtede data.
- [ ] Forventet og faktisk er beskrevet.
- [ ] Logudtrækket indeholder ingen kundedata eller hemmeligheder.
- [ ] Alvorsgrad er sat.
- [ ] En test viser fejlen før rettelsen.

## Eksempel

```
Fejl: Eksporten stopper, når en dato står som tekst
Version: v1.39.2
Reproduktion:
1. Importér testdata/eksempel_ccwr.xlsx (TESTKUNDE ALFA A/S, dato "23-Nov-2026" som tekst).
2. Tryk "Eksportér".
Forventet: eksporten laves med datoen 23-11-2026.
Faktisk: eksporten stopper med "Ukendt dato".
Logudtræk (uden kundedata): ValueError: ukendt datoformat i linje 4
Alvorsgrad: P1 (eksporten kan ikke laves)
Test, der viser fejlen: tests/eksempel_dato_test.py (fejler før rettelsen)
```
