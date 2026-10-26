---
name: afl-overlevering
description: AFL-overlevering mellem agenter i Cisco Renewals Manager – format, nummerering, kvittering og kontrol af, at overleveringen er gemt på GitHub. Brug den, når en anden agent skal udføre en konkret handling.
---

# AFL-overlevering

## Formål

Ejeren skal altid kunne se, hvilke beskeder der er sendt mellem agenterne, og om de er modtaget.
Kilde: `AGENTS.md` ("Kommunikation og PR-overlevering mellem agenter", "Kun aktivér en agent, når der kræves handling",
"Lukket kæde for overlevering", "Løbenummer og kvittering"). **`AGENTS.md` gælder; denne skill er et resumé.**

## Hvornår

Kun når en anden agent skal udføre en konkret opgave, afklare et nødvendigt spørgsmål eller løse en blokering. Før hver
besked skal afsenderen kunne sige: "Modtageren skal nu [konkret handling]." Er der ingen handling, skrives
"Ingen besked skal viderebringes." Grundlagsdokumentet afsnit 6: AFL-beskeder bruges kun, hvor en overlevering ikke
sker automatisk.

## Trin – afsender

1. Læs de seneste relevante kommentarer, og kontrollér PR'ens aktuelle head.
2. Find næste nummer: `AFL-<PR-nr>-<løbenummer>`, eller `AFL-I<issue-nr>-<løbenummer>`, når der ingen PR er. Se efter
   det højeste nummer i kommentarerne og samtalen. Gæt ikke – spørg ejeren ved tvivl.
3. Gem den fulde overlevering som kommentar på issuet eller PR'en (skabelonerne står i `AGENTS.md`).
4. **Kontrollér, at kommentaren er gemt på GitHub**, og notér dens direkte link.
5. Skriv til ejeren: kort status, linjen **"Kent: Kopiér nedenstående til [platform · præcist agentnavn]."** og den
   korte aktiveringsbesked i én kodeblok.
6. Påstå aldrig, at beskeden er sendt eller modtaget. Fejler skrivningen på GitHub, så sig præcist hvad der ikke blev gemt.

Aktiveringsbesked (fra `AGENTS.md`):

```
AFL-<nr>-<løbenummer> · fra [platform · præcist agentnavn] · til [platform · præcist agentnavn]
Overlevering på GitHub: <direkte link til kommentaren>
Ønsket handling: <én konkret handling>
Forventet tilbagemelding: <fx AFL-<nr>-<løbenummer+1> med kvittering og resultat> til [returmodtager]
Læs AGENTS.md og overleveringen på GitHub, og kvittér der, før du går i gang.
```

## Trin – modtager

1. Genlæs `AGENTS.md`, og læs overleveringen via linket.
2. Kvittér på GitHub, før arbejdet udføres:
   `Kvittering AFL-83-3 · modtaget af <modtageragent> · head <fuld SHA>` (PR) eller
   `Kvittering AFL-I82-1 · modtaget af <modtageragent> · issue #82` (issue uden PR).
3. Ved handling på en PR: passer SHA'en ikke med PR'ens aktuelle head, skrives
   `Kvittering AFL-83-3 · AFVIST · head passer ikke (besked: X, PR: Y)`, og modtageren stopper.
4. Udfør opgaven, eller angiv den konkrete blokering.

## Tjekliste

- [ ] Der er en konkret handling for modtageren.
- [ ] Nummeret er fundet efter reglerne (ikke gættet).
- [ ] Overleveringen er gemt på GitHub, og linket er kontrolleret.
- [ ] Fuld head-SHA og base-SHA, når der er en PR.
- [ ] Status på forrige AFL-besked er nævnt.
- [ ] Ingen kundedata og ingen kollegers navne.
- [ ] Intet om merge-tilladelse – et AFL-nummer giver aldrig tilladelse til merge eller release.

## Eksempel

PR #200 er klar. Højeste nummer i PR'en er AFL-200-1. Udviklingschefen gemmer overleveringen som PR-kommentar med første
linje `AFL-200-2 · fra Claude · CRM · Udvikler · I199 · Eksempel · til ChatGPT · CRM · PR-reviewer · PR200 · Eksempel`,
kontrollerer linket og skriver til ejeren "Kent: Kopiér nedenstående til ChatGPT · CRM · PR-reviewer · PR200 · Eksempel."
efterfulgt af aktiveringsbeskeden med linket.
