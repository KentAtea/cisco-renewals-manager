---
name: atea-design
description: Atea-design i Cisco Renewals Manager – tokens, statusfarver, typografi, kontrast og dialoger. Brug den ved designspec og ved ændringer i brugerfladen, Excel eller PDF.
---

# Atea-design

## Formål

Ens udseende i hele programmet efter Ateas designsystem (design.atea.com), så skærme, Excel og PDF ligner hinanden.
Kilder: `assets/atea-tokens.css`, `atea_style.py`, versionsnoterne v1.14.0, v1.14.1 og v1.39.0 i `README.md`.

## Hvornår

Når designeren skriver en designspec, og når `ui-designer` eller `udvikler` ændrer brugerfladen, Excel eller PDF.

## Trin

1. **Farver:** brug kun variablerne i `assets/atea-tokens.css` (skærm) og `atea_style.py` (Excel og PDF) – ingen nye
   farvekoder. Grøn bruges som accent (primærknapper, aktiv menu, markering) – ikke til overskrifter.
2. **Statusfarver:** brug de fælles statusmærker (`.status--booked` osv.):
   Booket (grøn), Fravalgt/tabt (rød), Udestående (gul), Under EA (blå), Info/PMC (teal), Udløbet/neutral (grå),
   Risiko/overdue (orange). Grafer med mange serier: Ateas sekundærfarver (`CHART_SERIES` i `atea_style.py`).
3. **Farve må ikke stå alene:** status vises altid med tekst + farve. Teksten bærer betydningen.
4. **Typografi:** skærm og eksterne PDF'er: Inter (ligger lokalt i `assets/fonts`, virker uden internet).
   Excel: Arial (Ateas regel for Office-filer).
5. **Kontrast:** al tekst opfylder WCAG AA (mindst 4,5:1). Alle statusmærker er kontrolleret til mindst 4,5:1.
6. **Hjørner, skygger og fokus:** brug `--radius-*`, `--elevation-level-*` og `--focus-outline`
   (2,5 px sort ramme ved tastaturbrug).
7. **Dialoger (modaler):** modal-baggrund følger Atea. Eksisterende mønster (v1.39.0): fokus flyttes ved åbn, luk, gem
   og annullér, og Escape lukker dialogen.
8. **Tekster:** brugerrettede tekster på dansk, enkelt sprog uden IT-jargon.
9. **Logo:** Ateas officielle SVG-logoer i `assets/`. Kundeportalens logo er en pladsholder – brandet er ikke valideret.

## Tjekliste

- [ ] Kun farver fra `atea-tokens.css` / `atea_style.py`.
- [ ] Grøn kun som accent.
- [ ] Status med tekst + farve.
- [ ] Kontrast mindst 4,5:1.
- [ ] Fokusmarkering synlig ved tastaturbrug; Escape lukker dialoger.
- [ ] Inter på skærm/PDF, Arial i Excel.
- [ ] Tekster på enkelt dansk.

## Eksempel

En linje med status "Kunden har fravalgt" vises som `<span class="status status--lost">Fravalgt</span>` – rød baggrund
`--status-lost-bg` og mørkerød tekst `--status-lost-fg`, med ordet "Fravalgt" synligt, så betydningen ikke kun ligger i
farven. I Excel bruges formatet `bad` fra `atea_style.excel_formats` med samme farver.
