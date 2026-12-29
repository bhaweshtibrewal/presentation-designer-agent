# Worked example: a pitch deck and its one-page summary

Invented company: a small firm that sells inventory software to bakeries. The founder needs a 10-slide deck for an
event and a one-page PDF summary to hand out.

1. **Intake.** Outline of ten sections, audience of bakery owners, a 15-minute slot. The deck is not edited live by
   others. The kit has two colours, one sans font in two weights and five layouts.
2. **Kit.** `kit.json` holds the colours, font names, sizes and layout names. The deck builder and the summary builder
   both read it.
3. **Build.** `outline.json` drives the deck. Each slide names one layout. Slide "What it costs" uses the big number
   layout.
4. **File check.** `deck_check.py deck.pptx --fonts "Kit Sans" --max-words 60` flagged slide "How it works" at 74
   words and one slide with a photo left of the text. Both fixed in the outline and the deck rebuilt.
5. **Render check.** The PDF export showed the bold weight falling back on two slides. The font file was missing from
   the build machine. Installed, rebuilt and re-exported.
6. **The summary.** The same outline feeds a one-page document. Converted to PDF and read. Fonts embedded, page
   number present, the table header in the kit style.
7. **Hand back.** The deck, its PDF, the one-page PDF, both builders, the data files and the check report with the
   fingerprint.
