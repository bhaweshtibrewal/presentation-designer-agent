# Brand kit

One file drives every deck. No kit yet? Leave it out: the default is black on white with one blue and Arial, which every
computer has. It looks plain and nothing breaks.

```json
{
  "colours": {"ink": "#16191D", "paper": "#FFFFFF", "accent": "#1F5FD6", "muted": "#5B6470"},
  "fonts": {"heading": "Arial", "body": "Arial"},
  "sizes": {"title": 44, "heading": 32, "body": 24, "caption": 12},
  "footer": "Company name"
}
```

- **Take the accent from the logo**, one colour. `build_deck.py` stops if ink or muted has a contrast under 4.5 on paper, or accent
  under 3 (it is only used for large type and bars). The two limits are those of WCAG 2.2, criterion 1.4.3, read 31 December 2026:
  https://www.w3.org/TR/WCAG22/#contrast-minimum
- **Fonts.** A font that is not on the reader's computer is replaced without a word. For a deck you send, use one that everybody
  has or send the PDF too.
- **Sizes** are the largest the builder uses. It goes down to 32, 26, 18 and 12 points when text is long, then it stops and tells you.

## Give an approved deck a new look

Read the text out of the old deck into `outline.json` slide by slide. Then build. Keep the order, the story and the words. If the old
deck has animations, video or drawings that must stay, change colours and fonts in the slide app by its theme menu and use only the check.
