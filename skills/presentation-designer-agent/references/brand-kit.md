# Three looks and your brand on them

| Look | What it is | Take it for |
|---|---|---|
| `field` | A full field of your colour for the title, the chapters and the one big number. White in between | A pitch, a sales talk |
| `stage` | True black, very large type, one bright colour | A dark room and people at the back |
| `page` | Headline and source in a column on the left, detail on the right, tiles in your colour on the cover | A deck that is sent and read without you |

![field](looks/field.png)
![stage](looks/stage.png)
![page](looks/page.png)

Show the three pictures and let the person choose, or build all three with `--look`: the outline stays the same.

No kit yet? The looks are finished without one. To put your brand on a look, change only what is yours:

```json
{
  "look": "field",
  "name": "Company name",
  "logo": "logo.png",
  "logo_on_colour": "logo-white.png",
  "colours": {"accent": "#1F5FD6"},
  "footer": "Company name, May"
}
```

Other keys: `colours` ink, paper, muted and tint, `fonts` heading and body, `sizes` title, heading, body and caption.

- **Take the accent from the logo**, one colour. The tint follows from it. `build_deck.py` stops if ink or muted has a contrast under 4.5
  on paper or tint, if accent is under 3 on paper or if neither black nor white text can be read on the accent. The two limits are those of WCAG 2.2, criterion 1.4.3, read 31 December 2026:
  https://www.w3.org/TR/WCAG22/#contrast-minimum
- **Fonts.** A font that is not on the reader's computer is replaced without a word. For a deck you send, use one that everybody
  has or send the PDF too.
- **Sizes** are the largest the builder uses. It goes down to 32, 24, 18 and 12 points when text is long, then it stops and tells you.
- **Logo.** `logo_on_colour` stands on the coloured title of `field`. Without it the name is written there.
- **Colours and fonts change later too.** Slides use the theme colours, so Design, Variants, Colors in PowerPoint recolours the deck.

## Charts and notes

`bars` and `line` are native charts with their own small sheet: right-click, Edit Data. The value stands beside each bar, so there is no
grid and no scale. The last bar has your colour, or the one named in `highlight`. The scale starts at zero, always.
`notes` on a slide goes into the speaker view. Put there what you say and leave it off the slide.

Quick Look on a Mac or iPhone draws a plain version of a chart, in grey and with a scale. Open the file in the app you present with.

## Give an approved deck a new look

Read the text out of the old deck into `outline.json` slide by slide. Then build. Keep the order, the story and the words. If the old
deck has animations, video or drawings that must stay, change colours and fonts in the slide app by its theme menu and use only the check.
