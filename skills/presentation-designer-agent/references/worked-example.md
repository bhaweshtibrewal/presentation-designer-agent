# Worked example: an eleven-slide pitch from an outline

Invented company and numbers: Wet Hands, a booking tool for dog groomers who work alone. The files are in `examples/pitch/`: `outline.json`,
`kit.json`, one picture and the deck they make, `pitch.pptx`. Look: `field`. Six of its slides in all three looks: `looks/`.

## The headlines, read alone

1. Dog groomers lose a day a week to people who do not show up
2. A groomer with wet hands cannot answer the phone
3. One line above the button did more than reminders
4. No-shows fell from nine a week to two
5. What changes is the mood
6. Groomers pay for it every month
7. 54 more shops in five months, with no advertising
8. Others sell to salons with a front desk
9. We find them where they buy shampoo
10. $180,000 pays for twelve months and 600 shops
11. Come with me to one shop next week

Checked by hand: 140 x $25 = $3,500. 140 - 86 = 54 shops from September to February. $7,000 + $5,000 + $3,000 = $15,000 a month, x 12 = $180,000. 600 x $25 = $15,000, so at 600 shops
the company pays for itself.

## Build

One slide in the outline:

```json
{"layout": "bars", "title": "No-shows fell from nine a week to two", "rows": [["January", 9], ["March", 2]], "unit": "a week",
 "source": "Shop in Porto, her paper diary, four weeks each",
 "notes": "One shop. Say that before somebody asks. The other shops start counting in April."}
```

```text
$ python3 build_deck.py outline.json --kit kit.json --out pitch.pptx
Built pitch.pptx: 11 slides, look field, fonts Arial. Now run deck_check.py --look, then open the PDF.
$ python3 deck_check.py pitch.pptx --fonts Arial --look
11 slides, 0 flag(s), fingerprint 1450000544de777107413c5b73b3e6b029fa1239b0bf76f8d034680e942f9b9e
```

An earlier version of slide 2 was one long paragraph. The builder did not shrink them until nobody could read them:

```text
build_deck: slide 2 "A groomer with wet hands cannot answer t": the text does not fit even at 18 pt. It has 200 words, there is room for about 168. Cut it or make two slides
```

## The same deck after two people edited it by hand

```text
$ python3 deck_check.py pitch-edited.pptx --fonts Arial --look
wordy   slide "A groomer with wet hands cannot answer the phone" (#2): 205 words
spill   slide "A groomer with wet hands cannot answer the phone" (#2): "So she books by text at night," needs about 287% of its box
off     slide "One line above the button did more than reminders" (#3): a picture is partly off the slide
alt     slide "One line above the button did more than reminders" (#3): a picture has no alt text
faint   slide "No-shows fell from nine a week to two" (#4): "Source: Shop in Porto, her pap" has a contrast of 1.8, it needs 4.5
small   slide "Groomers pay for it every month" (#6): "Source: Billing count, 1 March" is 9 pt
title   slide "We find them where they buy shampoo" (#9): no title for screen readers and the outline view
11 slides, 7 flag(s), fingerprint e9e4facf34f6b3e9f8d58f5c56854fcd9290a34183e2b53ecfab34f247b9f553
```

Fix it in `outline.json` and build again under a new name.

## What the check cannot see

If the picture is the right one, if the story holds, how it looks with another font and how the charts are drawn. Somebody opens the PDF
and reads every page.
