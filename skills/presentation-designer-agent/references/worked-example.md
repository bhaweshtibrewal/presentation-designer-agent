# Worked example: a ten-slide pitch from an outline

Invented company and numbers: Wet Hands, a booking tool for dog groomers who work alone. The files are in `examples/pitch/`: `outline.json`,
`kit.json`, one picture and the deck they make, `pitch.pptx`. Open that file to see the look.

## The ten headlines, read alone

1. Dog groomers lose a day a week to people who do not show up
2. A groomer with wet hands cannot answer the phone
3. One line above the button did more than reminders
4. No-shows fell from nine a week to two
5. What changes is the mood
6. Groomers pay for it every month
7. Others sell to salons with a front desk
8. We find them where they buy shampoo
9. $180,000 pays for twelve months and 600 shops
10. Come with me to one shop next week

Checked by hand: 140 x $25 = $3,500. $7,000 + $5,000 + $3,000 = $15,000 a month, x 12 = $180,000. 600 x $25 = $15,000, so at 600 shops
the company pays for itself.

## Build

One slide in the outline:

```json
{"layout": "bars", "title": "No-shows fell from nine a week to two", "rows": [["January", 9], ["March", 2]], "unit": "a week",
 "source": "Shop in Porto, her paper diary, four weeks each"}
```

```text
$ python3 build_deck.py outline.json --kit kit.json --out pitch.pptx
Built pitch.pptx: 10 slides, 16:9, fonts Arial. Now run deck_check.py --look, then open the PDF.
$ python3 deck_check.py pitch.pptx --fonts Arial --look
10 slides, 0 flag(s), fingerprint b248c050d655cb1954bb51c086ef8edd4012b415901e5b4b5634709925216052
```

An earlier version of slide 2 had seven long lines. The builder did not shrink them until nobody could read them:

```text
build_deck: slide 2 "A groomer with wet hands cannot answer t": the text does not fit even at 18 pt. It has 189 words, there is room for about 162. Cut it or make two slides
```

## The same deck after two people edited it by hand

```text
$ python3 deck_check.py pitch-edited.pptx --fonts Arial --look
wordy   slide "A groomer with wet hands cannot answer the phone" (#2): 127 words
spill   slide "A groomer with wet hands cannot answer the phone" (#2): "So she books by text at night," needs about 102% of its box
off     slide "One line above the button did more than reminders" (#3): a picture is partly off the slide
alt     slide "One line above the button did more than reminders" (#3): a picture has no alt text
faint   slide "No-shows fell from nine a week to two" (#4): "Source: Shop in Porto, her pap" has a contrast of 1.8, it needs 4.5
small   slide "Groomers pay for it every month" (#6): "Source: Billing count, 1 March" is 9 pt
title   slide "We find them where they buy shampoo" (#8): no title for screen readers and the outline view
10 slides, 11 flag(s), fingerprint 02c68295d81f0f3218788ed958b6133a242f3bc82daf54f9e1959f0df5f44ddf
```

(Lines that repeat for the footer and page number are left out here.) Fix it in `outline.json` and build again under a new name.

## What the check cannot see

If the picture is the right one, if the story holds and how it looks with another font. Somebody opens the PDF and reads every page.
