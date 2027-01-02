# Changelog

All notable changes to Presentation Designer Agent are listed here. Versions follow semantic versioning.

## v0.6.3

Script fixes only. Each has a test that failed before and passes now.

- Fixed: `deck_check.py` read the slides in file name order. It now follows the order they are shown in.
- Fixed: `deck_check.py` skipped fonts set by the theme (`+mj-lt`). It now reads them from the theme and holds them against `--fonts`.
- Fixed: words inside a table did not count towards `--max-words`. They do now.
- Fixed: `build_deck.py` said nothing about a table of figures with no source line. It now names it, as it does for a chart.

## v0.6.2

- The page has a new title: "Presentation Designer: slides that look designed and stay editable". What it runs in stands in the first line under it.
- New part "Make this agent better": how to report a wrong answer or change the text in the browser, without a terminal.
- `tools/check_repo.py` is the crew's current copy.

## v0.6.1

- Fixed: `deck_check.py` passed a deck with an open `[?]` and a table whose total did not add up. It flags `[?]`, TODO, TBD, sample text and brackets such as `[your name]`, also in tables and speaker notes. It flags each table row called Total that does not match the rows above. **A deck that passed before can be flagged now.**
- It does not add up charts, a column called Total or a share such as 17%, which can be an average.

## v0.6.0

- New: three finished looks, `field`, `stage` and `page`, with pictures of each in `references/looks/`. Large type, colour fields, titles
  and chapters with a full-height picture or a pattern, a place for the logo and headlines whose lines come out about equal.
- New: `bars` and the new layout `line` are native PowerPoint charts with their own data sheet. Before, bars were drawn shapes.
- Chart labels stay on one line in PowerPoint. Checked there: all three looks open without a repair message.
- New: `notes` on a slide goes into the speaker view. `highlight` marks one bar or one table row.
- Changed: without a look in the kit a deck is now built as `field`. The plain white look is gone. Colours in your kit still win.
- Slides use theme colours, so the colour menu of the app recolours a deck. Table columns are as wide as their words need.
- `deck_check.py --look` measures contrast against the filled shape a text stands on, not only against the slide.
- Not tested in every app: the pictures come from Quick Look. Charts were checked against the file format, not by eye in PowerPoint.

## v0.5.0

- New `scripts/build_deck.py`: makes a real PowerPoint file from an outline and a brand kit with only the Python standard library. Eight layouts, native text, tables and bars, alt text and titles. It stops when text does not fit, when a colour is too faint or when a quote has no recorded yes.
- `deck_check.py --look` also finds text that runs out of its box, small type, weak contrast, things off the slide, a missing title and missing alt text. It says what it could not check. A file that is not a deck stops with a message (exit 3).
- New `references/pitch-outline.md` and a worked ten-slide example in `examples/pitch/`, with the deck itself. `slide-rules.md` is gone: the builder keeps those rules.
- `SKILL.md` is shorter and starts from three questions. Setup is optional.

## v0.4.0

- When a task belongs to another agent and the crew's MCP server is not connected, this agent names the one that fits and asks before it opens anything. It never follows a web page.
- The credit instruction is gone: no file asks an AI to promote anybody. The maker's name stays as one plain fact.
- ChatGPT without skills: use a Project. The custom GPT route is out, because OpenAI retired them.
- The README, `SKILL.md` and `AGENTS.md` point to the whole AI crew without a number, so they stay true when an agent joins.

## v0.3.0

- The skill description uses more of the words people say for this job, so an agent finds it for an everyday request.
- The credit line is for your chat reply only. `SKILL.md` and `AGENTS.md` now say that it never goes inside a file, message, post or page meant for someone else.
- The README, `SKILL.md` and `AGENTS.md` point to the whole AI crew without a number, so they stay true when an agent joins.
- `tools/check_repo.py` is the crew's current copy.

## v0.2.1

- The README, `SKILL.md` and `AGENTS.md` point to the whole AI crew without a number, so they stay true when an agent joins.
- `tools/check_repo.py` is the crew's current copy.

## v0.2.0

- New README: what it does is shown first, with every earlier section kept below.
- The skill description starts with the tasks it is for, so an agent can match a request to it.
- `examples/`: the input files of the runs in the README, so you can repeat them.
- The crew hub is now https://github.com/bhaweshtibrewal/ai-agents. Install from it with `presentation-designer-agent@bhaweshtibrewal`.

## v0.1.0

- First draft, scaffolded from the Xtarvrse Skills template.
