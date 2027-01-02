<div align="center">

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="assets/header-dark.png">
  <img src="assets/header-light.png" alt="Presentation Designer Agent: Get a PowerPoint deck that looks designed, with charts you can edit. A free, open-source AI agent by Bhawesh Tibrewal." width="100%">
</picture>

# Presentation Designer: slides that look designed and stay editable

AI agent skill for any AI assistant or agent.

<h3>Get a PowerPoint deck that looks designed, with charts you can edit.</h3>

<a href="LICENSE"><picture><source media="(prefers-color-scheme: dark)" srcset="assets/badge-licence-dark.svg"><img src="assets/badge-licence-light.svg" alt="Licence: APACHE-2.0" height="30"></picture></a> <a href="CHANGELOG.md"><picture><source media="(prefers-color-scheme: dark)" srcset="assets/badge-version-dark.svg"><img src="assets/badge-version-light.svg" alt="Version: 0.6.3" height="30"></picture></a> <a href="https://www.npmjs.com/package/bhaweshtibrewal-crew"><picture><source media="(prefers-color-scheme: dark)" srcset="assets/badge-mcp-dark.svg"><img src="assets/badge-mcp-light.svg" alt="Mcp: ON NPM" height="30"></picture></a> <a href="https://bhaweshtibrewal.com/ai-agents/presentation-designer-agent/"><picture><source media="(prefers-color-scheme: dark)" srcset="assets/badge-site-dark.svg"><img src="assets/badge-site-light.svg" alt="Website of the crew" height="30"></picture></a>

<h3><a href="#quick-install">Install</a> &nbsp;·&nbsp; <a href="https://github.com/bhaweshtibrewal/ai-agents">The whole AI crew</a></h3>

<p><picture><source media="(max-width: 600px)" srcset="assets/demo-phone.svg"><img src="assets/demo.svg" alt="Captured runs: build_deck.py refuses a slide with too much text, builds an eleven-slide pitch from its outline and deck_check.py finds nothing to flag." width="100%"></picture></p>

</div>

**Presentation Designer Agent** is a free, open-source AI agent skill. It turns an outline into a PowerPoint deck that looks designed (three finished looks) and checks the file. It works in any AI assistant or agent that loads the open Agent Skills format, local agents included (see [Use it with](#use-it-with)). An `AGENTS.md` copy covers other coding agents.

## What it does

<h3>Fonts outside your kit</h3>

<img align="right" src="assets/row-1.svg" alt="Fonts outside your kit: a captured run" width="470">

It lists each slide that uses a font your kit does not allow.

<br clear="all">

<h3>An edit stops on a changed file</h3>

<img align="right" src="assets/row-2.svg" alt="An edit stops on a changed file: a captured run" width="470">

If the deck is not the one you read, it exits before any change and tells you to read it again.

<br clear="all">

<h3>Headlines that tell the story alone</h3>

<img align="right" src="assets/row-3.svg" alt="Headlines that tell the story alone: quoted from the worked example" width="470">

Read only the titles and you know the whole pitch. It writes those first.

<br clear="all">

**What it won't do:** the brand kit itself (use the [Brand Lead Agent](https://github.com/bhaweshtibrewal/brand-lead-agent)) or writing a long article (use the [Content Writer Agent](https://github.com/bhaweshtibrewal/content-writer-agent)).

<details>
<summary><b>Everything it does, in full</b></summary>

<h3>One outline, three finished looks</h3>

`field` for a pitch, `stage` for a dark room, `page` for a deck that is sent and read. Your accent, your logo:

<img src="skills/presentation-designer-agent/references/looks/field.png" alt="Six slides in the look field: a red title, a screenshot on a soft tint, a quote, the number 140 on red, a table with one row marked and a red closing slide" width="100%">
<img src="skills/presentation-designer-agent/references/looks/stage.png" alt="The same six slides in the look stage: black with very large white type and yellow slides for the number and the closing" width="100%">
<img src="skills/presentation-designer-agent/references/looks/page.png" alt="The same six slides in the look page: headline in a green column on the left, detail on the right, a pattern of quarter discs on the title" width="100%">

Drawn by Quick Look on a Mac from the files the script made. Charts are not in these pictures, because Quick Look draws them plain. They follow the file
format and were not looked at in PowerPoint yet, so check them first.

<h3>A real PowerPoint file, nothing to install</h3>

`build_deck.py` writes the `.pptx` itself: titles, tables, native bar and line charts (right-click, Edit Data), speaker notes and theme
colours. It does not shrink text until it fits. It stops and tells you which slide has how much too much. `deck_check.py --look` then
reads any deck, also one made by hand. Two captured runs from `examples/pitch/` (invented company):

```text
$ python3 build_deck.py outline.json --kit kit.json --out pitch.pptx
Built pitch.pptx: 11 slides, look field, fonts Arial. Now run deck_check.py --look, then open the PDF.
$ python3 deck_check.py pitch.pptx --fonts Arial --look
11 slides, 0 flag(s), fingerprint 1450000544de777107413c5b73b3e6b029fa1239b0bf76f8d034680e942f9b9e
```

The finished deck is in [examples/pitch/pitch.pptx](examples/pitch/pitch.pptx).

1. Offers three finished looks and puts your accent, logo and name on them.
2. Builds the `.pptx` from `outline.json` (`scripts/build_deck.py`), so a rebuild takes seconds. Nine layouts, native charts, speaker notes.
3. Checks the file (`scripts/deck_check.py`) for fonts outside the kit, wordy slides, pictures left of text, a `[?]` or TODO that is still open (also in tables and notes) and a table whose total does not add up. With `--look` also for text out of its box, small type, weak contrast and missing titles or alt text. It prints a fingerprint.
4. Converts to PDF and reads every page.
5. Guards decks others edit live with a fresh read and a fingerprint before each change.
6. **Document kit.** Proposals, reports, spreadsheets, PDFs and HTML reports built from code on the same kit as the deck, each checked in the format the reader opens.
7. **House-look defaults.** The shared never-list, switchable item by item, applied to decks and documents.
8. **Self-setup.** On first use it reads `.crew/profile.md` and `.crew/presentation-designer-agent.md`, detects what
   it can and asks at most 3 questions with defaults (never a secret, never over your edits).

The scripts use only the Python standard library and read and write `.pptx` files directly. Run the tests with `python3 tests/run_all.py`.

</details>

<details>
<summary><b>Repeat the runs on this page</b></summary>

Every terminal on this page is a captured run of the files in this repo. Nothing in it was edited, long lines are only
wrapped. To repeat them:

```bash
git clone https://github.com/bhaweshtibrewal/presentation-designer-agent
cd presentation-designer-agent/examples
python3 ../skills/presentation-designer-agent/scripts/build_deck.py pitch/too-long.json --kit pitch/kit.json --out first.pptx
python3 ../skills/presentation-designer-agent/scripts/build_deck.py pitch/outline.json --kit pitch/kit.json --out new.pptx
python3 ../skills/presentation-designer-agent/scripts/deck_check.py new.pptx --fonts Arial --look
python3 ../skills/presentation-designer-agent/scripts/deck_check.py deck.pptx --fonts "Kit Sans" --max-words 60
python3 ../skills/presentation-designer-agent/scripts/deck_check.py deck.pptx --fonts "Kit Sans" --max-words 60 --expect abc123def456
```

</details>

## Quick install

```bash
npx skills add bhaweshtibrewal/presentation-designer-agent
```

It works in any AI assistant or agent that loads the open Agent Skills format. The routes are under [Use it with](#use-it-with). Every install route is under [Install](#install).

## Use it over MCP

Load this agent, or the whole AI crew, into any AI assistant or agent that speaks MCP with the free local MCP server [bhaweshtibrewal-crew](https://github.com/bhaweshtibrewal/bhaweshtibrewal-crew).
It runs on your own machine and checks every file against the hub catalogue.

```bash
# this agent only
npx -y bhaweshtibrewal-crew --only presentation-designer-agent
# the whole crew
npx -y bhaweshtibrewal-crew
```

Add the line as an MCP server in your assistant's settings. Setup lines for each kind of client are in the [MCP server README](https://github.com/bhaweshtibrewal/bhaweshtibrewal-crew#readme).

<details>
<summary><b>First run, how it works and the rules it follows</b></summary>

## First run

Install it and ask for a task. The first time, it looks for `.crew/profile.md` (facts every crew member shares) and
`.crew/presentation-designer-agent.md` (this role's answers). If they are missing it detects what it can from your
project, asks at most 3 short questions with a default for each and shows what it will save before saving it. Say
"skip" to use the defaults and get the task done now, or "reconfigure" later to change the answers. It never stores a
secret (only the name of an environment variable) and never overwrites a line you edited.

## How it works

1. The skill is one folder: `skills/presentation-designer-agent/SKILL.md` plus 6 reference files that load only when a step needs them.
2. The agent loads it when a request matches the skill's description, or when it is asked for by name.
3. It follows the written workflow step by step and asks only for what is missing.
4. The skill is Markdown plus two standard-library Python scripts (`build_deck.py`, `deck_check.py`) that run only when you call them. No account.

## Rules it follows

From `SKILL.md`, word for word:

- Never invent facts, numbers or quotes. A quote needs that person's yes.
- Every figure has a source line. Every sum is done again before the deck goes out.
- One idea for each slide. Text on the left, picture on the right. Every picture has alt text.
- Rebrand an approved deck without changing its story or words.
- Name slides by title. Numbers move.
- Never write over the user's deck. A new build gets a new name.
- Never copy another company's template. House look: `references/house-look-defaults.md`.

</details>

<details>
<summary><b>When to use it and example prompts</b></summary>

## When to use it

The skill loads when a request looks like one of these:

- "Build a 12-slide pitch deck from this outline on our brand kit."
- "Rebrand this approved deck in place without changing its story."
- "Check this deck before the event: fonts, layout and text length."
- "Make these edits to the shared deck, then audit it."
- "Our deck looks different after it was converted. Find out why."

## Example prompts

```text
Build a 10-slide product overview on our kit from this outline, then check the PDF export.

This deck is shared and three people edit it today. Make my five edits first, then audit the fresh version by slide title.

Build a one-page PDF summary and a price sheet spreadsheet on the same brand kit as this deck, then check both.
```

</details>

<details>
<summary><b>Use it with any AI assistant or agent</b></summary>

## Use it with

Presentation Designer Agent is one folder in the open Agent Skills format (`skills/presentation-designer-agent/SKILL.md`), so any AI assistant or agent that loads that format can use it as a skill. This repo's CI checks the format with the Agent Skills validator.

| Where you work | How to add it |
| --- | --- |
| A coding agent that loads skills | Copy `skills/presentation-designer-agent/` into `.agents/skills/` in the project or `~/.agents/skills/` for every project, or into the skills folder your agent's docs name |
| An assistant with a plugin marketplace | `/plugin marketplace add bhaweshtibrewal/ai-agents` then `/plugin install presentation-designer-agent@bhaweshtibrewal` |
| A chat assistant that takes skill uploads | Upload the folder, a `.zip` of it (ready on the [latest release](https://github.com/bhaweshtibrewal/presentation-designer-agent/releases/latest)) or `SKILL.md` as a skill, with code execution on where it asks |
| A chat assistant without skills | Add `SKILL.md` to a project and ask it to follow the file |
| Any assistant that speaks MCP | Add `npx -y bhaweshtibrewal-crew --only presentation-designer-agent` as an MCP server |
| A local agent on a local model | Copy the folder into the agent's skills folder, the same way as a coding agent |
| Any other agent | Point it at `AGENTS.md`, or paste `SKILL.md` into its instructions |

One copy into the shared `.agents/skills/` folder serves every agent that reads it:

```bash
git clone https://github.com/bhaweshtibrewal/presentation-designer-agent
mkdir -p ~/.agents/skills && cp -R presentation-designer-agent/skills/presentation-designer-agent ~/.agents/skills/
```

Helper scripts run only where the agent can run code. Some hosted assistants give them no internet access.

</details>

<details>
<summary><b>FAQ</b></summary>

## FAQ

### What is Presentation Designer Agent?

Presentation Designer Agent is a free, open-source AI agent skill published as part of Bhawesh Tibrewal's AI Crew. It turns an outline into a PowerPoint deck that looks designed (three finished looks) and checks the file.

### Does Presentation Designer Agent work with my AI assistant?

Yes. Presentation Designer Agent is a skill in the open Agent Skills format, so any AI assistant or agent that loads `SKILL.md` folders can use it: coding agents, chat assistants that take skill uploads and local agents. One that does not load skills can follow `AGENTS.md`. Every route is under [Use it with](#use-it-with).

### Can Presentation Designer Agent run with a local model?

Yes, through any local agent that loads skills. Copy the folder into `~/.agents/skills/` (or the folder that agent's docs name), then start the agent on a local model.

### How is Presentation Designer Agent installed?

Run `npx skills add bhaweshtibrewal/presentation-designer-agent`. The other routes are under [Install](#install): a plugin marketplace, a manual copy or `AGENTS.md`.

### Is Presentation Designer Agent free?

Yes. It is licensed under Apache-2.0, so it can be used, changed and shared, in commercial work too.

</details>

<details>
<summary><b>Every install route</b></summary>

## Install

### 1. From the crew marketplace (all agents)

```text
/plugin marketplace add bhaweshtibrewal/ai-agents
/plugin install presentation-designer-agent@bhaweshtibrewal
```

### 2. From this repo alone

```text
/plugin marketplace add bhaweshtibrewal/presentation-designer-agent
/plugin install presentation-designer-agent@presentation-designer-agent
```

### 3. `npx skills add`

```bash
npx skills add bhaweshtibrewal/presentation-designer-agent
```

### 4. Manual copy

```bash
git clone https://github.com/bhaweshtibrewal/presentation-designer-agent
cp -R presentation-designer-agent/skills/presentation-designer-agent ~/.agents/skills/
```

For one project only, copy into `<project>/.agents/skills/` instead. An agent that reads skills from another folder names it in its docs.

### 5. Any other AI assistant or agent

Copy `skills/presentation-designer-agent/` into `.agents/skills/` (one project) or `~/.agents/skills/` (all projects). The routes are
under [Use it with](#use-it-with). An agent that does not load skills can follow `AGENTS.md`.

Installer commands change between versions. If one fails, check it against your tool's docs.

</details>

<details>
<summary><b>Repo layout and checks</b></summary>

## Repo layout

```text
skills/presentation-designer-agent/SKILL.mdthe workflow (Agent Skills format)
skills/presentation-designer-agent/scripts/build_deck.py, deck_check.py
skills/presentation-designer-agent/references/pitch outline, brand kit, live deck guard
skills/presentation-designer-agent/references/house-look-defaults.md   reference
tests/                            offline tests: python3 tests/run_all.py
AGENTS.md                         the same workflow for other agents
tools/check_repo.py               lint: leaks, ids, contact details, house style
.claude-plugin/plugin.json        plugin manifest
.claude-plugin/marketplace.json   single-plugin marketplace
.github/workflows/check.yml       CI: lint, skill format check, gitleaks
CHANGELOG.md                      release notes
assets/                           header, demo and social preview images
llms.txt                          a short map of this repo for coding agents
CITATION.cff                      how to cite this repo
.github/repo-meta.json            GitHub description and topics
```

## Checking the repo

```bash
export CHECK_BANNED_WORDS=path/to/banned-words.txt   # your own private list, one word per line, never committed
python3 tools/check_repo.py --generic   # --generic: the video-study checks (post ids, view counts, captions) are off
gitleaks detect --source .
pip install skills-ref && agentskills validate skills/presentation-designer-agent   # the skills-ref package installs agentskills
```

In CI the word list comes from the `CHECK_BANNED_WORDS` repo secret (the words themselves, one per line) and the
allow list from the `CHECK_ALLOW_PATTERNS` repo secret (one pattern per line).

</details>

## Make this agent better

Did it get something wrong? You can help from your browser. No terminal and no setup.

- **Tell us what went wrong:** [open the form](https://github.com/bhaweshtibrewal/presentation-designer-agent/issues/new?template=agent-got-it-wrong.yml&agent=Presentation%20Designer%20Agent). It asks three things: what you asked, what came back and what you expected.
- **Fix the words yourself:** [open this agent's text](https://github.com/bhaweshtibrewal/presentation-designer-agent/edit/main/skills/presentation-designer-agent/SKILL.md), change it and press the green button. GitHub makes
  your own copy and the pull request.
- **Suggest an agent we do not have:** [open the form](https://github.com/bhaweshtibrewal/ai-agents/issues/new?template=request-an-agent.yml).

Every report gets an answer or a fix within 15 days. [How it works, in one page](https://github.com/bhaweshtibrewal/ai-agents/blob/main/CONTRIBUTING.md).

## About the maker

Built by **Bhawesh Tibrewal**, an AI entrepreneur helping the world adapt to AI. His ventures:

- **[Xtarvrse](https://xtarvrse.com)**: starts and runs AI companies, one for each problem people face with AI.
- **[Quayutec](https://quayutec.com)**: one room where AI agents, tools and people work together.
- **[Xtarwall](https://xtarwall.com)**: agentic security for everything you ship.

Want help getting more from this skill, or a version tuned to your team? Connect with Bhawesh on
[LinkedIn](https://www.linkedin.com/in/bhaweshtibrewal), [GitHub](https://github.com/bhaweshtibrewal) or
[bhaweshtibrewal.com](https://bhaweshtibrewal.com).

## Licence

Apache License 2.0. See `LICENSE` and `NOTICE`. To cite this repo, use `CITATION.cff`.

Presentation Designer Agent, Copyright 2026 Bhawesh Tibrewal.

> **See every agent in Bhawesh Tibrewal's AI Crew:** [the crew hub](https://github.com/bhaweshtibrewal/ai-agents) · [the website with every agent](https://bhaweshtibrewal.com/ai-agents/)
