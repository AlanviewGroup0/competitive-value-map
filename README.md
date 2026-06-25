# competitive-value-map

A [Claude](https://claude.com/claude-code) **skill** for winning a B2B deal against a
comparable or cheaper competitor — by changing the buying criteria instead of dropping price.

It builds a **Value Map**, a five-column table:

| Customer Problem | Root Causes | Capabilities | Value Statements | Proof Statements |
|---|---|---|---|---|

…finds the **wedge** (a root cause only you can solve), then turns it into a sequenced deal
plan: get a champion to self-discover the wedge, multi-thread the belief across the buying
committee, and bake it into pre-agreed pilot success criteria — so when price comes up, the
cheaper option no longer fully solves the problem the buyer agreed mattered.

When you don't yet know your differentiation, it routes you to find it (win/loss and
happiest-customer interviews) and treats the wedge as a hypothesis to validate rather than
inventing one.

A fillable spreadsheet version of the table is included at
[`assets/value-map-template.xlsx`](assets/value-map-template.xlsx) — opens in Excel or Google
Sheets (drag it into Drive).

## Install (Claude Code)

```bash
git clone https://github.com/AlanviewGroup0/competitive-value-map.git ~/.claude/skills/competitive-value-map
```

Recommended companion (this skill's first step is a deal diagnosis):

```bash
git clone https://github.com/AlanviewGroup0/diagnose-the-deal.git ~/.claude/skills/diagnose-the-deal
```

Start a new Claude Code session — skills auto-load and trigger on relevant prompts. For a
project-only install, clone into `<your-project>/.claude/skills/`. On Claude.ai, add the folder
as a skill (or paste `SKILL.md`).

## Try it

> "We keep losing deals because a competitor is 20% cheaper and the buyer thinks our products
> are basically the same. How do I stop losing on price?"

Claude should build the Value Map and a plan to win without discounting.

## License

MIT — see [LICENSE](LICENSE).
