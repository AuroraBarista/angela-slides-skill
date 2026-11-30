# Angela Slides

A Claude Code / Codex skill for building a McIntire consulting deck as `.pptx`: a consistent slide template, Professor Pentz's deck rules, porting a group's existing slides onto a clean template, a rule check, and a real PowerPoint render.

## Install

Copy this folder to `.claude/skills/angela-slides/` (Claude Code) or `.agents/skills/angela-slides/` (Codex) in your project, then run `/angela-slides`.

## Quick start

1. Edit `templates/brand.json`: colours, font, section names, logo.
2. `python3 templates/build_example.py templates/brand.json Sample.pptx`
3. `python3 scripts/audit.py Sample.pptx templates/brand.json`
4. `zsh scripts/render.sh Sample.pptx` (macOS + Microsoft PowerPoint; exports PDF and PNGs)

Requires Python 3 with `python-pptx`, `lxml`, `Pillow`, `pypdf`.

See `SKILL.md` for the workflow and `references/` for the course rules, design system and porting steps.

![Sample](templates/sample-overview.png)
