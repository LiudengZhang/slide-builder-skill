# Slide Builder Skill

A [Claude Code](https://claude.ai/claude-code) skill for building professional PPTX presentations programmatically using python-pptx.

## What It Does

Give Claude Code your slide content and it generates a clean, editable PPTX with:

- **Teal/dark color scheme** with consistent design system
- **Styled tables** with alternating row colors and dark headers
- **Bullet lists** with bold prefixes and accent colors
- **Title slides** with dark teal backgrounds and centered text
- **Highlight boxes** for key takeaways

## Installation

Copy `SKILL.md` into your Claude Code skills directory:

```bash
mkdir -p ~/.claude/skills/slide-builder
cp SKILL.md ~/.claude/skills/slide-builder/SKILL.md
```

### Dependency

```bash
pip install python-pptx
```

## Usage

Ask Claude Code to make slides:

- "Make a 5-slide deck for my weekly meeting"
- "Create a presentation about our analysis pipeline"
- "Build slides for the hackathon strategy"

Claude Code will write a Python script using the design system defined in the skill, run it, and produce an editable `.pptx` file.

## Example

See `example_hackathon.py` for a complete 5-slide presentation generated with this skill.

## Design Principles

- **Widescreen 16:9** (13.333" x 7.5")
- **Calibri** font throughout
- **Teal accent** for titles, bars, and emphasis
- **Alternating row** table styling
- **Blank layouts** for full control (no PowerPoint template dependencies)

## License

[CC0 1.0 Universal](https://creativecommons.org/publicdomain/zero/1.0/)
