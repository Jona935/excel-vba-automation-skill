# Excel + VBA Automation Skill

Claude Code skill for creating professional Excel files (.xlsx/.xlsm) with VBA macros, buttons, formulas, styles, and full automation using Python.

## What This Skill Does

When activated, Claude Code will:
- Set up your environment (check/install `openpyxl` and `pywin32`)
- Create Excel files with professional styling, formulas, data validation, charts
- Inject VBA macros automatically via COM automation
- Create clickable buttons with assigned macros
- Handle all known VBA pitfalls (reserved keywords, encoding, merged cells, etc.)
- Debug and fix errors from user feedback

## Installation

### Option 1: Copy skill directly

```bash
# Copy to your Claude Code skills directory
cp -r .claude/skills/excel-vba-automation ~/.claude/skills/
```

### Option 2: Clone repo

```bash
git clone https://github.com/Jona935/excel-vba-automation-skill.git
cp -r excel-vba-automation-skill/.claude/skills/excel-vba-automation ~/.claude/skills/
```

## Requirements (for the generated Excel files)

| Requirement | For Creating .xlsm | For Using .xlsm |
|-------------|--------------------|--------------------|
| Python 3.x | Yes | No |
| openpyxl | Yes | No |
| pywin32 | Yes (Windows only) | No |
| Microsoft Excel | Yes | Yes |
| Enable VBA Trust | Yes | No (just "Enable Content") |

**Users who receive the .xlsm only need Excel.** No Python or libraries needed.

## Usage

Once installed, just ask Claude Code:

- "Create an Excel file with sales tracking and macros"
- "Make me an .xlsm with a data entry form and WhatsApp message generator"
- "Build an Excel template with VLOOKUP formulas and dropdown validation"
- "I'm getting a VBA Error 13, help me fix it" (paste screenshot)

## Key Features

- **Two-phase pipeline**: openpyxl for structure, pywin32 for VBA/buttons
- **Complete VBA reserved keywords list**: Prevents the #1 cause of syntax errors
- **Error feedback loop**: Systematic approach to diagnose and fix VBA errors
- **COM automation patterns**: Buttons, shapes, macros, clipboard, file formats
- **Professional styling**: Color palettes, borders, merged headers, conditional formatting

## License

MIT
