# docx-chinese-punctuation

[![Python 3.8+](https://img.shields.io/badge/python-3.8%2B-blue.svg)](https://www.python.org/downloads/)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)

**Fix Chinese/CJK full-width punctuation rendering in Word DOCX files.**

## The Problem

When generating DOCX files with `python-docx`, `docx-js`, or similar libraries, Chinese curly quotes (`"` `"`) and other CJK punctuation often appear as ugly, half-width characters in Microsoft Word:

| Before Fix | After Fix |
|:---:|:---:|
| ![before](docs/images/before.png) | ![after](docs/images/after.png) |

The quotes look like ASCII `"` instead of proper full-width `"` `"`.

## Root Cause

DOCX libraries merge text into a single `<w:r>` (run) element. Word resolves glyph tables **per run** — without `w:hint="eastAsia"` on `<w:rFonts>`, Word uses the Western glyph table and renders CJK punctuation as half-width characters.

Simply adding `w:hint="eastAsia"` to the whole run can break Latin text rendering. The correct fix is to **split mixed runs** — isolating CJK punctuation into their own sub-runs with the East Asian hint.

## Quick Start

### Install

```bash
pip install docx-chinese-punctuation
```

### CLI Usage

```bash
# Fix a single file
fix-docx-chinese input.docx output.docx

# Fix in-place
fix-docx-chinese input.docx
```

### Python API

```python
from docx_chinese_punctuation import fix_docx

# Fix and save to a new file
result = fix_docx("report.docx", "report_fixed.docx")
print(result)
# {'ea_chars_before': 70, 'ea_chars_after': 70, 'runs_split': 12}

# Fix in-place
fix_docx("report.docx")
```

### As an AI Coding Assistant Skill

This project also ships as a skill for [Claude Code (Anthropic)](https://docs.anthropic.com/en/docs/claude-code):

```
# Copy the skill directory to your skills folder
cp -r skill/ ~/.gemini/antigravity/skills/docx-chinese-punctuation
```

The AI assistant will automatically detect Chinese DOCX generation tasks and apply the fix.

## Characters Handled

The following CJK punctuation characters are isolated and fixed by default:

| Character | Unicode | Name |
|-----------|---------|------|
| `"` `"` | U+201C / U+201D | Chinese double curly quotes |
| `'` `'` | U+2018 / U+2019 | Chinese single curly quotes |
| `、` | U+3001 | Ideographic comma (顿号) |
| `。` | U+3002 | Ideographic full stop (句号) |
| `《` `》` | U+300A / U+300B | Double angle brackets (书名号) |
| `【` `】` | U+3010 / U+3011 | Black lenticular brackets |
| `（` `）` | U+FF08 / U+FF09 | Fullwidth parentheses |
| `：` | U+FF1A | Fullwidth colon |
| `；` | U+FF1B | Fullwidth semicolon |
| `！` | U+FF01 | Fullwidth exclamation mark |
| `？` | U+FF1F | Fullwidth question mark |
| `，` | U+FF0C | Fullwidth comma |
| `—` | U+2014 | Em dash |
| `…` | U+2026 | Horizontal ellipsis |

You can customize the character set:

```python
from docx_chinese_punctuation import fix_docx

# Only fix curly quotes
fix_docx("report.docx", ea_chars='""''')

# Add extra characters
fix_docx("report.docx", ea_chars=DEFAULT_EA_CHARS + '〈〉')
```

## How It Works

```
Original DOCX XML:
<w:r>
  <w:rPr><w:rFonts w:ascii="SimSun" w:eastAsia="SimSun"/></w:rPr>
  <w:t>研究发现了"植被悖论"现象</w:t>
</w:r>

After fix:
<w:r>
  <w:rPr><w:rFonts w:ascii="SimSun" w:eastAsia="SimSun"/></w:rPr>
  <w:t>研究发现了</w:t>
</w:r>
<w:r>
  <w:rPr><w:rFonts w:ascii="SimSun" w:eastAsia="SimSun" w:hint="eastAsia"/></w:rPr>
  <w:t>"</w:t>                                          ← isolated with EA hint
</w:r>
<w:r>
  <w:rPr><w:rFonts w:ascii="SimSun" w:eastAsia="SimSun"/></w:rPr>
  <w:t>植被悖论</w:t>
</w:r>
<w:r>
  <w:rPr><w:rFonts w:ascii="SimSun" w:eastAsia="SimSun" w:hint="eastAsia"/></w:rPr>
  <w:t>"</w:t>                                          ← isolated with EA hint
</w:r>
<w:r>
  <w:rPr><w:rFonts w:ascii="SimSun" w:eastAsia="SimSun"/></w:rPr>
  <w:t>现象</w:t>
</w:r>
```

## Integration with DOCX Generation

If you're generating Chinese DOCX files in code, follow this two-step workflow:

### Step 1: Use Unicode characters in source code

```python
# ✅ Correct — Unicode curly quotes
text = '研究发现了\u201c植被悖论\u201d现象'

# ❌ Wrong — ASCII straight quotes
text = '研究发现了"植被悖论"现象'
```

### Step 2: Post-process with this library

```python
from docx import Document
from docx_chinese_punctuation import fix_docx

doc = Document()
doc.add_paragraph('研究发现了\u201c植被悖论\u201d现象')
doc.save('report.docx')

# Post-process to fix rendering
fix_docx('report.docx')  # fixes in-place
```

## Development

```bash
git clone https://github.com/v4-hub/docx-chinese-punctuation.git
cd docx-chinese-punctuation
pip install -e ".[dev]"
pytest
```

## Contributing

Contributions are welcome! Whether it's:

- 🐛 Bug reports for specific punctuation characters
- 🌍 Support for Japanese/Korean punctuation
- 📝 Documentation improvements
- 🧪 Additional test cases

Please open an issue or submit a PR.

## License

MIT License — see [LICENSE](LICENSE) for details.

## Acknowledgments

This tool was born from real-world frustration while generating Chinese academic reports with `docx-js`. After extensive debugging of Word's OOXML rendering engine, we discovered the root cause in the `w:hint` attribute and developed the run-splitting approach documented here.
