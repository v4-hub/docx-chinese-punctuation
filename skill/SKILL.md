---
name: docx-chinese-punctuation
description: Ensures Chinese full-width punctuation (curly quotes " "、ellipsis、brackets etc.) renders correctly in Word/WPS when generating DOCX files with docx-js, python-docx, or similar libraries. Use this skill whenever generating a Chinese DOCX or fixing garbled/half-width punctuation in Word documents. Two-step workflow — (1) use correct Unicode characters in source, (2) run post-processing script to split runs and inject w:hint="eastAsia". Trigger on Chinese DOCX generation, Chinese report writing, or half-width CJK punctuation issues.
---

# DOCX Chinese Punctuation Fix

## Root Cause

DOCX libraries merge text into a single `<w:r>` run. Word resolves glyph tables **per run** via `w:hint`. Without `w:hint="eastAsia"`, CJK punctuation renders as half-width.

## Workflow

### Step 1 — Use correct Unicode in source code

```python
# ✅ Correct
text = '研究发现了\u201c植被悖论\u201d现象'  # Unicode curly quotes
# ❌ Wrong
text = '研究发现了"植被悖论"现象'            # ASCII quotes
```

For JS: use `\u201c`/`\u201d` or template literals (`` ` ``) when strings contain apostrophes.

### Step 2 — Post-process the DOCX

```bash
python3 scripts/fix_docx_chinese_quotes.py INPUT.docx OUTPUT.docx
```

Or use the pip-installable package:

```bash
pip install docx-chinese-punctuation
fix-docx-chinese input.docx output.docx
```

## Common Pitfalls

- `Fisher's` inside `'...'` JS strings breaks quoting — use `` ` `` template literals
- Must re-run fix after every DOCX regeneration
- Run isolation is mandatory — `w:hint` alone on long mixed runs still fails
