#!/usr/bin/env python3
"""
fix_docx_chinese_quotes.py
==========================
Post-processes a DOCX file to ensure Chinese curly quotes (" " U+201C/U+201D)
and other CJK punctuation render as full-width characters in Microsoft Word.

ROOT CAUSE: docx-js and similar libraries merge all text into a single <w:r> run.
Word resolves the glyph table per-run based on w:hint. In a mixed Sino-English run
without w:hint="eastAsia", Word treats punctuation as Western characters, rendering
" " as small half-width marks instead of full-width 「」-style curly quotes.

FIX: Split each run that contains Chinese curly quotes into sub-runs, isolating the
quote characters. Each quote sub-run gets w:hint="eastAsia" in its w:rFonts element,
forcing Word to use the East Asian glyph table.

Usage:
    python3 fix_docx_chinese_quotes.py INPUT.docx OUTPUT.docx

    # Or use in a pipeline:
    from fix_docx_chinese_quotes import fix_docx
    fix_docx("report.docx", "report_fixed.docx")
"""

import sys
import zipfile
import shutil
import re
import os


# Characters to isolate into separate EA runs (extend this list as needed)
EA_CHARS = '\u201c\u201d\u2018\u2019\u3001\u3002\u300a\u300b\u3010\u3011'
EA_PATTERN = re.compile(f'([{re.escape(EA_CHARS)}])')


def _inject_ea_hint(r_block: str) -> str:
    """Add w:hint="eastAsia" to w:rFonts in the <w:r>...<w:t> portion of a run."""
    if 'w:hint="eastAsia"' in r_block:
        return r_block
    if '<w:rFonts' in r_block:
        return re.sub(r'(<w:rFonts\b[^>]*?)(/?>)', r'\1 w:hint="eastAsia"\2', r_block, count=1)
    if '<w:rPr' in r_block:
        return r_block.replace('</w:rPr>', '<w:rFonts w:hint="eastAsia"/></w:rPr>', 1)
    # No w:rPr at all — insert one after the <w:r ...> opener
    m = re.match(r'<w:r\b[^>]*>', r_block)
    if m:
        return r_block[:m.end()] + '<w:rPr><w:rFonts w:hint="eastAsia"/></w:rPr>' + r_block[m.end():]
    return r_block


def _split_run(match: re.Match) -> str:
    """Regex callback: split a <w:r> if it contains EA characters."""
    full_r = match.group(0)

    # Fast-path: nothing to fix
    if not EA_PATTERN.search(full_r):
        return full_r

    # Deconstruct:  <w:r ...> [w:rPr] <w:t [attrs]>  TEXT  </w:t> [misc] </w:r>
    m = re.match(
        r'(<w:r\b.*?>.*?<w:t[^>]*>)(.*?)(</w:t>.*?</w:r>)',
        full_r, re.DOTALL
    )
    if not m:
        return full_r  # unexpected structure — leave untouched

    start_tag, text, end_tag = m.group(1), m.group(2), m.group(3)

    if not EA_PATTERN.search(text):
        return full_r  # EA chars are in attributes/tags, not in the text — safe to skip

    # Build EA-hinted version of start_tag
    wt_match = re.search(r'(<w:t\b.*?>)$', start_tag)
    if wt_match:
        wt_tag = wt_match.group(1)
        r_block = start_tag[: -len(wt_tag)]
        ea_start_tag = _inject_ea_hint(r_block) + wt_tag
    else:
        ea_start_tag = start_tag  # fall back — hint may already be present

    # Split text around EA characters and rebuild runs
    parts = EA_PATTERN.split(text)
    runs = []
    for part in parts:
        if not part:
            continue
        tag = ea_start_tag if EA_PATTERN.fullmatch(part) else start_tag
        runs.append(f'{tag}{part}{end_tag}')

    return ''.join(runs)


def fix_docx(src: str, dst: str) -> dict:
    """
    Fix EA punctuation rendering in *src* and write result to *dst*.
    Returns a summary dict: {'quotes_before': int, 'quotes_after': int, 'splits': int}
    """
    tmp = dst + '.tmp_unpack'
    if os.path.exists(tmp):
        shutil.rmtree(tmp)
    os.makedirs(tmp)

    with zipfile.ZipFile(src, 'r') as z:
        z.extractall(tmp)

    doc_path = os.path.join(tmp, 'word', 'document.xml')
    with open(doc_path, 'r', encoding='utf-8') as f:
        xml = f.read()

    q_before = sum(xml.count(c) for c in EA_CHARS)
    split_count = 0

    def _callback(m):
        nonlocal split_count
        result = _split_run(m)
        if result != m.group(0):
            split_count += 1
        return result

    new_xml = re.sub(r'<w:r\b.*?>.*?</w:r>', _callback, xml, flags=re.DOTALL)
    q_after = sum(new_xml.count(c) for c in EA_CHARS)

    with open(doc_path, 'w', encoding='utf-8') as f:
        f.write(new_xml)

    if os.path.exists(dst):
        os.remove(dst)
    with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zout:
        for root, _, files in os.walk(tmp):
            for file in files:
                fp = os.path.join(root, file)
                zout.write(fp, os.path.relpath(fp, tmp))

    shutil.rmtree(tmp)
    return {'quotes_before': q_before, 'quotes_after': q_after, 'splits': split_count}


if __name__ == '__main__':
    if len(sys.argv) != 3:
        print(f'Usage: {sys.argv[0]} INPUT.docx OUTPUT.docx')
        sys.exit(1)
    src, dst = sys.argv[1], sys.argv[2]
    result = fix_docx(src, dst)
    print(f'✅ Fixed: {result["splits"]} runs split, '
          f'{result["quotes_before"]} → {result["quotes_after"]} EA chars preserved.')
    print(f'   Output: {dst}')
