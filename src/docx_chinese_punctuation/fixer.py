"""
Core fixer module.

Splits DOCX text runs containing CJK punctuation into sub-runs
and injects w:hint="eastAsia" to force correct glyph rendering.
"""

import os
import re
import shutil
import sys
import zipfile

# ── Default characters to isolate into EA-hinted runs ──────────────────────
DEFAULT_EA_CHARS = (
    '\u201c\u201d'     # " " Chinese double curly quotes
    '\u2018\u2019'     # ' ' Chinese single curly quotes
    '\u3001'           # 、  Ideographic comma
    '\u3002'           #  。 Ideographic period
    '\u300a\u300b'     # 《》 Double angle brackets
    '\u3010\u3011'     # 【】 Black lenticular brackets
    '\uff08\uff09'     # （） Fullwidth parentheses
    '\uff1a'           # ：  Fullwidth colon
    '\uff1b'           # ；  Fullwidth semicolon
    '\uff01'           # ！  Fullwidth exclamation
    '\uff1f'           # ？  Fullwidth question mark
    '\uff0c'           # ，  Fullwidth comma
    '\u2014'           # —   Em dash
    '\u2026'           # …   Horizontal ellipsis
)


def _make_pattern(ea_chars: str) -> re.Pattern:
    return re.compile(f'([{re.escape(ea_chars)}])')


def _inject_ea_hint(r_block: str) -> str:
    """Add w:hint="eastAsia" to w:rFonts in a run's property block."""
    if 'w:hint="eastAsia"' in r_block:
        return r_block
    if '<w:rFonts' in r_block:
        return re.sub(
            r'(<w:rFonts\b[^>]*?)(/?>)',
            r'\1 w:hint="eastAsia"\2',
            r_block, count=1
        )
    if '<w:rPr' in r_block:
        return r_block.replace(
            '</w:rPr>',
            '<w:rFonts w:hint="eastAsia"/></w:rPr>',
            1
        )
    # No w:rPr — insert one after the <w:r> opener
    m = re.match(r'<w:r\b[^>]*>', r_block)
    if m:
        return (
            r_block[:m.end()]
            + '<w:rPr><w:rFonts w:hint="eastAsia"/></w:rPr>'
            + r_block[m.end():]
        )
    return r_block


def _make_splitter(ea_pattern: re.Pattern):
    """Return a regex callback that splits runs containing EA characters."""
    split_count = 0

    def _split_run(match: re.Match) -> str:
        nonlocal split_count
        full_r = match.group(0)

        if not ea_pattern.search(full_r):
            return full_r

        # Deconstruct: <w:r ...> [rPr] <w:t [attrs]> TEXT </w:t> ... </w:r>
        m = re.match(
            r'(<w:r\b.*?>.*?<w:t[^>]*>)(.*?)(</w:t>.*?</w:r>)',
            full_r, re.DOTALL
        )
        if not m:
            return full_r

        start_tag, text, end_tag = m.group(1), m.group(2), m.group(3)

        if not ea_pattern.search(text):
            return full_r  # EA chars in attributes, not text

        # Build EA-hinted start tag
        wt_match = re.search(r'(<w:t\b.*?>)$', start_tag)
        if wt_match:
            wt_tag = wt_match.group(1)
            r_block = start_tag[:-len(wt_tag)]
            ea_start_tag = _inject_ea_hint(r_block) + wt_tag
        else:
            ea_start_tag = start_tag

        # Split and rebuild
        parts = ea_pattern.split(text)
        runs = []
        for part in parts:
            if not part:
                continue
            tag = ea_start_tag if ea_pattern.fullmatch(part) else start_tag
            runs.append(f'{tag}{part}{end_tag}')

        if len(runs) > 1:
            split_count += 1

        return ''.join(runs)

    return _split_run, lambda: split_count


def _process_xml(xml: str, ea_chars: str) -> tuple[str, dict]:
    """Process a document.xml string and return (new_xml, stats)."""
    ea_pattern = _make_pattern(ea_chars)
    splitter, get_count = _make_splitter(ea_pattern)

    q_before = sum(xml.count(c) for c in ea_chars)
    new_xml = re.sub(r'<w:r\b.*?>.*?</w:r>', splitter, xml, flags=re.DOTALL)
    q_after = sum(new_xml.count(c) for c in ea_chars)

    return new_xml, {
        'ea_chars_before': q_before,
        'ea_chars_after': q_after,
        'runs_split': get_count(),
    }


def fix_docx(
    src: str,
    dst: str | None = None,
    ea_chars: str = DEFAULT_EA_CHARS,
) -> dict:
    """
    Fix CJK punctuation rendering in a DOCX file.

    Parameters
    ----------
    src : str
        Path to the input DOCX file.
    dst : str or None
        Path to the output DOCX file. If None, fixes in-place (overwrites src).
    ea_chars : str
        Characters to isolate into EA-hinted runs.
        Defaults to DEFAULT_EA_CHARS (common CJK punctuation).

    Returns
    -------
    dict
        Summary with keys: ea_chars_before, ea_chars_after, runs_split.
    """
    if dst is None:
        dst = src

    tmp = dst + '.tmp_unpack'
    if os.path.exists(tmp):
        shutil.rmtree(tmp)
    os.makedirs(tmp)

    try:
        with zipfile.ZipFile(src, 'r') as z:
            z.extractall(tmp)

        doc_path = os.path.join(tmp, 'word', 'document.xml')
        with open(doc_path, 'r', encoding='utf-8') as f:
            xml = f.read()

        new_xml, stats = _process_xml(xml, ea_chars)

        with open(doc_path, 'w', encoding='utf-8') as f:
            f.write(new_xml)

        # Also fix headers and footers
        for fname in os.listdir(os.path.join(tmp, 'word')):
            if fname.startswith(('header', 'footer')) and fname.endswith('.xml'):
                fpath = os.path.join(tmp, 'word', fname)
                with open(fpath, 'r', encoding='utf-8') as f:
                    hf_xml = f.read()
                new_hf, hf_stats = _process_xml(hf_xml, ea_chars)
                if new_hf != hf_xml:
                    with open(fpath, 'w', encoding='utf-8') as f:
                        f.write(new_hf)
                    stats['runs_split'] += hf_stats['runs_split']

        if os.path.exists(dst):
            os.remove(dst)
        with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zout:
            for root, _, files in os.walk(tmp):
                for fname in files:
                    fp = os.path.join(root, fname)
                    zout.write(fp, os.path.relpath(fp, tmp))

    finally:
        if os.path.exists(tmp):
            shutil.rmtree(tmp)

    return stats


# ── XML-only API (for advanced usage) ──────────────────────────────────────

def fix_xml(xml: str, ea_chars: str = DEFAULT_EA_CHARS) -> tuple[str, dict]:
    """
    Fix CJK punctuation in a raw OOXML string (e.g. document.xml content).

    Parameters
    ----------
    xml : str
        The raw XML content of a DOCX document part.
    ea_chars : str
        Characters to isolate.

    Returns
    -------
    tuple[str, dict]
        (fixed_xml, stats_dict)
    """
    return _process_xml(xml, ea_chars)
