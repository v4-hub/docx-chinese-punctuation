"""CLI entry point for docx-chinese-punctuation."""

import argparse
import sys

from . import __version__
from .fixer import fix_docx


def main():
    parser = argparse.ArgumentParser(
        prog='fix-docx-chinese',
        description='Fix Chinese/CJK punctuation rendering in DOCX files.',
    )
    parser.add_argument(
        'input',
        help='Path to the input DOCX file.',
    )
    parser.add_argument(
        'output',
        nargs='?',
        default=None,
        help='Path to the output DOCX file. If omitted, fixes in-place.',
    )
    parser.add_argument(
        '--version',
        action='version',
        version=f'%(prog)s {__version__}',
    )
    parser.add_argument(
        '--quiet', '-q',
        action='store_true',
        help='Suppress output.',
    )

    args = parser.parse_args()

    try:
        result = fix_docx(args.input, args.output)
    except FileNotFoundError:
        print(f'Error: file not found: {args.input}', file=sys.stderr)
        sys.exit(1)
    except Exception as e:
        print(f'Error: {e}', file=sys.stderr)
        sys.exit(1)

    if not args.quiet:
        dst = args.output or args.input
        print(
            f'✅ Fixed: {result["runs_split"]} runs split, '
            f'{result["ea_chars_before"]} → {result["ea_chars_after"]} '
            f'EA chars preserved.'
        )
        print(f'   Output: {dst}')


if __name__ == '__main__':
    main()
