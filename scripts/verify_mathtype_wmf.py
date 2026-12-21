"""
Deterministic pre-flight and post-conversion verifier for YSU Master's Thesis Word (.docx) files
with MathType 7.0 (Equation.DSMT4) equations.

Usage:
  1) Pre-flight check on LaTeX draft .docx (before running convert_mathtype.ps1):
     python scripts/verify_mathtype_wmf.py --mode preflight path/to/draft.docx
  2) Post-conversion check on MathType .docx (after running convert_mathtype.ps1):
     python scripts/verify_mathtype_wmf.py --mode post path/to/final_mt.docx
"""
import argparse
import re
import struct
import sys
import zipfile
from pathlib import Path

FORBIDDEN_TOKENS = [
    (r'\mathbf', 'Forbidden boldface command (use default MathType Math style)'),
    (r'\boldsymbol', 'Forbidden boldsymbol command (use default MathType Math style)'),
    (r'\mathcal', 'Forbidden calligraphic font (use plain letter in Math style)'),
    (r'\mathbb', 'Forbidden blackboard bold font (use plain letter e.g. R)'),
    (r'\mathfrak', 'Forbidden fraktur font (use plain letter in Math style)'),
    (r'\succeq', 'Use flat >= (\\ge) instead of \\succeq'),
    (r'\preceq', 'Use flat <= (\\le) instead of \\preceq'),
    (r'\geqslant', 'Use flat >= (\\ge) instead of \\geqslant'),
    (r'\leqslant', 'Use flat <= (\\le) instead of \\leqslant'),
    (r'\begin{aligned}', 'MathType 7.0 does not support aligned (use cases or split equations)'),
    ('$[', 'MathType TeXToggle chokes on $[ (write plain numeric intervals outside $)'),
]


def run_preflight(docx_path: Path) -> int:
    try:
        import docx
    except ImportError:
        print('ERROR: python-docx is required for preflight mode.', file=sys.stderr)
        return 2

    doc = docx.Document(str(docx_path))
    texts = [p.text for p in doc.paragraphs]
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    texts.append(p.text)
    full_txt = '\n'.join(texts)

    issues = []
    for tok, reason in FORBIDDEN_TOKENS:
        if tok in full_txt:
            issues.append(f'FORBIDDEN TOKEN `{tok}`: {reason}')

    odd_paras = [t[:60] for t in texts if t.count('$') % 2 != 0]
    for op in odd_paras:
        issues.append(f'UNBALANCED `$` IN PARAGRAPH: {op!r}')

    disp = re.findall(r'\\\[.*?\\\]', full_txt)
    inl = re.findall(r'\$[^$]+\$', full_txt)
    print(f'[PREFLIGHT] File: {docx_path}')
    print(f'  Display equations (\\[...\\]): {len(disp)}')
    print(f'  Inline equations ($...$):    {len(inl)}')
    print(f'  Total formulas to convert:   {len(disp) + len(inl)}')
    if issues:
        print(f'  STATUS: FAIL ({len(issues)} issue(s))')
        for item in issues:
            print('   -', item)
        return 1
    print('  STATUS: PASS (0 forbidden tokens, balanced delimiters)')
    return 0


def run_post_check(docx_path: Path) -> int:
    with zipfile.ZipFile(str(docx_path), 'r') as z:
        xml = z.read('word/document.xml').decode('utf-8', errors='ignore')
        ole_count = xml.count('Equation.DSMT4')
        pngs = [n for n in z.namelist() if n.startswith('word/media/') and n.endswith('.png')]
        wmfs = [n for n in z.namelist() if n.startswith('word/media/') and n.endswith('.wmf')]

        # Strip XML tags to inspect visible text for leftover raw TeX delimiters
        plain = re.sub(r'<[^>]+>', '', xml)
        rem_dollar = plain.count('$')
        rem_bracket = plain.count(r'\[')

        red_wmfs = []
        for w in wmfs:
            data = z.read(w)
            pos = 18
            if data[:4] == b'\xd7\xcd\xc6\x9a':  # Aldus Placeable Metafile header (22 bytes)
                pos = 22 + 18
            while pos + 6 <= len(data):
                sz, fn = struct.unpack_from('<IH', data, pos)
                if sz < 3 or pos + sz * 2 > len(data):
                    break
                # WMF record META_SETTEXTCOLOR = 0x0209 -> RGB bytes at offset +6..+8
                if fn == 0x0209 and sz >= 5:
                    r, g, b = data[pos + 6], data[pos + 7], data[pos + 8]
                    if r > 200 and g < 50 and b < 50:
                        red_wmfs.append((w, (r, g, b)))
                        break
                pos += sz * 2

    print(f'[POST-CONVERSION] File: {docx_path}')
    print(f'  MathType OLE (Equation.DSMT4): {ole_count}')
    print(f'  WMF preview images:            {len(wmfs)}')
    print(f'  Embedded PNG figures:          {len(pngs)}')
    print(f'  Remaining `$` in text:         {rem_dollar}')
    print(f'  Remaining `\\[` in text:        {rem_bracket}')
    print(f'  Red-error MathType WMFs:       {len(red_wmfs)}')

    if red_wmfs or rem_dollar > 0 or rem_bracket > 0 or ole_count == 0:
        print('  STATUS: FAIL')
        if red_wmfs:
            print('   - Red WMF files:', red_wmfs[:10])
        return 1
    print('  STATUS: PASS (100% clean MathType 7.0 conversion, 0 red errors)')
    return 0


def main():
    parser = argparse.ArgumentParser(description='Verify YSU thesis MathType .docx files.')
    parser.add_argument('--mode', choices=['preflight', 'post'], required=True)
    parser.add_argument('docx_path', type=Path)
    args = parser.parse_args()
    if args.mode == 'preflight':
        sys.exit(run_preflight(args.docx_path))
    else:
        sys.exit(run_post_check(args.docx_path))


if __name__ == '__main__':
    main()
