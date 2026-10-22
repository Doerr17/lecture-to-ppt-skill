"""Extract a lecture into lossless, position-addressed paragraph units."""
import argparse
import hashlib
import json
import re
from pathlib import Path


def extract(path):
    suffix = path.suffix.lower()
    if suffix in ('.txt', '.md'):
        return [('text', path.read_text(encoding='utf-8-sig'))]
    if suffix == '.pptx':
        from pptx import Presentation
        p = Presentation(path)
        return [(f'slide:{i}', s.notes_slide.notes_text_frame.text
                 if s.has_notes_slide and s.notes_slide.notes_text_frame else '')
                for i, s in enumerate(p.slides, 1)]
    if suffix == '.docx':
        from docx import Document
        from docx.table import Table
        result = []
        for i, block in enumerate(Document(path).iter_inner_content(), 1):
            if isinstance(block, Table):
                text = '\n'.join('\t'.join(c.text for c in row.cells) for row in block.rows)
            else:
                text = block.text
            result.append((f'block:{i}', text))
        return result
    raise ValueError('Supported inputs: UTF-8 TXT/MD, DOCX, PPTX notes')


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('input', type=Path)
    ap.add_argument('output', type=Path)
    args = ap.parse_args()
    chunks = extract(args.input)
    canonical, units, empty = '', [], []
    for origin, text in chunks:
        text = text.replace('\r\n', '\n').replace('\r', '\n').replace('\v', '\n')
        if not text.strip():
            empty.append(origin)
            continue
        if canonical:
            canonical += '\n\n'
        offset = len(canonical)
        canonical += text
        for match in re.finditer(r'[^\n]+', text):
            raw = match.group()
            if not raw.strip():
                continue
            start = offset + match.start() + len(raw) - len(raw.lstrip())
            end = offset + match.end() - len(raw) + len(raw.rstrip())
            units.append(dict(id=f'P{len(units)+1:04}', origin=origin,
                              start=start, end=end, text=canonical[start:end]))
    result = dict(schema_version=1, source_file=args.input.name,
                  source_sha256=hashlib.sha256(args.input.read_bytes()).hexdigest(),
                  canonical_text=canonical, units=units, empty_origins=empty)
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding='utf-8')
    print(json.dumps({'units':len(units), 'empty_origins':empty, 'output':str(args.output)}))


if __name__ == '__main__':
    main()
