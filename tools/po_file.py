#!/usr/bin/env python3
"""Get a PO's PDF or photo ready to go on its case in Chi West (AJ 12/30: "with POs I want you to start adding the pdf files I'm
sending you. Don't add past ones, but going forward add the file or photo to the case").

    python3 -I tools/po_file.py FILE OUTDIR

FILE     the PO as AJ sent it (.pdf, .jpg, .png, .webp). It is kept as it is: never cropped, covered or written on, because it
         stays in Chi West, which is private. It never goes into this repo, on the GitHub pages or on the Schedule page.
OUTDIR   an empty working folder outside the repo (not /tmp: upload_asset refuses files there)

A PDF also gets one picture per page (page-1.jpg ...), which is what the PO file button opens on his phone; the PDF itself is one
tap further. Prints the files to send to Chi West with `upload_asset`, in order, and the fields for the `uploads` doc
(tools/chiwest_HOWTO.md, "The PO's file goes on its case").
"""
import json
import os
import re
import shutil
import subprocess
import sys

TYPES = {'.pdf': 'application/pdf', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.png': 'image/png', '.webp': 'image/webp'}
MAGIC = {'application/pdf': b'%PDF', 'image/jpeg': b'\xff\xd8', 'image/png': b'\x89PNG', 'image/webp': b'RIFF'}


def main():
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    src, out = os.path.abspath(sys.argv[1]), os.path.abspath(sys.argv[2])
    head = open(src, 'rb').read(1024)
    typ = next((t for t, m in MAGIC.items() if head.startswith(m)), None) or ('application/pdf' if b'%PDF' in head else None)
    if not typ:
        sys.exit(f'STOP: {src} is not a PDF, JPG, PNG or WEBP')
    os.makedirs(out, exist_ok=True)
    if os.listdir(out):
        sys.exit(f'STOP: {out} is not empty')
    ext = next(e for e, t in TYPES.items() if t == typ)
    main_file = os.path.join(out, 'po' + ext)
    shutil.copyfile(src, main_file)
    pages = []
    if typ == 'application/pdf':
        if not shutil.which('pdftoppm'):
            sys.exit('STOP: pdftoppm is missing (apt-get install -y poppler-utils)')
        r = subprocess.run(['pdftoppm', '-jpeg', '-r', '150', main_file, os.path.join(out, 'page')], capture_output=True, text=True)
        pages = sorted((f for f in os.listdir(out) if re.fullmatch(r'page-\d+\.jpg', f)), key=lambda f: int(re.findall(r'\d+', f)[0]))
        if r.returncode or not pages:
            sys.exit('STOP: the PDF could not be turned into pictures: ' + r.stderr[-500:])
    print('upload_asset on Chi West, in this order:')
    for f in ['po' + ext] + pages:
        print('  ' + os.path.join(out, f))
    print('fields for the uploads doc: ' + json.dumps({
        'kind': 'po', 'asset': '<id of po' + ext + '>', 'type': typ, 'size': os.path.getsize(main_file), 'po': '<PO number>',
        **({'pages': [f'<id of {f}>' for f in pages]} if pages else {})}))


if __name__ == '__main__':
    main()
