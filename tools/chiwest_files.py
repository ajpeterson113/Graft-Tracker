#!/usr/bin/env python3
"""Chi West's case sheet image map (AJ 11/5: every case and PO in Chi West opens its real case sheet).

Cases carry their file names (cases[].files[].f). The page opens each image from Chi West's own asset store through
the db doc data/files {files: {name: {id: Chi West asset id}}}. Since 12/2/2026 the images are uploaded straight to
Chi West: the tracker build lists new ones in OUT/upload.txt, they are uploaded with Artifact publish (url = Chi West,
asset true, file_paths) and recorded with `graft_app.py assets-add`, which keeps OUT/meta/assets.json
{files: {name: asset id}}. This script turns that list into the data/files doc.

    python3 -I tools/chiwest_files.py OUT/meta/assets.json CW/data/files.json OUT_CW/files.json

Prints "changed" or "unchanged". When changed, ArtifactData set Chi West data/files from OUT_CW/files.json, pinned to
the version of CW/data/files.json. A case sheet that is re-made under the same name (a PO added to its banner) has to
be uploaded again and recorded with assets-add, or Chi West keeps showing the old image.
"""
import datetime as dt
import json
import os
import sys

IMG = ('.jpg', '.jpeg', '.png')


def load(p):
    if not p or not os.path.exists(p):
        return {}
    d = json.load(open(p))
    return d.get('data', d) if isinstance(d.get('data'), dict) else d


def main():
    if len(sys.argv) != 4:
        sys.exit(__doc__)
    assets = load(sys.argv[1]).get('files') or {}
    doc = load(sys.argv[2]) or {}
    old = doc.get('files') or {}
    files = {}
    for name, aid in sorted(assets.items()):
        if not name.lower().endswith(IMG):
            continue
        prev = old.get(name) or {}
        files[name] = prev if prev.get('id') == aid else {'id': aid}
    out = {'files': files, 'about': 'Case sheet / transport log images in Chi West\'s own asset store, keyed by file name as '
                                    'months cases[].files[].f (from meta/assets, tools/chiwest_files.py)',
           'updated': dt.datetime.now(dt.timezone(dt.timedelta(hours=-6))).isoformat(timespec='seconds')}
    json.dump(out, open(sys.argv[3], 'w'))
    gone = sorted(set(old) - set(files))
    print(('unchanged' if files == old else 'changed') + f': {len(files)} image(s) mapped' +
          (f'; dropped {len(gone)}: {", ".join(gone[:8])}' if gone else ''))


if __name__ == '__main__':
    main()
