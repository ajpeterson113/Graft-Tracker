"""Recalculate every formula in an .xlsx with headless LibreOffice and save it in place.

Usage: python3 -I tools/recalc.py /full/path/book.xlsx
Needs LibreOffice (`soffice`). If it's missing on Ubuntu:
    apt-get update && apt-get install -y libreoffice-calc-nogui
Prints a JSON line: {"status": "success"|"errors_found"|"error", ...}
openpyxl drops cached formula values when it saves; run this after every openpyxl save.
"""
import json, os, shutil, subprocess, sys, tempfile, time
from pathlib import Path

MACRO = """<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE script:module PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "module.dtd">
<script:module xmlns:script="http://openoffice.org/2000/script" script:name="Module1" script:language="StarBasic">
    Sub RecalculateAndSave()
      ThisComponent.calculateAll()
      ThisComponent.store()
      ThisComponent.close(True)
    End Sub
</script:module>"""
ERRORS = ('#VALUE!', '#DIV/0!', '#REF!', '#NAME?', '#NULL!', '#NUM!', '#N/A')


def soffice():
    for name in ('soffice', 'libreoffice'):
        p = shutil.which(name)
        if p:
            return p
    for p in ('/usr/bin/soffice', '/usr/lib/libreoffice/program/soffice', '/opt/libreoffice/program/soffice'):
        if os.path.exists(p):
            return p
    return None


def main(path):
    book = Path(path).resolve()
    if not book.exists():
        return {'status': 'error', 'error': f'{book} not found'}
    exe = soffice()
    if not exe:
        return {'status': 'error', 'error': 'soffice not found: apt-get update && apt-get install -y libreoffice-calc-nogui'}
    env = dict(os.environ, SAL_USE_VCLPLUGIN='svp', HOME=os.environ.get('HOME', '/root'))
    with tempfile.TemporaryDirectory(prefix='lo-profile-') as prof:
        url = Path(prof).as_uri()
        subprocess.run([exe, '--headless', '--terminate_after_init', f'-env:UserInstallation={url}'],
                       capture_output=True, timeout=120, env=env)
        mdir = Path(prof) / 'user' / 'basic' / 'Standard'
        if not mdir.exists():
            return {'status': 'error', 'error': 'LibreOffice did not create a profile; formulas NOT recalculated'}
        (mdir / 'Module1.xba').write_text(MACRO)
        before = book.stat().st_mtime_ns
        r = subprocess.run([exe, '--headless', '--norestore', f'-env:UserInstallation={url}',
                            'vnd.sun.star.script:Standard.Module1.RecalculateAndSave?language=Basic&location=application',
                            str(book)], capture_output=True, timeout=300, env=env)
        for _ in range(20):
            if book.stat().st_mtime_ns != before:
                break
            time.sleep(0.5)
        if book.stat().st_mtime_ns == before:
            return {'status': 'error', 'error': 'file was not re-saved; formulas NOT recalculated',
                    'stderr': r.stderr.decode(errors='replace')[-500:]}
    import openpyxl
    wb_f = openpyxl.load_workbook(book, data_only=False)
    wb_v = openpyxl.load_workbook(book, data_only=True)
    total, empty, errs = 0, 0, {}
    for ws in wb_f.worksheets:
        wv = wb_v[ws.title]
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if hasattr(v, 'text'):
                    v = v.text
                if isinstance(v, str) and v.startswith('='):
                    total += 1
                    val = wv[c.coordinate].value
                    if isinstance(val, str) and val in ERRORS:
                        errs.setdefault(val, []).append(f'{ws.title}!{c.coordinate}')
    out = {'status': 'errors_found' if errs else 'success', 'total_formulas': total,
           'total_errors': sum(len(v) for v in errs.values()),
           'error_summary': {k: {'count': len(v), 'locations': v[:20]} for k, v in errs.items()}}
    return out


if __name__ == '__main__':
    if len(sys.argv) != 2:
        print(__doc__)
        sys.exit(2)
    res = main(sys.argv[1])
    print(json.dumps(res, indent=2))
    sys.exit(0 if res.get('status') == 'success' else 1)
