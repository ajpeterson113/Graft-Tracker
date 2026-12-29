#!/usr/bin/env python3
"""Make a filled S+N case sheet (JPG for the web page + PDF) from sticker photos.

    python3 -I tools/case_sheet.py SPEC.json OUT_BASENAME
    python3 -I tools/case_sheet.py --banner PHOTO.jpg "PO 660040000285130   |   Application 5" OUT_BASENAME

--banner puts the orange-trimmed strip on top of one of AJ's own case sheet photos
(replacing a strip this script added before) and writes OUT_BASENAME.jpg/.pdf. The photo
itself is never written on: on AJ's photos the PO goes in this banner (his call, 10/14).

SPEC.json:
  {"banner": "PO pending  |  Application 3",          # top strip; omit for none
   "acct": "Acct #253985",                             # optional, top centre (like AJ's handwritten sheets)
   "po": "",                                           # Purchase Order line ("" while waiting)
   "hospital": "...", "street": "...", "city": "...",
   "rep": "AJ Peterson", "surgeon": "Dr. Joshi", "patient": "M.L.",   # initials only
   "dos": "10-13-26", "price": "$360.00",
   "stickers": [{"image": "sticker.png", "crop": [x0, y0, x1, y1]}],  # crop optional
   "items": [{"item": "Stravix PL\n3 x 6 cm", "lot": "LYU-260325\nSN 36002\nExp 1/12/28", "ref": "PS61036", "price": "$2,655.50"}],
                                                       # typed rows, only when AJ asks for a typed sheet (max 3)
   "total": "Total:\n$5,311.00",                       # with items: written in the row under them
   "typed": [{"lines": [["Stravix PL 3x6 cm", "LYU-261255", "PS61036 / SN 36004"], ...], "note": "..."}],
                                                       # with stickers: lot / SN typed under them (AJ 12/29), up to 2 blocks
                                                       # (table rows 2 and 3), one [item, lot, ref] line per piece; "note"
                                                       # (e.g. a missing sticker) runs under the lines. The Total then
                                                       # goes in row 3 and the stickers stay inside row 1
   "sig_date": "10-13-26", "email": "ajoseph.peterson@smith-nephew.com"}

Writes OUT_BASENAME.jpg (1200 px wide, for the case-sheets page) and OUT_BASENAME.pdf
(full 300 DPI). The blank form is tools/case_sheet_template.png (AJ's Case Sheet.pdf at
300 DPI). AJ's rules: use the real sticker photos (typed lot/SN only when he asks); once a PO
exists it goes on the Purchase Order line and the banner must not still say "PO pending";
multi-piece cases put the stickers large across the middle of the table, date once, and
"Each:" / "Total:" in the Unit Price column (pass "price": "Each: $x\\nTotal: $y"). Pieces at different
prices: one line per piece and a Total line ("2x4: $x\\n3x6: $y\\nTotal: $z"); the last line goes in row 2.
"""
import json
import os
import sys

from PIL import Image, ImageDraw, ImageFont, ImageOps

HERE = os.path.dirname(os.path.abspath(__file__))
TEMPLATE = os.path.join(HERE, 'case_sheet_template.png')
SANS = '/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf'
BOLD = '/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf'
# Template geometry at 300 DPI (2550 x 3300): field underlines and table grid
FIELD_X = 745
FIELD_Y = {'po': 828, 'hospital': 889, 'street': 950, 'city': 1011, 'rep': 1071, 'surgeon': 1132, 'patient': 1192}
COLS = [218, 729, 1123, 1499, 1875, 2328]          # Date | Item | Lot | Ref | Unit Price
ROWS = [1434, 1609, 1795, 1985]                     # three line-item rows
PRINT_NAME = (860, 2055)
SIGN = (930, 2138)
SIGN_DATE_X = 1930
EMAIL = (640, 2220)
BANNER_H = 200


def font(path, size):
    try:
        return ImageFont.truetype(path, size)
    except OSError:
        return ImageFont.load_default()


def text_on_line(d, x, line_y, s, f):
    """Write s so it sits just above an underline at line_y."""
    if not s:
        return
    d.text((x, line_y - 9), s, fill=(25, 25, 25), font=f, anchor='ls')   # baseline just above the line


def centred(d, box, s, f):
    lines = str(s).split('\n')
    hs = [d.textbbox((0, 0), ln, font=f) for ln in lines]
    total = sum(b[3] - b[1] for b in hs) + 18 * (len(lines) - 1)
    y = (box[1] + box[3]) / 2 - total / 2
    for ln, b in zip(lines, hs):
        w = b[2] - b[0]
        d.text(((box[0] + box[2]) / 2 - w / 2 - b[0], y - b[1]), ln, fill=(25, 25, 25), font=f)
        y += (b[3] - b[1]) + 18


BANNER_BG, BANNER_LINE = (252, 235, 217), (233, 150, 62)


def banner_height(width):
    return round(BANNER_H * width / 2550)


def draw_banner(page, text, width):
    """The top strip, scaled from the 2550 px form: light band, orange line, grey bold text."""
    s = width / 2550
    top, line = banner_height(width), max(3, round(12 * s))
    d = ImageDraw.Draw(page)
    d.rectangle([0, 0, width, top - line], fill=BANNER_BG)
    d.rectangle([0, top - line, width, top], fill=BANNER_LINE)
    fb = font(BOLD, round(92 * s))
    b = d.textbbox((0, 0), text, font=fb)
    d.text((round(70 * s), (top - line) / 2 - (b[3] + b[1]) / 2), text, fill=(80, 80, 80), font=fb)


def strip_banner(im):
    """Cut off a banner added earlier (light band + orange line at the very top), if any."""
    w, h = im.size
    near = lambda c, ref, tol: sum(abs(a - b) for a, b in zip(c, ref)) <= tol
    probe = im.crop((int(w * 0.85), 0, int(w * 0.99), int(h * 0.12))).resize((1, int(h * 0.12)), Image.BOX)
    rows = [probe.getpixel((0, y)) for y in range(probe.height)]
    if not rows or not near(rows[0], BANNER_BG, 30):
        return im
    line_rows = [y for y, c in enumerate(rows) if near(c, BANNER_LINE, 60)]
    if not line_rows:
        return im
    cut = line_rows[-1] + 1          # also drop the blurred line edge and light gap under it (JPEG)
    while cut < len(rows) and cut <= line_rows[-1] + 4 and (
            near(rows[cut], BANNER_LINE, 110) or near(rows[cut], BANNER_BG, 45) or near(rows[cut], (255, 255, 255), 45)):
        cut += 1
    return im.crop((0, cut, w, h))


def add_banner(photo, text, out):
    im = ImageOps.exif_transpose(Image.open(photo)).convert('RGB')
    im = strip_banner(im)
    W = im.width
    top = banner_height(W)
    page = Image.new('RGB', (W, im.height + top), 'white')
    page.paste(im, (0, top))
    draw_banner(page, text, W)
    page.save(out + '.jpg', quality=88)
    page.save(out + '.pdf', 'PDF', resolution=W / 8.5)
    return out + '.jpg', out + '.pdf'


def build(spec, out):
    form = Image.open(TEMPLATE).convert('RGB')
    W, H = form.size
    top = BANNER_H if spec.get('banner') else 0
    page = Image.new('RGB', (W, H + top), 'white')
    page.paste(form, (0, top))
    d = ImageDraw.Draw(page)
    if top:
        draw_banner(page, spec['banner'], W)
    f = font(SANS, 54)
    if spec.get('acct'):
        d.text((900, top + 330), spec['acct'], fill=(25, 25, 25), font=font(SANS, 76))
    for k, y in FIELD_Y.items():
        text_on_line(d, FIELD_X, top + y, spec.get(k, ''), f)
    typed = (spec.get('typed') or [])[:2] if spec.get('stickers') else []
    # line item: date in column 1, price in column 5, stickers across the middle
    r0, r1 = top + ROWS[0], top + ROWS[1]
    centred(d, (COLS[0], r0, COLS[1], r1), spec.get('dos', ''), f)
    price = str(spec.get('price', ''))
    lines = price.split('\n')
    if len(lines) >= 3:
        # pieces at different prices + a total don't fit one row: the piece prices go in row 1, the last line
        # (the total) in row 2, so no grid line runs through a number
        size = 54                                            # a long piece price must not touch the column lines
        while typed and size > 36 and max(d.textlength(ln, font=font(SANS, size)) for ln in lines) > COLS[5] - COLS[4] - 36:
            size -= 1
        fp = font(SANS, size)
        centred(d, (COLS[4], r0, COLS[5], r1), '\n'.join(lines[:-1]), fp)
        t = 2 if len(typed) == 2 else 1                      # Total on the last typed row
        centred(d, (COLS[4], top + ROWS[t], COLS[5], top + ROWS[t + 1]), lines[-1], fp)
    else:
        centred(d, (COLS[4], r0, COLS[5], r1), price, f)
    stickers = []
    for s in spec.get('stickers') or []:
        im = ImageOps.exif_transpose(Image.open(s['image'])).convert('RGB')
        if s.get('crop'):
            im = im.crop(tuple(s['crop']))
        stickers.append(im)
    if stickers:
        n = len(stickers)
        span_w = COLS[4] - COLS[1] - 40                      # Item..Ref columns
        w = min(700, (span_w - 20 * (n - 1)) // n) if n > 1 else 700
        x = COLS[1] + 20 + (span_w - (w * n + 20 * (n - 1))) // 2
        for im in stickers:
            h = int(im.height * w / im.width)
            sw, y = w, r0 + 14
            if typed:                                        # keep the row line clear for the typed row under it
                room = r1 - r0 - 14
                if h > room:
                    sw, h = int(w * room / h), room
                y = r0 + 7 + (room - h) // 2
            page.paste(im.resize((sw, h), Image.LANCZOS), (x + (w - sw) // 2, y))
            x += w + 20
    for i, blk in enumerate(typed):
        y0, y1 = top + ROWS[i + 1], top + ROWS[i + 2]
        rows, note = blk.get('lines') or [], blk.get('note', '')
        step = (y1 - y0 - 20) / (len(rows) + (1 if note else 0))
        for j, cells in enumerate(rows):
            ya = y0 + 10 + step * j
            for c, cell in enumerate(cells[:3]):
                size = 42
                while size > 28 and d.textlength(cell, font=font(SANS, size)) > COLS[c + 2] - COLS[c + 1] - 24:
                    size -= 1
                d.text(((COLS[c + 1] + COLS[c + 2]) / 2, ya + step / 2), cell, fill=(25, 25, 25), font=font(SANS, size), anchor='mm')
        if note:                                             # a box over the column lines, so none runs through it
            fn = font(BOLD, 36)
            cx, cy = (COLS[1] + COLS[4]) / 2, y0 + 10 + step * (len(rows) + 0.5)
            half = d.textlength(note, font=fn) / 2
            d.rectangle([cx - half - 14, cy - 28, cx + half + 14, cy + 28], fill='white')
            d.text((cx, cy), note, fill=(25, 25, 25), font=fn, anchor='mm')
    # typed line items (AJ asked for a typed sheet: no sticker photo), one per table row
    items = (spec.get('items') or [])[:3]
    fs = font(SANS, 44)
    for i, it in enumerate(items):
        y0, y1 = top + ROWS[i], top + ROWS[i + 1]
        centred(d, (COLS[1], y0, COLS[2], y1), it.get('item', ''), fs)
        centred(d, (COLS[2], y0, COLS[3], y1), it.get('lot', ''), fs)
        centred(d, (COLS[3], y0, COLS[4], y1), it.get('ref', ''), fs)
        if it.get('price'):
            centred(d, (COLS[4], y0, COLS[5], y1), it['price'], f)
    if items and spec.get('total') and len(items) < 3:
        y0, y1 = top + ROWS[len(items)], top + ROWS[len(items) + 1]
        centred(d, (COLS[4], y0, COLS[5], y1), spec['total'], f)
    text_on_line(d, PRINT_NAME[0], top + PRINT_NAME[1], spec.get('rep', ''), f)
    text_on_line(d, SIGN[0], top + SIGN[1], spec.get('rep', ''), f)
    text_on_line(d, SIGN_DATE_X, top + SIGN[1], spec.get('sig_date', spec.get('dos', '')), f)
    text_on_line(d, EMAIL[0], top + EMAIL[1], spec.get('email', ''), f)
    dpi = (H + top) / 11.0                                   # fit an 11-inch page height
    page.save(out + '.pdf', 'PDF', resolution=dpi)
    small = page.resize((1200, int(page.height * 1200 / W)), Image.LANCZOS)
    small.save(out + '.jpg', quality=88)
    return out + '.jpg', out + '.pdf'


if __name__ == '__main__':
    if len(sys.argv) == 5 and sys.argv[1] == '--banner':
        print('\n'.join(add_banner(sys.argv[2], sys.argv[3], sys.argv[4])))
    elif len(sys.argv) == 3:
        print('\n'.join(build(json.load(open(sys.argv[1], encoding='utf-8')), sys.argv[2])))
    else:
        sys.exit(__doc__)
