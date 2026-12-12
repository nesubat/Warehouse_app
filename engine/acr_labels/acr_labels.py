"""ACR labels for the Zebra GK420d (4.09" x 5.71" stock) from a horizontal distribution file.

Column A names the rows (found by their words, so layouts can differ): Job Number, ACR Code (or Portal ID), Size,
Quantity, Description, Item Number, Bulk, and Artwork when there is one. Each other column is an item.

- A value merged across columns belongs to each of them (an ACR code, a quantity, a Bulk 'Y' ...).
- An ACR code merged across columns makes those columns one group: one label carries all of them, laid out side by
  side as in the sheet (turned sideways on the label when there's more than one, so the page stays the Zebra's
  4.09" x 5.71"). The group's smallest quantity is how many labels: 'ACR 2345' over B-D with 6, 12 and 24 is 6
  labels of B 1, C 2, D 4 each. A quantity that doesn't divide evenly is spread (10 over 6: 2, 2, 2, 2, 1, 1) and
  said in the warnings; nothing stops.
- A column on its own: one label per unit ('Qty: 1'), as the acrlabelszebra skill does.
- Bulk 'Y': one label with the whole quantity (of each column, for a group).
- Every label has its page number at the bottom right, small.
Description, size, job and item number come only from their own column. Artwork keeps its colour; none leaves its
space blank.
"""
import re

import openpyxl
import pymupdf as fitz
from openpyxl.utils import get_column_letter

from engine.packing_labels.packing_label_generator import extract_rich_value_images, _floating_image_cell

INCH = 72
LABEL_W, LABEL_H = 4.09 * INCH, 5.71 * INCH  # the Zebra GK420d stock, portrait
MARGIN = 0.15 * INCH
ROW_PATTERNS = {  # field -> what its column-A label starts with
    'job': r'^job', 'acr': r'^acr|^portal', 'size': r'^size', 'qty': r'^qty|^quantity', 'desc': r'^desc',
    'item': r'^item\s*(no|num|#)', 'bulk': r'^bulk', 'art': r'^art|^artowrk|^thumb|^image|^picture',
}
NEEDED = ('acr', 'qty')
PER_ROW = 4  # columns side by side on a group label; more go on further rows


class AcrError(ValueError):
    pass


def _text(value):
    if value is None:
        return ''
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return " ".join(str(value).split())


def _quantity(value):
    """A whole number of units, or None ('Remaining', blank)."""
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return int(value) if float(value).is_integer() and value >= 0 else None
    m = re.fullmatch(r'\s*(\d+)\s*', str(value or ''))
    return int(m.group(1)) if m else None


def read_acr(path, sheet=None):
    """The file's items and groups: {'sheet', 'sheets', 'rows': {field: row}, 'groups': [...], 'warnings': [...]}.
    Each group: {'acr', 'columns': [{'col', 'letter', 'job', 'size', 'desc', 'item', 'qty', 'art'}], 'bulk',
    'labels': [{letter: qty}], 'notes': [...]}, in column order."""
    wb = openpyxl.load_workbook(path)
    try:
        ws = wb[sheet] if sheet else wb.active
    except KeyError:
        raise AcrError(f"There's no tab called {sheet!r} in the file.")
    merged = {}  # (row, col) -> (top-left row, col), for every cell of a merged range
    spans = {}   # (row, first col) -> last col, for ranges across columns
    for rng in ws.merged_cells.ranges:
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                merged[(r, c)] = (rng.min_row, rng.min_col)
            if rng.max_col > rng.min_col:
                spans[(r, rng.min_col)] = rng.max_col

    def value(r, c):
        return ws.cell(*merged.get((r, c), (r, c))).value

    rows = {}
    for r in range(1, min(ws.max_row, 80) + 1):
        label = _text(ws.cell(r, 1).value).lower()
        for field, pattern in ROW_PATTERNS.items():
            if label and field not in rows and re.search(pattern, label):
                rows[field] = r
    missing = [f for f in NEEDED if f not in rows]
    if missing:
        names = {'acr': "ACR Code", 'qty': "Quantity"}
        raise AcrError(f"Column A has no {' or '.join(names[m] for m in missing)} row. Name the rows in column A "
                       f"(Job Number, ACR Code, Size, Quantity, Description, Item Number, Bulk) and try again.")

    pictures = {cell: data.getvalue() for cell, data in extract_rich_value_images(path, ws.title).items()}
    for image in getattr(ws, '_images', []):
        try:
            cell = _floating_image_cell(ws, image.anchor)
            pictures.setdefault(cell, image._data())
        except Exception:
            continue

    def art(c):
        if 'art' in rows and (rows['art'], c) in pictures:
            return pictures[(rows['art'], c)]
        found = sorted((r, data) for (r, col), data in pictures.items() if col == c)
        return found[0][1] if found and 'art' not in rows else None

    def column(c):
        get = lambda f: _text(value(rows[f], c)) if f in rows else ''  # noqa: E731
        return {'col': c, 'letter': get_column_letter(c), 'job': get('job'), 'size': get('size'), 'desc': get('desc'),
                'item': get('item'), 'acr': get('acr'), 'qty_text': get('qty'),
                'qty': _quantity(value(rows['qty'], c)), 'bulk': get('bulk').lower() in ('y', 'yes'), 'art': art(c)}

    groups, warnings, c = [], [], 2
    while c <= ws.max_column:
        last = spans.get((rows['acr'], c), c)
        cols = [column(x) for x in range(c, last + 1)]
        c = last + 1
        cols = [x for x in cols if x['acr'] or x['job'] or x['item']]
        if not cols:
            continue
        groups.append(_plan(cols, warnings))
    if not groups:
        raise AcrError("No item columns found: from column B on, each item needs its ACR code or job number.")
    return {'sheet': ws.title, 'sheets': wb.sheetnames, 'rows': rows, 'groups': groups, 'warnings': warnings}


def _plan(cols, warnings):
    """One group's labels: [{letter: qty}] (see the module's rules), with its notes added to warnings."""
    acr = next((x['acr'] for x in cols if x['acr']), '')
    where = f"ACR {acr or '(no code)'} ({cols[0]['letter']}{'-' + cols[-1]['letter'] if len(cols) > 1 else ''})"
    notes = []
    for x in cols:
        if x['qty'] is None:
            notes.append(f"column {x['letter']}: quantity '{x['qty_text'] or 'blank'}' isn't a number - no labels for it")
    counted = [x for x in cols if x['qty']]
    bulk = any(x['bulk'] for x in cols)
    if bulk and not all(x['bulk'] for x in cols):
        notes.append("Bulk is Y on only some of its columns - treated as bulk")
    labels = []
    if counted:
        if bulk:
            labels = [{x['letter']: x['qty'] for x in counted}]
        else:
            n = min(x['qty'] for x in counted)
            share = {}
            for x in counted:
                base, extra = divmod(x['qty'], n)
                share[x['letter']] = [base + (1 if i < extra else 0) for i in range(n)]
                if extra:
                    notes.append(f"column {x['letter']}: {x['qty']} doesn't split evenly over {n} labels - "
                                 f"{', '.join(map(str, share[x['letter']]))}")
            labels = [{letter: q[i] for letter, q in share.items()} for i in range(n)]
    for x in cols:
        if x['qty'] and not x['art']:
            notes.append(f"column {x['letter']}: no artwork - its space is left blank")
        if x['qty'] and not x['desc']:
            notes.append(f"column {x['letter']}: no description")
    warnings += [f"{where}: {n}" for n in notes]
    return {'acr': acr, 'where': where, 'columns': cols, 'bulk': bulk, 'labels': labels, 'notes': notes}


# ---------- drawing ----------

def _fit(text, font, size, width, least=6):
    while size > least and fitz.get_text_length(text, fontname=font, fontsize=size) > width:
        size -= 0.5
    return size


def _wrap(text, font, size, width, most=3, least=8):
    """Word-wrapped lines [(line, size)], shrinking (down to least) to fit in `most` lines."""
    while True:
        lines, cur = [], ''
        for word in text.split():
            trial = f"{cur} {word}".strip()
            if not cur or fitz.get_text_length(trial, fontname=font, fontsize=size) <= width:
                cur = trial
            else:
                lines.append(cur)
                cur = word
        if cur:
            lines.append(cur)
        if len(lines) <= most or size <= least:
            return [(line, _fit(line, font, size, width)) for line in lines[:most]]
        size -= 0.5


def _centred(page, lines, x0, x1, y, colour=(0, 0, 0)):
    """[(text, font, size)] centred between x0 and x1 from y down; returns the y below them."""
    for text, font, size in lines:
        y += size * 1.2
        w = fitz.get_text_length(text, fontname=font, fontsize=size)
        page.insert_text((x0 + (x1 - x0 - w) / 2, y - size * 0.22), text, fontname=font, fontsize=size, color=colour)
    return y


def _image(page, rect, data, xrefs):
    """The artwork fitted in rect, centred, in its own colours; embedded once per file (xrefs: id -> xref)."""
    if not data:
        return
    try:
        key = id(data)
        if key in xrefs:
            page.insert_image(rect, xref=xrefs[key], keep_proportion=True)
        else:
            xrefs[key] = page.insert_image(rect, stream=data, keep_proportion=True)
    except Exception:
        pass  # a picture PyMuPDF can't read: the space stays blank


def _block(page, x0, x1, y0, y1, x, qty, xrefs, show_job=True, big=False):
    """One column of the sheet as a block: job, size, description, item number, artwork, quantity."""
    w = x1 - x0
    head = 16 if big else 11
    body = 13 if big else 9.5
    lines = []
    if show_job and x['job']:
        lines.append((f"Job N: {x['job']}", 'hebo', _fit(f"Job N: {x['job']}", 'hebo', head, w)))
    if x['size']:
        lines.append((x['size'], 'helv', _fit(x['size'], 'helv', body, w)))
    lines += [(t, 'helv', s) for t, s in _wrap(x['desc'], 'helv', body, w)] if x['desc'] else []
    if x['item']:
        lines.append((f"Item No: {x['item']}", 'hebo', _fit(f"Item No: {x['item']}", 'hebo', body, w)))
    qty_size = 22 if big else 15
    text_h = sum(s * 1.2 for _, _, s in lines)
    gap = 8 if big else 5
    art_h = max(20, (y1 - y0) - text_h - qty_size * 1.3 - 2 * gap)
    art_h = min(art_h, (2.2 * INCH) if big else art_h)
    block_h = text_h + gap + art_h + gap + qty_size * 1.2
    y = y0 + max(0, ((y1 - y0) - block_h) / 2)
    y = _centred(page, lines, x0, x1, y)
    art_w = w * (0.65 if big else 0.9)
    _image(page, fitz.Rect(x0 + (w - art_w) / 2, y + gap, x0 + (w + art_w) / 2, y + gap + art_h), x['art'], xrefs)
    y += gap + art_h + gap
    _centred(page, [(f"Qty: {qty}", 'hebo', qty_size)], x0, x1, y)


def _single(doc, group, x, qty, xrefs):
    """A column on its own, as the acrlabelszebra skill draws it, everything centred and the block centred down the
    label: Job N, ACR SKU (bold), size, description (wrapped), Item No (bold), the artwork (65% wide, up to 2.2"
    tall; blank space when there's none), Qty (bold)."""
    page = doc.new_page(width=LABEL_W, height=LABEL_H)
    w = LABEL_W - 2 * MARGIN
    lines = [(t, 'hebo', _fit(t, 'hebo', 18, w)) for t in (f"Job N: {x['job']}", f"ACR SKU: {group['acr']}")]
    if x['size']:
        lines.append((x['size'], 'helv', _fit(x['size'], 'helv', 14, w)))
    if x['desc']:
        lines += [(t, 'helv', s) for t, s in _wrap(x['desc'], 'helv', 14, w, least=9)]
    if x['item']:
        lines.append((f"Item No: {x['item']}", 'hebo', _fit(f"Item No: {x['item']}", 'hebo', 14, w)))
    gap, qty_size = 12, 22
    art_w, art_h = w * 0.65, 2.2 * INCH
    if x['art']:
        try:
            pix = fitz.Pixmap(x['art'])
            scale = min(art_w / pix.width, art_h / pix.height)
            art_w, art_h = pix.width * scale, pix.height * scale
        except Exception:
            art_w, art_h = w * 0.65, 1.2 * INCH
    else:
        art_h = 1.2 * INCH
    text_h = sum(s * 1.2 for _, _, s in lines)
    block = text_h + gap + art_h + gap + qty_size * 1.2
    y = _centred(page, lines, MARGIN, LABEL_W - MARGIN, (LABEL_H - block) / 2)
    _image(page, fitz.Rect((LABEL_W - art_w) / 2, y + gap, (LABEL_W + art_w) / 2, y + gap + art_h), x['art'], xrefs)
    _centred(page, [(f"Qty: {qty}", 'hebo', qty_size)], MARGIN, LABEL_W - MARGIN, y + gap + art_h + gap)
    return page


def _design(doc, group, label, xrefs):
    """One label's design on a page of doc: portrait for a single column (as the skill), landscape for a group."""
    cols = [x for x in group['columns'] if x['letter'] in label]
    if len(cols) == 1:
        return _single(doc, group, cols[0], label[cols[0]['letter']], xrefs)
    page = doc.new_page(width=LABEL_H, height=LABEL_W)  # landscape: the columns side by side
    jobs = {x['job'] for x in cols if x['job']}
    head = f"ACR SKU: {group['acr']}" + (f"   Job N: {next(iter(jobs))}" if len(jobs) == 1 else '')
    y = _centred(page, [(head, 'hebo', _fit(head, 'hebo', 16, LABEL_H - 2 * MARGIN))], MARGIN, LABEL_H - MARGIN, MARGIN - 2)
    per_row = min(PER_ROW, len(cols))
    rows = [cols[i:i + per_row] for i in range(0, len(cols), per_row)]
    row_h = (LABEL_W - MARGIN - 8 - (y + 4)) / len(rows)
    for r, row in enumerate(rows):
        col_w = (LABEL_H - 2 * MARGIN) / per_row
        top = y + 4 + r * row_h
        for i, x in enumerate(row):
            x0 = MARGIN + i * col_w
            if i:
                page.draw_line((x0, top + 4), (x0, top + row_h - 4), color=(0.6, 0.6, 0.6), width=0.5)
            _block(page, x0 + 4, x0 + col_w - 4, top, top + row_h, x, label[x['letter']], xrefs, show_job=len(jobs) != 1)
    return page


def generate_acr_labels(data, out_path):
    """The labels PDF (one label a page, 4.09" x 5.71" portrait, in column order) from read_acr(). Each distinct label
    is drawn once and placed on as many pages as need it. Returns {'labels', 'groups', 'by_group': [(where, n)]}."""
    from engine.packing_labels.packing_label_generator import save_for_print
    designs, xrefs = fitz.open(), {}
    plan = []  # (design page index, landscape)
    seen = {}
    for g in data['groups']:
        for label in g['labels']:
            key = (id(g), tuple(sorted(label.items())))
            if key not in seen:
                page = _design(designs, g, label, xrefs)
                seen[key] = (page.number, page.rect.width > page.rect.height)
            plan.append(seen[key])
    if not plan:
        raise AcrError("Nothing to print: no column has a quantity.")
    out = fitz.open()
    total = len(plan)
    for n, (index, landscape) in enumerate(plan, 1):
        page = out.new_page(width=LABEL_W, height=LABEL_H)
        page.show_pdf_page(page.rect, designs, index, rotate=90 if landscape else 0)
        # The page number, small at the bottom right: just enough to find a label again
        text = f"{n}/{total}"
        size = 5
        w = fitz.get_text_length(text, fontname="helv", fontsize=size)
        page.insert_text((LABEL_W - 0.08 * INCH - w, LABEL_H - 0.08 * INCH), text, fontname="helv", fontsize=size,
                         color=(0.25, 0.25, 0.25))
    save_for_print(out, out_path)
    out.close()
    designs.close()
    return {'labels': total, 'groups': len(data['groups']),
            'by_group': [(g['where'], len(g['labels'])) for g in data['groups']]}
