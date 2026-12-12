"""Cut & Stack: impose a PDF's pages N to a sheet for cutting and stacking.

The pages go down the stack, not across the sheet: with N positions and S sheets, position k of sheet s holds page
k * S + s + 1. Cut the printed stack into its N piles and put pile 1 on pile 2, that on pile 3 ..., and the pages run
1, 2, 3 ... from the top. A guide sheet goes first: the same grid with each position's pile number, printed and cut
with the rest, so every pile has its number on top.

Pages are placed at 100% with a gap between them when they fit (plan: 'gap'); else the user chooses (layouts):
butted together at 100% ('butted'), scaled down to fit with the gap ('scaled'), or fewer per sheet ('fewer').
Every sheet has crop marks in its margins with each cut's distance from the sheet's left or top edge in mm, and the
guide sheet lists the guillotine settings in cutting order. The marks are exact in the file; a printer can shift or
skew the print by a millimetre or two, so the guide says to test-cut the first sheet and trust the marks over the
numbers when they differ.
"""
import math
import pymupdf as fitz

MM = 72 / 25.4
SHEETS = {  # name -> (width, height) in mm, portrait
    'A4': (210, 297), 'A3': (297, 420), 'SRA3': (320, 450), 'A5': (148, 210),
    'Letter': (215.9, 279.4), 'Tabloid': (279.4, 431.8),
}
MARGIN_MM = 8    # each side: the printer's unprintable edge, and room for the crop marks and their numbers
GAP_MM = 4       # between pages, so each page gets clean cuts on its own and a slight shift doesn't touch the next
MAX_PER_SHEET = 64


class ImposeError(ValueError):
    pass


def _grids(n):
    """(rows, cols) for n positions: every way to arrange them in full rows."""
    return [(r, n // r) for r in range(1, n + 1) if n % r == 0]


def _fit(page, sheet, n, gap, margin, scaled):
    """The best layout of n pages (page: (w, h) pt) on the sheet ((w, h) mm, portrait), or None. Tries both sheet
    orientations, both page turns and every grid; at 100% (scaled=False) it must fit; scaled, the largest scale wins.
    Ties go to an unturned page, then the least space left over."""
    best = None
    for sw_mm, sh_mm in (sheet, sheet[::-1]):
        sw, sh = sw_mm * MM, sh_mm * MM
        room_w, room_h = sw - 2 * margin, sh - 2 * margin
        for turn in (0, 90):
            pw, ph = (page[1], page[0]) if turn else page
            for rows, cols in _grids(n):
                free_w, free_h = room_w - (cols - 1) * gap, room_h - (rows - 1) * gap
                if free_w <= 0 or free_h <= 0:
                    continue
                scale = min(free_w / (cols * pw), free_h / (rows * ph))
                if not scaled:
                    if scale < 1 - 1e-6:
                        continue
                    scale = 1.0
                scale = min(scale, 1.0)  # only ever shrunk to fit, never enlarged
                cw, ch = pw * scale, ph * scale
                block_w, block_h = cols * cw + (cols - 1) * gap, rows * ch + (rows - 1) * gap
                waste = sw * sh - n * cw * ch
                key = (round(scale, 4) if scaled else 0, -turn, -waste)
                if best is None or key > best[0]:
                    best = (key, {'sheet_w': sw, 'sheet_h': sh, 'rows': rows, 'cols': cols, 'turn': turn,
                                  'scale': scale, 'gap': gap, 'cell_w': cw, 'cell_h': ch,
                                  'x0': (sw - block_w) / 2, 'y0': (sh - block_h) / 2, 'per_sheet': n})
    return best[1] if best else None


def layouts(page, sheet, n, gap_mm=GAP_MM, margin_mm=MARGIN_MM):
    """What the user can choose from: {'gap', 'butted', 'scaled', 'fewer'}, each a layout or None.
    'gap': 100% with the gap (the default). 'butted': 100%, pages touching (one cut between neighbours). 'scaled':
    shrunk to fit with the gap. 'fewer': the most per sheet (under n) that fit at 100% with the gap."""
    gap, margin = gap_mm * MM, margin_mm * MM
    out = {'gap': _fit(page, sheet, n, gap, margin, False),
           'butted': _fit(page, sheet, n, 0, margin, False),
           'scaled': _fit(page, sheet, n, gap, margin, True),
           'fewer': None}
    for fewer in range(n - 1, 0, -1):
        found = _fit(page, sheet, fewer, gap, margin, False)
        if found:
            out['fewer'] = found
            break
    return out


def cells(layout):
    """Each position's rectangle on the sheet, in reading order (left to right, top to bottom): pile 1, 2, 3 ..."""
    out = []
    for r in range(layout['rows']):
        for c in range(layout['cols']):
            x = layout['x0'] + c * (layout['cell_w'] + layout['gap'])
            y = layout['y0'] + r * (layout['cell_h'] + layout['gap'])
            out.append(fitz.Rect(x, y, x + layout['cell_w'], y + layout['cell_h']))
    return out


def cut_lines(layout):
    """Where the guillotine cuts, in mm from the sheet's left edge (x) and top edge (y), sorted. With a gap each page
    has two cuts of its own; butted, neighbours share one."""
    xs, ys = set(), set()
    for rect in cells(layout):
        xs |= {round(rect.x0 / MM, 1), round(rect.x1 / MM, 1)}
        ys |= {round(rect.y0 / MM, 1), round(rect.y1 / MM, 1)}
    return sorted(xs), sorted(ys)


def slot_pages(page_count, per_sheet):
    """[[page index or None for each position] for each sheet]: position k of sheet s is page k * S + s."""
    sheets = max(1, math.ceil(page_count / per_sheet))
    return [[k * sheets + s if k * sheets + s < page_count else None for k in range(per_sheet)] for s in range(sheets)]


def _marks(page, layout, labels=True):
    """Crop marks in the sheet's margins at every cut, each with its distance from the left / top edge in mm."""
    xs, ys = cut_lines(layout)
    sw, sh = layout['sheet_w'], layout['sheet_h']
    grid = fitz.Rect(layout['x0'], layout['y0'], sw - layout['x0'], sh - layout['y0'])
    inset, length, ink = 1.5 * MM, 4 * MM, (0, 0, 0)
    for x_mm in xs:
        x = x_mm * MM
        for y0, y1 in ((grid.y0 - inset - length, grid.y0 - inset), (grid.y1 + inset, grid.y1 + inset + length)):
            page.draw_line((x, y0), (x, y1), color=ink, width=0.3)
        if labels:
            page.insert_text((x + 0.8, grid.y0 - inset - length + 3), f"{x_mm:g}", fontname="helv", fontsize=4.5, color=ink)
    for y_mm in ys:
        y = y_mm * MM
        for x0, x1 in ((grid.x0 - inset - length, grid.x0 - inset), (grid.x1 + inset, grid.x1 + inset + length)):
            page.draw_line((x0, y), (x1, y), color=ink, width=0.3)
        if labels:
            page.insert_text((grid.x0 - inset - length, y - 1), f"{y_mm:g}", fontname="helv", fontsize=4.5, color=ink)


def _guillotine_lines(layout):
    """The guillotine settings in cutting order: first across the width (left edge against the back gauge, the largest
    number first, so each cut takes the right-hand piece off), then each strip's height (top edge against the gauge)."""
    xs, ys = cut_lines(layout)
    return (f"1. Width cuts - LEFT edge to the back gauge: {', '.join(f'{x:g}' for x in reversed(xs))} mm",
            f"2. Each strip - TOP edge to the back gauge: {', '.join(f'{y:g}' for y in reversed(ys))} mm")


def _guide_sheet(doc, layout, sheets, page_count, title):
    """Sheet 1: the grid with each position's pile number, which pages its pile holds, how to cut and how to stack."""
    page = doc.new_page(width=layout['sheet_w'], height=layout['sheet_h'])
    per = len(sheets)
    for k, rect in enumerate(cells(layout)):
        first, last = k * per + 1, min((k + 1) * per, page_count)
        page.draw_rect(rect, color=(0.4, 0.4, 0.4), width=0.6, dashes="[4 3] 0")
        size = min(rect.width, rect.height) * 0.45
        num = str(k + 1)
        w = fitz.get_text_length(num, fontname="hebo", fontsize=size)
        page.insert_text((rect.x0 + (rect.width - w) / 2, rect.y0 + rect.height / 2 + size * 0.35), num,
                         fontname="hebo", fontsize=size, color=(0, 0, 0))
        note = (f"PILE {k + 1}  -  {'page ' + str(first) if first == last else f'pages {first}-{last}'}"
                if first <= page_count else f"PILE {k + 1}  -  blank")
        small = max(5, min(9, rect.width / 22))
        nw = fitz.get_text_length(note, fontname="hebo", fontsize=small)
        # At the top of the position: the instructions' box sits in the middle of the sheet
        page.insert_text((rect.x0 + (rect.width - nw) / 2, rect.y0 + small * 2), note, fontname="hebo", fontsize=small)
    _marks(page, layout)
    lines = [f"CUT & STACK GUIDE - {title}" if title else "CUT & STACK GUIDE",
             f"{page_count} pages, {layout['per_sheet']} to a sheet, {per} sheet{'s' if per != 1 else ''} + this guide."
             f" Pages at {layout['scale'] * 100:.0f}%, {'gap ' + format(layout['gap'] / MM, 'g') + ' mm' if layout['gap'] else 'butted'}.",
             *_guillotine_lines(layout),
             "3. Stack: pile 1 on top of pile 2, that on pile 3 ... (this guide's numbers are on top of each pile).",
             "The numbers are exact in the file; a printer can shift the print 1-2 mm. Test-cut the first sheet and follow the marks."]
    # In a white box in the middle of the sheet: read before cutting (the margins are too narrow for it)
    size = 7
    width = max(fitz.get_text_length(line, fontname="helv", fontsize=size) for line in lines)
    while size > 4.5 and width > layout['sheet_w'] * 0.86:
        size -= 0.5
        width = max(fitz.get_text_length(line, fontname="helv", fontsize=size) for line in lines)
    pad, step = 3 * MM, size * 1.35
    box_w, box_h = width + 2 * pad, len(lines) * step + 2 * pad - (step - size)
    box = fitz.Rect((layout['sheet_w'] - box_w) / 2, (layout['sheet_h'] - box_h) / 2,
                    (layout['sheet_w'] + box_w) / 2, (layout['sheet_h'] + box_h) / 2)
    page.draw_rect(box, color=(0.2, 0.2, 0.2), fill=(1, 1, 1), width=0.8)
    y = box.y0 + pad + size * 0.9
    for i, line in enumerate(lines):
        page.insert_text((box.x0 + pad, y), line, fontname="hebo" if i == 0 else "helv", fontsize=size, color=(0, 0, 0))
        y += step
    return page


def impose(src_pdf, out_path, layout, title=''):
    """Writes the imposed PDF: the guide sheet, then the sheets. src_pdf: path or bytes. Returns {'pages', 'sheets',
    'blanks', 'x_cuts', 'y_cuts', 'size_warning'}."""
    src = fitz.open(src_pdf) if isinstance(src_pdf, str) else fitz.open(stream=src_pdf, filetype="pdf")
    if not len(src):
        raise ImposeError("The PDF has no pages.")
    sheets = slot_pages(len(src), layout['per_sheet'])
    first = src[0].rect
    odd = [p.number + 1 for p in src if abs(p.rect.width - first.width) > 1 or abs(p.rect.height - first.height) > 1]
    out = fitz.open()
    _guide_sheet(out, layout, sheets, len(src), title)
    rects = cells(layout)
    for slots in sheets:
        page = out.new_page(width=layout['sheet_w'], height=layout['sheet_h'])
        for rect, index in zip(rects, slots):
            if index is not None:
                page.show_pdf_page(rect, src, index, rotate=layout['turn'])
        _marks(page, layout)
    from engine.packing_labels.packing_label_generator import save_for_print
    save_for_print(out, out_path)
    out.close()
    xs, ys = cut_lines(layout)
    blanks = sum(1 for s in sheets for i in s if i is None)
    return {'pages': len(src), 'sheets': len(sheets), 'blanks': blanks, 'x_cuts': xs, 'y_cuts': ys,
            'size_warning': (f"Pages {', '.join(map(str, odd[:10]))}{' ...' if len(odd) > 10 else ''} aren't the size of "
                             f"page 1: each is fitted into page 1's space.") if odd else ''}


def page_size(src_pdf):
    """The first page's size in pt (w, h) and the page count."""
    src = fitz.open(src_pdf) if isinstance(src_pdf, str) else fitz.open(stream=src_pdf, filetype="pdf")
    try:
        if not len(src):
            raise ImposeError("The PDF has no pages.")
        return (src[0].rect.width, src[0].rect.height), len(src)
    finally:
        src.close()


def preview_png(src_pdf, layout, dpi=50):
    """The first sheet of pages (after the guide) as a PNG, to decide before generating."""
    src = fitz.open(src_pdf) if isinstance(src_pdf, str) else fitz.open(stream=src_pdf, filetype="pdf")
    out = fitz.open()
    page = out.new_page(width=layout['sheet_w'], height=layout['sheet_h'])
    for rect, index in zip(cells(layout), slot_pages(len(src), layout['per_sheet'])[0]):
        if index is not None:
            page.show_pdf_page(rect, src, index, rotate=layout['turn'])
        else:
            page.draw_rect(rect, color=(0.8, 0.8, 0.8), width=0.5, dashes="[3 3] 0")
    _marks(page, layout)
    png = page.get_pixmap(dpi=dpi).tobytes("png")
    out.close()
    src.close()
    return png


def describe(layout):
    """'2 x 2 on A4 landscape, pages at 100%, 4 mm gap' for the page."""
    if not layout:
        return ''
    orient = 'landscape' if layout['sheet_w'] > layout['sheet_h'] else 'portrait'
    return (f"{layout['cols']} across x {layout['rows']} down, sheet {orient}, pages at {layout['scale'] * 100:.0f}%"
            f"{' turned' if layout['turn'] else ''}, " + (f"{layout['gap'] / MM:g} mm gap" if layout['gap'] else "butted together"))
