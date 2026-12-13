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
GAP_MM = 2       # between pages, so each page gets clean cuts on its own and a slight shift doesn't touch the next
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


MARK_INSET, MARK_LEN = 1.5 * MM, 4 * MM  # each crop mark: this far from the pages, this long
LABEL_PT = 7.5  # the measurement beside each mark: bold, big enough to set the guillotine from
EDGE = 4 * MM   # the printer's unprintable edge: nothing of the guide's notes goes in it


def _open(src_pdf):
    """The PDF to impose, each page's resources trimmed to what it draws (clean_contents), in memory only: the page
    looks the same. Some PDFs give every page the whole file's images and fonts (175 of each on a 175-page label
    file); placing such a page dragged them all along, and every page and number added to a sheet scanned them again:
    31 s to place 175 pages and 10 s for the marks, before."""
    src = fitz.open(src_pdf) if isinstance(src_pdf, str) else fitz.open(stream=src_pdf, filetype="pdf")
    for page in src:
        try:
            page.clean_contents()
        except Exception:
            pass  # a page MuPDF can't clean is placed as it is
    return src


def _grid(layout):
    return fitz.Rect(layout['x0'], layout['y0'], layout['sheet_w'] - layout['x0'], layout['sheet_h'] - layout['y0'])


def _marks(page, layout):
    """Crop marks in the sheet's margins at every cut, each with its distance from the left / top edge in mm, in bold.
    A page's left / top cut has its number towards the page's middle, its right / bottom cut the other way, so two cuts
    either side of a gap never print their numbers over each other. The height numbers run upright beside their mark
    (sideways they wouldn't fit the narrowest margin)."""
    xs, ys = cut_lines(layout)
    grid = _grid(layout)
    rects = cells(layout)
    starts_x = {round(r.x0 / MM, 1) for r in rects}
    starts_y = {round(r.y0 / MM, 1) for r in rects}
    shape = page.new_shape()  # every line in one go
    for x_mm in xs:
        x = x_mm * MM
        for y0, y1 in ((grid.y0 - MARK_INSET - MARK_LEN, grid.y0 - MARK_INSET), (grid.y1 + MARK_INSET, grid.y1 + MARK_INSET + MARK_LEN)):
            shape.draw_line((x, y0), (x, y1))
    for y_mm in ys:
        y = y_mm * MM
        for x0, x1 in ((grid.x0 - MARK_INSET - MARK_LEN, grid.x0 - MARK_INSET), (grid.x1 + MARK_INSET, grid.x1 + MARK_INSET + MARK_LEN)):
            shape.draw_line((x0, y), (x1, y))
    shape.finish(color=(0, 0, 0), width=0.4)
    shape.commit()
    baseline = grid.y0 - MARK_INSET - 1
    for x_mm in xs:
        text = f"{x_mm:g}"
        w = fitz.get_text_length(text, fontname="hebo", fontsize=LABEL_PT)
        left = x_mm * MM + 1.5 if x_mm in starts_x else x_mm * MM - 1.5 - w
        page.insert_text((left, baseline), text, fontname="hebo", fontsize=LABEL_PT, color=(0, 0, 0))
    column = grid.x0 - MARK_INSET - 1
    for y_mm in ys:
        text = f"{y_mm:g}"
        w = fitz.get_text_length(text, fontname="hebo", fontsize=LABEL_PT)
        # Read bottom to top: it starts at its point and runs up the page
        start = y_mm * MM + 1.5 + w if y_mm in starts_y else y_mm * MM - 1.5
        page.insert_text((column, start), text, fontname="hebo", fontsize=LABEL_PT, rotate=90, color=(0, 0, 0))


def _template(layout):
    """A one-page PDF with the sheet's crop marks and numbers, drawn once: every sheet starts as a copy of it, and the
    pages go on top (the numbers are never drawn again, on sheets heavy with pages)."""
    doc = fitz.open()
    _marks(doc.new_page(width=layout['sheet_w'], height=layout['sheet_h']), layout)
    return doc


def _guillotine_lines(layout):
    """The guillotine settings in cutting order: first across the width (left edge against the back gauge, the largest
    number first, so each cut takes the right-hand piece off), then each strip's height (top edge against the gauge)."""
    xs, ys = cut_lines(layout)
    return (f"1. Width cuts - LEFT edge to the back gauge: {', '.join(f'{x:g}' for x in reversed(xs))} mm",
            f"2. Each strip - TOP edge to the back gauge: {', '.join(f'{y:g}' for y in reversed(ys))} mm")


NOTE_BEST, NOTE_READABLE, NOTE_LEAST = 11, 7, 5  # the guide's notes: as big as fits, readable from 7 pt
NOTE_PAD = 2.5 * MM
MARGIN_FIRST = 1.5  # pt: how much bigger the notes must be across the first row to be put there instead of a margin
BOLD = fitz.Font("hebo")  # the pile numbers' font, for their text box's true height


def _note_lines(lines, size, width):
    """The notes ([(text, font)]: the title and the guillotine settings bold) word-wrapped to width at this size:
    [(text, font)], or None when a word alone is wider."""
    out = []
    for line, font in lines:
        cur = ''
        for word in line.split():
            trial = f"{cur} {word}".strip()
            if not cur or fitz.get_text_length(trial, fontname=font, fontsize=size) <= width:
                cur = trial
            else:
                out.append((cur, font))
                cur = word
        out.append((cur, font))
    if any(fitz.get_text_length(t, fontname=f, fontsize=size) > width for t, f in out):
        return None
    return out


def _note_fit(lines, room):
    """The biggest size the notes fit in room at (wrapping as needed): (size, wrapped lines, w, h), or None."""
    size = NOTE_BEST
    while size >= NOTE_LEAST and room.width > 2 * NOTE_PAD and room.height > 2 * NOTE_PAD:
        wrapped = _note_lines(lines, size, room.width - 2 * NOTE_PAD)
        if wrapped:
            h = len(wrapped) * size * 1.3 + 2 * NOTE_PAD
            w = max(fitz.get_text_length(t, fontname=f, fontsize=size) for t, f in wrapped) + 2 * NOTE_PAD
            if h <= room.height:
                return size, wrapped, w, h
        size -= 0.5
    return None


def _notes_place(layout, lines, top_room):
    """Where the guide's notes go, as big as they can be: (box, size, wrapped lines, inside). Tried: the bottom margin,
    the top margin (clear of the marks, their numbers and the printer's edge), and a band across the whole first row
    of positions, under its pile lines (inside=True: that row's numbers go below it, smaller). A margin wins unless
    the band gives clearly bigger type (MARGIN_FIRST pt more): the numbers keep their room. Never over another text."""
    grid, sw, sh = _grid(layout), layout['sheet_w'], layout['sheet_h']
    marks = MARK_INSET + MARK_LEN + 1 * MM
    rects = cells(layout)
    row = [r for r in rects if abs(r.y0 - rects[0].y0) < 0.5]
    band = fitz.Rect(min(r.x0 for r in row) + 1 * MM, rects[0].y0 + top_room,
                     max(r.x1 for r in row) - 1 * MM, rects[0].y0 + top_room + (rects[0].height - top_room) * 0.55)
    places = [(fitz.Rect(EDGE, grid.y1 + marks, sw - EDGE, sh - EDGE), False),
              (fitz.Rect(EDGE, EDGE, sw - EDGE, grid.y0 - marks - LABEL_PT - 1 * MM), False),
              (band, True)]
    best = None
    for room, inside in places:
        fit = _note_fit(lines, room)
        score = fit and fit[0] - (MARGIN_FIRST if inside else 0)
        if fit and (best is None or score > best[3]):
            best = (fit, room, inside, score)
    best = best[:3] if best else None
    if best is None:  # too small anywhere: the band, at the least size, as many lines as it takes
        wrapped = _note_lines(lines, NOTE_LEAST, band.width - 2 * NOTE_PAD) or list(lines)
        best = ((NOTE_LEAST, wrapped, band.width, len(wrapped) * NOTE_LEAST * 1.3 + 2 * NOTE_PAD), band, True)
    (size, wrapped, w, h), room, inside = best
    top = room.y0 if inside else room.y0 + (room.height - h) / 2
    return fitz.Rect(room.x0 + (room.width - w) / 2, top, room.x0 + (room.width + w) / 2, top + h), size, wrapped, inside


def _guide_sheet(doc, layout, sheets, page_count, title):
    """Sheet 1: the grid with each position's pile number, which pages its pile holds, how to cut and how to stack.
    The notes are as big as the sheet allows (_notes_place) and never cover a pile line or number: in a margin, or
    across the first row with that row's numbers below them. Its marks are drawn on it (no pages on it, so nothing to
    slow them; text added over a placed template took the wrong font)."""
    page = doc.new_page(width=layout['sheet_w'], height=layout['sheet_h'])
    _marks(page, layout)
    per = len(sheets)
    rects = cells(layout)
    small = max(5, min(9, rects[0].width / 22))
    top_room = small * 2.6
    # The title and the guillotine settings (the numbers to key in) in bold
    lines = [(f"CUT & STACK GUIDE - {title}" if title else "CUT & STACK GUIDE", "hebo"),
             (f"{page_count} pages, {layout['per_sheet']} to a sheet, {per} sheet{'s' if per != 1 else ''} + this guide."
              f" Pages at {layout['scale'] * 100:.0f}%, {'gap ' + format(layout['gap'] / MM, 'g') + ' mm' if layout['gap'] else 'butted'}.", "helv"),
             *[(line, "hebo") for line in _guillotine_lines(layout)],
             ("3. Stack: pile 1 on top of pile 2, that on pile 3 ... (this guide's numbers are on top of each pile).", "helv"),
             ("The numbers are exact in the file; a printer can shift the print 1-2 mm. Test-cut the first sheet and follow the marks.", "helv")]
    box, size, wrapped, inside = _notes_place(layout, lines, top_room)
    for k, rect in enumerate(rects):
        first, last = k * per + 1, min((k + 1) * per, page_count)
        page.draw_rect(rect, color=(0.4, 0.4, 0.4), width=0.6, dashes="[4 3] 0")
        note = (f"PILE {k + 1}  -  {'page ' + str(first) if first == last else f'pages {first}-{last}'}"
                if first <= page_count else f"PILE {k + 1}  -  blank")
        nw = fitz.get_text_length(note, fontname="hebo", fontsize=small)
        page.insert_text((rect.x0 + (rect.width - nw) / 2, rect.y0 + small * 2), note, fontname="hebo", fontsize=small)
        # The number in what's left of the position: under the notes when they're across this row
        under_notes = inside and box.intersects(rect)
        area = fitz.Rect(rect.x0, (box.y1 + 1 * MM) if under_notes else rect.y0 + top_room, rect.x1, rect.y1 - 1 * MM)
        # Its whole text box inside the area (the font's ascender to descender, not only the visible digit), so
        # nothing above it is ever touched; the digit centred when there's room
        tall = BOLD.ascender - BOLD.descender
        big = max(8, min(area.width * 0.6, area.height / tall))
        num = str(k + 1)
        w = fitz.get_text_length(num, fontname="hebo", fontsize=big)
        while (w > area.width * 0.9 or big * tall > area.height) and big > 8:
            big -= 1
            w = fitz.get_text_length(num, fontname="hebo", fontsize=big)
        baseline = area.y0 + area.height / 2 + big * 0.36
        baseline = min(max(baseline, area.y0 + BOLD.ascender * big), area.y1 + BOLD.descender * big)
        page.insert_text((area.x0 + (area.width - w) / 2, baseline), num, fontname="hebo", fontsize=big, color=(0, 0, 0))
    page.draw_rect(box, color=(0.2, 0.2, 0.2), fill=(1, 1, 1), width=0.8)
    y = box.y0 + NOTE_PAD + size * 0.95
    for text, font in wrapped:
        page.insert_text((box.x0 + NOTE_PAD, y), text, fontname=font, fontsize=size, color=(0, 0, 0))
        y += size * 1.3
    return page


def impose(src_pdf, out_path, layout, title=''):
    """Writes the imposed PDF: the guide sheet, then the sheets. Every sheet is a copy of one template with the marks
    and numbers (_template), the pages placed on it. src_pdf: path or bytes. Returns {'pages', 'sheets', 'blanks',
    'x_cuts', 'y_cuts', 'size_warning'}."""
    src = _open(src_pdf)
    if not len(src):
        raise ImposeError("The PDF has no pages.")
    count = len(src)
    sheets = slot_pages(count, layout['per_sheet'])
    first = src[0].rect
    odd = [p.number + 1 for p in src if abs(p.rect.width - first.width) > 1 or abs(p.rect.height - first.height) > 1]
    template = _template(layout)
    out = fitz.open()
    _guide_sheet(out, layout, sheets, count, title)
    rects = cells(layout)
    for slots in sheets:
        page = out.new_page(width=layout['sheet_w'], height=layout['sheet_h'])
        page.show_pdf_page(page.rect, template, 0)
        for rect, index in zip(rects, slots):
            if index is not None:
                page.show_pdf_page(rect, src, index, rotate=layout['turn'])
    from engine.packing_labels.packing_label_generator import save_for_print
    save_for_print(out, out_path)
    out.close()
    template.close()
    src.close()
    xs, ys = cut_lines(layout)
    blanks = sum(1 for s in sheets for i in s if i is None)
    return {'pages': count, 'sheets': len(sheets), 'blanks': blanks, 'x_cuts': xs, 'y_cuts': ys,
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


def preview_png(src_pdf, layout, dpi=50, jpeg=False):
    """The first sheet of pages (after the guide) as a PNG (or a JPEG: a quarter of the size for a sharp, big preview),
    to decide before generating."""
    src = _open(src_pdf)
    template = _template(layout)
    out = fitz.open()
    page = out.new_page(width=layout['sheet_w'], height=layout['sheet_h'])
    page.show_pdf_page(page.rect, template, 0)
    for rect, index in zip(cells(layout), slot_pages(len(src), layout['per_sheet'])[0]):
        if index is not None:
            page.show_pdf_page(rect, src, index, rotate=layout['turn'])
        else:
            page.draw_rect(rect, color=(0.8, 0.8, 0.8), width=0.5, dashes="[3 3] 0")
    pix = page.get_pixmap(dpi=dpi)
    png = pix.tobytes("jpeg", jpg_quality=82) if jpeg else pix.tobytes("png")
    for doc in (out, template, src):
        doc.close()
    return png


def describe(layout):
    """'2 x 2 on A4 landscape, pages at 100%, 4 mm gap' for the page."""
    if not layout:
        return ''
    orient = 'landscape' if layout['sheet_w'] > layout['sheet_h'] else 'portrait'
    return (f"{layout['cols']} across x {layout['rows']} down, sheet {orient}, pages at {layout['scale'] * 100:.0f}%"
            f"{' turned' if layout['turn'] else ''}, " + (f"{layout['gap'] / MM:g} mm gap" if layout['gap'] else "butted together"))
