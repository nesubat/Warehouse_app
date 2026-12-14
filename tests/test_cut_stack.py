"""Cut & Stack (engine/cut_stack/impose.py, the /cut-stack page): pages N to a sheet in cut-and-stack order, a guide
sheet first, crop marks with the guillotine settings, and the choices when the pages don't fit at 100%."""
import io
import os
import sys

import pymupdf as fitz
import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from engine.cut_stack import impose as I  # noqa: E402


def _pdf(pages, w_mm, h_mm):
    doc = fitz.open()
    for n in range(1, pages + 1):
        p = doc.new_page(width=w_mm * I.MM, height=h_mm * I.MM)
        p.insert_text((20, 40), f"PAGE {n}", fontsize=14)
    return doc.tobytes()


def _numbers(page):
    return [int(w[4]) for w in page.get_text('words') if w[4].isdigit() and any(x[4] == 'PAGE' and abs(x[1] - w[1]) < 2 for x in page.get_text('words'))]


def test_pages_go_down_the_stack_so_the_piles_stack_in_order(tmp_path):
    """10 pages, 4 to a sheet: 3 sheets. Pile 1 is pages 1-3, pile 2 4-6 ...: stacked, 1 to 10."""
    src = _pdf(10, 90, 120)
    layout = I.layouts((90 * I.MM, 120 * I.MM), I.SHEETS['A4'], 4)['gap']
    assert layout and layout['scale'] == 1.0 and layout['rows'] * layout['cols'] == 4
    info = I.impose(src, str(tmp_path / 'out.pdf'), layout, 'test')
    assert (info['pages'], info['sheets'], info['blanks']) == (10, 3, 2)
    doc = fitz.open(tmp_path / 'out.pdf')
    assert len(doc) == 4 and "CUT & STACK GUIDE" in doc[0].get_text()  # the guide, then the sheets
    assert I.slot_pages(10, 4) == [[0, 3, 6, 9], [1, 4, 7, None], [2, 5, 8, None]]
    piles = [[sheet[k] for sheet in I.slot_pages(10, 4) if sheet[k] is not None] for k in range(4)]
    assert [p + 1 for pile in piles for p in pile] == list(range(1, 11))
    assert _numbers(doc[1]) == [1, 4, 7, 10]
    guide = doc[0].get_text()
    assert "PILE 1  -  pages 1-3" in guide and "PILE 4  -  page 10" in guide


def test_the_guillotine_settings_are_the_cuts_and_every_sheet_has_its_marks(tmp_path):
    layout = I.layouts((90 * I.MM, 120 * I.MM), I.SHEETS['A4'], 4, gap_mm=4)['gap']
    xs, ys = I.cut_lines(layout)
    assert len(xs) == 4 and len(ys) == 4  # a gap: each page has its own two cuts each way
    assert round(xs[2] - xs[1], 1) == 4.0 and round(xs[1] - xs[0], 1) == 90.0  # the gap, a page's width
    info = I.impose(_pdf(4, 90, 120), str(tmp_path / 'out.pdf'), layout)
    doc = fitz.open(tmp_path / 'out.pdf')
    guide = doc[0].get_text()
    assert ", ".join(f"{x:g}" for x in reversed(xs)) in guide and ", ".join(f"{y:g}" for y in reversed(ys)) in guide
    assert all(f"{x:g}" in doc[1].get_text() for x in xs)  # each mark carries its distance
    assert info['x_cuts'] == xs
    butted = I.layouts((90 * I.MM, 120 * I.MM), I.SHEETS['A4'], 4)['butted']
    assert len(I.cut_lines(butted)[0]) == 3  # butted: neighbours share a cut


def test_when_the_pages_dont_fit_at_100_percent_the_choices_are_offered():
    """Four A6 on A4 fill it edge to edge: no room for the margin, so not at 100% with a gap or butted."""
    options = I.layouts((105 * I.MM, 148 * I.MM), I.SHEETS['A4'], 4)
    assert options['gap'] is None and options['butted'] is None
    assert options['scaled'] and options['scaled']['scale'] < 1 and options['scaled']['per_sheet'] == 4
    assert options['fewer'] and options['fewer']['per_sheet'] < 4 and options['fewer']['scale'] == 1.0
    assert I.layouts((105 * I.MM, 148 * I.MM), I.SHEETS['A4'], 2)['scaled']['scale'] == 1.0  # never enlarged


@pytest.fixture
def client(tmp_path, monkeypatch):
    import app as app_module
    monkeypatch.setattr(app_module, "PROJECTS_FOLDER", str(tmp_path / "projects"))
    monkeypatch.setitem(app_module.app.config, "UPLOAD_FOLDER", str(tmp_path / "projects"))
    monkeypatch.setattr(app_module, "VIEW_FOLDER", str(tmp_path / "data" / "page_views"))
    os.makedirs(tmp_path / "projects", exist_ok=True)
    app_module.app.config['TESTING'] = True
    return app_module.app.test_client(), tmp_path / "projects"


def test_the_page_previews_the_choices_and_makes_the_pdf_in_a_project(client):
    c, projects = client
    page = c.get('/cut-stack')
    assert page.status_code == 200 and b'Cut &amp; Stack' in page.data
    r = c.post('/cut-stack', data={'pdf_file': (io.BytesIO(_pdf(6, 105, 148)), 'a6 cards.pdf'), 'sheet': 'A4',
                                   'per_sheet': '4', 'gap': '4', 'preview': '1'},
               content_type='multipart/form-data', follow_redirects=True)
    html = r.get_data(as_text=True)
    assert "don't fit on A4 at 100%" in html and 'value="scaled"' in html and 'data:image/jpeg;base64,' in html
    upload = next(f for f in os.listdir(projects) if f.startswith('cutstack_'))
    r = c.post('/cut-stack', data={'upload': upload, 'sheet': 'A4', 'per_sheet': '4', 'gap': '4', 'fit': 'scaled',
                                   'generate': '1'}, follow_redirects=True)
    html = r.get_data(as_text=True)
    assert 'Cut &amp; Stack PDF Ready!' in html and 'Impose Another PDF' in html
    folder = next(d for d in os.listdir(projects) if os.path.isdir(projects / d))
    out = next(f for f in os.listdir(projects / folder) if f.startswith('Cut and Stack 1'))
    assert len(fitz.open(projects / folder / out)) == 1 + 2  # the guide and 2 sheets
    assert 'a6_cards.pdf' in os.listdir(projects / folder)  # the source moved into the project (a safe file name)
    # The dashboard card does it again with the same PDF: its Cut & Stack button opens the page with it
    from urllib.parse import quote, quote_plus
    card = c.get('/').get_data(as_text=True).replace('&amp;', '&')
    assert any(f'/cut-stack?folder={q(folder)}&file=a6_cards.pdf' in card for q in (quote, quote_plus))
    page = c.get(f'/cut-stack?folder={quote(folder)}&file=a6_cards.pdf').get_data(as_text=True)
    assert 'name="folder"' in page and 'a6_cards.pdf' in page


def test_earlier_uploads_of_the_pdf_go_into_the_project_too(client):
    """Uploading the PDF again left the earlier copy loose at the top of projects/: Impose moves every upload of that
    PDF into the project. Another PDF's upload isn't this job's: it stays."""
    c, projects = client
    c.post('/cut-stack', data={'pdf_file': (io.BytesIO(_pdf(6, 105, 148)), 'a6 cards.pdf'), 'sheet': 'A4',
                               'per_sheet': '4', 'gap': '4', 'preview': '1'}, content_type='multipart/form-data')
    upload = next(f for f in os.listdir(projects) if f.startswith('cutstack_'))
    (projects / 'cutstack_261213_094200_a6_cards.pdf').write_bytes((projects / upload).read_bytes())  # an earlier upload
    (projects / 'cutstack_261213_094500_other.pdf').write_bytes((projects / upload).read_bytes())     # another PDF
    r = c.post('/cut-stack', data={'upload': upload, 'sheet': 'A4', 'per_sheet': '4', 'gap': '4', 'fit': 'scaled',
                                   'generate': '1'}, follow_redirects=True)
    assert 'Cut &amp; Stack PDF Ready!' in r.get_data(as_text=True)
    folder = next(d for d in os.listdir(projects) if os.path.isdir(projects / d))
    files = os.listdir(projects / folder)
    assert 'a6_cards.pdf' in files and 'a6_cards (earlier upload 13-12 09.42.00).pdf' in files
    assert sorted(f for f in os.listdir(projects) if os.path.isfile(projects / f)) == ['cutstack_261213_094500_other.pdf']


def test_a_project_pdf_opens_straight_in_cut_and_stack(client):
    c, projects = client
    os.makedirs(projects / 'Job_1')
    (projects / 'Job_1' / 'ACR Labels 1 - J1.pdf').write_bytes(_pdf(3, 104, 145))
    page = c.get('/cut-stack?folder=Job_1&file=ACR%20Labels%201%20-%20J1.pdf').get_data(as_text=True)
    assert 'ACR Labels 1 - J1.pdf' in page and 'name="folder" value="Job_1"' in page
    assert 'name="folder"' not in c.get('/cut-stack?folder=..&file=app.py').get_data(as_text=True)  # only a project's PDF


def test_a_source_page_keeps_only_the_resources_it_draws():
    """Some PDFs give every page the whole file's fonts and images: placing those dragged them all along (31 s for 175
    pages). The copy imposed keeps each page's own."""
    doc = fitz.open()
    page = doc.new_page()
    page.insert_font(fontname="F1", fontbuffer=fitz.Font("helv").buffer)
    page.insert_font(fontname="F2", fontbuffer=fitz.Font("cour").buffer)
    page.insert_text((50, 50), "only F1", fontname="F1")
    assert len(page.get_fonts()) == 2
    trimmed = I._open(doc.tobytes())
    assert len(trimmed[0].get_fonts()) == 1


def test_the_guide_notes_never_cover_a_pile_number(tmp_path):
    for size, sheet, n in (((90, 120), 'A4', 4), ((105, 148), 'A4', 4), ((104, 145), 'A4', 2)):
        options = I.layouts((size[0] * I.MM, size[1] * I.MM), I.SHEETS[sheet], n)
        layout = options['gap'] or options['butted'] or options['scaled']
        out = tmp_path / f'g{size[0]}_{n}.pdf'
        I.impose(_pdf(6, *size), str(out), layout)
        guide = fitz.open(out)[0]
        words = guide.get_text('words')
        box = next(d['rect'] for d in guide.get_drawings() if d.get('fill') == (1.0, 1.0, 1.0))
        numbers = [fitz.Rect(w[:4]) for w in words if w[4].isdigit() and (w[3] - w[1]) > 30]  # the big pile numbers
        assert len(numbers) == n and not any(box.intersects(r) for r in numbers), (size, sheet, n)


def test_the_cut_measurements_are_bold_and_readable(tmp_path):
    layout = I.layouts((90 * I.MM, 120 * I.MM), I.SHEETS['A4'], 4)['gap']
    I.impose(_pdf(4, 90, 120), str(tmp_path / 'm.pdf'), layout)
    spans = [s for b in fitz.open(tmp_path / 'm.pdf')[1].get_text('dict')['blocks'] for line in b.get('lines', [])
             for s in line['spans'] if s['text'].strip() in {f"{x:g}" for x in I.cut_lines(layout)[0] + I.cut_lines(layout)[1]}]
    assert spans and all(s['size'] >= 7 and 'Bold' in s['font'] for s in spans)


def test_the_guide_notes_are_readable_and_touch_no_other_text_from_a6_to_small_cards(tmp_path):
    """The notes take the biggest type that fits (up to 11 pt, wrapped as needed), in a margin or across the first row
    with that row's numbers below them; no other text on the guide is touched."""
    assert I.GAP_MM == 2
    for size, sheet, n in (((105, 148), 'A4', 4), ((105, 148), 'A5', 2), ((50, 70), 'A4', 16), ((105, 148), 'A3', 8),
                           ((90, 120), 'A4', 4), ((30, 40), 'A4', 30)):
        options = I.layouts((size[0] * I.MM, size[1] * I.MM), I.SHEETS[sheet], n)
        layout = options['gap'] or options['butted'] or options['scaled']
        out = tmp_path / f'r{size[0]}_{sheet}_{n}.pdf'
        I.impose(_pdf(20, *size), str(out), layout, 'Job')
        guide = fitz.open(out)[0]
        spans = [s for b in guide.get_text('dict')['blocks'] for line in b.get('lines', []) for s in line['spans']
                 if s['text'].strip()]
        box = next(d['rect'] for d in guide.get_drawings() if d.get('fill') == (1.0, 1.0, 1.0))
        notes = [s for s in spans if box.contains(fitz.Rect(s['bbox']))]
        assert notes and min(s['size'] for s in notes) >= 9, (size, sheet, n)  # readable
        assert not [s['text'] for s in spans if s not in notes and (box & fitz.Rect(s['bbox'])).get_area() > 0.5], (size, sheet, n)


def test_the_guillotine_settings_are_bold_and_the_preview_is_big_enough_to_check(tmp_path):
    layout = I.layouts((90 * I.MM, 120 * I.MM), I.SHEETS['A4'], 4)['gap']
    I.impose(_pdf(4, 90, 120), str(tmp_path / 'b.pdf'), layout, 'Job')
    spans = [s for b in fitz.open(tmp_path / 'b.pdf')[0].get_text('dict')['blocks'] for line in b.get('lines', [])
             for s in line['spans']]
    settings = [s for s in spans if 'back gauge' in s['text'] or s['text'].strip().endswith(' mm')]
    assert settings and all('Bold' in s['font'] for s in settings)  # the numbers to key in
    assert not any('Bold' in s['font'] for s in spans if s['text'].startswith('3. Stack'))  # the rest plain
    image = fitz.Pixmap(I.preview_png(_pdf(4, 90, 120), layout, dpi=100, jpeg=True))
    assert image.width >= 800  # A4 at 100 dpi: sharp across its card
