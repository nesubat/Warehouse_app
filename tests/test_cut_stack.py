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
    assert "don't fit on A4 at 100%" in html and 'value="scaled"' in html and 'data:image/png;base64,' in html
    upload = next(f for f in os.listdir(projects) if f.startswith('cutstack_'))
    r = c.post('/cut-stack', data={'upload': upload, 'sheet': 'A4', 'per_sheet': '4', 'gap': '4', 'fit': 'scaled',
                                   'generate': '1'}, follow_redirects=True)
    html = r.get_data(as_text=True)
    assert 'Imposed:' in html
    folder = next(d for d in os.listdir(projects) if os.path.isdir(projects / d))
    out = next(f for f in os.listdir(projects / folder) if f.startswith('Cut and Stack 1'))
    assert len(fitz.open(projects / folder / out)) == 1 + 2  # the guide and 2 sheets
    assert 'a6_cards.pdf' in os.listdir(projects / folder)  # the source moved into the project (a safe file name)


def test_a_project_pdf_opens_straight_in_cut_and_stack(client):
    c, projects = client
    os.makedirs(projects / 'Job_1')
    (projects / 'Job_1' / 'ACR Labels 1 - J1.pdf').write_bytes(_pdf(3, 104, 145))
    page = c.get('/cut-stack?folder=Job_1&file=ACR%20Labels%201%20-%20J1.pdf').get_data(as_text=True)
    assert 'ACR Labels 1 - J1.pdf' in page and 'name="folder" value="Job_1"' in page
    assert 'name="folder"' not in c.get('/cut-stack?folder=..&file=app.py').get_data(as_text=True)  # only a project's PDF
