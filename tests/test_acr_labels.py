"""ACR labels (engine/acr_labels/acr_labels.py, the /acr-labels page): Zebra labels from a horizontal file whose column
A names the rows. The sample file (tests/acr_fixture.py) has a group of each kind."""
import os
import sys

import pymupdf as fitz
import pytest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from acr_fixture import build  # noqa: E402
from engine.acr_labels.acr_labels import read_acr, generate_acr_labels, AcrError, LABEL_W, LABEL_H  # noqa: E402


@pytest.fixture
def sample(tmp_path):
    path = tmp_path / 'acr.xlsx'
    build(str(path))
    return path


def _group(data, acr):
    return next(g for g in data['groups'] if g['acr'] == acr)


def test_rows_are_found_by_their_names_in_column_a(sample):
    data = read_acr(str(sample))
    assert data['rows'] == {'desc': 1, 'size': 2, 'art': 3, 'job': 4, 'qty': 5, 'acr': 6, 'item': 7, 'bulk': 8}
    assert [g['acr'] for g in data['groups']] == ['2345', '5000', '6000', '7000', '8000']  # column order


def test_a_merged_acr_code_is_one_group_split_by_its_smallest_quantity(sample):
    g = _group(read_acr(str(sample)), '2345')
    assert [x['letter'] for x in g['columns']] == ['B', 'C', 'D']
    assert g['labels'] == [{'B': 1, 'C': 2, 'D': 4}] * 6  # 6, 12, 24 -> 6 labels of 1, 2, 4
    assert not g['notes']


def test_a_quantity_that_doesnt_split_evenly_is_spread_and_said_but_nothing_stops(sample):
    data = read_acr(str(sample))
    g = _group(data, '8000')
    assert len(g['labels']) == 6 and [lab['J'] for lab in g['labels']] == [2, 2, 2, 2, 1, 1] and sum(lab['J'] for lab in g['labels']) == 10
    assert any("column J: 10 doesn't split evenly over 6 labels" in w for w in data['warnings'])


def test_single_columns_print_per_unit_bulk_prints_one_and_a_merged_quantity_counts_for_each(sample):
    data = read_acr(str(sample))
    assert _group(data, '5000')['labels'] == [{'E': 1}] * 3
    bulk = _group(data, '6000')
    assert bulk['bulk'] and bulk['labels'] == [{'F': 40}]
    assert _group(data, '7000')['labels'] == [{'G': 1, 'H': 1}] * 5  # quantity 5 merged over G-H


def test_the_pdf_has_a_zebra_page_per_label_with_its_page_number(sample, tmp_path):
    data = read_acr(str(sample))
    info = generate_acr_labels(data, str(tmp_path / 'acr.pdf'))
    assert info['labels'] == 6 + 3 + 1 + 5 + 6
    doc = fitz.open(tmp_path / 'acr.pdf')
    assert len(doc) == info['labels']
    assert all(round(p.rect.width) == round(LABEL_W) and round(p.rect.height) == round(LABEL_H) for p in doc)
    corner = fitz.Rect(LABEL_W * 0.6, LABEL_H - 20, LABEL_W, LABEL_H)
    assert [p.get_text(clip=corner).strip() for p in doc][:3] == ['1/21', '2/21', '3/21']
    text = " ".join(doc[0].get_text().split())
    for part in ('ACR SKU: 2345', 'Job N: J483074-01', 'Cold Drinks Magnet', 'Item No: 3', 'Qty: 4'):
        assert part in text  # a group: every column on one label
    single = " ".join(doc[6].get_text().split())
    assert 'Job N: J483074-04' in single and 'ACR SKU: 5000' in single and 'Qty: 1' in single
    assert doc[6].get_images() and doc[0].get_images()  # the artwork, in colour
    assert 'Qty: 40' in doc[9].get_text()


def test_a_file_without_the_needed_rows_says_what_to_add(tmp_path):
    import openpyxl
    wb = openpyxl.Workbook()
    wb.active['A1'], wb.active['B1'] = 'Description', 'Poster'
    wb.save(tmp_path / 'bad.xlsx')
    with pytest.raises(AcrError, match="ACR Code or Quantity"):
        read_acr(str(tmp_path / 'bad.xlsx'))


@pytest.fixture
def client(tmp_path, monkeypatch):
    import app as app_module
    monkeypatch.setattr(app_module, "PROJECTS_FOLDER", str(tmp_path / "projects"))
    monkeypatch.setitem(app_module.app.config, "UPLOAD_FOLDER", str(tmp_path / "projects"))
    monkeypatch.setattr(app_module, "VIEW_FOLDER", str(tmp_path / "data" / "page_views"))
    for name in ("close_if_open_elsewhere", "save_if_open_elsewhere"):  # Excel-only helpers
        monkeypatch.setattr(app_module, name, lambda *a, **k: None)
    os.makedirs(tmp_path / "projects", exist_ok=True)
    return app_module.app.test_client(), tmp_path / "projects"


def test_the_page_previews_then_generates_into_a_project_with_cut_and_stack_next(client, sample):
    c, projects = client
    assert b'ACR labels' in c.get('/acr-labels').data and b'ACR labels' in c.get('/packing-labels').data
    with open(sample, 'rb') as f:
        html = c.post('/acr-labels', data={'excel_file': (f, 'Spares J483074.xlsx'), 'preview': '1'},
                      content_type='multipart/form-data', follow_redirects=True).get_data(as_text=True)
    assert '21 labels' in html and "doesn&#39;t split evenly" in html
    # ACR 7000's quantity is merged over G-H in the sheet: merged in the table too, and said once on the label
    assert html.count('once on the label') == 1 and 'rowspan="2" class="acr-num acr-merged"' in html
    upload = next(f for f in os.listdir(projects) if f.startswith('acr_'))
    html = c.post('/acr-labels', data={'filename': upload, 'project_name': 'Spares run', 'generate': '1'},
                  follow_redirects=True).get_data(as_text=True)
    assert 'ACR Labels Generated!' in html and '21 labels from' in html and 'Open in Cut &amp; Stack' in html
    assert 'Process Another File' in html and 'View on Dashboard' in html  # as Generate Labels' finished page
    folder = next(d for d in os.listdir(projects) if os.path.isdir(projects / d))
    files = os.listdir(projects / folder)
    out = next(f for f in files if f.startswith('ACR Labels 1 - J483074'))
    assert len(fitz.open(projects / folder / out)) == 21 and 'Spares_J483074.xlsx' in files
    from urllib.parse import quote, quote_plus
    link = html.replace('&amp;', '&')
    assert any(f'/cut-stack?folder={q(folder)}' in link for q in (quote, quote_plus))  # its PDF, straight into Cut & Stack


def test_earlier_uploads_of_the_file_go_into_the_project_too(client, sample):
    """Uploading the file again while preparing the job left the earlier copy loose at the top of projects/: Generate
    moves every upload of that workbook into the project. Another workbook's upload isn't this job's: it stays."""
    import shutil
    c, projects = client
    with open(sample, 'rb') as f:
        c.post('/acr-labels', data={'excel_file': (f, 'Spares J483074.xlsx'), 'preview': '1'},
               content_type='multipart/form-data', follow_redirects=True)
    upload = next(f for f in os.listdir(projects) if f.startswith('acr_'))
    shutil.copy(projects / upload, projects / 'acr_261213_094200_Spares_J483074.xlsx')  # an earlier upload
    shutil.copy(projects / upload, projects / 'acr_261213_094500_Other_job.xlsx')         # another workbook
    html = c.post('/acr-labels', data={'filename': upload, 'project_name': 'Spares run', 'generate': '1'},
                  follow_redirects=True).get_data(as_text=True)
    assert 'ACR Labels Generated!' in html
    folder = next(d for d in os.listdir(projects) if os.path.isdir(projects / d))
    files = os.listdir(projects / folder)
    assert 'Spares_J483074.xlsx' in files and 'Spares_J483074 (earlier upload 13-12 09.42.00).xlsx' in files
    assert sorted(f for f in os.listdir(projects) if os.path.isfile(projects / f)) == ['acr_261213_094500_Other_job.xlsx']


def _sheet(tmp_path, quantities, bulk=()):
    """A one-tab file: a column per quantity (B, C ...), each its own ACR code; bulk: the letters marked Bulk Y."""
    import openpyxl
    from openpyxl.utils import get_column_letter
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'ACR'
    for r, name in enumerate(['Job Number', 'ACR Code', 'Description', 'Quantity', 'Item Number', 'Bulk'], 1):
        ws.cell(r, 1, name)
    for i, q in enumerate(quantities):
        col = get_column_letter(i + 2)
        ws[f'{col}1'], ws[f'{col}2'], ws[f'{col}3'], ws[f'{col}5'] = f'J1-0{i}', str(100 + i), f'Item {col}', i + 1
        if q is not None:
            ws[f'{col}4'] = q
        if col in bulk:
            ws[f'{col}6'] = 'Y'
    path = tmp_path / 'q.xlsx'
    wb.save(path)
    return str(path)


def test_quantities_with_a_unit_print_one_set_a_label_or_all_of_them_in_bulk(tmp_path):
    data = read_acr(_sheet(tmp_path, ['7 sets', '7 sets', '3 Boxes'], bulk=('C',)))
    b, c, d = data['groups']
    assert b['labels'] == [{'B': 1}] * 7 and c['labels'] == [{'C': 7}] and d['labels'] == [{'D': 1}] * 3
    generate_acr_labels(data, str(tmp_path / 'q.pdf'))
    texts = [" ".join(p.get_text().split()) for p in fitz.open(tmp_path / 'q.pdf')]
    assert 'Qty: 1 set' in texts[0] and 'Qty: 7 sets' in texts[7] and 'Qty: 1 Box' in texts[8]
    assert not [w for w in data['warnings'] if 'no artwork' not in w]  # (this sheet has no pictures)


def test_blank_quantities_are_counted_apart_not_warned_about_and_a_part_quantity_is_one_label(tmp_path):
    data = read_acr(_sheet(tmp_path, [None, 'Remaining', 0, '2.5', 4]))
    assert [len(g['labels']) for g in data['groups']] == [0, 0, 0, 1, 4]
    assert len(data['no_labels']) == 3 and "Column B" in data['no_labels'][0] and "'Remaining'" in data['no_labels'][1]
    assert [w for w in data['warnings'] if 'no artwork' not in w] == [
        "ACR 103 (E): column E: 2.5 isn't a whole number - one label of it all"]


def test_the_acr_sku_goes_under_the_artwork(sample, tmp_path):
    generate_acr_labels(read_acr(str(sample)), str(tmp_path / 'acr.pdf'))
    page = fitz.open(tmp_path / 'acr.pdf')[6]  # column E on its own
    y = {w[4]: w[1] for w in page.get_text('words')}
    art = page.get_image_rects(page.get_images()[0][0])[0]
    assert y['Item'] < art.y0 < art.y1 < y['SKU:'] < y['Qty:']  # Job, ..., Item No, artwork, ACR SKU, Qty


def test_the_tab_laid_out_for_acr_is_picked_and_another_tab_keeps_the_page(client, tmp_path):
    import openpyxl
    c, projects = client
    build(str(tmp_path / 'acr.xlsx'))
    wb = openpyxl.load_workbook(tmp_path / 'acr.xlsx')
    wb.create_sheet('Store Listing', 0)['A1'] = 'Store Name'  # not for ACR labels, and first
    wb.save(tmp_path / 'two.xlsx')
    from engine.acr_labels.acr_labels import acr_tabs
    assert acr_tabs(str(tmp_path / 'two.xlsx')) == (['Store Listing', 'ACR'], 'ACR')
    with open(tmp_path / 'two.xlsx', 'rb') as f:
        html = c.post('/acr-labels', data={'excel_file': (f, 'two.xlsx'), 'preview': '1'},
                      content_type='multipart/form-data', follow_redirects=True).get_data(as_text=True)
    assert '<option value="ACR" selected>' in html and '21 labels' in html  # the ACR tab, picked for you
    upload = next(f for f in os.listdir(projects) if f.startswith('acr_'))
    html = c.post('/acr-labels', data={'filename': upload, 'sheet': 'Store Listing', 'preview': '1'},
                  follow_redirects=True).get_data(as_text=True)
    assert "isn&#39;t laid out for ACR labels" in html and 'id="acr-sheet"' in html  # said, and the tabs stay
    assert f'value="{upload}"' in html  # the file too: no need to upload it again
    html = c.post('/acr-labels', data={'filename': upload, 'sheet': 'ACR', 'preview': '1'},
                  follow_redirects=True).get_data(as_text=True)
    assert '21 labels' in html


def test_a_quantity_merged_over_the_group_is_said_once_under_the_artwork(sample, tmp_path):
    data = read_acr(str(sample))
    assert {g['acr']: g['shared_qty'] for g in data['groups']} == {'2345': False, '5000': False, '6000': False,
                                                                   '7000': True, '8000': False}
    generate_acr_labels(data, str(tmp_path / 'acr.pdf'))
    page = next(p for p in fitz.open(tmp_path / 'acr.pdf') if 'ACR SKU: 7000' in p.get_text())
    text = page.get_text()
    assert text.count('Qty:') == 1 and 'Qty: 1' in text  # once for G and H, not under each
    rects = [page.get_image_rects(i[0])[0] for i in page.get_images()]
    qty = page.search_for('Qty: 1')[0]
    assert all(qty.x0 > r.x1 for r in rects)  # turned sideways: 'below the artwork' is to its right on the page
    other = fitz.open(tmp_path / 'acr.pdf')[0]  # 2345: quantities of their own, one under each column
    assert other.get_text().count('Qty:') == 3


def test_the_page_has_open_excel_and_update_previews_and_generate_closes_excel(client, sample, monkeypatch):
    import app as app_module
    c, projects = client
    calls = []
    monkeypatch.setattr(app_module, "save_if_open_elsewhere", lambda p: calls.append(('save', os.path.basename(p))) or None)
    monkeypatch.setattr(app_module, "close_if_open_elsewhere", lambda p: calls.append(('close', os.path.basename(p))))
    with open(sample, 'rb') as f:
        html = c.post('/acr-labels', data={'excel_file': (f, 'acr.xlsx'), 'preview': '1'},
                      content_type='multipart/form-data', follow_redirects=True).get_data(as_text=True)
    upload = next(f for f in os.listdir(projects) if f.startswith('acr_'))
    assert f'/open_upload/{upload}' in html and 'form="acr-form" name="preview"' in html and 'id="acr-form"' in html
    assert 'read the version saved' in html
    c.post('/acr-labels', data={'filename': upload, 'generate': '1'}, follow_redirects=True)
    assert ('save', upload) in calls and ('close', upload) in calls  # saved, then closed before it moves
    monkeypatch.setattr(app_module, "save_if_open_elsewhere", lambda p: 'busy')
    with open(sample, 'rb') as f:
        c.post('/acr-labels', data={'excel_file': (f, 'acr.xlsx'), 'preview': '1'},
               content_type='multipart/form-data', follow_redirects=True)
    upload = next(f for f in os.listdir(projects) if f.startswith('acr_') and os.path.isfile(projects / f))
    html = c.post('/acr-labels', data={'filename': upload, 'generate': '1'}, follow_redirects=True).get_data(as_text=True)
    assert 'in the middle of editing a cell' in html and upload in os.listdir(projects)  # nothing made, file kept


def test_a_group_of_five_is_two_rows_of_three_and_two_centred_and_the_same_width(tmp_path):
    import openpyxl
    from engine.acr_labels.acr_labels import arrangement
    assert [arrangement(n) for n in (1, 4, 5, 6, 7, 9, 10)] == [[1], [4], [3, 2], [3, 3], [4, 3], [3, 3, 3], [4, 3, 3]]
    wb = openpyxl.Workbook()
    ws = wb.active
    for r, name in enumerate(['Job Number', 'ACR Code', 'Description', 'Quantity', 'Item Number'], 1):
        ws.cell(r, 1, name)
    for i, col in enumerate('BCDEF'):
        ws[f'{col}1'], ws[f'{col}3'], ws[f'{col}5'] = f'J1-0{i}', f'Item {col}', 18 + i
    ws['B2'], ws['B4'] = '23470', '5 sets'
    ws.merge_cells('B2:F2')
    ws.merge_cells('B4:F4')
    wb.save(tmp_path / 'five.xlsx')
    generate_acr_labels(read_acr(str(tmp_path / 'five.xlsx')), str(tmp_path / 'five.pdf'))
    page = fitz.open(tmp_path / 'five.pdf')[0]
    # Turned sideways on the page: across the label is down the page (y), its rows are across the page (x)
    spots = {n: page.search_for(f"Item No: {n}")[0] for n in range(18, 23)}
    first, second = [spots[n] for n in (18, 19, 20)], [spots[n] for n in (21, 22)]
    assert len({round(r.x0) for r in first}) == 1 and len({round(r.x0) for r in second}) == 1  # two rows
    middle = lambda rs: sum((r.y0 + r.y1) / 2 for r in rs) / len(rs)  # noqa: E731
    assert abs(middle(first) - middle(second)) < 2  # the row of two centred under the row of three
    step = lambda rs: sorted((r.y0 + r.y1) / 2 for r in rs)  # noqa: E731
    gaps = [b - a for rs in (first, second) for a, b in zip(step(rs), step(rs)[1:])]
    assert max(gaps) - min(gaps) < 2  # every column the same width
