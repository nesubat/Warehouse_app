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
    os.makedirs(tmp_path / "projects", exist_ok=True)
    return app_module.app.test_client(), tmp_path / "projects"


def test_the_page_previews_then_generates_into_a_project_with_cut_and_stack_next(client, sample):
    c, projects = client
    assert b'ACR labels' in c.get('/acr-labels').data and b'ACR labels' in c.get('/packing-labels').data
    with open(sample, 'rb') as f:
        html = c.post('/acr-labels', data={'excel_file': (f, 'Spares J483074.xlsx'), 'preview': '1'},
                      content_type='multipart/form-data', follow_redirects=True).get_data(as_text=True)
    assert '21 labels' in html and "doesn&#39;t split evenly" in html
    upload = next(f for f in os.listdir(projects) if f.startswith('acr_'))
    html = c.post('/acr-labels', data={'filename': upload, 'project_name': 'Spares run', 'generate': '1'},
                  follow_redirects=True).get_data(as_text=True)
    assert '21 ACR labels' in html and 'Open in Cut &amp; Stack' in html
    folder = next(d for d in os.listdir(projects) if os.path.isdir(projects / d))
    files = os.listdir(projects / folder)
    out = next(f for f in files if f.startswith('ACR Labels 1 - J483074'))
    assert len(fitz.open(projects / folder / out)) == 21 and 'Spares_J483074.xlsx' in files
    from urllib.parse import quote, quote_plus
    link = html.replace('&amp;', '&')
    assert any(f'/cut-stack?folder={q(folder)}' in link for q in (quote, quote_plus))  # its PDF, straight into Cut & Stack
