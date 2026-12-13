"""The ACR labels and Cut & Stack pages next to the rest: every page still opens, the new actions are refused from
other websites and outside the projects folder, the dashboard shows their projects, and the start-up cleanup keeps
them (and clears their old uploads)."""
import io
import os
import sys
import time

import pymupdf as fitz

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from test_horizontal import client  # noqa: E402, F401  (every store on temp files)
from acr_fixture import build  # noqa: E402

PAGES = ['/', '/matrix', '/pdf', '/packing-labels', '/packing-labels/horizontal', '/courier-import', '/address-book',
         '/packing-specs', '/logs', '/data-transfer', '/address-data', '/cut-stack', '/acr-labels']


def _pdf(pages=3):
    doc = fitz.open()
    for _ in range(pages):
        doc.new_page(width=200, height=280)
    return doc.tobytes()


def test_every_page_still_opens_and_generate_labels_offers_both_kinds(client):  # noqa: F811
    c, *_ = client
    for url in PAGES:
        assert c.get(url).status_code == 200, url
    vertical = c.get('/packing-labels').get_data(as_text=True)
    horizontal = c.get('/packing-labels/horizontal').get_data(as_text=True)
    assert 'href="/acr-labels"' in vertical and 'href="/acr-labels"' in horizontal
    # 'Packing labels' keeps the layout you're on
    assert 'href="/packing-labels/horizontal" class="pl-layout-option" aria-current="page">\n                <strong>Packing labels' in horizontal
    assert 'href="/cut-stack"' in c.get('/').get_data(as_text=True)


def test_the_new_actions_are_refused_from_another_website(client):  # noqa: F811
    c, *_ = client
    for url in ('/cut-stack', '/acr-labels'):
        assert c.post(url, headers={"Sec-Fetch-Site": "cross-site"}).status_code == 403
        assert c.post(url, headers={"Origin": "http://evil.example"}).status_code == 403
        assert c.get(url, headers={"Sec-Fetch-Site": "cross-site"}).status_code == 200  # just the page


def test_nothing_outside_the_projects_folder_or_of_the_wrong_kind_is_read(client, tmp_path):  # noqa: F811
    c, _, projects = client[0], None, tmp_path / "projects"
    (tmp_path / "secret.pdf").write_bytes(_pdf())
    for data in ({'upload': '../secret.pdf', 'preview': '1'}, {'upload': 'cutstack_../../secret.pdf', 'preview': '1'},
                 {'folder': '..', 'file': 'secret.pdf', 'preview': '1'}):
        html = c.post('/cut-stack', data=data, follow_redirects=True).get_data(as_text=True)
        assert 'Choose the PDF to impose' in html, data
    html = c.post('/cut-stack', data={'pdf_file': (io.BytesIO(b'MZ'), 'tool.exe'), 'preview': '1'},
                  content_type='multipart/form-data', follow_redirects=True).get_data(as_text=True)
    assert 'Choose a PDF file' in html
    (tmp_path / "acr_secret.xlsx").write_bytes(b'x')
    for name in ('../acr_secret.xlsx', '..\\acr_secret.xlsx', 'acr_missing.xlsx'):
        html = c.post('/acr-labels', data={'filename': name, 'preview': '1'}, follow_redirects=True).get_data(as_text=True)
        assert 'Choose the distribution file' in html, name
    html = c.post('/acr-labels', data={'excel_file': (io.BytesIO(b'x'), 'notes.txt'), 'preview': '1'},
                  content_type='multipart/form-data', follow_redirects=True).get_data(as_text=True)
    assert 'Choose an Excel file' in html
    assert not [f for f in os.listdir(projects) if f.endswith(('.exe', '.txt'))]  # refused files aren't kept


def test_the_dashboard_shows_acr_and_cut_and_stack_projects(client, tmp_path):  # noqa: F811
    c = client[0]
    projects = tmp_path / "projects"
    build(str(tmp_path / 'acr.xlsx'))
    with open(tmp_path / 'acr.xlsx', 'rb') as f:
        c.post('/acr-labels', data={'excel_file': (f, 'Spares J483074.xlsx'), 'preview': '1'},
               content_type='multipart/form-data', follow_redirects=True)
    upload = next(f for f in os.listdir(projects) if f.startswith('acr_'))
    c.post('/acr-labels', data={'filename': upload, 'project_name': 'Spares run', 'generate': '1'}, follow_redirects=True)
    folder = next(d for d in os.listdir(projects) if os.path.isdir(projects / d))
    acr_pdf = next(f for f in os.listdir(projects / folder) if f.startswith('ACR Labels'))
    c.post('/cut-stack', data={'folder': folder, 'file': acr_pdf, 'sheet': 'A3', 'per_sheet': '4', 'fit': 'gap',
                               'generate': '1'}, follow_redirects=True)
    files = os.listdir(projects / folder)
    assert any(f.startswith('Cut and Stack 1') for f in files)  # imposed into the same project
    home = c.get('/').get_data(as_text=True)
    assert 'Spares run' in home and acr_pdf in home and 'J483074' in home


def test_startup_cleanup_clears_old_uploads_and_keeps_new_projects(client, tmp_path, monkeypatch):  # noqa: F811
    import app as app_module
    projects = tmp_path / "projects"
    old, fresh = projects / 'cutstack_261201_120000_old.pdf', projects / 'cutstack_261213_120000_new.pdf'
    old_xlsx = projects / 'acr_261201_120000_old.xlsx'
    for f in (old, fresh, old_xlsx):
        f.write_bytes(_pdf())
    day_ago = time.time() - 2 * 24 * 60 * 60
    os.utime(old, (day_ago, day_ago))
    os.utime(old_xlsx, (day_ago, day_ago))
    made = projects / 'Spares run_261213_1200'
    os.makedirs(made)
    (made / 'ACR Labels 1 - J1 - Spares run - 261213_1200.pdf').write_bytes(_pdf())
    (made / 'project_record.json').write_text('{"version": 1, "features": {"acr_labels": {}}}')
    monkeypatch.setattr(app_module, "force_delete_upload", lambda p: os.remove(p))
    app_module.clean_old_projects()
    left = set(os.listdir(projects))
    assert old.name not in left and old_xlsx.name not in left  # uploads left for good
    assert fresh.name in left and made.name in left  # a fresh upload and a real project stay


def test_only_acr_labels_projects_get_cut_and_stack_on_the_dashboard(client, tmp_path):  # noqa: F811
    c = client[0]
    projects = tmp_path / "projects"
    build(str(tmp_path / 'acr.xlsx'))
    with open(tmp_path / 'acr.xlsx', 'rb') as f:
        c.post('/acr-labels', data={'excel_file': (f, 'Spares.xlsx'), 'preview': '1'},
               content_type='multipart/form-data', follow_redirects=True)
    upload = next(f for f in os.listdir(projects) if f.startswith('acr_') and os.path.isfile(projects / f))
    c.post('/acr-labels', data={'filename': upload, 'project_name': 'Spares run', 'generate': '1'}, follow_redirects=True)
    folder = next(d for d in os.listdir(projects) if os.path.isdir(projects / d))
    pdf = next(f for f in os.listdir(projects / folder) if f.startswith('ACR Labels'))
    # Again and again: each Cut & Stack is a new numbered file beside the labels, and the button still opens the labels
    for _ in range(2):
        c.post('/cut-stack', data={'folder': folder, 'file': pdf, 'sheet': 'A3', 'per_sheet': '4', 'fit': 'gap',
                                   'generate': '1'}, follow_redirects=True)
    made = sorted(f for f in os.listdir(projects / folder) if f.startswith('Cut and Stack'))
    assert [f.split(' - ')[0] for f in made] == ['Cut and Stack 1', 'Cut and Stack 2']
    other = projects / 'Packing_job_261213_1200'  # a labels project of another kind: no Cut & Stack
    os.makedirs(other)
    (other / 'Packing Labels Only 1 - J1 - x.pdf').write_bytes(_pdf())
    home = c.get('/').get_data(as_text=True)
    from urllib.parse import quote
    assert home.count('btn-cutstack') == 1
    assert f"/cut-stack?folder={quote(folder)}&amp;file={quote(pdf)}" in home or \
           f"/cut-stack?folder={quote(folder).replace('%20', '+')}" in home
    page = c.get(f"/cut-stack?folder={quote(folder)}&file={quote(pdf)}").get_data(as_text=True)
    assert f'value="{pdf}"' in page  # opens with that PDF, ready for the settings
