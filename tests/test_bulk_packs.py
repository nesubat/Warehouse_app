"""Bulk packs from the distribution file: a 'Bulk packs' column whose merged cell over several stores' rows holds the
bulk pack's own Packing Spec (Pallet1200800500, CS700600300) puts those stores' packs on one pallet. Each pallet is
one courier CSV entry of its own (its size, weight and item type from that spec; the weight can be changed in the
preview), never stitched: its courier label goes on the pallet. The packs on it get no CSV row and no courier label;
their labels say 'BULK PACK 1' and 'PACK 3 OF 6' (a '2 x' pack is one pack: one label, no BOX watermark). The app still
suggests a pallet for people at one address left off it, also when the address isn't complete yet.

The sample files here are made up, laid out like the real ones: store rows, address columns (postcode headed 'P/C'),
a Packing Spec column per pack headed 1, 2, the Bulk packs column, then the item columns under merged pack headers."""
import csv
import io
import json
import os
import re
import sys

import openpyxl
import pymupdf as fitz
import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from engine.courier.courier_export import (build_consignments, bulk_entries, bulk_item_references, open360_items,  # noqa: E402
                                           pallet_summary, sendable, write_courier_csv, write_open360_csv, CSV_HEADER)
from engine.courier.courier_import import read_allocation  # noqa: E402
from engine.packing_labels.horizontal_distribution import read_horizontal  # noqa: E402
from engine.packing_labels.label_stitcher import find_bulk_code, find_code, packing_slots  # noqa: E402
from engine.packing_labels.packing_label_generator import _header_field, parse_packing_data  # noqa: E402

TAB = "Running Zones"
KINGSWAY = ("600 The Kingsway", "Miranda", "NSW", 2228)
# store, address (street, suburb, state, postcode), pack 1 spec, pack 2 spec, quantities (pack 1: 2 items, pack 2: 2)
STORES = [
    ("Sport Hub Miranda", KINGSWAY, "OB1250150150", "2 x OB400150150", [1, 2, 1, 1]),       # row 7  ┐ Bulk packs
    ("Sport Hub Parramatta", KINGSWAY, "OB1250150150", "x", [1, 1, 0, 0]),                 # row 8  │ H7:H9
    ("Sport Hub Penrith", KINGSWAY, "x", "CS700600300", [0, 0, 2, 1]),                     # row 9  ┘ Pallet1200800500
    ("Sport Hub Bondi", ("500 Oxford Street", "Bondi Junction", "NSW", 2022), "OB1250150150", "x", [1, 0, 0, 0]),  # 10: CS700600300
    ("Sport Hub Erina", KINGSWAY, "OB1250150150", "x", [1, 0, 0, 0]),                      # row 11: Kingsway, left off
    ("Sport Hub Ballina", ("84 Kerr Street", "Ballina", "NSW", None), "OB1250150150", "x", [1, 0, 0, 0]),  # 12 ┐ no postcode,
    ("Sport Hub Ballina Fair", ("84 Kerr St", "Ballina", "NSW", None), "OB1250150150", "x", [1, 0, 0, 0]),  # 13 ┘ one street
    ("Sport Hub Dubbo", ("102 Macquarie Street", "Dubbo", "NSW", 2830), "OB1250150150", "x", [1, 0, 0, 0]),  # 14
]


def build_bulk_file(path, bulk=True, item_numbers=None, item_label=None):
    """The horizontal sample: header row 6, job numbers in row 2, the Bulk packs column H (H7:H9 merged, H10 alone).
    item_numbers: written in row 5 under the items, with item_label in I5 (none: no label)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = TAB
    for c, h in enumerate(["Receiver Name", "Address", "Suburb", "STATE", "P/C", "1", "2", "Bulk packs:" if bulk else ""], 1):
        if h:
            ws.cell(row=6, column=c, value=h)
    jobs = ["J900201-01", "J900201-02", "J900201-03", "J900201-04"]
    for i, job in enumerate(jobs):
        ws.cell(row=2, column=10 + i, value=job)
        ws.cell(row=3, column=10 + i, value=f"Item {i + 1}")
    ws.cell(row=3, column=9, value="Description")
    for i, n in enumerate(item_numbers or []):
        ws.cell(row=5, column=10 + i, value=n)
    if item_label:
        ws.cell(row=5, column=9, value=item_label)
    ws.cell(row=2, column=9, value="Job Number")
    ws.cell(row=6, column=10, value="1")
    ws.merge_cells("J6:K6")
    ws.cell(row=6, column=12, value="2")
    ws.merge_cells("L6:M6")
    for n, (store, (street, suburb, state, postcode), spec1, spec2, qty) in enumerate(STORES):
        r = 7 + n
        for c, v in enumerate([store, street, suburb, state, postcode, spec1, spec2], 1):
            ws.cell(row=r, column=c, value=v)
        for i, q in enumerate(qty):
            ws.cell(row=r, column=10 + i, value=q or None)
    if bulk:
        ws["H7"] = "Pallet1200800500"
        ws.merge_cells("H7:H9")
        ws["H10"] = "CS700600300"
    wb.save(path)
    return path


@pytest.fixture()
def bulk_file(tmp_path):
    return build_bulk_file(tmp_path / "Running zones J900201.xlsx")


def groups_of(path):
    groups, *_ = read_horizontal(str(path), 6, TAB)
    return groups


def by_receiver(cons):
    return {c['destination']['receiver']: c for c in cons}


# ---------- reading the file ----------

def test_the_bulk_packs_and_a_short_postcode_header_are_read():
    assert _header_field("Bulk packs:") == 'bulk_pack' and _header_field("Bulk pack spec") == 'bulk_pack'
    assert _header_field("Pallet") == 'bulk_pack'
    assert _header_field("P/C") == 'postcode' and _header_field("P.C.") == 'postcode'
    assert _header_field("PC") is None  # could be a piece count


def test_a_merged_bulk_packs_cell_is_one_bulk_pack_for_every_store_under_it(bulk_file):
    groups = groups_of(bulk_file)
    bulk = {g['store_name']: g['bulk'] for g in groups.values()}
    pallet = {'id': f"{TAB}!H7", 'spec': "Pallet1200800500", 'cells': "H7:H9"}
    assert bulk["Sport Hub Miranda"] == bulk["Sport Hub Parramatta"] == bulk["Sport Hub Penrith"] == pallet
    assert bulk["Sport Hub Bondi"] == {'id': f"{TAB}!H10", 'spec': "CS700600300", 'cells': "H10"}  # a cell of its own
    assert bulk["Sport Hub Erina"] is None and bulk["Sport Hub Dubbo"] is None
    # The postcode headed P/C is read, so these addresses are complete
    assert {g['postcode'] for g in groups.values() if g['store_name'] == "Sport Hub Miranda"} == {"2228"}


def test_courier_import_reads_the_bulk_packs_column_too(bulk_file):
    groups, *_ = read_allocation(str(bulk_file), 6, TAB)
    bulk = {g['store_name']: (g['bulk'] or {}).get('cells') for g in groups.values()}
    assert bulk["Sport Hub Penrith"] == "H7:H9" and bulk["Sport Hub Bondi"] == "H10" and bulk["Sport Hub Erina"] is None


def test_vertical_files_read_the_bulk_packs_column(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "VIC"
    ws.append(["Store Name", "Address", "Suburb", "State", "Postcode", "Packing Spec", "Job Number", "Install", "Qty", "Bulk pack"])
    rows = [("Store A", "OB600100100", "J1-01"), ("Store A", "OB600100100", "J1-02"),
            ("Store B", "CS450320150", "J1-01"), ("Store B", "CS450320150", "J1-03"), ("Store C", "OB600100100", "J1-01")]
    for store, spec, job in rows:
        ws.append([store, "12 Hall Street", "Bondi", "NSW", 2026, spec, job, "N", 1, None])
    for rng in ("F2:F3", "F4:F5", "J2:J5"):
        ws.merge_cells(rng)
    ws["J2"] = "Pallet1200800500"
    path = tmp_path / "vertical.xlsx"
    wb.save(path)
    groups, *_ = parse_packing_data(str(path), 1, "VIC")
    bulk = {k: (g['bulk'] or {}).get('cells') for k, g in groups.items()}
    assert bulk == {'ROW_2_OB600100100': 'J2:J5', 'ROW_4_CS450320150': 'J2:J5', 'ROW_6_OB600100100': None}


# ---------- pallets from the file, and the preview's changes ----------

def test_the_file_makes_the_pallets_and_each_is_one_courier_csv_entry(bulk_file):
    cons, cartons, warnings = build_consignments(groups_of(bulk_file))
    by = by_receiver(cons)
    p1 = by["Sport Hub Miranda"]['pallet']
    assert p1 is by["Sport Hub Parramatta"]['pallet'] is by["Sport Hub Penrith"]['pallet']
    assert (p1['name'], p1['cells'], p1['spec'], p1['size_cm'], p1['item_type']) == \
           ("BULK PACK 1", "H7:H9", "Pallet1200800500", (120, 80, 50), "Pallet")
    assert by["Sport Hub Bondi"]['pallet']['name'] == "BULK PACK 2" and by["Sport Hub Bondi"]['pallet']['spec'] == "CS700600300"
    assert by["Sport Hub Erina"]['pallet'] is None and by["Sport Hub Dubbo"]['pallet'] is None
    # In the courier CSV: the stores off the pallets, then one entry per pallet; the packs on them have no rows
    sent, sent_cartons = sendable(cons, cartons)
    assert sorted(c['destination']['receiver'] for c in sent) == ["Sport Hub Dubbo", "Sport Hub Erina"]
    bulk_cons, bulk_cartons = bulk_entries(cons)
    assert [(x['bulk'], x['packing_spec'], x['size_cm'], x['weight_kg'], x['item_type'], x['store']) for x in bulk_cartons] == [
        ("BULK PACK 1", "Pallet1200800500", (120, 80, 50), 200, "Pallet", "Sport Hub Miranda"),
        ("BULK PACK 2", "CS700600300", (70, 60, 30), 2, "Carton", "Sport Hub Bondi")]
    assert bulk_cons[0]['destination']['line1'] == "600 The Kingsway" and bulk_cons[0]['number'] == by["Sport Hub Miranda"]['number']


def test_the_packs_on_a_pallet_are_counted_in_label_order_and_a_two_box_pack_is_one(bulk_file):
    cons, cartons, _ = build_consignments(groups_of(bulk_file))
    on = [(x['store'], x['packing_spec'], x['pallet']['x'], x['pallet']['n']) for x in cartons
          if x['pallet'] and x['pallet']['name'] == "BULK PACK 1"]
    # Pack 1 for Miranda and Parramatta, then pack 2 for Miranda ('2 x': one pack) and Penrith: 4 packs
    assert [n for *_, n in on] == [4, 4, 4, 4] and [x for _, _, x, _ in on] == [1, 2, 3, 4]
    assert ("Sport Hub Miranda", "2 x OB400150150", 3, 4) in on
    summary = pallet_summary(cons)[0]
    assert (summary['packs'], summary['boxes'], summary['rows']) == (4, 5, [7, 8, 9])
    assert [m['receiver'] for m in summary['members']] == ["Sport Hub Miranda", "Sport Hub Parramatta", "Sport Hub Penrith"]


def test_the_preview_can_take_a_store_off_its_files_pallet_or_move_it(bulk_file):
    groups = groups_of(bulk_file)
    cons, _, _ = build_consignments(groups)
    by = by_receiver(cons)
    off = {by["Sport Hub Penrith"]['id']: {'pallet': False}, by["Sport Hub Bondi"]['id']: {'pallet': by["Sport Hub Miranda"]['pallet']['token']}}
    cons, _, warnings = build_consignments(groups, off)
    by = by_receiver(cons)
    assert by["Sport Hub Penrith"]['pallet'] is None
    assert by["Sport Hub Bondi"]['pallet'] is by["Sport Hub Miranda"]['pallet'] and by["Sport Hub Bondi"]['pallet']['mixed']
    # Off the pallet at the pallet's address: suggested again, by its number
    line = next(w for w in warnings if w.startswith("Same address as BULK PACK 1"))
    assert f"#{by['Sport Hub Penrith']['number']} Sport Hub Penrith" in line
    assert any(w.startswith("Different addresses in BULK PACK 1") for w in warnings)


def test_a_store_at_a_pallets_address_but_not_in_its_cell_is_suggested(bulk_file):
    cons, _, warnings = build_consignments(groups_of(bulk_file))
    by = by_receiver(cons)
    erina = by["Sport Hub Erina"]
    assert erina['pallet'] is None and erina['pallet_set'] is by["Sport Hub Miranda"]['pallet_set']  # under its banner
    line = next(w for w in warnings if w.startswith("Same address as BULK PACK 1, not in it"))
    assert f"#{erina['number']} Sport Hub Erina" in line and "600 The Kingsway" in line


def test_an_address_without_a_postcode_still_gets_its_neighbours_suggested(bulk_file):
    cons, _, warnings = build_consignments(groups_of(bulk_file))
    by = by_receiver(cons)
    a, b = by["Sport Hub Ballina"], by["Sport Hub Ballina Fair"]
    assert a['no_address'] and b['no_address']  # no postcode yet
    assert a['pallet_set'] and a['pallet_set'] is b['pallet_set']  # '84 Kerr Street' / '84 Kerr St': one place
    assert any(w.startswith("Same address, not in a bulk pack") and f"#{a['number']}" in w for w in warnings)
    # A suburb alone isn't an address to suggest by
    lone = {k: {**g, 'address_1': ''} for k, g in groups_of(bulk_file).items()}
    cons, _, _ = build_consignments(lone)
    assert by_receiver(cons)["Sport Hub Ballina"]['pallet_set'] is None


def test_a_pallet_with_no_complete_address_has_no_courier_entry_and_says_so(bulk_file):
    groups = groups_of(bulk_file)
    cons, _, _ = build_consignments(groups)
    by = by_receiver(cons)
    token = "made-here"
    edits = {by["Sport Hub Ballina"]['id']: {'pallet': token}, by["Sport Hub Ballina Fair"]['id']: {'pallet': token}}
    cons, _, warnings = build_consignments(groups, edits)
    pallet = by_receiver(cons)["Sport Hub Ballina"]['pallet']
    assert pallet['goes_to'] is None and pallet['spec'] == '' and pallet['weight_kg'] == 200  # the page's pallet weight
    assert all(x['bulk'] != pallet['name'] for x in bulk_entries(cons)[1])
    assert any(w.startswith(f"{pallet['name']} has no complete address") for w in warnings)


def test_the_bulk_packs_weight_and_spec_typed_in_the_preview_go_in_the_csv(bulk_file):
    groups = groups_of(bulk_file)
    cons, _, _ = build_consignments(groups)
    token = by_receiver(cons)["Sport Hub Miranda"]['pallet']['token']
    cons, _, _ = build_consignments(groups, weights={f"pallet:{token}": "350"}, pallet_specs={token: "Pallet1000800600"})
    p = by_receiver(cons)["Sport Hub Miranda"]['pallet']
    assert (p['spec'], p['spec_from'], p['size_cm'], p['weight_kg'], p['weight_default']) == \
           ("Pallet1000800600", "preview", (100, 80, 60), 350, 200)


def test_the_courier_csvs_have_one_row_per_pallet_after_the_packs(bulk_file, tmp_path):
    cons, cartons, _ = build_consignments(groups_of(bulk_file), weights={})
    sent, sent_cartons = sendable(cons, cartons)
    bulk_cons, bulk_cartons = bulk_entries(cons)
    refs = [(f"{n:02d}T1QWX{chr(65 + n)} {x['store']}", f"{n:02d}T1QWX{chr(65 + n)}") for n, x in enumerate(sent_cartons)]
    bulk_refs = bulk_item_references(bulk_cartons, [code for _, code in refs])
    assert [re.match(r"BULKPACK\d[A-Z]{4} ", ref) is not None for ref, _ in bulk_refs] == [True, True]
    assert not {code[-4:] for _, code in bulk_refs} & {code[-4:] for _, code in refs}  # never a pack's code
    items = open360_items(sent_cartons, sent) + open360_items(bulk_cartons, bulk_cons)
    write_open360_csv(str(tmp_path / "o360.csv"), items, "J900201", item_refs=refs + bulk_refs)
    # Open360's own header has spaces in front of a few names (' Receiver Address Line1'): read without them
    rows = [{k.strip(): v for k, v in r.items()} for r in csv.DictReader(open(tmp_path / "o360.csv", encoding="utf-8"))]
    assert [r["Receiver Name"] for r in rows] == [x['store'] for x in sent_cartons] + ["Sport Hub Miranda", "Sport Hub Bondi"]
    pallet = rows[-2]
    assert (pallet["Item Quantity"], pallet["Item Weight"], pallet["Item Length"], pallet["Item Width"], pallet["Item Height"],
            pallet["Item Type"], pallet["Item Description"], pallet["Total Weight"]) == \
           ("1", "200", "120", "80", "50", "Pallet", "Pallet1200800500", "200")
    assert pallet["Item Reference"] == bulk_refs[0][0] and pallet["Receiver Address Line1"] == "600 The Kingsway"
    assert not any("Penrith" in r["Receiver Name"] or "Parramatta" in r["Receiver Name"] for r in rows)
    # OpenFreight: the same rows
    write_courier_csv(str(tmp_path / "of.csv"), sent_cartons + bulk_cartons, sent + bulk_cons, "J900201",
                      {'who_pays': 'S', 'charge_account': '', 'service_code': ''})
    of_rows = list(csv.reader(open(tmp_path / "of.csv", encoding="utf-8-sig")))[1:]
    last = of_rows[-2]
    assert (last[CSV_HEADER.index('No Items')], last[CSV_HEADER.index('Total Weight')], last[CSV_HEADER.index('Item Type')],
            last[CSV_HEADER.index('Total Cubic')]) == ("1", "200", "Pallet", "0.48")


def test_a_one_pallet_bulk_pack_label_is_set_aside_by_stitch_never_matched_to_a_pack():
    known_packs = {"01T1P1ABCD", "02T1P1EFGH"}
    label = "TIG Freight\nItem Ref: BULKPACK1QWXK Sport Hub Miranda\nItem Desc: Pallet1200800500"
    assert find_code(label, known_packs) is None
    assert find_bulk_code(label, {"BULKPACK1QWXK", "BULKPACK2ZZZZ"}) == "BULKPACK1QWXK"
    assert find_bulk_code("Item Ref: BULK PACK 1 QWXKSPORTHUB", {"BULKPACK1QWXK"}) == "BULKPACK1QWXK"  # run on, spaced
    assert find_bulk_code("Item Ref: BULKPACK12QWXK", {"BULKPACK1QWXK"}) is None
    # The packs on a pallet expect no courier label of their own
    slot = packing_slots({'stores': {}, 'not_in_courier_csv': [
        {'item_reference': '01T1P1', 'store': 'Sport Hub Miranda', 'pallet': 'BULK PACK 1', 'collect': '', 'boxes': 1, 'box_pages': [2]}]})[0]
    assert slot['not_in_csv'] and slot['collect'] == 'BULK PACK 1'


# ---------- the whole page: preview, Generate, Stitch ----------

@pytest.fixture()
def client(tmp_path, monkeypatch):
    import app as app_module
    from engine.addresses.address_book import AddressBook
    from engine.courier.courier_services import ServiceStore
    from engine.courier.packing_specs import SpecStore
    monkeypatch.setitem(app_module.app.config, "UPLOAD_FOLDER", str(tmp_path / "projects"))
    monkeypatch.setattr(app_module, "PROJECTS_FOLDER", str(tmp_path / "projects"))
    os.makedirs(tmp_path / "projects", exist_ok=True)
    data = tmp_path / "data"  # every store the page reads or writes: the test's own, never the real data/ folder
    os.makedirs(data, exist_ok=True)
    monkeypatch.setattr(app_module, "ADDRESS_BOOK", AddressBook(str(data / "address_book.db")))
    monkeypatch.setattr(app_module, "SPEC_STORE", SpecStore(str(data / "packing_specs.json")))
    monkeypatch.setattr(app_module, "SERVICE_USAGE_FILE", str(data / "service_code_usage.json"))
    monkeypatch.setattr(app_module, "SERVICE_STORE", ServiceStore(str(data / "courier_services.json"), str(data / "courier logos")))
    monkeypatch.setattr(app_module, "EXPORT_FILE", str(data / "export_details.json"))
    monkeypatch.setattr(app_module, "VIEW_FOLDER", str(data / "page_views"))
    for name in ("close_if_open_elsewhere", "save_if_open_elsewhere"):  # Excel-only helpers
        monkeypatch.setattr(app_module, name, lambda *a, **k: None)
    monkeypatch.setattr(app_module, "convert_legacy_excel_to_xlsx", lambda p: p)
    monkeypatch.setattr(app_module, "generate_all_outputs", lambda *a, **k: (None, None, None, ["Excel isn't here"]))
    app_module.app.config["TESTING"] = True
    return app_module.app.test_client(), app_module, tmp_path / "projects"


def _form(app_module, path, url, c):
    with open(path, "rb") as f:
        r = c.post(url, data={"file": (f, path.name)}, content_type="multipart/form-data", follow_redirects=True)
    assert r.status_code == 200
    return {"filename": app_module.secure_filename(path.name), "all_tabs": [TAB], "selected_tabs": [TAB], f"header_row_{TAB}": "6"}


def test_the_page_shows_each_bulk_pack_and_generates_its_csv_entry_labels_and_stitch(client, bulk_file):
    from engine.packing_labels.label_stitcher import stitch
    c, app_module, projects = client
    url = "/packing-labels/horizontal"
    form = _form(app_module, bulk_file, url, c)
    page = c.post(url, data={**form, "preview": "1"}, follow_redirects=True).data.decode()
    assert "Cannot Generate" not in page
    # The Bulk packs cards: each pallet, where it comes from, what goes in the CSV, its weight box and its packs
    assert "Bulk packs" in page and "from the file's Bulk packs cell H7:H9" in page
    assert 'value="Pallet1200800500"' in page and "120 × 80 × 50 cm" in page and 'data-pack="pallet:file:Running Zones!H7"' in page
    assert "Sport Hub Parramatta" in page[page.find('id="pl-bulk"'):page.find('id="pl-con-bar"')]
    assert 'data-bulk="file:Running Zones!H7"' in page  # the rows start in their bulk pack
    # A bulk pack's consignments are rows in its card, each with a tick box and ▸ for its packs, not in the table
    # below; the card has Split and its courier CSV entry's Service (the service of the consignment it goes to)
    cards = page[page.find('id="pl-bulk"'):page.find('id="pl-con-bar"')]
    table = page[page.find('id="pl-con-table"'):page.find('</table>', page.find('id="pl-con-table"'))]
    for store in ("Sport Hub Miranda", "Sport Hub Parramatta", "Sport Hub Penrith", "Sport Hub Bondi"):
        assert f'data-name="{store}"' in cards and f'data-name="{store}"' not in table
    for store in ("Sport Hub Erina", "Sport Hub Dubbo"):
        assert f'data-name="{store}"' in table and f'data-name="{store}"' not in cards
    assert cards.count('class="pl-bulk-check"') == 4 and cards.count('class="pl-bulk-toggle"') == 4
    assert cards.count('pl-bulk-split') == 2 and cards.count('class="pl-bulk-service"') == 2
    miranda = re.search(r'data-id="([^"]+)"[^>]*data-name="Sport Hub Miranda"', cards).group(1)
    assert f'class="pl-bulk-service" data-row="{miranda}"' in cards
    assert "Bulk pack</span></button>" in page and "Pallet</span></button>" not in page  # the switch says Bulk pack
    assert "Same address as BULK PACK 1, not in it" in page  # Erina, suggested
    # Generate with the pallet's weight changed in its box
    service = app_module.SERVICE_STORE.services()[0]['code']
    gen = {**form, "generate": "1", "who_pays": "S", "service_code": service, "reference": "J900201", "project_name": "Running zones",
           "courier_csv": ["open360", "openfreight"], "attribute_order": "job_no,qty",
           "carton_weights": json.dumps({"pallet:file:Running Zones!H7": 320})}
    r = c.post(url, data=gen, follow_redirects=True)
    assert "Labels Successfully Generated" in r.data.decode(), r.data.decode()[:1500]
    folder = next(p for p in projects.iterdir() if p.is_dir())
    names = os.listdir(folder)
    rows = list(csv.DictReader(open(folder / next(n for n in names if n.endswith("Open360.csv")), encoding="utf-8")))
    pallets = [r for r in rows if r["Item Reference"].startswith("BULKPACK")]
    assert [(r["Item Reference"].split()[0][:9], r["Item Weight"], r["Item Description"], r["Item Type"]) for r in pallets] == \
           [("BULKPACK1", "320", "Pallet1200800500", "Pallet"), ("BULKPACK2", "2", "CS700600300", "Carton")]
    # The pallets' packs have no rows (Ballina's are in when the official data on this computer filled its postcode)
    receivers = {r["Receiver Name"] for r in rows}
    assert {"Sport Hub Miranda", "Sport Hub Bondi", "Sport Hub Erina", "Sport Hub Dubbo"} <= receivers
    assert not receivers & {"Sport Hub Parramatta", "Sport Hub Penrith"}
    assert [r["Receiver Name"] for r in rows].count("Sport Hub Miranda") == 1 and rows[-2]["Receiver Name"] == "Sport Hub Miranda"
    # The label map: the packs on a pallet expect no courier label; the pallets' entries are known to Stitch
    labelmap = json.load(open(folder / next(n for n in names if n.endswith(".labelmap.json")), encoding="utf-8"))
    assert [b['name'] for b in labelmap['bulk_packs']] == ["BULK PACK 1", "BULK PACK 2"]
    assert len(labelmap['bulk_packs'][0]['packs']) == 4 and labelmap['bulk_packs'][0]['csv_row'] == len(rows)
    on_pallet = [x for x in labelmap['not_in_courier_csv'] if x['pallet']]
    assert len(on_pallet) == 5 and all(x['boxes'] == 1 for x in on_pallet)
    # The labels: the bulk pack's packs say BULK PACK 1 and PACK n OF 4, the '2 x' pack once and with no BOX watermark
    pdf = fitz.open(folder / next(n for n in names if n.startswith("Packing Labels Only")))
    texts = [p.get_text() for p in pdf]
    p1 = [t for t in texts if "BULK PACK 1" in t and "PACK " in t and " OF 4" in t]
    assert len(p1) == 4 and not any("BOX 1 OF 2" in t for t in texts)
    # Stitch: courier labels booked from the CSV; the pallets' go 4-up after the packing labels, never on one
    courier = fitz.open()
    for row in rows:
        page = courier.new_page(width=288, height=432)
        page.insert_text((20, 40), "TIG Freight - Open360", fontsize=12)
        page.insert_text((20, 300), f"Item Ref: {row['Item Reference']}", fontsize=10)
    result = stitch(str(folder), labelmap, [("courier.pdf", courier.tobytes())], str(folder / "Complete.pdf"))
    assert not result['unmatched'] and result['complete']
    assert len(result['placed']) == len(rows) - 2 and [b['name'] for b in result['bulk']] == ["BULK PACK 1", "BULK PACK 2"]
    report = fitz.open(folder / "Complete.pdf")[0].get_text()
    assert "Bulk packs - one courier label each, not stitched" in report and "BULK PACK 1 (Pallet1200800500)" in report


def test_courier_import_writes_one_entry_per_bulk_pack(client, bulk_file):
    c, app_module, projects = client
    url = "/courier-import"
    form = _form(app_module, bulk_file, url, c)
    page = c.post(url, data={**form, "preview": "1"}, follow_redirects=True).data.decode()
    assert "Bulk packs" in page and "H7:H9" in page
    service = app_module.SERVICE_STORE.services()[0]['code']
    gen = {**form, "generate": "1", "who_pays": "S", "service_code": service, "reference": "J900201",
           "project_name": "Running zones import", "courier_csv": ["open360"]}
    r = c.post(url, data=gen, follow_redirects=True)
    assert r.status_code == 200
    folder = next(p for p in projects.iterdir() if p.is_dir())
    data = open(folder / next(n for n in os.listdir(folder) if n.endswith("Open360.csv")), encoding="utf-8").read()
    rows = list(csv.DictReader(io.StringIO(data)))
    assert [r["Item Reference"] for r in rows if r["Item Reference"].startswith("BULK PACK")] == \
           ["BULK PACK 1 - Sport Hub Miranda", "BULK PACK 2 - Sport Hub Bondi"]
    assert not any(r["Receiver Name"] in ("Sport Hub Parramatta", "Sport Hub Penrith") for r in rows)


def test_a_same_receiver_heading_goes_to_its_first_consignment_left_in_the_table():
    """A bulk pack's consignments are shown in its card: a same-receiver group whose first one is in a card gets its
    heading on the next one still in the table."""
    import app as app_module
    members = [{'number': 1, 'id': 'a'}, {'number': 2, 'id': 'b'}]
    first = {'number': 1, 'pallet': {'no': 1}, 'group': {'id': 'g1', 'first': True, 'members': members}}
    second = {'number': 2, 'pallet': None, 'group': {'id': 'g1', 'first': False, 'members': None}}
    out = app_module._table_group_heads([first, second])
    assert out[1]['group']['first'] and out[1]['group']['members'] == members
    alone = {'number': 3, 'pallet': None, 'group': {'id': 'g2', 'first': True, 'members': members}}
    assert app_module._table_group_heads([alone])[0]['group']['first']


def test_a_long_bulk_pack_name_stays_on_one_line_of_the_labels_courier_box(tmp_path):
    """'BULK PACK 12' shrinks to fit rather than being cut short: packers find their bulk pack by it."""
    from engine.addresses.collectors import pallet_colour
    from engine.packing_labels.packing_label_generator import generate_packing_labels, MARGIN, ZONE_A_W, ZONE_A_H
    from test_pallets import _group
    groups = {'a': _group('Rebel Brookvale (Warringah)', '12 Hall Street', 2, spec='2 x OB200200200', contact='Store Manager')}
    p = {'no': 12, 'name': 'BULK PACK 12', 'colour': pallet_colour(12), 'x': 27, 'n': 29, 'boxes': 1,
         'receiver': 'Rebel Brookvale (Warringah)', 'contact': 'Store Manager'}
    pdf = tmp_path / 'labels.pdf'
    generate_packing_labels(groups, str(pdf), ['job_no', 'qty'],
                            {'a': {'address': '', 'receiver': p['receiver'], 'contact': p['contact'], 'sent': False, 'pallet': p}})
    doc = fitz.open(pdf)
    lines = [ln for ln in doc[0].get_text(clip=fitz.Rect(MARGIN, MARGIN, MARGIN + ZONE_A_W, MARGIN + ZONE_A_H)).split('\n') if ln]
    assert len(doc) == 1 and lines[:2] == ['BULK PACK 12', 'PACK 27 OF 29']


# ---------- the item number: a box of its own on the label ----------

def test_the_item_number_is_read_from_its_row_labelled_or_not_and_never_from_repeated_numbers(tmp_path):
    from engine.packing_labels.horizontal_distribution import read_horizontal as read
    labelled = build_bulk_file(tmp_path / "a.xlsx", item_numbers=["A12", "A13", "A14", "A15"], item_label="Item No.")
    groups, _, found, _ = read(str(labelled), 6, TAB)
    assert found['Item Number'] and found['Item number row'] == "row 5"
    assert [i['item_no'] for g in groups.values() if g['store_name'] == "Sport Hub Miranda" for i in g['items']] == ["A12", "A13", "A14", "A15"]
    # No label: a different whole number under every item is the item number, and the tab's card says where it came from
    bare = build_bulk_file(tmp_path / "b.xlsx", item_numbers=[11, 12, 13, 14.0])
    groups, _, found, _ = read(str(bare), 6, TAB)
    assert found['Item number row'].startswith("row 5, no label")
    assert {i['item_no'] for g in groups.values() for i in g['items']} == {"11", "12", "13", "14"}
    assert not any(x['id'] == 'row_5' for x in found['Extra rows'])
    # The same number twice isn't an item number (a quantity row, a size): it stays a row of its own
    repeated = build_bulk_file(tmp_path / "c.xlsx", item_numbers=[1, 1, 2, 2])
    groups, _, found, _ = read(str(repeated), 6, TAB)
    assert not found['Item Number'] and any(x['id'] == 'row_5' for x in found['Extra rows'])
    assert all(i['item_no'] == '' for g in groups.values() for i in g['items'])


def test_a_vertical_files_item_number_column_is_read():
    assert _header_field("Item Number") == 'item_no' and _header_field("Item No.") == 'item_no' and _header_field("Item #") == 'item_no'
    assert _header_field("Item Name") != 'item_no' and _header_field("Job Number") == 'job_no'


def test_the_item_number_prints_alone_large_and_bold_with_no_box(tmp_path):
    from engine.packing_labels.packing_label_generator import cell_preview, generate_packing_labels
    from test_pallets import _group
    groups = {'a': _group('Store A', '12 Hall Street', 2)}
    groups['a']['items'][0]['item_no'] = '12'
    pdf = tmp_path / 'labels.pdf'
    generate_packing_labels(groups, str(pdf), ['item_no', 'job_no', 'qty'])
    page = fitz.open(pdf)[0]
    assert "ITEM" not in page.get_text()  # the number alone
    span = next(s for b in page.get_text('dict')['blocks'] for ln in b.get('lines', []) for s in ln['spans'] if s['text'] == '12')
    assert round(span['size']) == 15 and 'Bold' in span['font']  # large and bold, as the job number
    cell = next(d['rect'] for d in page.get_drawings() if d['rect'].contains(fitz.Rect(span['bbox'])) and d['rect'].height > 100)
    filled = [d for d in page.get_drawings() if d.get('fill') and cell.contains(d['rect']) and d['rect'].intersects(fitz.Rect(span['bbox']))]
    assert not filled  # no box behind it: only the job number's black box and the quantity's outline have one
    assert cell_preview(groups)['items'][0]['item_no'] == '12'  # the live preview draws it too


# ---------- the bulk pack's own address, and Keep separate ----------

def test_the_bulk_packs_receiver_address_and_atl_are_changed_on_the_bulk_pack_itself(bulk_file):
    groups = groups_of(bulk_file)
    cons, _, _ = build_consignments(groups)
    miranda = by_receiver(cons)["Sport Hub Miranda"]
    token = miranda['pallet']['token']
    edit = {token: {'receiver': 'Sport Hub DC', 'contact': 'Dock 4', 'line1': '1 Depot Road', 'line2': '', 'suburb': 'Wetherill Park',
                    'state': 'NSW', 'postcode': '2164', 'country': 'AU', 'authority_to_leave': True}}
    cons, _, _ = build_consignments(groups, pallet_edits=edit)
    p = by_receiver(cons)["Sport Hub Miranda"]['pallet']
    assert p['edited'] and p['goes_to'] == miranda['number']
    bulk_cons, bulk_cartons = bulk_entries(cons)
    d = bulk_cons[0]['destination']
    assert (d['receiver'], d['contact'], d['line1'], d['suburb'], d['postcode'], d['authority_to_leave']) == \
           ("Sport Hub DC", "Dock 4", "1 Depot Road", "WETHERILL PARK", "2164", True)
    assert bulk_cartons[0]['store'] == "Sport Hub DC"
    # The stores in it keep their own names and addresses: only the bulk pack's courier CSV entry changes
    assert by_receiver(cons)["Sport Hub Parramatta"]['destination']['line1'] == "600 The Kingsway"


def test_a_bulk_pack_with_no_address_gets_one_typed_on_the_bulk_pack(bulk_file):
    groups = groups_of(bulk_file)
    cons, _, _ = build_consignments(groups)
    by = by_receiver(cons)
    token = "made-here"
    edits = {by["Sport Hub Ballina"]['id']: {'pallet': token}, by["Sport Hub Ballina Fair"]['id']: {'pallet': token}}
    cons, _, warnings = build_consignments(groups, edits)
    name = by_receiver(cons)["Sport Hub Ballina"]['pallet']['name']
    assert any(w.startswith(f"{name} has no complete address") and "in its card" in w for w in warnings)
    cons, _, warnings = build_consignments(groups, edits, pallet_edits={token: {'postcode': '2478'}})
    assert not any(w.startswith(f"{name} has no complete address") for w in warnings)
    entry = next(x for x in bulk_entries(cons)[1] if x['bulk'] == name)
    assert entry['store'] == "Sport Hub Ballina" and bulk_entries(cons)[0][-1]['destination']['postcode'] == '2478'


def test_a_neighbour_is_suggested_on_the_bulk_pack_and_keep_separate_sends_it_on_its_own(bulk_file):
    groups = groups_of(bulk_file)
    cons, cartons, _ = build_consignments(groups)
    by = by_receiver(cons)
    p = by["Sport Hub Miranda"]['pallet']
    assert [(s['number'], s['receiver'], s['packs']) for s in p['suggested']] == [(by["Sport Hub Erina"]['number'], "Sport Hub Erina", 1)]
    # Keep separate: no longer suggested anywhere, and every one of its packs is a courier CSV row of its own
    keep = {by["Sport Hub Erina"]['id']: {'bulk_separate': True}}
    cons, cartons, warnings = build_consignments(groups, keep)
    by = by_receiver(cons)
    assert by["Sport Hub Erina"]['pallet'] is None and by["Sport Hub Erina"]['pallet_set'] is None
    assert not by["Sport Hub Miranda"]['pallet']['suggested'] and not any("Erina" in w for w in warnings)
    sent, sent_cartons = sendable(cons, cartons)
    erina = [x for x in sent_cartons if x['store'] == "Sport Hub Erina"]
    assert len(erina) == len(by["Sport Hub Erina"]['cartons']) == 1 and "Sport Hub Erina" in [c['destination']['receiver'] for c in sent]


def test_the_page_suggests_on_the_bulk_pack_and_a_kept_separate_store_is_sent_and_stitched_on_its_own(client, bulk_file):
    from engine.packing_labels.label_stitcher import stitch
    c, app_module, projects = client
    url = "/packing-labels/horizontal"
    form = _form(app_module, bulk_file, url, c)
    page = c.post(url, data={**form, "preview": "1"}, follow_redirects=True).data.decode()
    cards = page[page.find('id="pl-bulk"'):page.find('id="pl-con-bar"')]
    # The suggestion is on the bulk pack itself; its main part has the one ✏️ and ATL for its courier CSV entry
    assert 'class="pl-bulk-suggestion"' in cards and "Sport Hub Erina" in cards and "Keep separate" in cards
    assert cards.count('class="pl-bulk-edit"') == 2 and cards.count('pl-bulk-atl') == 2 and 'id="pallet-edits"' in page
    erina = re.search(r'class="pl-bulk-suggestion" data-id="([^"]+)"', cards).group(1)
    edits = json.dumps({erina: {'bulk_separate': True}})
    page = c.post(url, data={**form, "preview": "1", "consignment_edits": edits}, follow_redirects=True).data.decode()
    cards = page[page.find('id="pl-bulk"'):page.find('id="pl-con-bar"')]
    assert 'class="pl-bulk-suggestion"' not in cards and ">Sent on its own<" in page
    assert "Same address as BULK PACK 1" not in page
    service = app_module.SERVICE_STORE.services()[0]['code']
    gen = {**form, "generate": "1", "who_pays": "S", "service_code": service, "reference": "J900201", "project_name": "Kept apart",
           "courier_csv": ["open360"], "attribute_order": "job_no,qty", "consignment_edits": edits}
    assert "Labels Successfully Generated" in c.post(url, data=gen, follow_redirects=True).data.decode()
    folder = next(p for p in projects.iterdir() if p.is_dir())
    names = os.listdir(folder)
    rows = list(csv.DictReader(open(folder / next(n for n in names if n.endswith("Open360.csv")), encoding="utf-8")))
    own = [r for r in rows if r["Receiver Name"] == "Sport Hub Erina"]
    assert len(own) == 1 and re.match(r"\d{2}T1P1[A-Z]{4} Sport Hub Erina", own[0]["Item Reference"])
    labelmap = json.load(open(folder / next(n for n in names if n.endswith(".labelmap.json")), encoding="utf-8"))
    assert "Sport Hub Erina" in labelmap['stores'] and len(labelmap['bulk_packs'][0]['packs']) == 4
    courier = fitz.open()
    for row in rows:
        pg = courier.new_page(width=288, height=432)
        pg.insert_text((20, 300), f"Item Ref: {row['Item Reference']}", fontsize=10)
    result = stitch(str(folder), labelmap, [("courier.pdf", courier.tobytes())], str(folder / "Complete.pdf"))
    assert result['complete'] and any(p['store'] == "Sport Hub Erina" for p in result['placed'])
