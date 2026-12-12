"""Pallets: packs going to one address for different people (receivers or Attn names) put on one pallet, booked
outside the courier CSV (courier_export.mark_pallets). Grouped in the preview; each label's courier box then shows the
pallet's colour, 'PALLET 1' and 'PACK 3 OF 5'."""
import os
import sys

import pymupdf as fitz

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from engine.addresses.collectors import PALETTE, PALLET_PALETTE, RESERVED, pallet_colour  # noqa: E402
from engine.courier.courier_export import build_consignments, sendable, pallet_summary  # noqa: E402
from engine.packing_labels.packing_label_generator import generate_packing_labels  # noqa: E402
from engine.packing_labels.label_stitcher import packing_slots  # noqa: E402


def _group(store, address, row, spec='OB600100100', contact='', postcode='2026', suburb='BONDI'):
    return {'pack_spec_name': spec, 'store_name': store, 'receiver_name': '', 'contact': contact, 'install': False,
            'address_1': address, 'address_2': '', 'suburb': suburb, 'state': 'NSW', 'postcode': postcode, 'country': '',
            'excel_rows': [row], 'items': [{'job_no': 'J1-01', 'qty': '1', 'desc': '', 'dimension': '', 'material': '',
                                             'install': '', 'notes': '', 'thumbnails': []}]}


def _job():
    """Two stores at 12 Hall Street (one gets 2 packs, the other 3, one of them '2 x'), and a store elsewhere."""
    return {'a1': _group('King Living Bondi', '12 Hall Street', 2), 'a2': _group('King Living Bondi', '12 Hall Street', 3),
            'b1': _group('John Smith', '12 Hall Street', 4), 'b2': _group('John Smith', '12 Hall Street', 5, '2 x OB250150150'),
            'b3': _group('John Smith', '12 Hall Street', 6),
            'c1': _group('Other Store', '99 Beach Road', 7)}


def _grouped(groups, **extra):
    cons, _, _ = build_consignments(groups)
    edits = {m['id']: {'pallet': True, **extra} for c in cons if c['pallet_set'] for m in c['pallet_set']['members']}
    return build_consignments(groups, edits), edits


def test_a_pallet_is_offered_only_for_one_address_with_several_people():
    cons, _, _ = build_consignments(_job())
    hall = next(c for c in cons if c['destination']['line1'] == '12 Hall Street')
    other = next(c for c in cons if c['destination']['line1'] == '99 Beach Road')
    assert hall['pallet_set'] and other['pallet_set'] is None  # one person at Beach Road: nothing to group
    assert {p['receiver'] for p in hall['pallet_set']['people']} == {'King Living Bondi', 'John Smith'}
    assert hall['pallet_set']['labels'] == 5 and all(c['pallet'] is None for c in cons)  # nothing grouped until clicked
    # One person at one address: no pallet; the same receiver with two Attn names is two people
    alone, _, _ = build_consignments({'a': _group('Store', '1 Main St', 2), 'b': _group('Store', '1 Main St', 3)})
    assert alone[0]['pallet_set'] is None
    attn, _, _ = build_consignments({'a': _group('Store', '1 Main St', 2, contact='Amy'),
                                     'b': _group('Store', '1 Main St', 3, contact='John')})
    assert attn[0]['pallet_set']


def test_the_same_address_written_slightly_differently_is_one_set_another_address_never():
    groups = {'a': _group('King Living Bondi', '12 Hall Street', 2), 'b': _group('John Smith', '12 Hal Street', 3),
              'c': _group('Amy Lee', '14 Hall Street', 4)}
    cons, _, _ = build_consignments(groups)
    by = {c['destination']['line1']: c for c in cons}
    assert len(cons) == 3  # three consignments: the addresses aren't written alike
    assert by['12 Hall Street']['pallet_set'] is by['12 Hal Street']['pallet_set']  # a typo apart: one place
    assert by['14 Hall Street']['pallet_set'] is None  # another street number: another place


def test_a_grouped_pallet_leaves_the_courier_csv_and_counts_packs_not_boxes():
    (cons, cartons, _), _ = _grouped(_job())
    csv_cons, csv_cartons = sendable(cons, cartons)
    assert [c['destination']['line1'] for c in csv_cons] == ['99 Beach Road'] and len(csv_cartons) == 1
    on = [x for x in cartons if x['pallet']]
    # 2 packs + 3 packs (one of them 2 x OB250150150): 5 packs on the pallet, numbered in label order
    assert [(x['pallet']['name'], x['pallet']['x'], x['pallet']['n']) for x in on] == [('PALLET 1', n, 5) for n in range(1, 6)]
    summary = pallet_summary(cons)
    assert len(summary) == 1 and summary[0]['labels'] == 5 and summary[0]['rows'] == [2, 3, 4, 5, 6]
    assert summary[0]['where'] == '12 Hall Street, BONDI'


def test_labels_show_the_pallet_and_a_two_box_pack_keeps_both_labels_and_its_watermark(tmp_path):
    groups = _job()
    (cons, cartons, _), _ = _grouped(groups)
    addresses = {x['pack_key']: {'address': '', 'receiver': x['receiver'], 'contact': '', 'sent': not x['pallet'],
                                 'pallet': x['pallet']} for x in cartons}
    pdf = tmp_path / 'labels.pdf'
    generate_packing_labels(groups, str(pdf), ['job_no', 'qty'], addresses)
    pages = [p.get_text() for p in fitz.open(pdf)]
    assert len(pages) == 7  # 6 packs, the '2 x' one two labels
    on_pallet = [t for t in pages if 'PALLET 1' in t]
    assert len(on_pallet) == 6
    assert sum('PACK 4 OF 5' in t for t in on_pallet) == 2  # both labels of the '2 x' pack: the same pack number
    assert sum('BOX 1 OF 2' in t or 'BOX 2 OF 2' in t for t in pages) == 2  # its watermark, as before
    assert not any('PALLET' in t for t in pages if 'Other Store' in t)


def test_collect_from_warehouse_wins_over_a_pallet():
    (cons, cartons, _), _ = _grouped(_job(), collect=True, collect_by='Kyle')
    assert all(c['pallet'] is None for c in cons) and not any(x['pallet'] for x in cartons)
    assert all(c['collection']['on'] for c in cons if c['pallet_set'])


def test_pallets_are_numbered_in_order_each_in_its_own_colour_never_a_collectors():
    groups = {**_job(), 'd1': _group('Shop A', '5 King Street', 8, postcode='2000', suburb='SYDNEY'),
              'd2': _group('Shop B', '5 King Street', 9, postcode='2000', suburb='SYDNEY')}
    (cons, _, _), _ = _grouped(groups)
    summary = pallet_summary(cons)
    assert [p['name'] for p in summary] == ['PALLET 1', 'PALLET 2']
    assert summary[0]['colour'] != summary[1]['colour']
    collector_fills = {c['fill'] for c in PALETTE} | RESERVED
    assert not {c['fill'] for c in PALLET_PALETTE} & collector_fills
    assert all(c['ink'] == '#FFFFFF' for c in PALLET_PALETTE)  # strong fill, white text: never a light collector fill
    assert pallet_colour(1, avoid=[PALLET_PALETTE[0]['fill']]) == PALLET_PALETTE[1]


def test_stitch_expects_no_courier_label_for_a_pack_on_a_pallet():
    label_map = {'stores': {}, 'not_in_courier_csv': [
        {'item_reference': 'Label 1 - John Smith', 'store': 'John Smith', 'pallet': 'PALLET 1', 'collect': '', 'boxes': 1,
         'box_pages': [2]}]}
    slot = packing_slots(label_map)[0]
    assert slot['not_in_csv'] and slot['collect'] == 'PALLET 1'  # treated like a collected pack: none by design


def test_the_job_report_lists_pallets_and_never_calls_them_left_out(monkeypatch, tmp_path):
    import app as app_module
    from engine.addresses.address_book import AddressBook
    monkeypatch.setattr(app_module, "ADDRESS_BOOK", AddressBook(str(tmp_path / "book.db")))
    (cons, cartons, _), _ = _grouped(_job())
    sent, sent_cartons = sendable(cons, cartons)
    report = app_module._generation_report('J1', 'P', 'J1', [], cartons, sent_cartons, sent, {c['number']: c for c in cons},
                                           'IPEC', {}, pallets=pallet_summary(cons))
    titles = {s['title']: s['items'] for s in report['sections']}
    assert not titles["Not in the courier CSV - no complete address, no courier label will come"]
    pallets = next(v for k, v in titles.items() if k.startswith("Pallets"))
    assert pallets == ["PALLET 1 (12 Hall Street, BONDI): 5 packs - King Living Bondi x2, John Smith x3 - rows 2-6"]
    assert ("Pallet 1", "5 packs") in report['facts']


def test_the_pallet_box_names_who_the_pack_is_for_not_the_address(tmp_path):
    from engine.packing_labels.packing_label_generator import MARGIN, ZONE_A_W, ZONE_A_H
    groups = {'a': _group('King Living Bondi', '12 Hall Street', 2, contact='Sam Lee'),
              'b': _group('John Smith', '12 Hall Street', 3, contact='Amy')}
    (cons, cartons, _), _ = _grouped(groups)
    addresses = {x['pack_key']: {'address': '12 Hall Street, BONDI', 'receiver': x['pallet']['receiver'],
                                 'contact': x['pallet']['contact'], 'sent': False, 'pallet': x['pallet']} for x in cartons}
    pdf = tmp_path / 'labels.pdf'
    generate_packing_labels(groups, str(pdf), ['job_no', 'qty'], addresses)
    box = fitz.Rect(MARGIN, MARGIN, MARGIN + ZONE_A_W, MARGIN + ZONE_A_H)
    panels = [" ".join(p.get_text(clip=box).split()) for p in fitz.open(pdf)]
    assert panels[0] == "PALLET 1 PACK 1 OF 2 King Living Bondi Attn Sam Lee"
    assert panels[1] == "PALLET 1 PACK 2 OF 2 John Smith Attn Amy"
    assert not any('Hall' in t for t in panels)


def test_the_foot_row_chips_never_run_into_the_packing_spec_box(tmp_path):
    """LABEL 12 OF 15, PAGE 1 OF 1 and BOX 1 OF 2 beside a '2 x' Packing Spec: the chips stay clear of its box."""
    groups = {f"g{n}": _group('King Living Bondi', '12 Hall Street', n, spec='2 x CS450320150') for n in range(2, 17)}
    pdf = tmp_path / 'labels.pdf'
    generate_packing_labels(groups, str(pdf), ['job_no', 'qty'])
    for page in fitz.open(pdf):
        foot = [d for d in page.get_drawings() if d['rect'].y0 > page.rect.height - 60 and d['rect'].height < 30]
        spec_box = next(d['rect'] for d in foot if d.get('fill') == (0.0, 0.0, 0.0))  # the black Packing Spec box
        chips = [d['rect'] for d in foot if not d.get('fill')]  # LABEL, PAGE and BOX outlines
        assert len(chips) == 3 and max(r.x1 for r in chips) < spec_box.x0, page.number
        assert spec_box.x1 > page.rect.width / 3  # still at the right of the courier column, its full height
