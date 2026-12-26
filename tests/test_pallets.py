"""Pallets (bulk packs): packs going to one address for different people (receivers or Attn names) put on one pallet,
which is one courier CSV entry of its own (courier_export.mark_pallets, bulk_entries). Grouped in the preview; each
label's courier box then shows the pallet's colour, 'BULK PACK 1' and 'PACK 3 OF 5' (packs are counted: a '2 x' pack is
one, with one label and no BOX watermark). The Bulk packs column of the file: tests/test_bulk_packs.py."""
import os
import sys

import pymupdf as fitz

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from engine.addresses.collectors import PALETTE, PALLET_PALETTE, RESERVED, pallet_colour  # noqa: E402
from engine.courier.courier_export import build_consignments, sendable, pallet_summary, bulk_entries  # noqa: E402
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
    assert hall['pallet_set']['packs'] == 5 and all(c['pallet'] is None for c in cons)  # nothing grouped until clicked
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


def test_a_grouped_pallet_is_one_courier_csv_entry_and_counts_packs():
    (cons, cartons, _), _ = _grouped(_job())
    csv_cons, csv_cartons = sendable(cons, cartons)
    assert [c['destination']['line1'] for c in csv_cons] == ['99 Beach Road'] and len(csv_cartons) == 1  # its packs: no rows
    bulk_cons, bulk_cartons = bulk_entries(cons)
    assert len(bulk_cartons) == 1 and bulk_cartons[0]['item_reference'] == 'BULK PACK 1 - King Living Bondi'
    assert bulk_cons[0]['destination']['line1'] == '12 Hall Street' and bulk_cons[0]['number'] == 1  # #1's address
    on = [x for x in cartons if x['pallet']]
    # 2 packs + 3 packs, one of them 2 x OB250150150: 5 packs on the pallet, numbered in label order; the '2 x' is one
    assert [(x['pallet']['name'], x['pallet']['x'], x['pallet']['boxes'], x['pallet']['n']) for x in on] == \
           [('BULK PACK 1', 1, 1, 5), ('BULK PACK 1', 2, 1, 5), ('BULK PACK 1', 3, 1, 5), ('BULK PACK 1', 4, 1, 5), ('BULK PACK 1', 5, 1, 5)]
    summary = pallet_summary(cons)
    assert len(summary) == 1 and summary[0]['packs'] == 5 and summary[0]['boxes'] == 6
    assert summary[0]['rows'] == [2, 3, 4, 5, 6]
    assert summary[0]['where'] == '12 Hall Street, BONDI'


def test_labels_on_a_pallet_count_packs_and_a_two_box_pack_is_one_label_without_its_watermark(tmp_path):
    groups = _job()
    (cons, cartons, _), _ = _grouped(groups)
    addresses = {x['pack_key']: {'address': '', 'receiver': x['receiver'], 'contact': '', 'sent': not x['pallet'],
                                 'pallet': x['pallet']} for x in cartons}
    pdf = tmp_path / 'labels.pdf'
    info = generate_packing_labels(groups, str(pdf), ['job_no', 'qty'], addresses)
    pages = [p.get_text() for p in fitz.open(pdf)]
    assert len(pages) == 6 and len(info['copies']['b2']) == 1  # 6 packs, one label each: the '2 x' one too, on the pallet
    on_pallet = [t for t in pages if 'BULK PACK 1' in t]
    assert len(on_pallet) == 5
    assert [next(n for n in range(1, 6) if f'PACK {n} OF 5' in t) for t in on_pallet] == [1, 2, 3, 4, 5]
    assert not any('BOX 1 OF 2' in t or 'BOX 2 OF 2' in t for t in pages)  # no watermark, no box chip on the pallet
    assert not any('BULK PACK' in t for t in pages if 'Other Store' in t)


def test_a_two_box_pack_not_on_a_pallet_keeps_both_labels_and_its_watermark(tmp_path):
    groups = _job()
    cons, cartons, _ = build_consignments(groups)  # nothing on a pallet: each box gets its own courier label
    addresses = {x['pack_key']: {'address': '', 'receiver': x['receiver'], 'contact': '', 'sent': True, 'pallet': None}
                 for x in cartons}
    pdf = tmp_path / 'labels.pdf'
    info = generate_packing_labels(groups, str(pdf), ['job_no', 'qty'], addresses)
    pages = [p.get_text() for p in fitz.open(pdf)]
    assert len(pages) == 7 and len(info['copies']['b2']) == 2
    assert sum('BOX 1 OF 2' in t for t in pages) == 1 and sum('BOX 2 OF 2' in t for t in pages) == 1


def test_collect_from_warehouse_wins_over_a_pallet():
    (cons, cartons, _), _ = _grouped(_job(), collect=True, collect_by='Kyle')
    assert all(c['pallet'] is None for c in cons) and not any(x['pallet'] for x in cartons)
    assert all(c['collection']['on'] for c in cons if c['pallet_set'])


def test_pallets_are_numbered_in_order_each_in_its_own_colour_never_a_collectors():
    groups = {**_job(), 'd1': _group('Shop A', '5 King Street', 8, postcode='2000', suburb='SYDNEY'),
              'd2': _group('Shop B', '5 King Street', 9, postcode='2000', suburb='SYDNEY')}
    (cons, _, _), _ = _grouped(groups)
    summary = pallet_summary(cons)
    assert [p['name'] for p in summary] == ['BULK PACK 1', 'BULK PACK 2']
    assert summary[0]['colour'] != summary[1]['colour']
    collector_fills = {c['fill'] for c in PALETTE} | RESERVED
    assert not {c['fill'] for c in PALLET_PALETTE} & collector_fills
    assert all(c['ink'] == '#FFFFFF' for c in PALLET_PALETTE)  # strong fill, white text: never a light collector fill
    assert pallet_colour(1, avoid=[PALLET_PALETTE[0]['fill']]) == PALLET_PALETTE[1]


def test_stitch_expects_no_courier_label_for_a_pack_on_a_pallet():
    label_map = {'stores': {}, 'not_in_courier_csv': [
        {'item_reference': 'Label 1 - John Smith', 'store': 'John Smith', 'pallet': 'BULK PACK 1', 'collect': '', 'boxes': 1,
         'box_pages': [2]}]}
    slot = packing_slots(label_map)[0]
    assert slot['not_in_csv'] and slot['collect'] == 'BULK PACK 1'  # treated like a collected pack: none by design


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
    pallets = next(v for k, v in titles.items() if k.startswith("Bulk packs"))
    assert pallets == ["BULK PACK 1 (no Packing Spec, no size, 200 kg, Pallet): 5 packs - King Living Bondi x2, John Smith x3"
                       " - rows 2-6 - to King Living Bondi, 12 Hall Street, BONDI, NSW, 2026 (#1)"]
    assert ("Bulk Pack 1", "5 packs") in report['facts']


def test_the_bulk_pack_box_names_where_the_bulk_pack_goes_as_its_courier_csv_entry_has_it(tmp_path):
    """Every pack's label in a bulk pack names the receiver, Attn and full address of the bulk pack's courier CSV entry
    (smaller than its name and pack number), whoever the pack itself is for: that goes on the label's Deliver to line."""
    from engine.packing_labels.packing_label_generator import MARGIN, ZONE_A_W, ZONE_A_H
    groups = {'a': _group('King Living Bondi', '12 Hall Street', 2, contact='Sam Lee'),
              'b': _group('John Smith', '12 Hall Street', 3, contact='Amy')}
    (cons, cartons, _), _ = _grouped(groups)
    addresses = {x['pack_key']: {'address': '12 Hall Street, BONDI', 'receiver': x['pallet']['receiver'],
                                 'contact': x['pallet']['contact'], 'sent': False, 'pallet': x['pallet']} for x in cartons}
    pdf = tmp_path / 'labels.pdf'
    generate_packing_labels(groups, str(pdf), ['job_no', 'qty'], addresses)
    box = fitz.Rect(MARGIN, MARGIN, MARGIN + ZONE_A_W, MARGIN + ZONE_A_H)
    doc = fitz.open(pdf)
    panels = [" ".join(p.get_text(clip=box).split()) for p in doc]
    to = "King Living Bondi Attn Sam Lee 12 Hall Street, BONDI, NSW, 2026"  # #1's: the bulk pack's courier CSV entry
    assert panels[0] == f"BULK PACK 1 PACK 1 OF 2 {to}"
    assert panels[1] == f"BULK PACK 1 PACK 2 OF 2 {to}"
    assert "Deliver to: John Smith" in doc[1].get_text()  # the pack's own person, outside the box
    sizes = {s['text']: s['size'] for b in doc[0].get_text('dict', clip=box)['blocks'] for ln in b.get('lines', [])
             for s in ln['spans']}
    assert sizes['King Living Bondi'] <= 14 and sizes['12 Hall Street, BONDI, NSW, 2026'] <= 11 < sizes['PACK 1 OF 2']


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


def test_each_person_at_one_address_is_their_own_consignment_and_csv_row():
    """Not on a pallet: each person is sent on their own, under their own name (no longer merged under the first)."""
    cons, cartons, _ = build_consignments(_job())
    at_hall = [c for c in cons if c['destination']['line1'] == '12 Hall Street']
    assert sorted(c['destination']['receiver'] for c in at_hall) == ['John Smith', 'King Living Bondi']
    assert len({c['id'] for c in at_hall}) == 2  # each its own edits
    sent, _ = sendable(cons, cartons)
    assert len(sent) == 3
    # The same person's packs at one address are still one consignment
    assert next(c for c in at_hall if c['destination']['receiver'] == 'John Smith')['packages'] == 4  # 1 + 2 x + 1


def test_only_the_rows_switched_on_go_on_the_pallet():
    groups = _job()
    cons, _, _ = build_consignments(groups)
    john = next(c for c in cons if c['destination']['receiver'] == 'John Smith')
    cons, cartons, _ = build_consignments(groups, {john['id']: {'pallet': True}})
    on = [c['destination']['receiver'] for c in cons if c['pallet']]
    assert on == ['John Smith']
    assert [(x['pallet']['x'], x['pallet']['n']) for x in cartons if x['pallet']] == [(1, 3), (2, 3), (3, 3)]  # packs
    sent, _ = sendable(cons, cartons)
    assert sorted(c['destination']['receiver'] for c in sent) == ['King Living Bondi', 'Other Store']


def test_the_preview_keeps_one_addresss_people_together_in_number_order():
    import app as app_module
    rows = [{'number': 1, 'pallet_set': {'id': 'a'}}, {'number': 2, 'pallet_set': None},
            {'number': 3, 'pallet_set': {'id': 'a'}}, {'number': 4, 'pallet_set': {'id': 'b'}},
            {'number': 5, 'pallet_set': {'id': 'b'}, 'group': {'id': 'g5'}}, {'number': 6, 'pallet_set': {'id': 'b'}}]
    order = [c['number'] for c in app_module._pallet_order([rows[2], rows[1], rows[0], rows[3], rows[4], rows[5]])]
    assert order[:3] == [1, 3, 2]  # 1 and 3 together where the first of them was
    assert order[3:] == [4, 5, 6]  # one of them in a same-receiver group: left where they were


def test_any_consignment_can_be_a_pallet_on_its_own():
    """A store with nobody else at its address: its Pallet switch makes it a pallet by itself, the same rules."""
    groups = _job()
    cons, _, _ = build_consignments(groups)
    other = next(c for c in cons if c['destination']['receiver'] == 'Other Store')
    assert other['pallet_set'] is None  # nothing suggested
    cons, cartons, _ = build_consignments(groups, {other['id']: {'pallet': other['id']}})
    on = [c for c in cons if c['pallet']]
    assert [c['destination']['receiver'] for c in on] == ['Other Store'] and on[0]['pallet']['name'] == 'BULK PACK 1'
    assert not on[0]['pallet']['mixed']
    sent, _ = sendable(cons, cartons)
    assert 'Other Store' not in [c['destination']['receiver'] for c in sent]
    assert [(x['pallet']['x'], x['pallet']['n']) for x in cartons if x['pallet']] == [(1, 1)]


def test_rows_of_the_users_choice_share_a_pallet_by_its_token_at_any_address():
    groups = _job()
    cons, _, _ = build_consignments(groups)
    by = {c['destination']['receiver']: c for c in cons}
    token = by['John Smith']['id']
    edits = {by['John Smith']['id']: {'pallet': token}, by['Other Store']['id']: {'pallet': token},
             by['King Living Bondi']['id']: {'pallet': 'another'}}
    cons, cartons, _ = build_consignments(groups, edits)
    by = {c['destination']['receiver']: c for c in cons}
    assert by['John Smith']['pallet'] is by['Other Store']['pallet']  # one pallet, two addresses
    assert by['John Smith']['pallet']['mixed'] and len(by['John Smith']['pallet']['addresses']) == 2
    assert by['King Living Bondi']['pallet']['name'] != by['John Smith']['pallet']['name']
    # Numbered by their lowest consignment number: King Living Bondi (#1) is PALLET 1
    assert by['King Living Bondi']['pallet']['name'] == 'BULK PACK 1' and by['John Smith']['pallet']['name'] == 'BULK PACK 2'
    summary = pallet_summary(cons)
    assert [(p['name'], p['packs'], p['mixed']) for p in summary] == [('BULK PACK 1', 2, False), ('BULK PACK 2', 4, True)]


def test_the_report_warns_when_a_pallet_holds_different_addresses(monkeypatch, tmp_path):
    import app as app_module
    from engine.addresses.address_book import AddressBook
    monkeypatch.setattr(app_module, "ADDRESS_BOOK", AddressBook(str(tmp_path / "book.db")))
    groups = _job()
    cons, _, _ = build_consignments(groups)
    edits = {c['id']: {'pallet': 'one'} for c in cons if c['destination']['receiver'] in ('John Smith', 'Other Store')}
    cons, cartons, _ = build_consignments(groups, edits)
    sent, sent_cartons = sendable(cons, cartons)
    report = app_module._generation_report('J1', 'P', 'J1', [], cartons, sent_cartons, sent, {c['number']: c for c in cons},
                                           'IPEC', {}, pallets=pallet_summary(cons))
    line = next(s for s in report['sections'] if s['title'].startswith("Bulk packs"))['items'][0]
    assert "DIFFERENT ADDRESSES" in line and "12 Hall Street" in line and "99 Beach Road" in line
