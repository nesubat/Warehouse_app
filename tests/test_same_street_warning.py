"""The "Same street, different suburb/postcode" note in To check: it flags a likely typo (one street, two suburbs or
postcodes), never two receivers at one identical address (shops in one centre), which the preview's same-address
banner already offers to combine on a pallet."""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from engine.courier.courier_export import build_consignments  # noqa: E402


def _group(store, address, suburb, postcode, row):
    return {'pack_spec_name': 'OB600100100', 'store_name': store, 'receiver_name': '', 'contact': '', 'install': False,
            'address_1': address, 'address_2': '', 'suburb': suburb, 'state': 'VIC', 'postcode': postcode, 'country': '',
            'excel_rows': [row], 'items': [{'job_no': 'J900101-01', 'qty': '1', 'desc': '', 'dimension': '',
                                            'material': '', 'install': '', 'notes': '', 'thumbnails': []}]}


def _street_notes(groups):
    return [w for w in build_consignments(groups)[2] if w.startswith('Same street')]


def test_two_receivers_at_one_identical_address_are_not_flagged():
    groups = {'L': _group('Lakeside', 'Unit 3, 1341 Dandenong Rd', 'MALVERN EAST', '3145', 13),
              'P': _group('Parkview', 'Unit 3, 1341 Dandenong Rd', 'Malvern East', '3145', 14)}
    cons = build_consignments(groups)[0]
    assert len(cons) == 2  # still two consignments: two receivers
    assert _street_notes(groups) == []


def test_one_street_in_two_suburbs_is_flagged_with_every_row():
    groups = {'L': _group('Lakeside', 'Unit 3, 1341 Dandenong Rd', 'MALVERN EAST', '3145', 13),
              'P': _group('Parkview', 'Unit 3, 1341 Dandenong Road', 'MALVERN EAST', '3145', 14),
              'H': _group('Hillcrest', 'Unit 3, 1341 Dandenong Rd', 'MALVERN', '3144', 15)}
    notes = _street_notes(groups)
    assert len(notes) == 1
    assert 'MALVERN EAST' in notes[0] and 'MALVERN, VIC, 3144' in notes[0]
    assert notes[0].count('#') == 3  # all three listed, so the odd one out can be seen


def test_same_suburb_different_postcode_is_flagged():
    groups = {'A': _group('Northside', '12 High St', 'RICHMOND', '3121', 9),
              'B': _group('Harbour View', '12 High Street', 'RICHMOND', '3122', 10)}
    assert len(_street_notes(groups)) == 1
