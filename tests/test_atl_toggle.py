"""The ATL button under the receiver in the consignment preview: an edit with only 'authority_to_leave' turns ATL on
or off for that consignment (the courier CSV reads it), without counting the address as checked."""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from engine.addresses.address_book import AddressBook  # noqa: E402
from engine.courier.courier_export import build_consignments  # noqa: E402


def _group(store, address, suburb, state, postcode):
    return {'pack_spec_name': 'OB600100100', 'store_name': store, 'receiver_name': '', 'contact': '', 'install': False,
            'address_1': address, 'address_2': '', 'suburb': suburb, 'state': state, 'postcode': postcode, 'country': '',
            'excel_rows': [2], 'items': [{'job_no': 'J476699-01', 'qty': '1', 'desc': '', 'dimension': '', 'material': '',
                                          'install': '', 'notes': '', 'thumbnails': []}]}


def test_atl_turned_on_alone_changes_only_atl_and_keeps_a_new_address_flagged(tmp_path, monkeypatch):
    import app as app_module
    monkeypatch.setattr(app_module, "ADDRESS_BOOK", AddressBook(str(tmp_path / "book.db")))
    groups = {'G': _group('Corio Village', 'Shop K001, Corio Village SC', 'CORIO', 'VIC', '3214')}
    cons, _, _ = build_consignments(groups)
    assert not cons[0]['destination']['authority_to_leave']
    edits = {cons[0]['id']: {'authority_to_leave': True}}  # what the button sends
    cons, _, _ = build_consignments(groups, edits)
    c = cons[0]
    assert c['destination']['authority_to_leave'] is True
    assert {k: c['destination'][k] for k in ('line1', 'suburb', 'state', 'postcode')} == \
           {k: c['original'][k] for k in ('line1', 'suburb', 'state', 'postcode')}
    checked = app_module._check_against_book(cons, edits)[0]
    assert checked['book'] == 'unverified'  # still "New address": turning ATL on doesn't check the address
    # An address changed by hand still counts as checked, as before
    edits = {c['id']: {'authority_to_leave': True, 'line1': 'Shop K001, Corio Village Shopping Centre'}}
    cons, _, _ = build_consignments(groups, edits)
    assert app_module._check_against_book(cons, edits)[0]['book'] == 'checked'
