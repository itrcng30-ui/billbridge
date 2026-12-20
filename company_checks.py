"""Shared Tally company and date checks used by creditor and sales tools."""
import datetime as dt
from tally_client import TallyError

def key(value):
    return ' '.join(value.casefold().split())


def tally_date(value):
    for fmt in ('%Y%m%d', '%Y-%m-%d', '%d-%b-%Y', '%d-%b-%y', '%d/%m/%Y', '%d/%m/%y'):
        try:
            return dt.datetime.strptime(value.strip(), fmt).date()
        except ValueError:
            continue
    raise ValueError(f'Unrecognised Tally date {value!r}.')


def check_company(client, company, guid):
    if company not in client.companies() or client._company_guids.get(company) != {guid}:
        raise TallyError('Open the company selected in BillBridge in TallyPrime, then refresh.')


