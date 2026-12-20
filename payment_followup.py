"""Read-only Tally data and local payment follow-up history."""
from __future__ import annotations

import datetime as dt
from contextlib import closing, contextmanager
import json
import re
import sqlite3
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path
from xml.etree import ElementTree as ET

from tally_client import TallyError, _envelope, _text


from company_checks import key, tally_date, check_company


@dataclass(frozen=True)
class Bill:
    customer: str
    number: str
    date: dt.date
    due: dt.date | None
    balance: Decimal

    @property
    def identity(self):
        return json.dumps([key(self.customer), key(self.number), self.date.isoformat()])

    def days(self, today):
        return (today - self.due).days if self.due else None


def parse_bills(root, asof):
    if root.tag != 'ENVELOPE':
        raise TallyError('Tally returned an unreadable Bills Receivable report.')
    rows = []
    fields = None

    def finish():
        if fields is None:
            return
        ref, party, issued = (fields.get(k, '') for k in ('BILLREF', 'BILLPARTY', 'BILLDATE'))
        if key(ref) in {'on account', 'on-account', 'on a/c'}:
            return
        raw = fields.get('BILLCL', '').replace(',', '').strip()
        match = re.fullmatch(r'([+-]?\d+(?:\.\d+)?)\s*(Dr|Cr)?', raw, re.I)
        if not match or not party or not ref or not issued:
            raise TallyError('A Tally receivable is missing its customer, bill reference, date or balance.')
        amount = Decimal(match[1])
        suffix = (match[2] or '').lower()
        receivable = abs(amount) if suffix == 'dr' else -abs(amount) if suffix == 'cr' else -amount
        if receivable <= 0:
            return
        day = tally_date(issued)
        if day > asof:
            raise TallyError('Tally returned a bill dated after the requested balance date.')
        due = tally_date(fields['BILLDUE']) if fields.get('BILLDUE') else None
        rows.append(Bill(party, ref, day, due, receivable))

    for node in root:
        if node.tag == 'BILLFIXED':
            finish()
            fields = {child.tag: (child.text or '').strip() for child in node}
        elif fields is not None and node.tag.startswith('BILL'):
            if node.tag in fields:
                raise TallyError('Repeated fields in the Tally receivables report. Refresh before following up.')
            fields[node.tag] = (node.text or '').strip()
        else:
            raise TallyError('Unexpected Tally receivables layout. Previous alerts have been retained.')
    finish()
    if len({row.identity for row in rows}) != len(rows):
        raise TallyError('Tally returned duplicate bill identities. Check Bills Receivable in Tally.')
    return rows


def read_receivables(client, company, guid, today):
    check_company(client, company, guid)
    result = client.request(_envelope('BBFollowCompany', 'Company', 'Name,GUID,IsBillWiseOn,StartingFrom', company))
    selected = [n for n in client.read_collection(result).findall('COMPANY') if _text(n,'GUID') == guid]
    if len(selected) != 1:
        raise TallyError('Could not confirm the company for Bills Receivable.')
    start = tally_date(_text(selected[0], 'STARTINGFROM'))
    enabled = _text(selected[0], 'ISBILLWISEON').lower()
    query = ET.fromstring('<ENVELOPE><HEADER><TALLYREQUEST>Export Data</TALLYREQUEST></HEADER><BODY><EXPORTDATA><REQUESTDESC><REPORTNAME>Bills Receivable</REPORTNAME><STATICVARIABLES/></REQUESTDESC></EXPORTDATA></BODY></ENVELOPE>')
    variables = query.find('.//STATICVARIABLES')
    ET.SubElement(variables,'SVCURRENTCOMPANY').text = company
    ET.SubElement(variables,'SVEXPORTFORMAT').text = '$$SysName:XML'
    for tag, day in [('SVFROMDATE',start),('SVTODATE',today)]:
        ET.SubElement(variables,tag,TYPE='Date').text = day.strftime('%Y%m%d')
    bills = parse_bills(client.request(ET.tostring(query, encoding='utf-8')), today)
    check_company(client, company, guid)
    return bills, enabled


@dataclass(frozen=True)
class Invoice:
    guid: str
    customer: str
    number: str
    reference: str
    date: dt.date
    gstin: str
    contacts: tuple


def contacts(value):
    addresses = [address.strip() for address in re.split('[;,]', value) if address.strip()]
    return tuple(dict.fromkeys(addresses))


def valid_email(address):
    return bool(re.fullmatch(r"[^\s@<>;,]+@[^\s@<>;,]+\.[^\s@<>;,]+", address))


def read_invoices(client, company, guid, start, end):
    if start > end:
        raise ValueError('Choose a start date on or before the end date.')
    check_company(client, company, guid)
    ledgers = client.read_collection(client.request(_envelope('BBFollowContacts','Ledger','Name,Email',company)))
    emails = {}
    for node in ledgers.findall('LEDGER'):
        name = node.get('NAME') or _text(node,'NAME')
        emails.setdefault(key(name), []).extend(contacts(_text(node,'EMAIL')))
    fetch = 'Date,GUID,VoucherNumber,Reference,BasicBuyerName,PartyName,PartyLedgerName,PartyGSTIN,IsCancelled,IsOptional'
    q = _envelope('BBFollowInvoices','Voucher',fetch,company,from_date=start.strftime('%Y%m%d'),to_date=end.strftime('%Y%m%d'),voucher_kind='Sales')
    rows = []
    for n in client.read_collection(client.request(q)).findall('VOUCHER'):
        if any(_text(n,k).lower() in {'yes','1','true'} for k in ('ISCANCELLED','ISOPTIONAL','ISDELETED')):
            continue
        day = tally_date(_text(n,'DATE'))
        if not start <= day <= end:
            raise TallyError('Tally returned a sales voucher outside the selected invoice dates.')
        buyer = _text(n,'BASICBUYERNAME') or _text(n,'PARTYNAME')
        name = buyer or _text(n,'PARTYLEDGERNAME')
        number, ref = _text(n,'VOUCHERNUMBER'), _text(n,'REFERENCE')
        identity = _text(n,'GUID')
        if not identity or not (number or ref):
            continue
        options = tuple(dict.fromkeys(emails.get(key(buyer), []))) if buyer else ()
        if key(name) in {'guest','cash','unregistered pos customer','guest control ledger','unregistered/consumer'}:
            options = ()
        rows.append(Invoice(identity,name,number or ref,ref,day,_text(n,'PARTYGSTIN'),options))
    check_company(client, company, guid)
    return sorted(rows,key=lambda v:(v.date,v.number),reverse=True)


class FollowStore:
    def __init__(self, folder, scope):
        folder = Path(folder)
        folder.mkdir(parents=True, exist_ok=True)
        self.path = folder/'payment_followup.sqlite3'
        self.scope = json.dumps(scope)
        with self.connect() as db:
            db.executescript("""
                CREATE TABLE IF NOT EXISTS snapshots(scope TEXT PRIMARY KEY, stamp REAL, bills TEXT);
                CREATE TABLE IF NOT EXISTS alerts(id INTEGER PRIMARY KEY, scope TEXT, stamp TEXT, message TEXT, seen INTEGER DEFAULT 0);
                CREATE INDEX IF NOT EXISTS follow_alerts ON alerts(scope,seen);
                CREATE TABLE IF NOT EXISTS settings(scope TEXT PRIMARY KEY, folder TEXT);
            """)

    @contextmanager
    def connect(self):
        with closing(sqlite3.connect(self.path, timeout=10)) as conn, conn:
            yield conn

    def record(self, rows, today, started):
        current = {r.identity: [r.customer,r.number,str(r.balance),bool(r.due and r.due < today)] for r in rows}
        with self.connect() as db:
            db.execute('BEGIN IMMEDIATE')
            old = db.execute('SELECT stamp,bills FROM snapshots WHERE scope=?',(self.scope,)).fetchone()
            if old and old[0] >= started:
                return
            previous = json.loads(old[1]) if old else {}
            notes = []
            for identity, (customer, number, balance, overdue) in current.items():
                prior = previous.get(identity)
                detail = []
                if overdue and (not prior or not prior[3]):
                    detail.append('overdue')
                if prior and Decimal(prior[2]) != Decimal(balance):
                    detail.append(f'balance changed from ₹{Decimal(prior[2]):,.2f} to ₹{Decimal(balance):,.2f}')
                if detail:
                    notes.append(f'{customer} · {number} · ' + ', '.join(detail) + (f' · ₹{Decimal(balance):,.2f}' if len(detail)==1 and detail[0]=='overdue' else ''))
            for identity in previous.keys() - current.keys():
                customer,number,old_balance,_ = previous[identity]
                notes.append(f'{customer} · {number} · no longer on Bills Receivable (previously ₹{Decimal(old_balance):,.2f})')
            stamp = dt.datetime.now().isoformat(timespec='seconds')
            db.executemany('INSERT INTO alerts(scope,stamp,message) VALUES(?,?,?)',((self.scope,stamp,n) for n in notes))
            db.execute('INSERT OR REPLACE INTO snapshots VALUES(?,?,?)',(self.scope,started,json.dumps(current)))

    def alerts(self):
        with self.connect() as db:
            return db.execute('SELECT id,stamp,message FROM alerts WHERE scope=? AND seen=0 ORDER BY id DESC',(self.scope,)).fetchall()

    def acknowledge(self, through):
        with self.connect() as db:
            db.execute('UPDATE alerts SET seen=1 WHERE scope=? AND id<=?',(self.scope,through))

    def folder(self):
        with self.connect() as db:
            value = db.execute('SELECT folder FROM settings WHERE scope=?',(self.scope,)).fetchone()
            return value[0] if value else ''

    def set_folder(self, folder):
        with self.connect() as db:
            db.execute('INSERT OR REPLACE INTO settings VALUES(?,?)',(self.scope,str(folder)))

