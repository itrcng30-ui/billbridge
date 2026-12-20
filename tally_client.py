"""Loopback-only Tally client. Import is used only by the explicit Save action."""
from __future__ import annotations

import datetime as dt
from collections import Counter
from decimal import Decimal, InvalidOperation
import hashlib
import json
import re
import sqlite3
from time import perf_counter, sleep
import urllib.error
import urllib.request
from pathlib import Path
from xml.etree import ElementTree as ET

from core import build_xml, fingerprint, _normal


class TallyError(RuntimeError):
    pass


class TallyResponseTooLarge(TallyError):
    """The complete response did not fit within the client's read limit."""


class DuplicateBillError(TallyError):
    """A successful read proved that the exact bill already exists in Tally."""


def _local_http_opener():
    # Tally is plain HTTP on loopback. Do not initialize unrelated TLS providers
    # in a frozen build, use system proxies, or follow redirects off loopback.
    opener = urllib.request.OpenerDirector()
    for handler in (urllib.request.ProxyHandler({}), urllib.request.HTTPHandler(),
                    urllib.request.HTTPDefaultErrorHandler(), urllib.request.HTTPErrorProcessor()):
        opener.add_handler(handler)
    return opener


def _text(node, tag):
    return (node.findtext(tag) or '').strip()

def _read_response(opener, request, timeout, retry_export):
    for delay in (0, .4, .8) if retry_export else (0,):
        if delay:sleep(delay)
        try:
            with opener.open(request,timeout=timeout) as response:
                return response.read(32*1024*1024+1)
        except (ConnectionRefusedError,urllib.error.URLError) as error:
            reason=getattr(error,'reason',error)
            if not isinstance(reason,ConnectionRefusedError) or not retry_export or delay==.8:
                raise


_SIMPLE_REFERENCE=r'^[A-Za-z0-9/_-]+$'
_REFERENCE_WITH_END=r'^[A-Za-z0-9/_-]+~$'


def _candidate_filter(draft):
    """Narrow ordinary IDs only. Unnumbered and non-ASCII identities stay in the read."""
    kind=draft['kind']
    if kind not in ('Sales','Journal','Receipt'):
        return ''
    references={draft.get('reference',''),draft.get('voucher_number','')}
    references.update(draft.get('consolidated_pos_references',[]))
    references.discard('')
    if not references or len(references)>20 or not all(
            isinstance(ref,str) and len(ref)<=128 and re.fullmatch(_SIMPLE_REFERENCE,ref) for ref in references):
        return ''
    terms=['(($$IsEmpty:$Reference) AND ($$IsEmpty:$VoucherNumber))']
    for field in ('$Reference','$VoucherNumber'):
        # Spaces, punctuation outside the admitted alphabet, and Unicode may
        # have aliases under Python's NFKC/casefold rules. Read every such row.
        terms.append(f'(($$StringLength:{field} > 0) AND (NOT $$IsPatternMatch:({field} + "~"):"{_REFERENCE_WITH_END}"))')
        terms.extend(f'({field} = "{ref}")' for ref in sorted(references))
    if kind=='Sales':
        terms.append('($$IsEmpty:$PartyLedgerName)')
    return '('+' OR '.join(terms)+')'


def _envelope(collection, collection_type, fetch, company='', filters='', from_date='', to_date='', voucher_kind=''):
    root = ET.Element('ENVELOPE')
    header = ET.SubElement(root, 'HEADER')
    for tag, val in [('VERSION', '1'), ('TALLYREQUEST', 'Export'), ('TYPE', 'Collection'), ('ID', collection)]:
        ET.SubElement(header, tag).text = val
    desc = ET.SubElement(ET.SubElement(root, 'BODY'), 'DESC')
    variables = ET.SubElement(desc, 'STATICVARIABLES')
    ET.SubElement(variables, 'SVEXPORTFORMAT').text = '$$SysName:XML'
    if company:
        ET.SubElement(variables, 'SVCURRENTCOMPANY').text = company
    if from_date:
        ET.SubElement(variables,'SVFROMDATE',TYPE='Date').text=from_date
        ET.SubElement(variables,'SVTODATE',TYPE='Date').text=to_date
    tdl = ET.SubElement(ET.SubElement(desc, 'TDL'), 'TDLMESSAGE')
    coll = ET.SubElement(tdl, 'COLLECTION', NAME=collection, ISMODIFY='No')
    # Gather the voucher-type hierarchy directly instead of materialising every
    # voucher in the company before applying its type filter. BelongsTo keeps
    # custom voucher types derived from the requested built-in type. The full
    # date/type filter and every returned-row validation still apply; this is
    # not a reference filter or a cache of live duplicate/accounting evidence.
    # Tally documents this indexed hierarchy in collection-definition-attributes
    # and how-to-choose-the-right-approach-from-tdl on help.tallysolutions.com.
    indexed_kind = voucher_kind if collection_type == 'Voucher' and voucher_kind in (
        'Sales', 'Purchase', 'Receipt', 'Payment', 'Journal', 'Contra', 'Credit Note') else ''
    ET.SubElement(coll, 'TYPE').text = 'Vouchers : VoucherType' if indexed_kind else collection_type
    if indexed_kind:
        ET.SubElement(coll, 'CHILDOF').text = '$$VchType' + indexed_kind.replace(' ', '')
        ET.SubElement(coll, 'BELONGSTO').text = 'Yes'
    ET.SubElement(coll, 'FETCH').text = fetch
    if voucher_kind:
        function_name=voucher_kind.replace(' ','')
        ET.SubElement(coll,'COMPUTE').text=f'BillBridgeBaseType : If $$Is{function_name}:$VoucherTypeName Then "{voucher_kind}" Else ""'
    if filters:
        ET.SubElement(coll, 'FILTER').text = 'BillBridgeFilter'
        ET.SubElement(tdl, 'SYSTEM', TYPE='Formulae', NAME='BillBridgeFilter').text = filters
    return ET.tostring(root, encoding='utf-8', xml_declaration=True)


class TallyClient:
    def __init__(self, port=9000, timeout=30):
        if not str(port).isdigit() or not 1024 <= int(port) <= 65535:
            raise ValueError('Enter a local Tally port from 1024 to 65535.')
        self.url = f'http://127.0.0.1:{int(port)}'
        self.timeout = timeout

    def request(self, xml):
        req = urllib.request.Request(self.url, data=xml, headers={'Content-Type': 'text/xml; charset=utf-8'}, method='POST')
        # Ignore system HTTP proxies: accounting data stays on the local computer.
        opener = _local_http_opener()
        try:
            data=_read_response(opener,req,self.timeout,
                                bool(re.search(rb'<TALLYREQUEST>\s*Export\s*</TALLYREQUEST>',xml,re.I)))
            if len(data) > 32 * 1024 * 1024:
                raise TallyResponseTooLarge('Tally response exceeded the supported size.')
            def clean_ref(match):
                value=int(match.group(1),16) if match.group(1) else int(match.group(2))
                return match.group(0) if value in (9,10,13) or 32<=value<=0xD7FF or 0xE000<=value<=0xFFFD or 0x10000<=value<=0x10FFFF else b''
            data=re.sub(rb'&#(?:x([0-9a-fA-F]+)|([0-9]+));',clean_ref,data)
            result = ET.fromstring(data)
        except (OSError, urllib.error.URLError, ET.ParseError) as exc:
            raise TallyError(f'Cannot read Tally on this computer, port {self.url.rsplit(":", 1)[1]}. Keep Tally open with HTTP server enabled. {exc}') from exc
        errors = [''.join(n.itertext()).strip() for tag in ('LINEERROR', 'ERRORMSG', 'ERROR', 'SVERROR') for n in result.iter(tag) if ''.join(n.itertext()).strip() not in ('','0')]
        if errors:
            raise TallyError('; '.join(errors))
        status = result.findtext('./HEADER/STATUS')
        if status is not None and status.strip() == '0':
            raise TallyError('Tally rejected the request. Check the company and HTTP configuration.')
        return result

    def companies(self):
        query=_envelope('BillBridgeCompanies', 'Company', 'Name,GUID')
        self._reference_filter_companies=set()
        if getattr(self,'_save_phase_name','')=='company_check':
            # Older Tally releases may not support regex. Enable narrowing only
            # after the current connection demonstrates the required semantics.
            probe=ET.fromstring(query)
            formula=(f'($$IsPatternMatch:("Ab-9/X_2" + "~"):"{_REFERENCE_WITH_END}")'
                     f' AND (NOT $$IsPatternMatch:("Ab 9" + "~"):"{_REFERENCE_WITH_END}")'
                     f' AND (NOT $$IsPatternMatch:("９" + "~"):"{_REFERENCE_WITH_END}")'
                     ' AND ("ab-09" = "AB-09") AND ($$StringLength:"AB-09" = 5)')
            ET.SubElement(probe.find('.//COLLECTION'),'COMPUTE').text='BillBridgeCanFilterIDs : '+formula
            try:
                root=self.request(ET.tostring(probe,encoding='utf-8'))
            except TallyError:
                root=self.request(query)
        else:
            root=self.request(query)
        collection=self.read_collection(root)
        self._company_guids={}
        for node in collection.findall('COMPANY'):
            name=_text(node,'NAME')or node.get('NAME','')
            if name:self._company_guids.setdefault(name,set()).add(_text(node,'GUID'))
            if name and _text(node,'BILLBRIDGECANFILTERIDS').casefold()=='yes':
                self._reference_filter_companies.add(name)
        return sorted(self._company_guids)

    def _posting_history_path(self,profile,db_path):
        """Use only an explicitly selected, live-company-bound history scope.

        Legacy history remains the conservative default. A copied or restored
        company may retain its GUID, so no scope is inferred automatically.
        """
        if 'posting_history_scope'not in profile:return Path(db_path)
        scope=profile['posting_history_scope'];company=profile['company']
        if not isinstance(scope,dict)or any(not isinstance(scope.get(key),str)or not scope[key].strip()for key in('id','label','company','company_guid')):
            raise TallyError('The selected company posting history is incomplete. Check its data selection before posting. Nothing was saved.')
        if not re.fullmatch(r'[0-9a-f]{32}',scope['id'])or scope['company']!=company:
            raise TallyError('The selected posting history belongs to another company or has an invalid identifier. Nothing was saved.')
        observed=getattr(self,'_company_guids',{}).get(company,set())
        if observed!={scope['company_guid']}:
            raise TallyError('The open Tally company does not uniquely match the selected posting history. Check the original/test data selection. Nothing was saved.')
        return Path(db_path).with_name('posting_history-'+scope['id']+'.sqlite3')

    @staticmethod
    def read_collection(root):
        collection=root.find('./BODY/DATA/COLLECTION')
        if root.tag!='ENVELOPE' or root.findtext('./HEADER/STATUS','').strip()!='1' or collection is None:
            raise TallyError('Tally did not return a successful collection export. No voucher will be sent.')
        return collection

    def existing_bills(self, company, kind, date):
        return self._read_existing_bills(company,kind,date)

    def _duplicate_candidates(self,company,draft):
        if (company in getattr(self,'_reference_filter_companies',())
                and getattr(self.existing_bills,'__func__',None) is TallyClient.existing_bills):
            condition=_candidate_filter(draft)
            if condition:
                return self._read_existing_bills(company,draft['kind'],draft['date'],condition)
        return self.existing_bills(company,draft['kind'],draft['date'])

    def _read_existing_bills(self,company,kind,date,candidate_filter=''):
        if kind not in ('Sales','Purchase','Receipt','Payment','Journal','Contra'):
            raise ValueError('Choose a supported voucher type.')
        day = dt.date.fromisoformat(date)
        first_year = day.year if day.month >= 4 else day.year - 1
        # Fiscal year is used so a duplicate is detected even if its day changes.
        formula = f'($Date >= $$Date:"1-Apr-{first_year}") AND ($Date <= $$Date:"31-Mar-{first_year+1}") AND (($VoucherTypeName = "{kind}") OR $$Is{kind}:$VoucherTypeName)'
        identity_fetch='Date,VoucherTypeName,PartyLedgerName,Reference,VoucherNumber,GUID,MasterID,IsCancelled,IsOptional,BillBridgeBaseType'
        filters=formula
        fetch=identity_fetch
        if candidate_filter:
            filters+=' AND '+candidate_filter
            fetch+=',AllLedgerEntries.LedgerName,AllLedgerEntries.Amount,LedgerEntries.LedgerName,LedgerEntries.Amount'
        root=self.request(_envelope('BillBridgeExistingBills','Voucher',fetch,company,filters,f'{first_year}0401',f'{first_year+1}0331',voucher_kind=kind))
        collection=self.read_collection(root)
        if any(node.tag!='VOUCHER' for node in collection):
            raise TallyError('Tally returned unexpected rows during duplicate checking. Check again before posting.')
        vouchers=collection.findall('VOUCHER')
        def active_unnumbered(voucher):
            return not(_text(voucher,'REFERENCE')or _text(voucher,'VOUCHERNUMBER'))and not any(_text(voucher,tag).casefold()in('yes','true','1')for tag in('ISCANCELLED','ISOPTIONAL'))
        unnumbered=[v for v in vouchers if active_unnumbered(v)]
        if any(not(v.findall('ALLLEDGERENTRIES.LIST')or v.findall('LEDGERENTRIES.LIST'))for v in unnumbered):
            # Numbered bills need only their identities. Read complete accounting
            # separately for every unnumbered candidate; none may disappear
            # between these reads or escape the independent candidate checks.
            full_fetch=identity_fetch+',AllLedgerEntries.LedgerName,AllLedgerEntries.Amount,LedgerEntries.LedgerName,LedgerEntries.Amount'
            details=self.read_collection(self.request(_envelope('BillBridgeUnnumberedBills','Voucher',full_fetch,company,
                formula+' AND ($$IsEmpty:$Reference) AND ($$IsEmpty:$VoucherNumber)',f'{first_year}0401',f'{first_year+1}0331',voucher_kind=kind))).findall('VOUCHER')
            def header(voucher):
                return tuple(_text(voucher,tag)for tag in('DATE','VOUCHERTYPENAME','PARTYLEDGERNAME','REFERENCE','VOUCHERNUMBER','GUID','MASTERID','ISCANCELLED','ISOPTIONAL','BILLBRIDGEBASETYPE'))+(voucher.get('VCHTYPE',''),)
            active_details=[v for v in details if active_unnumbered(v)]
            if any(not active_unnumbered(v)and not any(_text(v,t).casefold()in('yes','true','1')for t in('ISCANCELLED','ISOPTIONAL'))for v in details)or Counter(map(header,unnumbered))!=Counter(map(header,active_details)):
                raise TallyError('Unnumbered vouchers changed during duplicate checking. Check Tally again; no voucher was sent.')
            vouchers=[v for v in vouchers if not active_unnumbered(v)]+active_details
        bills = []
        for voucher in vouchers:
            flags=[]
            for tag in ('ISCANCELLED','ISOPTIONAL'):
                value=_text(voucher,tag).casefold()
                if value not in ('','yes','no','true','false','1','0'):raise TallyError('Tally returned an invalid voucher status during duplicate checking.')
                flags.append(value in ('yes','true','1'))
            raw_date = _text(voucher, 'DATE')
            if len(raw_date) == 8 and raw_date.isdigit():
                raw_date = f'{raw_date[:4]}-{raw_date[4:6]}-{raw_date[6:]}'
            try:bill_day=dt.date.fromisoformat(raw_date)
            except ValueError:raise TallyError('Tally returned an incomplete voucher during duplicate checking. No voucher will be sent.')
            actual_kind=_text(voucher, 'VOUCHERTYPENAME') or voucher.get('VCHTYPE','')
            if (actual_kind!=kind and _text(voucher,'BILLBRIDGEBASETYPE')!=kind) or not dt.date(first_year,4,1)<=bill_day<=dt.date(first_year+1,3,31):
                raise TallyError('Tally returned an unexpected voucher type or financial year during duplicate checking.')
            if any(flags):continue
            party=_text(voucher,'PARTYLEDGERNAME');reference=_text(voucher,'REFERENCE') or _text(voucher,'VOUCHERNUMBER')
            if kind in ('Sales','Purchase') and not party:
                raise TallyError('Tally returned an incomplete active voucher during duplicate checking. No voucher will be sent.')
            bill={'kind': kind,'actual_type':actual_kind, 'date': raw_date, 'party': party, 'reference': reference, 'voucher_number':_text(voucher,'VOUCHERNUMBER'),'master_id':_text(voucher,'MASTERID'),'guid':_text(voucher,'GUID')}
            if not reference:
                # A real unnumbered voucher is not an incomplete export when
                # its full balanced accounting is available. Preserve it for
                # an independent date/party/value candidate check at save time.
                all_nodes=voucher.findall('ALLLEDGERENTRIES.LIST')
                alias_nodes=voucher.findall('LEDGERENTRIES.LIST')
                if any(_text(n,'AMOUNT') and not _text(n,'LEDGERNAME') for n in all_nodes+alias_nodes):
                    raise TallyError('An unnumbered voucher has an amount without its ledger. No voucher will be sent.')
                nodes=[n for n in all_nodes if _text(n,'LEDGERNAME')]
                if not nodes:nodes=[n for n in alias_nodes if _text(n,'LEDGERNAME')]
                if not party or len(nodes)<2:
                    raise TallyError('Tally returned an incomplete active voucher during duplicate checking. No voucher will be sent.')
                values=[];party_amount=Decimal('0')
                for node in nodes:
                    raw=_text(node,'AMOUNT').replace(',','')
                    if len(raw)>100 or not re.fullmatch(r'[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)',raw):
                        raise TallyError('An unnumbered voucher has incomplete accounting. No voucher will be sent.')
                    value=Decimal(raw);values.append(value)
                    if _text(node,'LEDGERNAME')==party:party_amount+=value
                if sum(values,Decimal('0'))!=0 or not party_amount:
                    raise TallyError('An unnumbered voucher has incomplete accounting. No voucher will be sent.')
                bill['unnumbered_total']=format(abs(party_amount),'f')
                bill['unnumbered_entries']=[{'ledger':_text(n,'LEDGERNAME'),'amount':format(value,'f')} for n,value in zip(nodes,values)]
            bills.append(bill)
        return bills

    def sales_snapshot(self, company, date_from, date_to):
        return self._accounting_snapshot(company,date_from,date_to,'Sales')

    def purchase_snapshot(self, company, date_from, date_to):
        """Read purchase accounting values; never import or change vouchers."""
        return self._accounting_snapshot(company,date_from,date_to,'Purchase')

    def voucher_snapshot(self, company, date_from, date_to, voucher_type):
        """Read one voucher type without repeatedly fetching the masters."""
        return self._accounting_snapshot(company,date_from,date_to,voucher_type,include_masters=False)

    def prior_sales_for_refs(self,company,date_from,date_to,references):
        """Read complete accounting for candidate POS bills only, never for posting totals.

        Restrict only exact plain IDs. Keep ambiguous or blank fields for the
        same Python matching as the full export. Fall back on unfamiliar IDs,
        a large set, an unsupported filter, or a custom client.
        """
        refs=set(references)
        if (not refs or len(refs)>80 or getattr(self.voucher_snapshot,'__func__',None) is not TallyClient.voucher_snapshot
                or any(not isinstance(ref,str) or len(ref)>32 or not re.fullmatch(_SIMPLE_REFERENCE,ref) for ref in refs)):
            return self.voucher_snapshot(company,date_from,date_to,'Sales')
        terms=['(($$IsEmpty:$Reference) AND ($$IsEmpty:$VoucherNumber))']
        for field in ('$Reference','$VoucherNumber'):
            terms.append(f'(($$StringLength:{field} > 0) AND (NOT $$IsPatternMatch:({field} + "~"):"{_REFERENCE_WITH_END}"))')
            terms.extend(f'({field} = "{ref}")' for ref in sorted(refs))
        condition='('+' OR '.join(terms)+')'
        if len(condition)>6500:
            return self.voucher_snapshot(company,date_from,date_to,'Sales')
        try:
            return self._accounting_snapshot(company,date_from,date_to,'Sales',include_masters=False,_prior_filter=(condition,refs))
        except TallyError:
            # Older Tally versions may reject a long expression.
            return self.voucher_snapshot(company,date_from,date_to,'Sales')

    def _reference_voucher_snapshot(self,company,date_from,date_to,voucher_type,reference,master_id=''):
        """Locate identities first, then fetch accounting only for the exact ID.

        Identity comparisons stay in Python so Unicode and whitespace follow
        the same normalization as duplicate protection. Existing API subclasses
        can continue supplying their own complete voucher snapshots.
        """
        if getattr(self.voucher_snapshot,'__func__',None)is not TallyClient.voucher_snapshot:
            return self.voucher_snapshot(company,date_from,date_to,voucher_type)
        if re.fullmatch(r'[0-9]+',str(master_id)):
            return self._accounting_snapshot(company,date_from,date_to,voucher_type,include_masters=False,master_id=str(master_id))
        start,end=dt.date.fromisoformat(date_from),dt.date.fromisoformat(date_to)
        if start>end:raise ValueError('The sales period start must not follow its end.')
        months=('Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec')
        formula=f'($Date >= $$Date:"{start.day}-{months[start.month-1]}-{start.year}") AND ($Date <= $$Date:"{end.day}-{months[end.month-1]}-{end.year}") AND (($VoucherTypeName = "{voucher_type}") OR $$Is{voucher_type.replace(" ","")}:$VoucherTypeName)'
        fetch='Date,VoucherTypeName,VoucherNumber,Reference,PartyLedgerName,GUID,MasterID,IsCancelled,IsOptional,BillBridgeBaseType'
        root=self.request(_envelope('BillBridge'+voucher_type+'Snapshot','Voucher',fetch,company,formula,start.strftime('%Y%m%d'),end.strftime('%Y%m%d'),voucher_kind=voucher_type))
        vouchers=self.read_collection(root).findall('VOUCHER');found=[]
        for voucher in vouchers:
            raw=_text(voucher,'DATE')
            if re.fullmatch(r'[0-9]{8}',raw):raw=f'{raw[:4]}-{raw[4:6]}-{raw[6:]}'
            try:day=dt.date.fromisoformat(raw)
            except ValueError as error:raise TallyError('Tally returned an invalid voucher date during identity checking.')from error
            actual=_text(voucher,'VOUCHERTYPENAME')or voucher.get('VCHTYPE','')
            if not start<=day<=end or(actual!=voucher_type and _text(voucher,'BILLBRIDGEBASETYPE')!=voucher_type):
                raise TallyError('Tally returned an unexpected voucher period or type during identity checking.')
            flags=[_text(voucher,tag).casefold()for tag in('ISCANCELLED','ISOPTIONAL')]
            if any(flag not in('','yes','no','true','false','1','0')for flag in flags):raise TallyError('Tally returned an invalid voucher status during identity checking.')
            if any(flag in('yes','true','1')for flag in flags):continue
            if _normal(reference)in{_normal(_text(voucher,'REFERENCE')),_normal(_text(voucher,'VOUCHERNUMBER'))}:found.append(voucher)
        if len(found)!=1:
            raise TallyError('The linked Sales is missing or repeated. Check its existing voucher before posting further entries.')
        complete=all(v.findall('ALLLEDGERENTRIES.LIST')or v.findall('LEDGERENTRIES.LIST')or any(_text(v,t).casefold()in('yes','true','1')for t in('ISCANCELLED','ISOPTIONAL'))for v in vouchers)
        if complete:return self._accounting_snapshot(company,date_from,date_to,voucher_type,include_masters=False,_export_root=root)
        selected_id=_text(found[0],'MASTERID')
        if re.fullmatch(r'[0-9]+',selected_id):
            return self._accounting_snapshot(company,date_from,date_to,voucher_type,include_masters=False,master_id=selected_id)
        # Older Tally versions/custom clients may omit the master ID. Reuse a
        # complete response when supplied; otherwise retain the full read.
        return self._accounting_snapshot(company,date_from,date_to,voucher_type,include_masters=False)

    def _accounting_snapshot(self, company, date_from, date_to, voucher_type, include_masters=True,master_id='',_export_root=None,_prior_filter=''):
        """Read accounting sales and ledger/group classification for a period.

        All three requests are collection exports. No import, master creation,
        alteration or local posting-history write is performed. Dates are
        inclusive ISO dates; malformed or unexpected source data fails the
        snapshot instead of producing a partially plausible reconciliation.
        Signed amounts are preserved as decimal strings: debit is negative.
        """
        if not isinstance(company, str) or not company.strip():
            raise ValueError('Choose the exact Tally company before checking sales.')

        def day(value):
            if not isinstance(value, str) or not re.fullmatch(r'[0-9]{4}-[0-9]{2}-[0-9]{2}', value):
                raise ValueError('Use period dates in YYYY-MM-DD format.')
            return dt.date.fromisoformat(value)

        start, end = day(date_from), day(date_to)
        if start > end:
            raise ValueError('The sales period start must not follow its end.')
        months = ('Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec')
        start_formula = f'{start.day}-{months[start.month-1]}-{start.year}'
        end_formula = f'{end.day}-{months[end.month-1]}-{end.year}'
        if voucher_type not in ('Sales','Purchase','Receipt','Payment','Journal','Contra','Credit Note'):raise ValueError('Unsupported accounting voucher type.')
        function_name=voucher_type.replace(' ','')
        formula = f'($Date >= $$Date:"{start_formula}") AND ($Date <= $$Date:"{end_formula}") AND (($VoucherTypeName = "{voucher_type}") OR $$Is{function_name}:$VoucherTypeName)'
        if _prior_filter:
            if voucher_type!='Sales' or include_masters or master_id or _export_root is not None:
                raise ValueError('Prior-reference filtering is only available for separate Sales evidence.')
            extra_filter, prior_refs = _prior_filter
            formula+=' AND '+extra_filter
            # Asking for GST attributes on thousands of unrelated sales makes
            # Tally calculate taxes even for records its own filter discards.
            identities='Date,VoucherTypeName,VoucherNumber,Reference,MasterID,BillBridgeBaseType'
            head=self.request(_envelope('BillBridgeSalesSnapshot','Voucher',identities,company,formula,
                                        start.strftime('%Y%m%d'),end.strftime('%Y%m%d'),voucher_kind='Sales'))
            possible=[]
            for row in self.read_collection(head).findall('VOUCHER'):
                raw=_text(row,'DATE')
                if re.fullmatch(r'[0-9]{8}',raw):raw=raw[:4]+'-'+raw[4:6]+'-'+raw[6:]
                kind=_text(row,'VOUCHERTYPENAME') or row.get('VCHTYPE','')
                if not start<=day(raw)<=end or (kind!='Sales' and _text(row,'BILLBRIDGEBASETYPE')!='Sales'):
                    raise ValueError('Unexpected voucher date or type in earlier sales.')
                if any(len(row.findall(field))>1 for field in ('REFERENCE','VOUCHERNUMBER')):
                    raise TallyError('Repeated reference fields on earlier sales.')
                ids={_text(row,'REFERENCE'),_text(row,'VOUCHERNUMBER')}-{''}
                if prior_refs & ids:
                    possible.append((raw,_text(row,'REFERENCE'),_text(row,'VOUCHERNUMBER'),_text(row,'MASTERID')))
            if not possible:
                return dict(company=company,date_from=date_from,date_to=date_to,vouchers=[],
                            exported_at=dt.datetime.now(dt.timezone.utc).isoformat())
        if master_id:
            if not re.fullmatch(r'[0-9]+',str(master_id)):raise ValueError('Use an exact numeric voucher ID.')
            formula+=' AND ($MasterID = '+str(master_id)+')'
        from einvoice_details import DISPATCH_FIELDS
        fetch = 'Date,VoucherTypeName,VoucherNumber,Reference,PartyLedgerName,PartyGSTIN,PlaceOfSupply,PartyName,StateName,CountryofResidence,Address.*,BasicBuyerAddress.*,DispatchFromName,DispatchFromStateName,DispatchFromPlace,DispatchFromPincode,DispatchFromAddress.*,PartyPincode,BasicBuyerPincode,Pincode,BillToPlace,IRN,GUID,MasterID,IsCancelled,IsOptional,AllLedgerEntries.LedgerName,AllLedgerEntries.Amount,LedgerEntries.LedgerName,LedgerEntries.Amount,BillBridgeBaseType,GSTRegistrationType,VATDealerType,PersistedView,IsInvoice,IsCommonParty,VchGSTStatusIsIncluded,VchGSTStatusIsUncertain,VchGSTStatusIsExcluded,Narration,OriginalVchNumber,OriginalVchDate'
        root = _export_root if _export_root is not None else self.request(_envelope('BillBridge'+voucher_type+'Snapshot', 'Voucher', fetch, company, formula, start.strftime('%Y%m%d'), end.strftime('%Y%m%d'),voucher_kind=voucher_type))
        voucher_collection = self.read_collection(root)
        vouchers = []

        def amount(value):
            raw = value.strip().replace(',', '')
            if len(raw) > 100 or not re.fullmatch(r'[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)', raw):
                raise TallyError('Tally returned a missing or invalid ledger amount. Sales checking stopped without changing any entries.')
            try:
                number = Decimal(raw)
            except InvalidOperation as error:
                raise TallyError('Tally returned an invalid ledger amount.') from error
            if not number.is_finite():
                raise TallyError('Tally returned a non-finite ledger amount.')
            return format(number, 'f')

        for voucher in voucher_collection.findall('VOUCHER'):
            kind = _text(voucher, 'VOUCHERTYPENAME') or voucher.get('VCHTYPE', '')
            raw_date = _text(voucher, 'DATE')
            if re.fullmatch(r'[0-9]{8}', raw_date):
                raw_date = f'{raw_date[:4]}-{raw_date[4:6]}-{raw_date[6:]}'
            try:
                voucher_day = day(raw_date)
            except ValueError as error:
                raise TallyError('Tally returned a missing or invalid voucher date. Sales checking stopped.') from error
            if (kind != voucher_type and _text(voucher,'BILLBRIDGEBASETYPE')!=voucher_type) or not start <= voucher_day <= end:
                raise TallyError('Tally returned a voucher outside the requested sales period or type. Sales checking stopped.')
            if master_id and _text(voucher,'MASTERID')!=str(master_id):
                raise TallyError('Tally returned another voucher ID during targeted accounting checking.')
            def flag(tag):
                value = _text(voucher, tag).casefold()
                if value not in ('', 'yes', 'no', 'true', 'false', '1', '0'):
                    raise TallyError('Tally returned an invalid voucher status. Sales checking stopped.')
                return value in ('yes', 'true', '1')
            cancelled, optional = flag('ISCANCELLED'), flag('ISOPTIONAL')
            # Tally can export the same accounting collection through both
            # aliases. Choose the complete alias once, never concatenate them.
            def accounting_nodes(alias):
                nodes = voucher.findall(alias)
                if any(_text(node, 'AMOUNT') and not _text(node, 'LEDGERNAME') for node in nodes):
                    raise TallyError('Tally returned an accounting amount without its ledger name. Sales checking stopped.')
                return [node for node in nodes if _text(node, 'LEDGERNAME')]
            all_entries = accounting_nodes('ALLLEDGERENTRIES.LIST')
            ledger_entries = accounting_nodes('LEDGERENTRIES.LIST')
            selected = all_entries or ledger_entries
            if not selected and not (cancelled or optional):
                raise TallyError('Tally returned an active sales voucher without accounting lines. Sales checking stopped.')
            entries = [{'ledger': _text(node, 'LEDGERNAME'), 'amount': amount(_text(node, 'AMOUNT'))} for node in selected]
            original_day=_text(voucher,'ORIGINALVCHDATE')
            if re.fullmatch(r'[0-9]{8}',original_day):original_day=f'{original_day[:4]}-{original_day[4:6]}-{original_day[6:]}'
            if original_day:
                try:original_day=day(original_day).isoformat()
                except ValueError as error:raise TallyError('Tally returned an invalid original invoice date. Sales checking stopped.')from error
            vouchers.append({'kind': voucher_type,'actual_type':kind, 'date': voucher_day.isoformat(), 'voucher_number': _text(voucher, 'VOUCHERNUMBER'),
                             'reference': _text(voucher, 'REFERENCE'), 'party': _text(voucher, 'PARTYLEDGERNAME'),
                             'party_gstin': _text(voucher, 'PARTYGSTIN'),'place_of_supply':_text(voucher,'PLACEOFSUPPLY'), 'cancelled': cancelled, 'optional': optional,
                             'gst_registration_type':_text(voucher,'GSTREGISTRATIONTYPE'),'vat_dealer_type':_text(voucher,'VATDEALERTYPE'),'persisted_view':_text(voucher,'PERSISTEDVIEW'),'is_common_party':_text(voucher,'ISCOMMONPARTY').casefold()=='yes',
                             'buyer_name':_text(voucher,'PARTYNAME'),'buyer_state':_text(voucher,'STATENAME'),'buyer_country':_text(voucher,'COUNTRYOFRESIDENCE'),'irn':_text(voucher,'IRN'),
                             **{'dispatch_' + key: _text(voucher, tag) for key, tag in DISPATCH_FIELDS.items()},
                             'dispatch_address':[line.strip() for n in voucher.findall('DISPATCHFROMADDRESS.LIST/DISPATCHFROMADDRESS') for line in (n.text or '').splitlines() if line.strip()],
                             'buyer_address':[n.text.strip()for n in voucher.findall('BASICBUYERADDRESS.LIST/BASICBUYERADDRESS')if(n.text or'').strip()],
                             'billing_address':[n.text.strip()for n in voucher.findall('ADDRESS.LIST/ADDRESS')if(n.text or'').strip()],
                             'bill_to_place':_text(voucher,'BILLTOPLACE'),
                             'buyer_pincode':_text(voucher,'PARTYPINCODE')or _text(voucher,'BASICBUYERPINCODE')or _text(voucher,'PINCODE'),
                             'is_invoice':flag('ISINVOICE') if _text(voucher,'ISINVOICE') else None,
                             'gst_included':flag('VCHGSTSTATUSISINCLUDED') if _text(voucher,'VCHGSTSTATUSISINCLUDED') else None,
                             'gst_uncertain':flag('VCHGSTSTATUSISUNCERTAIN') if _text(voucher,'VCHGSTSTATUSISUNCERTAIN') else None,
                             'gst_excluded':flag('VCHGSTSTATUSISEXCLUDED') if _text(voucher,'VCHGSTSTATUSISEXCLUDED') else None,
                             'guid': _text(voucher, 'GUID'), 'master_id': _text(voucher, 'MASTERID'), 'entries': entries,
                             'narration':_text(voucher,'NARRATION'), 'original_reference':_text(voucher,'ORIGINALVCHNUMBER'),'original_date':original_day})

        if _prior_filter:
            verified=[(v['date'],v['reference'],v['voucher_number'],v['master_id']) for v in vouchers
                      if {v['reference'],v['voucher_number']} & prior_refs]
            if Counter(verified)!=Counter(possible):
                raise TallyError('Earlier sales changed during checking. Read complete evidence again.')
        if not include_masters:
            return {'company':company,'date_from':start.isoformat(),'date_to':end.isoformat(),
                    'exported_at':dt.datetime.now(dt.timezone.utc).isoformat(),'vouchers':vouchers}
        ledger_root = self.request(_envelope('BillBridgeLedgerSnapshot', 'Ledger', 'Name,Parent,TaxType,GSTDutyHead', company))
        ledgers = []
        for ledger in self.read_collection(ledger_root).findall('LEDGER'):
            name = _text(ledger, 'NAME') or ledger.get('NAME', '').strip()
            if not name:
                raise TallyError('Tally returned a ledger without its name. Sales checking stopped.')
            ledgers.append({'name': name, 'parent': _text(ledger, 'PARENT'), 'tax_type': _text(ledger, 'TAXTYPE'), 'duty_head': _text(ledger, 'GSTDUTYHEAD')})
        group_root = self.request(_envelope('BillBridgeGroupSnapshot', 'Group', 'Name,Parent', company))
        groups = []
        for group in self.read_collection(group_root).findall('GROUP'):
            name = _text(group, 'NAME') or group.get('NAME', '').strip()
            if not name:
                raise TallyError('Tally returned a group without its name. Sales checking stopped.')
            groups.append({'name': name, 'parent': _text(group, 'PARENT')})
        return {'company': company, 'date_from': start.isoformat(), 'date_to': end.isoformat(),
                'exported_at': dt.datetime.now(dt.timezone.utc).isoformat(), 'vouchers': vouchers, 'ledgers': ledgers, 'groups': groups}

    def _check_current_invoice_hold(self, draft, profile, db_path):
        """A newer saved hold overrides the settings copied into an old preview."""
        if not isinstance(draft,dict)or draft.get('kind') not in ('Sales','Receipt','Journal'):
            return
        linked=draft.get('kind')=='Receipt' or draft.get('journal_purpose')=='Room advance adjustment'
        sale=draft.get('linked_sales_draft',{}) if linked else draft
        if not isinstance(sale,dict):sale={}
        proof=next((obj[key]for obj in(draft,sale)for key in('xml_hotel_proof','xml_credit_proof','xml_payment_proof','invoice_hold_source')
                    if isinstance(obj.get(key),dict)and obj[key].get('gstr_sha256')),None)
        if not isinstance(proof,dict)or not proof.get('gstr_sha256'):
            return
        reference=draft.get('linked_sales_reference')if linked else draft.get('reference')
        day=draft.get('linked_sales_date')if linked else draft.get('date')
        marker=draft.get('invoice_hold_source')or sale.get('invoice_hold_source')
        if marker:
            try:
                valid=isinstance(marker,dict)and marker.get('reference')==reference and marker.get('date')==day
                valid=valid and hashlib.sha256(Path(marker['gstr_path']).read_bytes()).hexdigest()==marker['gstr_sha256']
                if not valid:raise ValueError('Source or invoice identity changed.')
            except (OSError,ValueError,TypeError,KeyError)as error:
                raise TallyError('The Sales source changed after preparation. Attach the current GSTR Excel and check again. Nothing was saved.')from error
        settings=Path(db_path).parent/'excel_mappings.json'
        try:
            data=json.loads(settings.read_text(encoding='utf-8'))
        except FileNotFoundError:
            return
        except (OSError,ValueError)as error:
            raise TallyError('Cannot check the latest pending bill decisions. Reopen BillBridge and check the batch before saving. Nothing was saved.')from error
        if not isinstance(data,dict)or not isinstance(data.get(profile['company'],{}),dict):
            raise TallyError('Cannot check the latest pending bill decisions. Review the saved company settings before saving. Nothing was saved.')
        holds=data.get(profile['company'],{}).get('invoice_holds',{})
        if not isinstance(holds,dict):
            raise TallyError('Cannot check the latest pending bill decisions. Review the saved company settings before saving. Nothing was saved.')
        hold=holds.get(reference,{})
        if isinstance(hold,dict)and hold.get('date')==day and hold.get('gstr_sha256')==proof['gstr_sha256']:
            raise TallyError('Pending by your choice: '+str(hold.get('reason','Review this invoice before posting.'))+' Nothing was saved.')

    def _save_phase(self,name):
        """Record local stage duration without changing any save result fields."""
        now=perf_counter()
        previous=getattr(self,'_save_phase_name','')
        if previous:
            elapsed=now-self._save_phase_started
            self.last_save_timings[previous]=round(self.last_save_timings.get(previous,0)+elapsed,4)
        self._save_phase_name=name;self._save_phase_started=now

    def save(self,draft,profile,db_path):
        started=perf_counter();self.last_save_timings={}
        self._save_phase_name='';self._save_phase_started=started
        self._save_phase('source_validation')
        try:return self._save_once(draft,profile,db_path)
        finally:
            self._save_phase('')
            self.last_save_timings['total_seconds']=round(perf_counter()-started,4)

    def _save_once(self, draft, profile, db_path):
        # Validate and prepare first. There is no automatic posting after OCR.
        self._check_current_invoice_hold(draft,profile,db_path)
        self._check_current_einvoice_settings(profile,db_path)
        payload = build_xml(draft, profile)
        company = profile['company']
        self._save_phase('company_check')
        if company not in self.companies():
            raise TallyError(f'Open the exact company in Tally first: {company}')
        from sales_tax_policy import check_live_masters, MODE
        if draft.get('kind')=='Sales'and draft.get('verify_gst_after_save')and profile.get('sales_tax_policy',{}).get('mode')==MODE and not draft.get('tally_tax_proof')and not draft.get('reviewed_bill_plan'):
            raise TallyError('Prepare this Sales in Post to Tally again so its tax follows the selected Tally calculation. Nothing was sent.')
        self._save_phase('live_tax_check')
        check_live_masters(draft,profile,self)
        if draft.get('reviewed_bill_plan'):
            from reviewed_bill_plan import check_masters
            check_masters(draft,profile,self)
        self._save_phase('live_buyer_check')
        self.check_party_gst(draft,profile)
        self._save_phase('duplicate_check')
        db_path=self._posting_history_path(profile,db_path)
        identity = fingerprint(draft, company)
        reversed_pos=self.check_pos_reversals(draft,company)if draft.get('pos_reversal_proof')is not None else{}
        for bill in self._duplicate_candidates(company,draft):
            if draft['kind']=='Sales' and {_normal(v)for v in draft.get('consolidated_pos_references',[])} & {_normal(bill.get('reference','')),_normal(bill.get('voucher_number',''))}:
                matched=[old for ref,old in reversed_pos.items()if _normal(ref)in{_normal(bill.get('reference','')),_normal(bill.get('voucher_number',''))}]
                def aliases(value):return {_normal(value.get(key,''))for key in('reference','voucher_number')}-{''}
                if len(matched)!=1 or any(str(bill.get(key,''))!=str(matched[0].get(key,''))for key in('master_id','guid','date','party'))or aliases(bill)!=aliases(matched[0]):
                    raise DuplicateBillError('An original room-charge POS bill already exists in Tally without a current, exact full Credit Note reversal. Review its accounting before consolidating this hotel Sales. Nothing was saved.')
            if 'unnumbered_total' in bill:
                same_total=Decimal(bill['unnumbered_total'])==Decimal(draft['total'])
                old_lines={};new_lines={}
                for entry in bill['unnumbered_entries']:
                    if entry['ledger']!=bill['party']:old_lines[entry['ledger']]=old_lines.get(entry['ledger'],Decimal('0'))+Decimal(entry['amount'])
                for entry in draft['entries']:
                    if not entry.get('is_party',entry['ledger']==draft.get('party')):
                        new_lines[entry['ledger']]=new_lines.get(entry['ledger'],Decimal('0'))+Decimal(entry.get('credit') or '0')-Decimal(entry.get('debit') or '0')
                same_accounting={k:v for k,v in old_lines.items() if v}=={k:v for k,v in new_lines.items() if v}
                # Amount alone is common across unrelated bills. Different
                # dates, parties and counter-entry accounts rule that match out.
                same_party=bill['party'].strip().casefold()==draft.get('party','').strip().casefold()
                if bill['date']==draft['date'] or (same_total and (same_party or same_accounting)):
                    raise TallyError('An unnumbered existing voucher might match this bill by date, party or accounting. Check it in Tally before saving; no voucher was sent.')
                continue
            if draft['kind'] in ('Journal','Receipt') and draft['reference'].strip().casefold() in {
                    str(bill.get('reference') or '').strip().casefold(),
                    str(bill.get('voucher_number') or '').strip().casefold()}:
                raise DuplicateBillError('This '+('Journal' if draft['kind']=='Journal' else 'Receipt')+' reference already exists in Tally for this financial year. Nothing was saved.')
            if bill['date'] and fingerprint(bill, company) == identity:
                raise DuplicateBillError('This bill reference already exists in Tally for this party and financial year. Nothing was saved.')
            if draft['kind']=='Sales' and draft.get('voucher_number','').strip() and _normal(bill.get('voucher_number',''))==_normal(draft['voucher_number']):
                raise DuplicateBillError('This sales invoice number already exists in Tally for this financial year, even if its payment ledger differs. Nothing was saved.')
            if draft['kind']=='Sales' and _normal(draft['reference'])in{_normal(bill.get('reference','')),_normal(bill.get('voucher_number',''))}:
                raise DuplicateBillError('This Sales invoice reference already exists in Tally for this financial year, even if its buyer differs. Nothing was saved.')
        self._save_phase('linked_entry_check')
        if draft.get('checkout_pair'):
            from checkout_allocation import live_guard
            live_guard(self,company,draft)
        is_advance = draft['kind']=='Receipt' and draft.get('receipt_purpose')=='Room advance'
        if draft['kind']=='Receipt':
            if is_advance:self.check_advance_receipt(draft,company)
            else:self.check_linked_sales(draft,company)
        if draft['kind']=='Journal' and draft.get('journal_purpose')=='Room advance adjustment':
            self.check_linked_sales(draft,company)
        self._save_phase('durable_history')
        db = sqlite3.connect(str(db_path))
        try:
            db.execute('CREATE TABLE IF NOT EXISTS posted (identity TEXT PRIMARY KEY, status TEXT NOT NULL, updated TEXT NOT NULL, details TEXT)')
            db.execute('BEGIN IMMEDIATE')
            old = db.execute('SELECT status FROM posted WHERE identity=?', (identity,)).fetchone()
            if old and old[0] in ('sending', 'uncertain', 'posted'):
                raise TallyError('This bill was already sent, or a previous save has an uncertain result. Check Tally before trying again.')
            # Network reads and a history lock can take time. A hold saved
            # during those checks must still stop this previously ready bill.
            self._check_current_invoice_hold(draft,profile,db_path)
            self._check_current_einvoice_settings(profile,db_path)
            details={'company':company,'kind':draft['kind'],'reference':draft['reference']}
            if 'posting_history_scope'in profile:details['posting_history_scope']=dict(profile['posting_history_scope'])
            db.execute('INSERT OR REPLACE INTO posted VALUES (?,?,?,?)', (identity, 'sending', dt.datetime.now(dt.timezone.utc).isoformat(), json.dumps(details)))
            db.commit()
            try:
                self._save_phase('tally_create_request')
                root = self.request(payload)
                self._save_phase('saved_entry_verification')
                values = {tag: int(root.findtext('.//' + tag) or '0') for tag in ('CREATED', 'ALTERED', 'ERRORS', 'DELETED', 'EXCEPTIONS')}
                if values['CREATED'] != 1 or any(values[k] for k in ('ALTERED', 'ERRORS', 'DELETED', 'EXCEPTIONS')):
                    raise TallyError('Tally did not confirm exactly one new voucher. Check Tally before retrying.')
                verification = self.verify_advance_receipt(draft,company,root.findtext('.//LASTVCHID') or '') if is_advance else {}
                if draft.get('journal_purpose')=='Room advance adjustment':
                    verification=self.verify_advance_adjustment(draft,company,root.findtext('.//LASTVCHID')or'')
            except Exception:
                # A timeout may happen after Tally has saved; never retry blindly.
                db.execute('UPDATE posted SET status=? WHERE identity=?', ('uncertain', identity))
                db.commit()
                raise
            db.execute('UPDATE posted SET status=? WHERE identity=?', ('posted', identity))
            db.commit()
            result={'created': 1, 'last_voucher_id': root.findtext('.//LASTVCHID') or ''}
            result.update(verification)
            from einvoice_details import buyer_for
            if draft['kind']=='Sales' and (draft.get('verify_gst_after_save') is True or buyer_for(draft,profile) is not None):
                # CREATED proves the ledger entry exists, not that GST is
                # complete. A failed verification never permits a blind resend.
                try:
                    verification=self.verify_sales_gst(draft,company,result['last_voucher_id'],profile=profile)
                    result.update(verification)
                except Exception as error:
                    result.update(gst_verified=False,verification_warnings=['Saved, but the GST status could not be verified: '+str(error)])
            return result
        finally:
            db.close()

    @staticmethod
    def _check_current_einvoice_settings(profile,db_path):
        """Stop a stale batch if another window changed the persisted policy."""
        from einvoice_details import KEY
        path=Path(db_path).parent/'profile.json'
        if not path.is_file():return
        try:
            saved=json.loads(path.read_text(encoding='utf-8'))
            if (KEY in saved or KEY in profile) and (saved.get('company')!=profile.get('company')or saved.get(KEY)!=profile.get(KEY)):
                raise TallyError('e-Invoice details changed after preparation. Review the new billing details and prepare again. Nothing was sent.')
        except (OSError,ValueError,TypeError,AttributeError)as error:
            raise TallyError('The saved e-Invoice settings could not be checked. Prepare again before posting. Nothing was sent.')from error

    def check_pos_reversals(self,draft,company):
        """Freshly prove only the original POS identities claimed by this draft.

        Prior Sales are never removed from the financial-year duplicate query.
        A valid reversal permits an exception for that exact existing identity
        only; the checkout invoice and all other duplicate checks still apply.
        """
        from pos_reversals import reversal_for
        try:
            proof=draft['pos_reversal_proof']
            if draft.get('kind')!='Sales'or not isinstance(proof,dict)or proof.get('company')!=company:
                raise ValueError('The restaurant reversal proof belongs to another company or voucher type.')
            reversals=proof.get('reversals');mappings=proof.get('mappings')
            linked=draft.get('consolidated_pos_references')
            if not isinstance(reversals,dict)or not reversals or not isinstance(mappings,dict)or not isinstance(linked,list):
                raise ValueError('The restaurant reversal proof is incomplete.')
            if any(not isinstance(ref,str)or not ref or ref not in linked for ref in reversals):
                raise ValueError('A reversed restaurant bill is not linked to this checkout.')
            if len({_normal(ref)for ref in reversals})!=len(reversals):
                raise ValueError('A reversed restaurant reference is repeated.')
            checkout=dt.date.fromisoformat(draft['date'])
            originals=[]
            for ref,stored in reversals.items():
                if not isinstance(stored,dict)or not isinstance(stored.get('original_sale'),dict)or not isinstance(stored.get('credit_note'),dict):
                    raise ValueError('The restaurant reversal proof is incomplete.')
                original=stored['original_sale'];originals.append(original)
                if not re.fullmatch(r'[0-9]+',str(original.get('master_id','')))or not str(original.get('guid','')).strip():
                    raise ValueError('The original restaurant Sales identity is incomplete.')
                if _normal(ref)not in{_normal(original.get('reference','')),_normal(original.get('voucher_number',''))}:
                    raise ValueError('The original restaurant Sales reference changed.')
                if dt.date.fromisoformat(original['date'])>checkout:
                    raise ValueError('The original restaurant Sales date follows the checkout.')
            start=min(dt.date.fromisoformat(v['date'])for v in originals).isoformat()
            sales=self.voucher_snapshot(company,start,checkout.isoformat(),'Sales')
            credits=self.voucher_snapshot(company,start,checkout.isoformat(),'Credit Note')
            if sales.get('company')!=company or credits.get('company')!=company:
                raise ValueError('The live restaurant reversal check belongs to another company.')
            result={}
            for ref,stored in reversals.items():
                live=reversal_for(ref,checkout.isoformat(),sales,credits,mappings)
                if live is None or live!=stored:
                    raise ValueError('The original restaurant Sales or its Credit Note changed after review: '+ref)
                result[ref]=live['original_sale']
            return result
        except (ValueError,KeyError,TypeError,ArithmeticError)as error:
            raise TallyError('Cannot confirm the original restaurant Sales and full Credit Note reversal. Prepare this checkout again. Nothing was saved. '+str(error))from error

    def check_advance_receipt(self,draft,company):
        """Block originals already present under any supported voucher type."""
        from sales_receipts import accounting_amounts
        day=dt.date.fromisoformat(draft['date'])
        first=day.year if day.month>=4 else day.year-1
        names={draft['reference'].strip().casefold(),draft['advance_source']['reference'].strip().casefold()}
        expected=accounting_amounts(draft['entries'])
        for kind in ('Sales','Receipt','Journal','Contra','Payment','Purchase','Credit Note'):
            snapshot=self.voucher_snapshot(company,f'{first}-04-01',f'{first+1}-03-31',kind)
            for voucher in snapshot['vouchers']:
                if voucher['cancelled'] or voucher['optional']:continue
                refs={voucher['reference'].strip().casefold(),voucher['voucher_number'].strip().casefold()}
                same_accounting=accounting_amounts(voucher['entries'],True)==expected
                same_date=voucher['date']==draft['date']
                if names & refs:
                    if same_date and same_accounting:
                        raise DuplicateBillError('This original room advance already exists in Tally under '+kind+'. No additional Receipt was saved.')
                    raise TallyError('This original room advance reference already exists with different accounting or date. Check Tally before saving.')
                if same_date and same_accounting:
                    raise TallyError('An existing '+kind+' has the same date and complete room advance accounting under another reference. Check it before saving to avoid a duplicate.')

    def verify_advance_receipt(self,draft,company,master_id=''):
        """A confirmed import must retain the approved accounting exactly."""
        from sales_receipts import accounting_amounts
        rows=self.voucher_snapshot(company,draft['date'],draft['date'],'Receipt')['vouchers']
        reference=draft['reference'].strip().casefold()
        found=[v for v in rows if not v['cancelled'] and not v['optional'] and reference in {v['reference'].strip().casefold(),v['voucher_number'].strip().casefold()}]
        if len(found)!=1:
            raise TallyError('The saved advance Receipt could not be identified uniquely. Check Tally; do not send it again.')
        voucher=found[0]
        if not master_id or voucher.get('master_id','').strip()!=str(master_id).strip():
            raise TallyError('The saved advance Receipt ID could not be confirmed. Check Tally; do not send it again.')
        if accounting_amounts(voucher['entries'],True)!=accounting_amounts(draft['entries']):
            raise TallyError('Saved advance accounting differs from the approved source. Check this Receipt in Tally; do not send it again.')
        # Tally may display the receiving cash/bank ledger as the Receipt's
        # header party. The complete signed accounting above is authoritative.
        allowed_parties={draft['party'],*draft.get('receipt_payment_ledgers',[])}
        if voucher.get('party') not in allowed_parties or voucher.get('persisted_view')!='Accounting Voucher View' or voucher.get('is_invoice') is not False:
            raise TallyError('Saved advance Receipt details differ from the approved entry. Check Tally; do not send it again.')
        return {'accounting_verified':True,'guid':voucher.get('guid','')}

    def verify_advance_adjustment(self,draft,company,master_id=''):
        """Confirm the exact Journal before declaring its advance applied."""
        from sales_receipts import accounting_amounts
        rows=self.voucher_snapshot(company,draft['date'],draft['date'],'Journal')['vouchers']
        reference=draft['reference'].strip().casefold()
        found=[v for v in rows if not v['cancelled']and not v['optional']and reference in{v['reference'].strip().casefold(),v['voucher_number'].strip().casefold()}]
        if len(found)!=1 or found[0]['date']!=draft['date']or(master_id and found[0].get('master_id')!=str(master_id))or accounting_amounts(found[0]['entries'],True)!=accounting_amounts(draft['entries']):
            raise TallyError('The advance Journal could not be confirmed exactly. Check its existing voucher before retrying.')
        return {'advance_adjustment_verified':True}

    def check_linked_sales(self, draft, company):
        """A Receipt never posts until its exact clearing Sales exists."""
        day=dt.date.fromisoformat(draft['linked_sales_date'])
        first=day.year if day.month>=4 else day.year-1
        snapshot=self._reference_voucher_snapshot(company,f'{first}-04-01',f'{first+1}-03-31','Sales',draft['linked_sales_reference'])
        reference=_normal(draft['linked_sales_reference'])
        found=[v for v in snapshot['vouchers'] if not v['cancelled'] and not v['optional'] and reference in {_normal(v['reference']),_normal(v['voucher_number'])}]
        if len(found)!=1 or found[0]['date']!=draft['linked_sales_date']:
            raise TallyError('The linked Sales is missing, repeated or dated differently. Save and verify its Sales voucher before the Receipt or advance Journal.')
        def amounts(entries, exported=False):
            values={}
            for row in entries:
                value=Decimal(row['amount']) if exported else Decimal(row.get('credit') or '0')-Decimal(row.get('debit') or '0')
                values[row['ledger']]=values.get(row['ledger'],Decimal('0'))+value
            return {k:v for k,v in values.items() if v}
        if amounts(found[0]['entries'],True)!=amounts(draft['linked_sales_draft']['entries']):
            raise TallyError('The linked Sales accounting differs. Check Tally before creating its Receipt or advance Journal.')

    def check_party_gst(self,draft,profile):
        from customer_ledgers import effective_party_gst,party_gst_settings,validate_party_gst
        if draft.get('kind')=='Receipt' and draft.get('linked_sales_draft',{}).get('common_party_pos_proof'):
            draft=draft['linked_sales_draft']
        if draft.get('kind')!='Sales'or not draft.get('verify_gst_after_save'):return
        party=draft['party'];expected=effective_party_gst(profile,party,draft['date'])
        if expected is None:return
        guid=profile['party_gst_settings'][party]['guid']
        formula='$GUID = "'+guid+'"'if re.fullmatch(r'[A-Za-z0-9-]+',guid)else''
        root=self.request(_envelope('BillBridgeBuyerGSTMaster','Ledger','Name,GUID,Parent,IsCommonParty,GSTRegistrationType,PartyGSTIN,LEDGSTREGDETAILS.*',profile['company'],formula))
        rows=[n for n in self.read_collection(root).findall('LEDGER')if (_text(n,'NAME')or n.get('NAME',''))==party]
        if len(rows)!=1:raise TallyError('The buyer ledger could not be confirmed. Refresh Tally customers before saving. Nothing was sent.')
        current={'party_gst_settings':{party:party_gst_settings(rows[0])}}
        actual=effective_party_gst(current,party,draft['date'])
        if actual!=expected or (guid and _text(rows[0],'GUID')!=guid):
            raise TallyError('The Tally buyer GST or Common party setting changed. Prepare posting again. Nothing was sent.')
        if draft.get('common_party_pos_proof'):
            from pos_buyers import registered_buyer
            name=draft['buyer_name']
            buyer={'name':name,'gstin':draft['party_gstin'],'registration_type':draft['gst_registration_type']}
            current.update(parties=[party],ledger_parents={party:_text(rows[0],'PARENT')})
            try:
                live_proof=registered_buyer(buyer,current,{'parties':{name:party}},draft['date']).get('common_party_pos_proof')
            except ValueError as error:
                raise TallyError('The matched POS debtor or its GST history changed. Prepare posting again. Nothing was sent.') from error
            if live_proof!=draft['common_party_pos_proof']:
                raise TallyError('The matched POS debtor GST history changed. Prepare posting again. Nothing was sent.')
        errors=validate_party_gst(draft,current)
        if errors:raise TallyError('\n'.join(errors))

    def verify_sales_gst(self,draft,company,master_id='',profile=None):
        from sales_receipts import accounting_amounts
        rows=self._reference_voucher_snapshot(company,draft['date'],draft['date'],'Sales',draft['reference'],master_id)['vouchers']
        reference=_normal(draft['reference'])
        found=[v for v in rows if not v['cancelled'] and not v['optional'] and reference in {_normal(v['reference']),_normal(v['voucher_number'])}]
        warnings=[]
        if len(found)!=1:return {'gst_verified':False,'verification_warnings':['The saved Sales voucher could not be identified uniquely. Check Tally before posting further entries.']}
        voucher=found[0]
        if profile:
            from customer_ledgers import effective_party_gst
            settings=effective_party_gst(profile,draft['party'],draft['date'])
            if settings and settings['common_party']and voucher.get('is_common_party')is not True:
                warnings.append('Tally did not retain Common party for this shared buyer account. Check its saved GST details before continuing.')
        if master_id and voucher.get('master_id','').strip()!=str(master_id).strip():warnings.append('Saved voucher ID differs from the confirmed import result.')
        if accounting_amounts(voucher['entries'],True)!=accounting_amounts(draft['entries']):warnings.append('Saved accounting amounts differ from the approved entry.')
        if voucher.get('gst_registration_type')!=draft.get('gst_registration_type'):warnings.append('Saved buyer GST registration differs from IDS.')
        if voucher.get('vat_dealer_type')!=draft.get('gst_registration_type'):warnings.append('Saved party dealer classification differs from the IDS buyer registration.')
        if str(voucher.get('party_gstin','')).strip().upper()!=str(draft.get('party_gstin','')).strip().upper():warnings.append('Saved buyer GSTIN differs from the confirmed Sales details.')
        def state(value):return re.sub(r'\s*-\s*[0-9]{2}$','',_normal(value))
        if state(voucher.get('place_of_supply',''))!=state(draft.get('place_of_supply','')):warnings.append('Saved place of supply differs from the confirmed Sales details.')
        from einvoice_details import buyer_for
        confirmed_buyer = buyer_for(draft, profile or {})
        for key in ('buyer_name','buyer_state','buyer_country'):
            if confirmed_buyer:
                continue  # The confirmed fields written into the voucher are checked below.
            if draft.get(key) and voucher.get(key)!=draft[key]:warnings.append('Saved '+key.replace('_',' ')+' differs from the confirmed Sales details.')
        expected_view=draft.get('persisted_view')or'Accounting Voucher View'
        if voucher.get('persisted_view')!=expected_view or voucher.get('is_invoice') is not (expected_view=='Invoice Voucher View'):warnings.append('Tally did not retain the approved accounting voucher mode.')
        if profile:
            from einvoice_details import readback_errors
            warnings.extend(readback_errors(draft,profile,voucher))
        if voucher.get('gst_included') is not True or voucher.get('gst_uncertain') is not False or voucher.get('gst_excluded') is not False:
            warnings.append('Tally has not confirmed this sale as included in GST returns without uncertainty. Review its GST exceptions.')
        return {'gst_verified':not warnings,'verification_warnings':warnings}
