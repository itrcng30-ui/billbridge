"""Create-only stock workflow with local durable phases and native readback."""
from collections import defaultdict,Counter
from contextlib import closing
from datetime import date, timedelta
from decimal import Decimal as D
from pathlib import Path
from xml.etree import ElementTree as E
import json,re,sqlite3,uuid
from tally_client import TallyResponseTooLarge, _envelope
from stock_workflow import (attached_earlier_bills,digest,fiscal_year,freight_reviews,invoice_date_reviews,matching_reviews,money,
                            prepare,read_invoice_date_review,reviewed_invoice_date,verify_sources)
import stock_narration
import stock_roundoff

FIELDS='Date,Reference,ReferenceDate,VoucherNumber,VoucherTypeName,PartyLedgerName,GUID,MasterID,IsCancelled,IsOptional,Narration,AllLedgerEntries.*,AllLedgerEntries.CategoryAllocations.*,AllLedgerEntries.CategoryAllocations.CostCentreAllocations.*,InventoryEntriesIn.*,InventoryEntriesIn.BatchAllocations.*,InventoryEntriesOut.*,InventoryEntriesOut.BatchAllocations.*,AllInventoryEntries.*,AllInventoryEntries.BatchAllocations.*'
def name(n):return(n.get('NAME')or n.findtext('NAME')or'').strip()

def ledger_masters(nodes,category):
    result={}
    for n in nodes:
        key=name(n);native=n.get('NAME')or n.findtext('NAME')or''
        if key in result:raise ValueError('Tally ledger names are ambiguous after removing surrounding whitespace: '+key)
        row=dict(guid=n.findtext('GUID'),parent=category(n.findtext('PARENT')),actual_parent=n.findtext('PARENT'),
                 gstin=(n.findtext('PARTYGSTIN')or'').strip(),registration=n.findtext('GSTREGISTRATIONTYPE')or'',cost_centres=n.findtext('ISCOSTCENTRESON')=='Yes')
        if native!=key:row['native_name']=native
        result[key]=row
    return result
def add(n,k,v):E.SubElement(n,k).text=str(v)
def qty(text):return D((text or'0').strip().split()[0])
def norm(text):return str(text or'').strip().casefold()

def reference_key(text):
    return re.sub(r'[^a-z0-9]','',norm(text)) or norm(text)

def possible_purchase(node,reference,party):
    supplier=node.findtext('PARTYLEDGERNAME')
    return bool(reference and reference_key(node.findtext('REFERENCE'))==reference_key(reference)
                and (not party or not norm(supplier) or reference_key(supplier)==reference_key(party)))

def pending_totals(steps):
    """Count outstanding accounting vouchers separately from stock movements."""
    totals = dict(bills=0, bill_amount=D(0), consumption=0, consumption_amount=D(0),
                  stock_in=0, stock_out=0)
    for step in steps:
        if step["kind"] == "Purchase":
            totals["bills"] += 1
            totals["bill_amount"] += sum(D(row["amount"]) for row in step["entries"]
                                         if row["ledger"] == step["party"])
        elif step["kind"] == "Journal":
            totals["consumption"] += 1
            totals["consumption_amount"] += (-1 if step.get('issue_return') else 1)*sum(-D(row["amount"]) for row in step["entries"]
                                                if D(row["amount"]) < 0)
        elif step["kind"] == "Stock In":
            totals["stock_in"] += 1
        elif step["kind"] == "Stock Out":
            totals["stock_out"] += 1
    for key in ("bill_amount", "consumption_amount"):
        totals[key] = money(totals[key])
    return totals

class PostedPhaseConflict(ValueError):
    def __init__(self, label):
        self.label=label
        super().__init__(label+': the current review differs from the previously sent source, account or quantity. Review that date separately. For new dates, attach the reports with a review date range that excludes the changed date.')

class IssueCoverageConflict(ValueError):
    def __init__(self,day,store):
        self.day=day
        self.store=store
        super().__init__(day+' / '+store+': this date/store was already sent with different issues or CAPEX treatment. Review that date separately. Use Apply dates to review the new dates in these reports.')

class ExistingIssueCoverage(ValueError):
    def __init__(self,day,store,label):
        self.day=day;self.store=store
        super().__init__(label+': these source issues are already covered by verified entries. Load the saved completed review or select missing dates through Backdated entries; do not post them again.')

def stock_projection(n):
    """Compare Tally's combined alias without counting a second movement."""
    quantity=lambda text:(qty(text),' '.join((text or'').split()[1:]))
    batches=sorted((b.findtext('GODOWNNAME')or'',b.findtext('BATCHNAME')or'',quantity(b.findtext('ACTUALQTY')),quantity(b.findtext('BILLEDQTY')),D(b.findtext('AMOUNT')or'0'))for b in n.findall('BATCHALLOCATIONS.LIST'))
    return(n.findtext('STOCKITEMNAME'),n.findtext('ISDEEMEDPOSITIVE'),quantity(n.findtext('ACTUALQTY')),quantity(n.findtext('BILLEDQTY')),D(n.findtext('AMOUNT')or'0'),tuple(batches))

class StockTally:
    def __init__(self,client,company,guid,scope,data):
        if not re.fullmatch('[0-9a-f]{32}',scope or''):raise ValueError('Choose a verified company posting-history scope.')
        self.client=client;self.company=company;self.guid=guid;self.scope=scope
        folder=Path(data)/'stock_workflow_history';folder.mkdir(parents=True,exist_ok=True)
        self.path=folder/(scope+'.sqlite3')
    def identity(self):
        if self.company not in self.client.companies()or self.client._company_guids[self.company]!={self.guid}:raise ValueError('Open Tally company does not match this review.')
    def export(self,label,typ,fields='*',start='',end=''):
        p=E.fromstring(_envelope('BBStock'+re.sub('[^a-zA-Z0-9]','',label),typ,fields,self.company,from_date=start.replace('-',''),to_date=end.replace('-','')))
        if typ.startswith('Indexed:'):
            c=p.find('.//COLLECTION');c.find('TYPE').text='Vouchers : VoucherType';add(c,'CHILDOF',typ.split(':',1)[1]);add(c,'BELONGSTO','Yes')
        try:
            response=self.client.request(E.tostring(p))
        except TallyResponseTooLarge:
            if not typ.startswith('Indexed:') or not start or start >= end:
                raise
            first=date.fromisoformat(start)
            midpoint=first+timedelta(days=(date.fromisoformat(end)-first).days//2)
            left=self.export(label,typ,fields,start,midpoint.isoformat())
            right=self.export(label,typ,fields,(midpoint+timedelta(days=1)).isoformat(),end)
            return left+right
        result=list(self.client.read_collection(response))
        if typ.startswith('Indexed:'):
            for n in result:
                day=n.findtext('DATE')or''
                if not re.fullmatch('[0-9]{8}',day)or not start.replace('-','')<=day<=end.replace('-',''):raise ValueError('Tally returned a voucher outside the requested dates. No entry will be sent.')
        return result
    def masters(self):
        self.identity();ns=self.export('Features','Company','Name,GUID,IsInventoryOn,IsIntegrated,IsBatchwiseOn');selected=[n for n in ns if n.findtext('GUID')==self.guid]
        if len(selected)!=1 or selected[0].findtext('ISINVENTORYON')!='Yes'or selected[0].findtext('ISINTEGRATED')!='No':raise ValueError('This workflow requires item tracking enabled and accounts/inventory integration off. No settings will be changed automatically.')
        if selected[0].findtext('ISBATCHWISEON')=='Yes':raise ValueError('Batch/expiry allocation needs a separate review; this workflow does not guess batches.')
        groups={name(n):(n.findtext('PARENT')or'').strip()for n in self.export('Groups','Group','Name,Parent')}
        def category(parent):
            seen=set()
            while parent in groups and parent not in seen and parent not in ('Fixed Assets','Sundry Creditors','INVENTORYS'):
                seen.add(parent);parent=groups[parent]
            return parent
        ledgers=ledger_masters(self.export('Ledgers','Ledger','Name,GUID,Parent,PartyGSTIN,GSTRegistrationType,IsCostCentresOn'),category)
        items=[dict(name=name(n),guid=n.findtext('GUID'),unit=n.findtext('BASEUNITS'))for n in self.export('Items','StockItem','Name,GUID,BaseUnits')]
        units={name(n):int(n.findtext('DECIMALPLACES')or'0')for n in self.export('Units','Unit','Name,DecimalPlaces')}
        stores={name(n):n.findtext('GUID')for n in self.export('Stores','Godown','Name,GUID')}
        cc=self.export('CostCentres','CostCentre','Name,GUID,Parent,Category');centres={name(n):dict(guid=n.findtext('GUID'),parent=n.findtext('PARENT'),category=n.findtext('CATEGORY'))for n in cc}
        if len(centres)!=len(cc):raise ValueError('Repeated cost centre names need a category-specific review.')
        categories={name(n):n.findtext('GUID')for n in self.export('CostCategories','CostCategory','Name,GUID')}
        return dict(ledgers=ledgers,items=items,units=units,stores=stores,cost_centres=centres,cost_categories=categories)
    def vouchers(self,kind,start,end):return self.export(kind,'Indexed:'+kind,FIELDS,start,end)
    def identities(self,kind,start,end):
        fields='Date,Reference,ReferenceDate,VoucherNumber,VoucherTypeName,PartyLedgerName,GUID,MasterID,IsCancelled,IsOptional,Narration'
        if kind=='Receipt Note':fields+=',AllInventoryEntries.StockItemName'
        return self.export(kind+'Ids','Indexed:'+kind,fields,start,end)
    def balance(self,day):
        p=E.Element('ENVELOPE');h=E.SubElement(p,'HEADER')
        for k,v in [('VERSION','1'),('TALLYREQUEST','Export'),('TYPE','Data'),('ID','Stock Summary')]:add(h,k,v)
        s=E.SubElement(E.SubElement(E.SubElement(p,'BODY'),'DESC'),'STATICVARIABLES')
        for k,v in [('SVCURRENTCOMPANY',self.company),('SVFROMDATE',day.replace('-','')),('SVTODATE',day.replace('-','')),('SVEXPORTFORMAT','$$SysName:XML'),('EXPLODEFLAG','Yes')]:add(s,k,v)
        r=self.client.request(E.tostring(p));result={};item=store=None
        for n in r:
            if n.tag=='DSPACCNAME':item=n.findtext('DSPDISPNAME');store=None
            elif n.tag=='SSBATCHNAME':store=n.findtext('SSGODOWN')
            elif n.tag=='DSPSTKINFO'and store:
                key=(item,store)
                if key in result:raise ValueError('Batch-wise or duplicate location balances need a separate review.')
                result[key]=dict(quantity=qty(n.findtext('.//DSPCLQTY')),value=-D(n.findtext('.//DSPCLAMTA')or'0'));store=None
        # A valid empty stock report is ENVELOPE without data rows; errors are
        # rejected by TallyClient. Never infer item values from rate display.
        return result
    def history(self,read_only=False):
        if read_only:
            return sqlite3.connect(self.path.resolve().as_uri()+'?mode=ro',uri=True)
        db=sqlite3.connect(self.path)
        db.execute('CREATE TABLE IF NOT EXISTS phase (key TEXT PRIMARY KEY, hash TEXT NOT NULL, state TEXT NOT NULL, proof TEXT)')
        db.execute('CREATE TABLE IF NOT EXISTS coverage (key TEXT PRIMARY KEY, hash TEXT NOT NULL)')
        return db
    def phase_key(self,doc,index):return digest([self.company,self.guid,self.scope,doc['id'],index])
    def marker(self,doc,index):return 'BillBridge stock ['+self.phase_key(doc,index)[:16]+'-'+digest(doc['steps'][index])[:24]+']'
    def coverage_key(self,row):return digest([self.company,self.guid,self.scope,row['date'],row['store']])
    def _posting_states(self):
        if not self.path.is_file():return {},''
        with closing(self.history(read_only=True)) as db:
            states={key:(state,json.loads(proof) if proof else {}) for key,state,proof in
                    db.execute('SELECT key,state,proof FROM phase')}
        latest=max((proof.get('date','') for state,proof in states.values() if state=='verified'),default='')
        return states,latest
    def suggest_new_dates(self,batch):
        """Offer a later range using verified local history for this company."""
        if (batch['company'],batch['guid'])!=(self.company,self.guid):return None
        states,through=self._posting_states()
        if any(state!='verified' for state,_ in states.values()):return None
        source_days={b['date'] for b in batch['bills']} | {x['date'] for x in batch['issues']}
        later=[day for day in source_days if day>through]
        if later and any(day<=through for day in source_days):
            return through,{'from':min(later),'to':max(later)}
        return None
    def check_earlier_bills(self,batch):
        """Read earlier receipts from the full workbook and look for existing Tally references."""
        if (batch['company'],batch['guid'])!=(self.company,self.guid):raise ValueError('The reports belong to another company.')
        states,through=self._posting_states()
        if not through:return through,[]
        candidates=[]
        for bill in attached_earlier_bills(batch,through):
            state,proof=states.get(self.phase_key({'id':'P'+bill['id']},0),('unverified',{}))
            review=read_invoice_date_review(self.path.parent.parent,batch,bill)
            try:invoice_date=reviewed_invoice_date(bill,review);date_error=''
            except ValueError as error:invoice_date=bill['invoice_date'];date_error=str(error)
            if state=='verified' and proof.get('date')==bill['date'] and not review and not date_error:
                continue
            candidates.append(dict(bill,reviewed_invoice_date=invoice_date,has_date_review=bool(review) and not date_error,invoice_date_error=date_error,
                                   phase_state=state))
        if not candidates:return through,[]
        self.identity()
        purchases={};notes={}
        for year in sorted({fiscal_year(b[k]) for b in candidates for k in ('date','reviewed_invoice_date')}):
            start,end=f'{year}-04-01',f'{year+1}-03-31'
            purchases[year]=self.identities('Purchase',start,end)
            notes[year]=self.identities('Receipt Note',start,end)
        from stock_workflow import company_key
        data=self.path.parent.parent
        settings_file=data/'stock_workflow_settings'/(company_key(batch['company'],batch['guid'])+'.json')
        maps_file=data/'excel_mappings.json'
        mappings=json.loads(maps_file.read_text(encoding='utf-8-sig')).get(batch['company'],{}) if maps_file.exists() else {}
        suppliers=dict(mappings.get('supplier_aliases',{}))
        if settings_file.exists():
            suppliers.update(json.loads(settings_file.read_text(encoding='utf-8-sig')).get('suppliers',{}))
        for bill in candidates:
            invoice=bill.get('posting_reference',bill['invoice']);grr=reference_key(bill['grr'])
            party=suppliers.get(bill['supplier'])
            years={fiscal_year(bill[k]) for k in ('date','reviewed_invoice_date')}
            bill['purchase_matches']=sum(possible_purchase(n,invoice,party) for year in years for n in purchases[year])
            bill['receipt_matches']=sum(1 for year in years for n in notes[year] if grr and grr in
                                        (reference_key(n.findtext('REFERENCE')),reference_key(n.findtext('VOUCHERNUMBER'))) and n.findtext('ISCANCELLED')!='Yes')
        verify_sources(batch)
        return through,candidates
    def check_coverage(self,plan,db=None,reserve=False,require_saved=False):
        owned=db is None;db=db or self.history()
        try:
            updates={(x['date'],x['store']):x for x in plan.get('coverage_updates',[])}
            if updates:
                from collections import Counter
                if len(updates)!=len(plan['coverage_updates'])or set(updates)!={(x['date'],x['store'])for x in plan['issue_coverage']}:raise ValueError('Backdated coverage selection changed.')
                for row in plan['issue_coverage']:
                    update=updates[(row['date'],row['store'])]
                    before=Counter(tuple(x)for x in update['before_pairs']);after=Counter(tuple(x)for x in update['after_pairs'])
                    added=sorted((after-before).elements())
                    if before-after or digest(added)!=row['hash']or digest(sorted(after.elements()))!=update['after_hash']or (digest(sorted(before.elements()))if before else None)!=update['before_hash']:
                        raise ValueError('Backdated coverage must contain only the reviewed additions.')
            for row in plan.get('issue_coverage',[]):
                key=self.coverage_key(row);old=db.execute('SELECT hash FROM coverage WHERE key=?',(key,)).fetchone()
                update=updates.get((row['date'],row['store']))
                if update:
                    from stock_backdated import reservation
                    reserved=reservation(plan,update)
                    if update['before_hash']and not update['documents']:raise ValueError('Original vouchers are required for backdated coverage.')
                    if (old[0] if old else None)not in(update['before_hash'],update['after_hash'],reserved):raise IssueCoverageConflict(row['date'],row['store'])
                    if reserve and (not old or old[0]!=update['after_hash']):db.execute('INSERT OR REPLACE INTO coverage VALUES (?,?)',(key,reserved))
                    continue
                if require_saved and not old:raise ValueError('Saved issue coverage is missing. Review the posting history before continuing.')
                if old and old[0]!=row['hash']:raise IssueCoverageConflict(row['date'],row['store'])
                if reserve:db.execute('INSERT OR IGNORE INTO coverage VALUES (?,?)',(key,row['hash']))
            if owned:db.commit()
        finally:
            if owned:db.close()
    def kind(self,step):return'Stock Journal'if step['kind'].startswith('Stock ')else step['kind']
    def matches(self,n,step):
        if step['kind']=='Purchase':return norm(n.findtext('REFERENCE'))==norm(step['reference'])and norm(n.findtext('PARTYLEDGERNAME'))==norm(step['party'])
        return n.findtext('REFERENCE')==step['reference']
    def verify(self,n,doc,index):
        s=doc['steps'][index]
        if n.findtext('DATE')!=s['date'].replace('-','')or n.findtext('ISCANCELLED')!='No'or n.findtext('ISOPTIONAL')!='No':raise ValueError('Saved date/status changed; review the existing voucher.')
        if not stock_narration.owns(n.findtext('NARRATION'),self.marker(doc,index)):raise ValueError('An existing voucher needs manual review; it is not this exact stock workflow phase.')
        actual=defaultdict(lambda:D(0));actual_cost=defaultdict(lambda:D(0))
        for x in n.findall('ALLLEDGERENTRIES.LIST')or n.findall('LEDGERENTRIES.LIST'):
            if x.findtext('LEDGERNAME'):actual[x.findtext('LEDGERNAME').strip()]+=D(x.findtext('AMOUNT'))
            for category in x.findall('CATEGORYALLOCATIONS.LIST'):
                for centre in category.findall('COSTCENTREALLOCATIONS.LIST'):
                    if centre.findtext('NAME'):actual_cost[((x.findtext('LEDGERNAME')or'').strip(),category.findtext('CATEGORY'),centre.findtext('NAME'))]+=D(centre.findtext('AMOUNT'))
        expected=defaultdict(lambda:D(0))
        entries=s['entries']
        roundoff=stock_roundoff.read_record(self,doc) if s['kind']=='Purchase' else None
        if roundoff:
            saved=roundoff['proofs'][index]
            if (n.findtext('MASTERID','').strip(), n.findtext('GUID'))!=(saved['master_id'],saved['guid']):
                raise ValueError('Saved invoice identity differs from the approved RoundOff.')
            entries=stock_roundoff.corrected_entries(doc,roundoff)
        from stock_entry_reviews import reviewed_entries
        entries=reviewed_entries(self,doc,index,n,entries)
        for e in entries:expected[e['ledger']]+=D(e['amount'])
        if dict(actual)!=dict(expected):raise ValueError('Saved accounting differs from the approved stock plan.')
        expected_cost=defaultdict(lambda:D(0))
        for e in entries:
            for c in e.get('cost_allocations',[]):expected_cost[(e['ledger'],c['category'],c['name'])]+=D(c['amount'])
        if dict(actual_cost)!=dict(expected_cost):raise ValueError('Saved department/cost centre allocations differ from the approved amounts.')
        if s['kind']=='Purchase'and(n.findtext('PARTYLEDGERNAME')or'').strip()!=s['party']:raise ValueError('Saved supplier changed.')
        if s['kind']=='Purchase'and n.findtext('REFERENCEDATE')!=s['invoice_date'].replace('-',''):raise ValueError('Saved supplier invoice date differs.')
        movements=defaultdict(lambda:[D(0),D(0)])
        inward=[x for x in n.findall('INVENTORYENTRIESIN.LIST')if x.findtext('STOCKITEMNAME')]
        outward=[x for x in n.findall('INVENTORYENTRIESOUT.LIST')if x.findtext('STOCKITEMNAME')]
        combined=[x for x in n.findall('ALLINVENTORYENTRIES.LIST')if x.findtext('STOCKITEMNAME')]
        # Native Tally exports the same Stock Journal rows through both its
        # directional collection and AllInventoryEntries. Require agreement,
        # but count only the directional collection. An opposite movement or
        # an unproved combined-only collection remains a hard stop.
        if not s['stock']and(inward or outward or combined):raise ValueError('Saved stock direction differs; do not resend.')
        directional=inward if s['kind']=='Stock In'else outward
        opposite=outward if s['kind']=='Stock In'else inward
        if opposite or(combined and not directional):raise ValueError('Saved stock direction differs; do not resend.')
        if combined and Counter(map(stock_projection,combined))!=Counter(map(stock_projection,directional)):raise ValueError('Saved combined stock view differs from its direction-specific entries; check Tally before continuing.')
        for x in directional:
            if x.findtext('ISDEEMEDPOSITIVE')!=('Yes'if s['kind']=='Stock In'else'No'):raise ValueError('Saved stock sign differs.')
            line_q=D(0);line_value=D(0)
            for b in x.findall('BATCHALLOCATIONS.LIST'):
                key=(x.findtext('STOCKITEMNAME'),b.findtext('GODOWNNAME'));movements[key][0]+=qty(b.findtext('ACTUALQTY'));movements[key][1]+=D(b.findtext('AMOUNT'))
                line_q+=qty(b.findtext('ACTUALQTY'));line_value+=D(b.findtext('AMOUNT'))
                if(b.findtext('ACTUALQTY')or'').strip().split()[-1]!=(x.findtext('ACTUALQTY')or'').strip().split()[-1]:raise ValueError('Saved batch unit differs.')
                if qty(b.findtext('BILLEDQTY'))!=qty(b.findtext('ACTUALQTY'))or(b.findtext('BILLEDQTY')or'').strip().split()[-1]!=(x.findtext('ACTUALQTY')or'').strip().split()[-1]:raise ValueError('Saved batch billed quantity/unit differs.')
            if line_q!=qty(x.findtext('ACTUALQTY'))or qty(x.findtext('ACTUALQTY'))!=qty(x.findtext('BILLEDQTY')):raise ValueError('Saved stock quantities differ between line and location.')
            if (x.findtext('ACTUALQTY') or '').split()[1:]!=(x.findtext('BILLEDQTY') or '').split()[1:]:
                raise ValueError('Saved stock line billed unit differs from its actual unit.')
            if line_value!=D(x.findtext('AMOUNT')):raise ValueError('Saved stock value differs between line and location.')
        wanted=defaultdict(lambda:[D(0),D(0)])
        for x in s['stock']:
            key=(x['item'],x['store']);wanted[key][0]+=D(x['quantity']);wanted[key][1]+=D(x['value'])*(-1 if s['kind']=='Stock In'else 1)
            found=[n for n in (n.findall('INVENTORYENTRIESIN.LIST')+n.findall('INVENTORYENTRIESOUT.LIST'))if n.findtext('STOCKITEMNAME')==x['item']]
            if any((n.findtext('ACTUALQTY')or'').strip().split()[-1]!=x['unit']for n in found):raise ValueError('Saved stock unit differs from the approved source.')
        if dict(movements)!=dict(wanted):raise ValueError('Saved item quantities, location or values differ; do not resend.')
        return dict(master_id=(n.findtext('MASTERID')or'').strip(),guid=n.findtext('GUID'),reference=n.findtext('REFERENCE'),date=s['date'])
    def check_review(self,plan,batch,masters):
        """Reopen a fully posted review for verification when newer mappings differ."""
        from stock_completed import matching,check,cumulative_plan
        if matching(self,batch):
            return check(self,batch)
        from stock_reopen import backdated_plan
        adjusted=backdated_plan(self,batch,plan,masters)
        if adjusted is not None:
            result=self.check(adjusted,posted_only=True)
            verify_sources(batch)
            if result['pending'] or result['shortages']:
                raise ValueError('The adjusted entries need review. No voucher was sent.')
            result.update(posted_phases=sum(len(d['steps']) for d in adjusted['documents']),
                          changed_review='\n'.join(adjusted['adjustment_notes']))
            return adjusted,result
        posted=cumulative_plan(self,batch,plan)
        if posted is not None:
            result=self.check(posted,posted_only=True)
            result.update(posted_phases=sum(len(d['steps'])for d in posted['documents']),
                          changed_review='All attached receipts and issues are covered by the verified saved entries.')
            return posted,result
        try:
            return plan,self.check(plan)
        except PostedPhaseConflict as conflict:
            with closing(self.history(read_only=True)) as db:
                phases=dict(db.execute("SELECT key,hash FROM phase WHERE state='verified' AND proof IS NOT NULL"))
                coverage=dict(db.execute('SELECT key,hash FROM coverage'))
            for review in matching_reviews(batch,self.path.parent.parent):
                settings=review['settings']
                if (settings.get('company'),settings.get('guid'))!=(self.company,self.guid):
                    continue
                posted=prepare(batch,settings,review['decisions'],masters,self.scope)
                if posted['errors'] or posted['missing_items'] or any(d['errors'] or not d['steps'] for d in posted['documents']):
                    continue
                expected={self.phase_key(d,i):digest(step)
                          for d in posted['documents'] for i,step in enumerate(d['steps'])}
                if not expected or any(phases.get(key)!=hash_ for key,hash_ in expected.items()):
                    continue
                if any(coverage.get(self.coverage_key(row))!=row['hash'] for row in posted['issue_coverage']):
                    continue
                checked=self.check(posted,posted_only=True)
                checked.update(posted_phases=len(expected),changed_review=conflict.label)
                return posted,checked
            raise
    def check(self,plan,posted_only=False):
        self.identity()
        if(plan['company'],plan['guid'],plan['scope'])!=(self.company,self.guid,self.scope):raise ValueError('Plan belongs to another company/history.')
        if plan.get('coverage_updates'):
            from stock_backdated import verify_originals
            verify_originals(self,plan)
        month=date.fromisoformat(plan['period']['from']);fy=month.year if month.month>=4 else month.year-1
        snapshots={k:self.identities(k,f'{fy}-04-01',f'{fy+1}-03-31')for k in ('Purchase','Journal','Stock Journal','Receipt Note')}
        source_parties={s['party']for d in plan['documents']for s in d['steps']if s['kind']=='Purchase'}
        source_items={x['item']for d in plan['documents']for s in d['steps']for x in s['stock']}
        source_grrs={norm(x)for x in plan.get('receipt_grrs',[])}
        for n in snapshots['Receipt Note']:
            if n.findtext('ISCANCELLED')=='Yes':continue
            direct=norm(n.findtext('REFERENCE'))in source_grrs or norm(n.findtext('VOUCHERNUMBER'))in source_grrs
            related=(n.findtext('DATE')or'')[:6]==plan['month'].replace('-','')and n.findtext('PARTYLEDGERNAME')in source_parties and any(x.findtext('STOCKITEMNAME')in source_items for x in n.findall('ALLINVENTORYENTRIES.LIST'))
            if direct or related:raise ValueError('A related Receipt Note may already include these goods. Review its tracking link before adding stock; the workflow will not guess it.')
        statuses={};pending=[];daily={};db=self.history(read_only=posted_only)
        try:
            self.check_coverage(plan,db,require_saved=posted_only)
            self.check_existing_consumption_coverage(plan,db)
            for doc in plan['documents']:
                phase_states=[]
                for i,s in enumerate(doc['steps']):
                    key=self.phase_key(doc,i);old=db.execute('SELECT hash,state,proof FROM phase WHERE key=?',(key,)).fetchone();ph=digest(s)
                    if old and old[0]!=ph:raise PostedPhaseConflict(doc['label'])
                    if posted_only and (not old or old[1]!='verified' or not old[2]):raise ValueError('A posted phase lacks verified history. Review it before continuing.')
                    kind=self.kind(s)
                    matches=[n for n in snapshots[kind]if self.matches(n,s)]
                    if matches:
                        if len(matches)!=1 or not old:raise ValueError(doc['label']+': matching voucher already exists. Review it before continuing.')
                        day=kind,s['date']
                        if day not in daily:daily[day]=self.vouchers(kind,s['date'],s['date'])
                        complete=[n for n in daily[day]if self.matches(n,s)]
                        if len(complete)!=1:raise ValueError('Existing phase was not read back exactly once.')
                        try:proof=self.verify(complete[0],doc,i)
                        except ValueError as error:
                            raise ValueError(doc['label']+' / '+kind+' '+str(complete[0].findtext('VOUCHERNUMBER')or'')+': '+str(error)) from error
                        saved=json.loads(old[2]) if old[2] else {}
                        if not proof['guid'] or not proof['master_id'] or (saved and saved!=proof):
                            raise ValueError('Saved voucher identity changed; review Tally data selection.')
                        if not posted_only:db.execute('UPDATE phase SET state=?,proof=? WHERE key=?',('verified',json.dumps(proof),key))
                        phase_states.append('Saved and verified')
                    elif old:raise ValueError(doc['label']+': previous save is missing or uncertain. Check Tally; automatic retry is blocked.')
                    else:
                        if s['kind']=='Purchase':
                            for n in snapshots['Purchase']:
                                if possible_purchase(n,s['reference'],s['party']):raise ValueError(doc['label']+': a similar supplier invoice reference exists in Tally. Review the existing voucher.')
                                if not n.findtext('REFERENCE')and n.findtext('PARTYLEDGERNAME')==s['party']and n.findtext('DATE') in (s['date'].replace('-',''),s['invoice_date'].replace('-','')):raise ValueError(doc['label']+': an unnumbered supplier voucher needs review.')
                        pending.append((doc,i,s));phase_states.append('Ready')
                statuses[doc['id']]='Saved and verified'if phase_states and all(x=='Saved and verified'for x in phase_states)else'Ready'if not doc['errors']else'Account match needed'
            if not posted_only:
                if not pending:
                    from stock_backdated import reservation
                    for update in plan.get('coverage_updates',[]):
                        db.execute('UPDATE coverage SET hash=? WHERE key=? AND hash=?',(update['after_hash'],self.coverage_key(update),reservation(plan,update)))
                db.commit()
        finally:db.close()
        # Existing dated stock already includes verified own phases. Simulate
        # only unsent steps, including same-day receipts before issue checks.
        stock_steps=[s for d,i,s in pending if s['stock']];shortages=[]
        issue_documents=defaultdict(set)
        for doc,_,step in pending:
            if step['kind']=='Stock Out':
                for row in step['stock']:
                    issue_documents[(step['date'],row['item'],row['store'])].add(doc['id'])
        for day in sorted({s['date']for s in stock_steps}):
            actual=self.balance(day);incoming=defaultdict(lambda:D(0));outgoing=defaultdict(lambda:D(0))
            for s in stock_steps:
                if s['date']>day:continue
                movement=incoming if s['kind']=='Stock In' else outgoing
                for x in s['stock']:movement[(x['item'],x['store'])]+=D(x['quantity'])
            for key in sorted(incoming.keys() | outgoing.keys()):
                balance=actual.get(key,{'quantity':D(0)})['quantity']
                end=balance+incoming[key]-outgoing[key]
                if end<0:
                    shortages.append(f'{day} | {key[0]} | {key[1]} | shortage {-end.normalize():f}'
                                     f' (Tally {balance.normalize():f} + receipts {incoming[key].normalize():f}'
                                     f' − issues {outgoing[key].normalize():f})')
                    for doc_id in issue_documents[(day,*key)]:
                        statuses[doc_id]='Blocked: stock shortage'
        return dict(statuses=statuses,shortages=shortages,pending=len(pending),
                    pending_keys=[(doc['id'],i) for doc,i,s in pending],
                    pending_totals=pending_totals(step for _,_,step in pending),
                    snapshot_counts={k:len(v)for k,v in snapshots.items()},signature=plan['signature'])

    def check_existing_consumption_coverage(self,plan,db):
        """A verified additive voucher must never be recreated under a normal ID."""
        from stock_workflow import company_key
        missing=[d for d in plan['documents']if d['kind']=='Consumption'and any(
            not db.execute('SELECT 1 FROM phase WHERE key=?',(self.phase_key(d,i),)).fetchone()for i in range(len(d['steps'])))]
        if not missing:return
        current={(r['date'],r['store']):r['hash']for r in plan.get('issue_coverage',[])}
        covered={key:value for key,value in current.items()if db.execute('SELECT hash FROM coverage WHERE key=?',(self.coverage_key(dict(date=key[0],store=key[1])),)).fetchone()==(value,)}
        if not covered:return
        folder=self.path.parent.parent/'stock_source_baselines'/company_key(self.company,self.guid)/plan['month']
        for path in folder.glob('*.json'):
            record=json.loads(path.read_text(encoding='utf-8'));saved=record.get('plan',{})
            if record.get('scope')!=self.scope:continue
            if record.get('hash')!=digest([record.get('batch'),saved,record.get('decisions')]):raise ValueError('A saved source comparison changed. Review the posting history.')
            hashes={(r['date'],r['store']):r['hash']for r in saved.get('issue_coverage',[])}
            hashes.update({(r['date'],r['store']):r['after_hash']for r in saved.get('coverage_updates',[])})
            relevant={key for key,value in covered.items()if hashes.get(key)==value}
            if not relevant:continue
            for previous in saved.get('documents',[]):
                if previous['kind']!='Consumption':continue
                if not all((old:=db.execute('SELECT hash,state,proof FROM phase WHERE key=?',(self.phase_key(previous,i),)).fetchone())and old[0]==digest(step)and old[1]=='verified'and old[2]for i,step in enumerate(previous['steps'])):continue
                groups={(s['date'],x['store'])for s in previous['steps']for x in s['stock']}&relevant
                for proposed in missing:
                    proposed_groups={(s['date'],x['store'])for s in proposed['steps']for x in s['stock']}
                    if proposed['id']!=previous['id']and groups&proposed_groups:
                        day,store=min(groups&proposed_groups)
                        raise ExistingIssueCoverage(day,store,proposed['label'])
    def payload(self,doc,index,masters):
        def native_ledger(value):return masters.get('ledgers',{}).get(value,{}).get('native_name',value)
        s=doc['steps'][index];r=E.Element('ENVELOPE');add(E.SubElement(r,'HEADER'),'TALLYREQUEST','Import Data');imp=E.SubElement(E.SubElement(r,'BODY'),'IMPORTDATA');desc=E.SubElement(imp,'REQUESTDESC');add(desc,'REPORTNAME','Vouchers');add(E.SubElement(desc,'STATICVARIABLES'),'SVCURRENTCOMPANY',self.company)
        guid=str(uuid.uuid5(uuid.NAMESPACE_URL,self.phase_key(doc,index)));view='Consumption Voucher View'if s['stock']else'Accounting Voucher View';v=E.SubElement(E.SubElement(E.SubElement(imp,'REQUESTDATA'),'TALLYMESSAGE'),'VOUCHER',ACTION='Create',VCHTYPE=self.kind(s),OBJVIEW=view,REMOTEID=guid)
        for k,val in [('DATE',s['date'].replace('-','')),('EFFECTIVEDATE',s['date'].replace('-','')),('GUID',guid),('VOUCHERTYPENAME',self.kind(s)),('REFERENCE',s['reference']),('PERSISTEDVIEW',view),('ISINVOICE','No'),('ISCANCELLED','No'),('ISOPTIONAL','No'),('NARRATION',stock_narration.text(doc,index,self.marker(doc,index)))]:add(v,k,val)
        if s['party']:
            add(v,'PARTYLEDGERNAME',native_ledger(s['party']));add(v,'REFERENCEDATE',s['invoice_date'].replace('-',''))
            if masters['ledgers'][s['party']]['gstin']:add(v,'PARTYGSTIN',masters['ledgers'][s['party']]['gstin'])
        entries = s['entries']
        if s['kind'] == 'Purchase':
            # Tally shows the first ledger in the Purchase Register. Keep the
            # approved phase and its saved identity independent of display order.
            entries = sorted(entries, key=lambda entry: entry['ledger'] != s['party'])
        for e in entries:
            n=E.SubElement(v,'ALLLEDGERENTRIES.LIST');amount=D(e['amount'])
            for k,val in [('LEDGERNAME',native_ledger(e['ledger'])),('ISDEEMEDPOSITIVE','Yes'if amount<0 else'No'),('ISPARTYLEDGER','Yes'if e['ledger']==s['party']else'No'),('AMOUNT',e['amount'])]:add(n,k,val)
            if e['ledger']==s['party']:
                b=E.SubElement(n,'BILLALLOCATIONS.LIST');add(b,'NAME',s['reference']);add(b,'BILLTYPE','New Ref');add(b,'AMOUNT',e['amount'])
            by_category={}
            for c in e.get('cost_allocations',[]):
                if c['category']not in by_category:
                    cat=E.SubElement(n,'CATEGORYALLOCATIONS.LIST');add(cat,'CATEGORY',c['category']);add(cat,'ISDEEMEDPOSITIVE','Yes'if amount<0 else'No');by_category[c['category']]=cat
                alloc=E.SubElement(by_category[c['category']],'COSTCENTREALLOCATIONS.LIST');add(alloc,'NAME',c['name']);add(alloc,'AMOUNT',c['amount'])
        for x in s['stock']:
            inward=s['kind']=='Stock In';n=E.SubElement(v,'INVENTORYENTRIESIN.LIST'if inward else'INVENTORYENTRIESOUT.LIST');q=D(x['quantity']);value=D(x['value'])*(-1 if inward else 1)
            for k,val in [('STOCKITEMNAME',x['item']),('ISDEEMEDPOSITIVE','Yes'if inward else'No'),('RATE',format(abs(value)/q,'.12f')+'/'+x['unit']),('ACTUALQTY',str(q)+' '+x['unit']),('BILLEDQTY',str(q)+' '+x['unit']),('AMOUNT',money(value))]:add(n,k,val)
            b=E.SubElement(n,'BATCHALLOCATIONS.LIST')
            for k,val in [('GODOWNNAME',x['store']),('BATCHNAME','Primary Batch'),('ACTUALQTY',str(q)+' '+x['unit']),('BILLEDQTY',str(q)+' '+x['unit']),('AMOUNT',money(value))]:add(b,k,val)
        return E.tostring(r,encoding='utf-8').replace(b'\r',b'&#13;').replace(b'\n',b'&#10;')
    def create_items(self,missing):
        """Explicit master action only; never creates units, stores or openings."""
        self.identity();masters=self.masters();existing={n['name']:n for n in masters['items']}
        requested={}
        for x in missing:
            key=norm(x['name'])
            if not key or (key in requested and requested[key]!=x):
                raise ValueError('Review the proposed stock items. The same name has conflicting details.')
            requested[key]=x
            if x['unit']not in masters['units']:raise ValueError('Create/match the existing unit in Tally first: '+x['unit'])
            code=x.get('code','')
            if code and x['name'] not in existing:
                related=[name for name,item in existing.items() if name.split(' - ')[0].split('-')[0]==code and item['unit']==x['unit']]
                if related:raise ValueError('Match existing stock item for IDS code '+code+': '+', '.join(sorted(related)))
            if x['name'] not in existing and any(norm(name)==key for name in existing):
                raise ValueError('Match the existing stock item name: '+x['name'])
        for x in missing:
            if x['unit']not in masters['units']:raise ValueError('Create/match the existing unit in Tally first: '+x['unit'])
            if x['name']in existing:
                if existing[x['name']]['unit']!=x['unit']:raise ValueError('Existing item unit differs.')
                continue
            r=E.Element('ENVELOPE');add(E.SubElement(r,'HEADER'),'TALLYREQUEST','Import Data');imp=E.SubElement(E.SubElement(r,'BODY'),'IMPORTDATA');desc=E.SubElement(imp,'REQUESTDESC');add(desc,'REPORTNAME','All Masters');add(E.SubElement(desc,'STATICVARIABLES'),'SVCURRENTCOMPANY',self.company);n=E.SubElement(E.SubElement(E.SubElement(imp,'REQUESTDATA'),'TALLYMESSAGE'),'STOCKITEM',ACTION='Create');add(n,'NAME',x['name']);add(n,'BASEUNITS',x['unit'])
            # Name and unit are re-read before every attempt. An uncertain
            # prior master request is never resent just because of a timeout.
            lock=self.path.parent/('master-'+digest([self.company,self.guid,x])+'.started')
            if lock.exists():raise ValueError('Previous item creation needs readback review: '+x['name'])
            with lock.open('x')as f:f.write(digest(x))
            response=self.client.request(E.tostring(r))
            if int(response.findtext('.//CREATED')or'0')!=1 or any(int(response.findtext('.//'+k)or'0')for k in ('ALTERED','ERRORS','EXCEPTIONS','DELETED')):raise ValueError('Tally did not confirm exactly one new item. Check Import Exceptions before retrying.')
            read=self.export('VerifyItem','StockItem','Name,GUID,BaseUnits');found=[n for n in read if name(n)==x['name']]
            if len(found)!=1 or not found[0].findtext('GUID') or found[0].findtext('BASEUNITS')!=x['unit']:raise ValueError('New item was not verified. No voucher was sent.')
            existing[x['name']]=x
        return self.masters()
    def create_departments(self,departments):
        """Explicit zero-balance department masters, within an existing category."""
        masters=self.masters();category='Primary Cost Category'
        if category not in masters['cost_categories']:raise ValueError('Match departments to existing cost centres in this company; its primary cost category was not returned.')
        for department in sorted(set(departments)):
            key=re.sub('[^a-z0-9]','',department.casefold());found=[n for n in masters['cost_centres']if re.sub('[^a-z0-9]','',n.casefold())==key]
            if len(found)>1:raise ValueError('Choose the exact existing cost centre for '+department+'; more than one name matches.')
            if found:continue
            if not department.strip()or len(department)>100:raise ValueError('Review the source department name before creating it.')
            # Tally exports its Primary root as "&#4; Primary". The cleaned
            # display text is a different name; preserve the native reserved
            # reference on the wire (it is not an XML 1.0 text character).
            self.identity();r=E.Element('ENVELOPE');add(E.SubElement(r,'HEADER'),'TALLYREQUEST','Import Data');imp=E.SubElement(E.SubElement(r,'BODY'),'IMPORTDATA');desc=E.SubElement(imp,'REQUESTDESC');add(desc,'REPORTNAME','All Masters');add(E.SubElement(desc,'STATICVARIABLES'),'SVCURRENTCOMPANY',self.company);n=E.SubElement(E.SubElement(E.SubElement(imp,'REQUESTDATA'),'TALLYMESSAGE'),'COSTCENTRE',NAME=department,ACTION='Create');add(n,'NAME',department);add(n,'PARENT','');add(n,'CATEGORY',category)
            lock=self.path.parent/('department-'+digest([self.company,self.guid,department,category])+'.started')
            if lock.exists():raise ValueError('Previous department creation needs readback review: '+department)
            with lock.open('x')as f:f.write(category)
            payload=E.tostring(r).replace(b'<PARENT />',b'<PARENT>&#4; Primary</PARENT>',1)
            response=self.client.request(payload)
            if int(response.findtext('.//CREATED')or'0')!=1 or any(int(response.findtext('.//'+k)or'0')for k in('ALTERED','ERRORS','EXCEPTIONS','DELETED')):raise ValueError('Department creation was not confirmed. Review Tally Import Exceptions before continuing.')
            cc=self.export('VerifyDepartment','CostCentre','Name,GUID,Parent,Category');found=[n for n in cc if name(n)==department]
            if len(found)!=1 or found[0].findtext('CATEGORY')!=category or norm(found[0].findtext('PARENT'))!='primary':raise ValueError('New department was not read back under Primary in the correct category.')
            masters['cost_centres'][department]=dict(category=category)
        return self.masters()
    def save(self,plan,batch,masters,on_progress=None,guard=None):
        if plan.get('verified_cumulative_review'):
            raise ValueError('This review contains previously verified entries. Nothing can be saved again.')
        verify_sources(batch)
        if plan['errors']or plan['missing_items']or any(d['errors']for d in plan['documents']):raise ValueError('Resolve every highlighted account/item before saving.')
        if plan.get('invoice_dates',{})!=invoice_date_reviews(self.path.parent.parent,batch):
            raise ValueError('Supplier invoice date reviews changed. Check with Tally again before saving.')
        if plan.get('freight_reviews',{})!=freight_reviews(self.path.parent.parent,batch):
            raise ValueError('Freight reviews changed. Check with Tally again before saving.')
        from stock_workflow import received_order_reviews
        if plan.get('received_order_reviews',{})!=received_order_reviews(self.path.parent.parent,batch):
            raise ValueError('Received PO invoice review changed. Check with Tally again before saving.')
        current=self.masters()
        if digest(current)!=digest(masters):raise ValueError('Tally masters/settings changed. Check again before saving.')
        checked=self.check(plan)
        if checked['shortages']:raise ValueError('\n'.join(checked['shortages']))
        # OS-independent SQLite lock covers the entire linked save sequence.
        db=self.history();db.execute('CREATE TABLE IF NOT EXISTS batch_lock (id INTEGER PRIMARY KEY)')
        lock=sqlite3.connect(self.path.with_suffix('.lock.sqlite3'),timeout=0)
        try:
            lock.execute('CREATE TABLE IF NOT EXISTS lockrow (id INTEGER PRIMARY KEY)');lock.execute('BEGIN EXCLUSIVE')
            import stock_valuation as valuation
            if plan.get('valuation'):
                valuation.recheck(self,plan,checked['pending_keys'])
                valuation.remember_costs(self,plan)
            before=self.balance(plan['period']['to']);expected={};moves=defaultdict(list)
            for doc in plan['documents']:
                for i,s in enumerate(doc['steps']):
                    if db.execute('SELECT 1 FROM phase WHERE key=?',(self.phase_key(doc,i),)).fetchone():continue
                    for pos,x in enumerate(s['stock']):
                        key=(x['item'],x['store']);z=expected.setdefault(key,dict(before.get(key,dict(quantity=D(0),value=D(0)))))
                        source=x['value']
                        if doc.get('issue_costs'):
                            source=doc['issue_costs'].get(doc['issue_ids'][pos],{}).get('source',source)
                        moves[key].append((s['kind'],x,source))
                        sign=1 if s['kind']=='Stock In'else-1;z['quantity']+=sign*D(x['quantity']);z['value']+=sign*D(x['value'])
            done=0
            for doc in sorted(plan['documents'],key=lambda d:(d['date'],d['kind']!='Purchase')):
                for i,s in enumerate(doc['steps']):
                    if guard and not guard():raise ValueError('Company or source review changed. Remaining entries were stopped; check saved phases before continuing.')
                    verify_sources(batch);self.identity();key=self.phase_key(doc,i);ph=digest(s);old=db.execute('SELECT hash,state,proof FROM phase WHERE key=?',(key,)).fetchone()
                    if old:
                        if old[0]!=ph or old[1]!='verified':raise ValueError('Previous linked phase requires reconciliation; choose Check with Tally.')
                        matches=[n for n in self.vouchers(self.kind(s),s['date'],s['date'])if self.matches(n,s)]
                        if len(matches)!=1:raise ValueError('A previously verified voucher changed or disappeared.')
                        if self.verify(matches[0],doc,i)!=json.loads(old[2]):raise ValueError('Saved voucher identity changed. Review the existing voucher.')
                        continue
                    if s['kind']=='Stock Out':
                        balances=self.balance(s['date']);needed=defaultdict(lambda:D(0))
                        for x in s['stock']:needed[(x['item'],x['store'])]+=D(x['quantity'])
                        if any(balances.get(k,{'quantity':D(0)})['quantity']<q for k,q in needed.items()):raise ValueError('Available stock changed; check again before saving consumption.')
                        valuation.guard_release(plan,doc,balances,'before')
                    if s['kind']=='Journal' and doc.get('issue_costs'):
                        valuation.guard_release(plan,doc,self.balance(s['date']),'after')
                    # Detect a concurrent/manual voucher just before creation.
                    if s['kind']=='Purchase':
                        day=date.fromisoformat(s['date']);fy=day.year if day.month>=4 else day.year-1
                        recent=self.export('LatestPurchaseIdentities','Indexed:Purchase','Date,Reference,PartyLedgerName,VoucherNumber,GUID,MasterID',f'{fy}-04-01',f'{fy+1}-03-31')
                    else:recent=self.vouchers(self.kind(s),s['date'],s['date'])
                    if any((possible_purchase(n,s['reference'],s['party']) if s['kind']=='Purchase' else self.matches(n,s)) for n in recent):raise ValueError('A matching voucher was saved elsewhere. Check with Tally before continuing.')
                    payload=self.payload(doc,i,masters);self.check_coverage(plan,db,reserve=True);db.execute('INSERT INTO phase VALUES (?,?,?,?)',(key,ph,'sending',None));db.commit()
                    try:
                        response=self.client.request(payload)
                        counts={k:int(response.findtext('.//'+k)or'0')for k in ('CREATED','ALTERED','DELETED','ERRORS','EXCEPTIONS')}
                        if counts!={'CREATED':1,'ALTERED':0,'DELETED':0,'ERRORS':0,'EXCEPTIONS':0}:raise ValueError('Uncertain save result; check Tally before continuing.')
                        matches=[n for n in self.vouchers(self.kind(s),s['date'],s['date'])if self.matches(n,s)]
                        if len(matches)!=1:raise ValueError('Saved phase was not read back exactly once.')
                        proof=self.verify(matches[0],doc,i)
                        if not proof['guid'] or not proof['master_id']:raise ValueError('Saved voucher identity is missing. Recheck the existing entry.')
                        db.execute('UPDATE phase SET state=?,proof=? WHERE key=?',('verified',json.dumps(proof),key));db.commit();done+=1
                        if on_progress:on_progress(doc['label']+' — '+s['kind']+' saved and verified')
                    except Exception:
                        db.execute('UPDATE phase SET state=? WHERE key=?',('uncertain',key));db.commit();raise
            after=self.balance(plan['period']['to']);warnings=[]
            for key,z in expected.items():
                actual=after.get(key,dict(quantity=D(0),value=D(0)))
                if actual['quantity']!=z['quantity']:raise ValueError('Entries were saved, but closing quantity changed for '+key[0]+'. Check Tally; do not re-upload.')
            rows=valuation.reconcile(before,after,moves,plan['period'])
            different=[r for r in rows if D(r['booked'])!=D(r['release'])]
            if different:
                net=sum(D(r['booked'])-D(r['release']) for r in different)
                warnings.append(f'{len(different)} stock values need review. Booked less stock release ₹{net:,.2f}. Open Stock valuation. No balancing entry made.')
            if rows:
                try:valuation.record(self,plan['period'],rows,'Actual stock movement for newly saved entries')
                except OSError as error:warnings.append('Stock entries were saved. Could not keep the local comparison. '+str(error))
            checked=self.check(plan)
            if checked['pending']:raise ValueError('Backdated entries require another read-back check before source coverage can be completed.')
            verify_sources(batch)
            for update in plan.get('coverage_updates',[]):
                from stock_backdated import reservation
                key=self.coverage_key(update)
                old=db.execute('SELECT hash FROM coverage WHERE key=?',(key,)).fetchone()
                if (old[0]if old else None)not in(update['before_hash'],update['after_hash'],reservation(plan,update)):raise IssueCoverageConflict(update['date'],update['store'])
                db.execute('INSERT OR REPLACE INTO coverage VALUES (?,?)',(key,update['after_hash']))
            db.commit()
            from stock_backdated import save_baseline
            try:save_baseline(self,plan,batch)
            except OSError as error:warnings.append('Entries are saved and verified, but the local backdated comparison could not be saved: '+str(error))
            return dict(created_phases=done,checked=checked,warnings=warnings,valuation_rows=rows)
        finally:
            lock.close();db.close()
