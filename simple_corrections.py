"""Small, explicit decisions for unposted sales. No Tally write action."""
from collections import Counter
from copy import deepcopy
from decimal import Decimal, ROUND_HALF_UP
import tkinter as tk
from tkinter import messagebox, ttk
from monthly_workflow import _month_path,check_review_source
from report_corrections import inspect_bill,save_correction_batch


def available(bundle):
    if not bundle:return []
    seen={r for v in bundle['check'].get('sales_snapshot',{}).get('vouchers',[])
          if not v.get('cancelled') and not v.get('optional') for r in (v.get('reference'),v.get('voucher_number')) if r}
    counts=Counter(i.draft.get('reference') for i in bundle['items'] if i.kind=='Sales')
    return [i for i in bundle['items'] if i.kind=='Sales' and i.status=='Needs correction'
            and i.draft.get('reference') and counts[i.draft['reference']]==1 and i.draft['reference'] not in seen]


def _inclusive_preview(details):
    """Offer only a supported, single missing local tax head. Never adjust a payment."""
    from core import _decimal
    from report_corrections import SUMMARY_FIELDS
    from excel_import import _reconcile_summary
    buyer=details.get('buyer',{})
    if (details.get('module')!='POS' or not details.get('can_edit_xml') or details.get('xml_error')
            or details.get('buyer_conflicts') or buyer.get('gstin') or buyer.get('name')
            or buyer.get('registration_type')!='Unregistered Person' or not buyer.get('place_of_supply')
            or not details.get('summary') or not details.get('gstr_rows')):return
    lines=details['gstr_rows']
    records=[line['values'] for line in lines]
    summary=details['summary']
    if (summary.get('gstn') or summary.get('invoice')!=details['reference']
            or summary.get('modulecode')!='POS' or summary.get('submodule')!=details.get('outlet')
            or str(summary.get('billdate',''))[:10]!=details['date']
            or not set(SUMMARY_FIELDS.values())<=summary.keys()
            or _reconcile_summary('bill',records,{'bill':[dict(summary,_errors=[])]})):return
    def money(amount):return amount.quantize(Decimal('.01'),rounding=ROUND_HALF_UP)
    total=_decimal(summary['invoicevalue'])
    if total<=0:return
    original_cgst=_decimal(summary['centraltax'])
    original_sgst=_decimal(summary['stateuttax'])
    if (original_cgst>0)==(original_sgst>0):return
    present='cgst' if original_cgst else 'sgstutgst'
    missing='sgstutgst' if original_cgst else 'cgst'
    changes=[]
    split=gross=Decimal(0)
    for line in lines:
        row=line['values']
        if (_decimal(row['gstrate'])!=5 or any(_decimal(row[k]) for k in (missing,'igst','cessamount','othertaxes'))):return
        base=_decimal(row['taxablevalueofinvoice'])
        current=_decimal(row[present])
        if base<=0 or current<=0 or current!=money(base/40):return
        amount=base+current
        half=money(amount/42)
        taxable=amount-half*2
        # Round each half from the inclusive price once. Require exact bill-level agreement below.
        if half<=0:return
        gross+=amount
        split+=half
        changes.append(dict(row=line['row'],sheet=line['sheet'],values=dict(
            taxablevalueofinvoice=f'{taxable:.2f}',cgst=f'{half:.2f}',sgstutgst=f'{half:.2f}')))
    taxable=total-2*split
    if gross!=total or split!=money(total/42) or split!=money(taxable/40):return
    xml=details['xml']
    if xml.get('tips_suspense') or len(xml['settlements'])!=1:return
    payment=xml['settlements'][0]
    ledger=payment['ledger'].strip().casefold()
    if ledger not in ('cash','cash in hand','upi','card','credit card','debit card'):return
    paid=_decimal(payment['amount'])
    # Check the original sale, one tax line, payment and any explicit RoundOff.
    entries=xml['ledger_entries']
    expected={ledger:-paid,'f&b sales @ 5%':_decimal(summary['taxableamount']),
              ('cgst' if original_cgst else 'sgst'):original_cgst+original_sgst}
    rounded=paid-total
    if abs(rounded)>Decimal('0.50'):return
    if rounded:expected['roundoff']=rounded
    if len(entries)!=len(expected) or {e['ledger'].strip().casefold():_decimal(e['signed_amount']) for e in entries}!=expected:return
    preview=f'₹{total:.2f} incl. 5% = ₹{taxable:.2f} taxable + ₹{split:.2f} CGST + ₹{split:.2f} SGST'
    return dict(action='Use 5% inclusive',label='Check 5% GST',changes={'gstr_rows':changes},
        text=f'Check the printed invoice before choosing. {preview}. Keep {payment["ledger"]} ₹{paid:.2f} and RoundOff ₹{rounded:.2f}.',
        confirmation=preview,
        reason=f'Reviewed inclusive guest sale. {preview}. Item totals and payment unchanged.')

def inclusive_preview(details):
    try:return _inclusive_preview(details)
    except (ValueError,KeyError,TypeError,ArithmeticError,AttributeError):return None

def classify(item,details,profile,reg,mappings=None):
    ref=item.draft['reference']
    msg=item.message.lower()
    xml=details.get('xml',{})
    buyer=details.get('buyer',{})
    if 'card payment mapping needs review' in msg:
        from card_payment_review import card_choice
        choice=card_choice(details,profile,mappings or {})
        if choice:return choice
    tip=xml.get('tips_suspense')
    pay=xml.get('settlements',[])
    paid=' + '.join(f"{p['ledger']} ₹{p['amount']}" for p in pay if p['ledger']!='SUSPENSE ENTRY')
    if details.get('can_edit_xml') and tip and 'xml account' in msg and Decimal(tip)>0:
        return dict(action='Exclude tips',label='Tips and suspense',changes={'xml':{'exclude_tips_suspense':True}},
            text=f"Exclude the matching ₹{tip} TIPS and SUSPENSE ENTRY lines from this bill. Keep {paid}.",
            reason=f'Reviewed matching tips and suspense of INR {tip}. Leave both outside this sale.')
    if (details.get('can_edit_xml') and not details.get('buyer_conflicts') and pay
            and 'registered buyer differs from the payment ledger' in msg
            and buyer.get('gstin') and buyer['gstin'] in profile.get('einvoice_details',{}).get('ota_payer_gstins',[])):
        return dict(action='Guest without GSTIN',label='Check invoice buyer',
            changes={'buyer':dict(name='',gstin='',registration_type='Unregistered Person')},
            text=f"Only choose this for an unregistered guest invoice. Remove {buyer.get('name')} and its GSTIN from this bill. Keep {paid}.",
            reason='Confirmed unregistered guest invoice. Remove the OTA name and GSTIN and retain the original payment.')
    pairs=[(r,b) for r in reg.get('rows',[]) for b in r.get('candidates',[]) if b['ref']==ref and not r.get('reviewed')]
    if len(pairs)==1 and 'guest transfer' in msg:
        r,b=pairs[0]
        a=r['bill']
        return dict(action='Confirm transfer',label='Check room transfer',pair=(r,b),
            text=f"Confirm ₹{a['amount']} from {a['ref']} (room {a['room']}) to {ref} (room {b['room']}) only if the folios agree. Keep {paid}.")
    if 'guest transfer' in msg:
        return dict(action='Guest transfers',label='Check room transfer',text='Check both folios. Select the original bill and its receiving checkout in Guest transfers.')
    if 'roundoff' in msg and 'tax' in msg:
        parts=[r['values'] for r in details.get('gstr_rows',[])]
        tax=[sum((Decimal(str(r.get(k) or 0)) for r in parts),Decimal(0)) for k in ('cgst','sgstutgst')]
        if tax[0]!=tax[1]:
            choice=inclusive_preview(details)
            if choice:return choice
            return dict(action='View tax details',label='Check invoice GST',
                text=f"IDS shows CGST ₹{tax[0]:.2f} and SGST ₹{tax[1]:.2f}. Check the issued invoice before editing. The difference cannot be cleared as rounding.")
    return dict(action='Review bill',label='Review required',text=item.message.split('\n')[0])


def update_for(item,choice):
    return dict(reference=item.draft['reference'],date=item.draft['date'],changes=deepcopy(choice['changes']),reason=choice['reason'])


class SimpleFix:
    def __init__(self,posting,reference=None):
        self.posting=posting
        self.owner=o=posting.owner
        self.bundle=posting.bundle
        self.items=available(self.bundle)
        self.reg=self.bundle['check'].get('guest_transfers',{})
        self.pending={}
        self.choices={}
        self.path=_month_path(o._data_dir(),o.company,o.active_key)
        self.stamp=self.version()
        self.window=win=tk.Toplevel(posting.window)
        win.title('BillBridge  •  Fix pending bills')
        win.transient(posting.window)
        win.geometry(f'{min(850,win.winfo_screenwidth()-50)}x{min(570,win.winfo_screenheight()-80)}')
        win.protocol('WM_DELETE_WINDOW',self.close)
        body=ttk.Frame(win,padding=16);body.pack(fill='both',expand=True)
        ttk.Label(body,text='Fix pending bills',style='Title.TLabel').pack(anchor='w')
        ttk.Label(body,text='Select a bill and choose the action below. Save your choices together. Nothing posts to Tally here.').pack(anchor='w',pady=(5,10))
        panel=ttk.Frame(body);panel.pack(fill='both',expand=True)
        self.table=t=ttk.Treeview(panel,columns=('date','bill','amount','action'),show='headings',selectmode='browse',height=6)
        for k,label,width in [('date','Date',105),('bill','Bill',185),('amount','Amount (₹)',105),('action','What to check',238)]:
            t.heading(k,text=label);t.column(k,width=width,minwidth=75,anchor='e' if k=='amount' else 'w')
        bar=ttk.Scrollbar(panel,command=t.yview);t.configure(yscrollcommand=bar.set)
        bar.pack(side='right',fill='y');t.pack(fill='both',expand=True)
        t.tag_configure('chosen',background='#d9f0e5',foreground='#12442c')
        self.text=tk.StringVar(win)
        ttk.Label(body,textvariable=self.text,wraplength=730,justify='left',font=('Segoe UI',11),foreground='#173958').pack(anchor='w',pady=(14,6))
        actions=ttk.Frame(body);actions.pack(fill='x',pady=(6,12))
        self.action=ttk.Button(actions,style='Accent.TButton',command=self.choose)
        self.action.pack(side='left')
        ttk.Button(actions,text='Full editor',command=lambda:self.more('full')).pack(side='left',padx=8)
        ttk.Button(actions,text='Close',command=self.close).pack(side='right')
        ttk.Separator(body).pack(fill='x',pady=6)
        footer=ttk.Frame(body);footer.pack(fill='x',pady=(4,0))
        self.count=tk.StringVar(win,value='No changes selected')
        ttk.Label(footer,textvariable=self.count).pack(side='left')
        self.save_button=ttk.Button(footer,text='Save & recheck',command=self.save,style='Accent.TButton',state='disabled')
        self.save_button.pack(side='right')
        start='0'
        for idx,i in enumerate(self.items):
            d=i.draft
            if d['reference']==reference:start=str(idx)
            label='Check invoice GST' if 'Tally tax held' in i.message else 'Review bill'
            if 'registered buyer differs' in i.message:label='Check invoice buyer'
            if 'Guest transfer' in i.message:label='Check room transfer'
            if 'XML account' in i.message:label='Check payment'
            t.insert('','end',iid=str(idx),values=(d['date'],d['reference'],d.get('total',''),label))
        t.bind('<<TreeviewSelect>>',self.show)
        t.selection_set(start);t.see(start)
        self.show()
        win.grab_set()

    def version(self):
        if self.path.exists():
            st=self.path.stat()
            return (st.st_mtime_ns,st.st_size)
        return None

    def current(self):
        p=self.posting
        return (self.bundle is p.bundle and self.bundle['check'] is self.owner.result and
                p.valid_context() and p.same_settings() and not p.posting and self.stamp==self.version())

    def show(self,*args):
        if not self.table.selection():return
        key=self.table.selection()[0]
        i=self.items[int(key)]
        d=i.draft
        if key not in self.choices:
            try:
                details=inspect_bill(self.posting.reports,self.posting.period,d['reference'],d['date'],self.owner.app.profile)
                self.choices[key]=classify(i,details,self.owner.app.profile,self.reg,self.bundle.get('mappings',{}))
            except (OSError,ValueError,TypeError,KeyError,ArithmeticError) as exc:
                self.choices[key]=dict(action='Review bill',label='Review source',text=str(exc))
        self.selected=key
        c=self.choices[key];picked=key in self.pending
        self.table.set(key,'action',('Selected • '+c['action']) if picked else c['label'])
        self.table.item(key,tags=('chosen',) if picked else ())
        self.text.set(d['reference']+'    '+c['text'])
        self.action.configure(text='Undo choice' if picked else c['action'])
        self.count.set(f'{len(self.pending)} selected for this review')
        self.save_button.state(['!disabled'] if self.pending else ['disabled'])

    def choose(self):
        k=self.selected
        c=self.choices[k]
        if k in self.pending:del self.pending[k]
        elif 'changes' in c:self.pending[k]=update_for(self.items[int(k)],c)
        elif 'pair' in c:
            if self.pending:
                self.count.set('Save your other choices first.');return
            if not self.current() or not self.posting.allowed():return
            if not messagebox.askyesno('Confirm both folios',c['text']+'\n\nSave this link in BillBridge and recheck?',parent=self.window):return
            from guest_transfers import review_link
            try:review_link(self.owner._data_dir(),self.reg,*c['pair'])
            except (OSError,ValueError) as exc:
                messagebox.showerror('Check the transfer',str(exc),parent=self.window);return
            self.window.destroy()
            self.posting.refresh()
            return
        else:
            self.more(c['action']);return
        self.show()
        if k in self.pending:
            other=next((key for key in self.table.get_children() if key not in self.pending and int(key)>int(k)),None)
            if other is not None:self.table.selection_set(other);self.table.see(other)

    def more(self,action):
        if self.pending:
            self.count.set('Save or undo the selected changes first.');return
        if not self.current():
            self.text.set('Review changed. Close and recheck amounts.');return
        i=self.items[int(self.selected)]
        self.window.destroy()
        if action=='Guest transfers':
            self.owner.open_guest_transfers()
        elif action=='Review bill':
            p=self.posting
            p.search.set('');p.queue_filter.set('Needs correction')
            key=next((k for k,v in p.visible.items() if v is i),None)
            if key is not None:
                p.table.selection_set(key);p.table.see(key);p.fix_selected(advanced=True)
        else:
            self.owner.open_data_corrections(i.draft['reference'],i.draft['date'])
            if action=='View tax details':
                editor=self.owner.data_corrections_window
                if editor and editor.bill and editor.bill['reference']==i.draft['reference']:editor.tabs.select(1)

    def close(self):
        if not self.owner.app.busy and (not self.pending or messagebox.askyesno('Close without saving?', 'Discard the selected choices?',parent=self.window)):
            self.window.destroy()

    def save(self):
        p=self.posting;o=self.owner
        if not self.pending or o.app.busy:return
        if not self.current():
            self.text.set('Review changed. Close and recheck amounts.');return
        if not p.allowed():return
        try:check_review_source(o._data_dir(),o.company,o.period,o.reports)
        except (ValueError,OSError) as error:
            self.text.set(str(error));return
        updates=deepcopy(list(self.pending.values()))
        if not messagebox.askyesno('Save reviewed changes?', '\n'.join(self.items[int(k)].draft['reference']+'   '+self.choices[k].get('confirmation',self.choices[k]['action']) for k in self.pending)+'\n\nSave in BillBridge and recheck once? No Tally entries will be posted.',parent=self.window):return
        o.invalidate_sales_preview()
        folder=o._data_dir();company=o.company;reports=deepcopy(o.reports);period=deepcopy(o.period);profile=deepcopy(o.app.profile)
        def done(saved):
            if not self.current():
                self.text.set('The month changed. Reopen this review before saving.');return
            from approved_decisions import carry_forward
            from monthly_workflow import save_month
            session=deepcopy(o.session)
            session.setdefault('original_reports',reports)
            session.setdefault('report_corrections',[]).extend(saved['corrections'])
            session.update(period=period,reports=saved['reports'],result={},approved_adjustments=carry_forward(session.get('approved_adjustments',{}),o.result))
            try:
                check_review_source(folder,company,period,reports)
                save_month(folder,company,o.active_key,session)
            except (ValueError,OSError) as error:
                self.text.set(str(error));return
            o.session,o.reports,o.result=session,saved['reports'],{}
            self.window.destroy()
            o.render()
            p.source_corrected();p.refresh()
        o.app.run_job('Saving reviewed bills…',lambda:save_correction_batch(reports,period,company,folder,updates,profile),done)
