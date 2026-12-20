"""A clear, reviewed Post to Tally option with full GSTR amount comparison."""
from copy import deepcopy
from collections import Counter
from types import SimpleNamespace
from datetime import datetime,timezone
from decimal import Decimal
import json
import threading
from time import monotonic
import tkinter as tk
from tkinter import ttk,messagebox

from posting_workflow import prepare_posting,post_ready
from monthly_ui import money
from bill_buyer import buyer_issue

LABELS={'revenue':'Net sales','service_charges':'Service charge','taxable':'Taxable value','cgst':'CGST','sgst':'SGST','igst':'IGST','cess':'Cess','other_taxes':'Other taxes','gross':'Bill total'}


class PostingWindow:
    def __init__(self,owner):
        self.owner=owner;self.company=owner.company;self.period=deepcopy(owner.period);self.reports=deepcopy(owner.reports)
        self.bundle=None;self.visible={}
        self.buyer_rows=()
        self.buyer_context=None
        self.prepared_reviews=deepcopy(getattr(owner,'session',{}).get('collection_reviews',[]))
        self.prepared_adjustments=deepcopy(getattr(owner,'session',{}).get('approved_adjustments',{}))
        self.search=tk.StringVar();self.queue_filter=tk.StringVar(value='All new bills');self.show_totals=tk.BooleanVar(value=False)
        self.cancel=threading.Event();self.posting=False
        self.prepared_profile=deepcopy(owner.app.profile);self.prepared_mappings=deepcopy(owner._mappings());self.prepared_port=owner.app.vars['port'].get()
        self.window=tk.Toplevel(owner.winfo_toplevel());self.window.title('BillBridge - Post to Tally')
        width=min(1120,self.window.winfo_screenwidth()-40);height=min(800,self.window.winfo_screenheight()-90)
        self.window.geometry(f'{width}x{height}+{max(0,(self.window.winfo_screenwidth()-width)//2)}+30')
        self.window.minsize(min(900,width),min(650,height));self.window.protocol('WM_DELETE_WINDOW',self.close)
        box=ttk.Frame(self.window,padding=14);box.pack(fill='both',expand=True)
        ttk.Label(box,text='Review new bills',style='Title.TLabel').pack(anchor='w')
        ttk.Label(box,text=self.company+' | '+self.period['from']+' to '+self.period['to'],wraplength=1080).pack(anchor='w',pady=5)
        scope=owner.app.profile.get('posting_history_scope',{})
        if isinstance(scope,dict)and scope.get('label'):
            ttk.Label(box,text='Posting record: '+str(scope['label']),wraplength=1080).pack(anchor='w',pady=(0,4))
        actions=ttk.Frame(box);actions.pack(fill='x')
        self.recheck_button=ttk.Button(actions,text='Recheck amounts',command=self.refresh)
        self.recheck_button.pack(side='left')
        self.quick_button=ttk.Button(actions,text='Fix pending bills',command=self.simple_fix,style='Accent.TButton',state='disabled')
        self.quick_button.pack(side='left',padx=(8,0))
        self.fix_button=ttk.Button(actions,text='Edit / rectify bill',command=self.fix_selected)
        self.fix_button.pack(side='left',padx=8)
        ttk.Button(actions,text='Customer / ledger settings',command=owner.open_sales).pack(side='left')
        controls=ttk.Frame(box);controls.pack(fill='x',pady=(4,0))
        ttk.Button(controls,text='Match repeated accounts',command=self.match_accounts).pack(side='left',padx=(0,8))
        ttk.Button(controls,text='Edit several bills',command=self.edit_several).pack(side='left',padx=(0,8))
        self.stop_button=ttk.Button(controls,text='Stop after current entry',command=self.stop);self.stop_button.pack(side='left');self.stop_button.state(['disabled'])
        self.log_button=ttk.Button(controls,text='Error log',command=lambda:owner.app.open_error_log());self.log_button.pack(side='left',padx=8)
        ttk.Button(controls,text='Close',command=self.close).pack(side='right')
        self.note=tk.StringVar(value='Check the bills, then review the amounts before posting.')
        note=ttk.Label(box,textvariable=self.note,wraplength=850,justify='left')
        note.pack(anchor='w',fill='x',pady=7)
        note.bind('<Configure>',lambda event:note.configure(wraplength=max(1,event.width-4)))
        footer=ttk.Frame(box);footer.pack(side='bottom',fill='x',pady=(8,0))
        self.post_button=ttk.Button(footer,text='Post all ready to Tally',command=self.post,style='Accent.TButton');self.post_button.pack(side='right');self.post_button.state(['disabled'])
        self.scope_note=tk.StringVar(value='Pending and existing bills are excluded.')
        ttk.Label(footer,textvariable=self.scope_note,wraplength=410,foreground='#804410').pack(side='left')
        ttk.Button(footer,text='e-Invoice details',command=lambda:owner.open_einvoice_details()).pack(side='left',padx=8)
        self.totals_frame=ttk.Frame(box)
        self.totals=ttk.Treeview(self.totals_frame,columns=('amount','gstr','tally','new','after','remaining'),show='headings',height=4)
        for key,title,width in(('amount','Amount',150),('gstr','Full GSTR',160),('tally','Linked Tally bills',160),('new','Ready to add',150),('after','After posting',160),('remaining','Still to match',160)):
            self.totals.heading(key,text=title);self.totals.column(key,width=width,minwidth=90,anchor='w'if key=='amount'else'e')
        totals_scroll=ttk.Scrollbar(self.totals_frame,command=self.totals.yview)
        self.totals.configure(yscrollcommand=totals_scroll.set)
        totals_x=ttk.Scrollbar(self.totals_frame,orient='horizontal',command=self.totals.xview)
        self.totals.configure(xscrollcommand=totals_x.set)
        self.totals.grid(row=0,column=0,sticky='nsew');totals_scroll.grid(row=0,column=1,sticky='ns')
        totals_x.grid(row=1,column=0,sticky='ew');self.totals_frame.columnconfigure(0,weight=1)
        detail_frame=ttk.Frame(box);detail_frame.pack(side='bottom',fill='x',pady=(7,0))
        self.detail=tk.Text(detail_frame,height=4,wrap='word',state='disabled',font=('Segoe UI',10))
        detail_scroll=ttk.Scrollbar(detail_frame,command=self.detail.yview)
        self.detail.configure(yscrollcommand=detail_scroll.set)
        self.detail.pack(side='left',fill='x',expand=True)
        detail_scroll.pack(side='right',fill='y')
        filters=ttk.Frame(box);filters.pack(fill='x',pady=(0,7))
        ttk.Combobox(filters,textvariable=self.queue_filter,values=('All new bills','Ready','Needs correction'),state='readonly',width=21).pack(side='left')
        ttk.Entry(filters,textvariable=self.search).pack(side='left',fill='x',expand=True,padx=8)
        ttk.Checkbutton(filters,text='Show amount totals',variable=self.show_totals,command=self.toggle_totals).pack(side='right')
        self.filter_frame=filters
        frame=ttk.Frame(box);frame.pack(fill='both',expand=True)
        self.table=ttk.Treeview(frame,columns=('date','kind','reference','amount','status'),show='headings',height=5)
        for key,title,width in(('date','Date',90),('kind','Voucher',90),('reference','Bill / Receipt',240),('amount','Amount',130),('status','Posting status',360)):
            self.table.heading(key,text=title);self.table.column(key,width=width,minwidth=80)
        scroll=ttk.Scrollbar(frame,command=self.table.yview);self.table.configure(yscrollcommand=scroll.set)
        table_x=ttk.Scrollbar(frame,orient='horizontal',command=self.table.xview)
        self.table.configure(xscrollcommand=table_x.set)
        self.table.grid(row=0,column=0,sticky='nsew');scroll.grid(row=0,column=1,sticky='ns')
        table_x.grid(row=1,column=0,sticky='ew');frame.rowconfigure(0,weight=1);frame.columnconfigure(0,weight=1)
        self.table.bind('<<TreeviewSelect>>',lambda _:self.show_detail())
        self.table.bind('<Double-1>',self.open_selected_row)
        self.table.bind('<Return>',lambda _:self.fix_selected())
        for variable in(self.search,self.queue_filter):variable.trace_add('write',lambda *_:self.render())

    def toggle_totals(self):
        if self.show_totals.get():self.totals_frame.pack(fill='x',pady=(0,8),before=self.filter_frame)
        else:self.totals_frame.pack_forget()

    def simple_fix(self,reference=None):
        from simple_corrections import available,SimpleFix
        if self.posting or not available(self.bundle) or not self.allowed():return
        if not self.same_settings() or self.bundle['check'] is not self.owner.result:
            self.note.set('Check amounts again to update the bill list.');return
        self.simple_window=SimpleFix(self,reference)

    def fix_selected(self,advanced=False):
        if self.posting or getattr(self.owner.app,'busy',False) or not self.valid_context():return
        if self.buyer_rows and (self.buyer_context is not self.owner.result or not self.same_settings()):
            self.note.set('The report or settings changed. Recheck amounts first.')
            return
        selected=self.table.selection()
        if not selected:
            messagebox.showinfo('Choose a bill','Select the bill to edit in the list first.',parent=self.window);return
        item=self.visible.get(selected[0])
        if item is None:return
        reference=item.draft.get('linked_sales_reference') or item.draft.get('reference')
        day=item.draft.get('linked_sales_date') or item.draft.get('date')
        if not advanced and self.bundle and item.status=='Needs correction' and any(
                key in item.message.lower() for key in ('registered buyer differs from the payment ledger','check the xml account ','guest transfer of','tally tax held: dated gst would require','card payment mapping needs review')):
            from simple_corrections import available
            if any(i.draft.get('reference')==reference for i in available(self.bundle)):
                self.simple_fix(reference)
                return
        from pending_guidance import pending_guide
        if pending_guide({'reason':item.message})['action']=='account_batch':
            self.match_accounts();return
        review=getattr(item,'roundoff_review',None)
        if item.kind=='Sales' and item.status=='Needs correction' and review and review.get('scope'):
            source_note=''
            if review.get('review_kind')=='issued_folio_tax':
                source_note=(f"Invoice CGST ₹{review['source_taxes']['CGST']} and SGST ₹{review['source_taxes']['SGST']}\n"
                             f"Current bill RoundOff ₹{review['source_roundoff']}\n\n"
                             'This choice changes the tax split shown on the issued invoice. The total and payment stay unchanged.\n\n')
            choice=messagebox.askyesnocancel('Review bill tax and RoundOff',
                f"{reference}   |   {day}\nBill total ₹{item.draft['total']}\nTally CGST ₹{review['taxes']['CGST']} and SGST ₹{review['taxes']['SGST']}\n"
                f"Proposed RoundOff ₹{review['roundoff']}\n\n"+source_note+
                "Yes — approve this exact calculation for this bill.\nNo — edit the source bill.\nCancel — leave pending.",parent=self.window)
            if choice is None:return
            if choice:
                from einvoice_ui import save_profile_if_current
                try:
                    path=self.owner._data_dir()/'profile.json'
                    before=path.read_bytes()
                    saved=json.loads(before.decode('utf-8-sig'))
                    if saved!=self.owner.app.profile or saved.get('posting_history_scope',{}).get('id')!=review['scope']:
                        raise ValueError('Company settings changed. Reload the company profile and recheck.')
                    saved.setdefault('reviewed_sales_roundoffs',{})[reference]=deepcopy(review)
                    save_profile_if_current(path,before,saved)
                    self.owner.app.profile=saved
                except (OSError,ValueError) as error:
                    messagebox.showerror('Review RoundOff',str(error),parent=self.window)
                    return
                self.refresh()
                return
        if item.kind=='Sales' and item.status=='Needs correction' and buyer_issue(item.message):
            from bill_buyer_ui import open_bill_buyer
            open_bill_buyer(self.owner,reference,day,item.message,self.window)
        else:
            self.owner.open_data_corrections(reference,day)

    def match_accounts(self):
        if self.posting or not self.valid_context()or not self.owner._allowed():return
        from sales_account_batch import open_account_batch
        open_account_batch(self.owner)

    def edit_several(self):
        if not self.posting and self.valid_context()and self.owner._allowed():self.owner.open_data_corrections()

    def open_selected_row(self,event):
        key=self.table.identify_row(event.y)
        if key in self.visible:
            self.table.selection_set(key)
            self.fix_selected()

    def remaining_buyers(self,reference,day):
        """Only review unresolved buyer choices. No approval, voucher, or tax basis is carried."""
        if self.posting or not self.valid_context() or not self.same_settings():
            return ()
        if self.buyer_rows:
            if self.buyer_context is not self.owner.result:return ()
            records=self.buyer_rows
        else:
            if not self.bundle or self.bundle['check'] is not self.owner.result:return ()
            seen=set()
            for v in self.bundle['check'].get('sales_snapshot',{}).get('vouchers',[]):
                if not v.get('cancelled') and not v.get('optional'):
                    seen.update((v.get('reference'),v.get('voucher_number')))
            counts=Counter(i.draft.get('reference') for i in self.bundle['items'] if i.kind=='Sales')
            records=[]
            for item in self.bundle['items']:
                if item.kind!='Sales' or item.status!='Needs correction' or not buyer_issue(item.message):continue
                d=item.draft
                ref=d.get('reference')
                when=d.get('date')
                if not ref or not when or counts[ref]!=1 or ref in seen:continue
                if not self.period['from']<=when<=self.period['to']:continue
                records.append((ref,when,d.get('total',''),item.message))
        for i,record in enumerate(records):
            if record[:2]==(reference,day):
                return tuple(records[i+1:])+tuple(records[:i])
        return ()

    def continue_buyers(self,records):
        """The previous posting bundle has already been thrown away."""
        if not records or not self.valid_context() or self.posting:return False
        self.buyer_rows=tuple(records)
        self.buyer_context=self.owner.result
        self.prepared_profile=deepcopy(self.owner.app.profile)
        self.prepared_mappings=deepcopy(self.owner._mappings())
        self.prepared_port=self.owner.app.vars['port'].get()
        self.prepared_reviews=deepcopy(self.owner.session.get('collection_reviews',[]))
        self.prepared_adjustments=deepcopy(self.owner.session.get('approved_adjustments',{}))
        self.search.set('')
        self.queue_filter.set('Needs correction')
        self.show_totals.set(False)
        self.toggle_totals()
        self.render()
        self.table.selection_set('buyer-0')
        self.table.focus('buyer-0')
        self.table.see('buyer-0')
        self.note.set(f'Buyer saved in BillBridge. Buyer decisions left: {len(records)}. Recheck amounts before posting.')
        self.owner.note.set('Buyer edits saved locally. Recheck amounts to refresh the posting list.')
        def advance():
            if (self.window.winfo_exists() and self.buyer_rows and self.buyer_rows[0]==records[0]
                    and self.buyer_context is self.owner.result and self.same_settings()
                    and self.table.selection()==('buyer-0',)):
                self.fix_selected()
        self.window.after_idle(advance)
        return True

    def source_corrected(self):
        """Drop the old prepared drafts before accepting corrected reports."""
        self.buyer_rows=()
        self.buyer_context=None
        self.bundle=None;self.reports=deepcopy(self.owner.reports)
        self.prepared_profile=None;self.prepared_mappings=None;self.prepared_port=None
        self.render()
        self.note.set('Correction saved. Preparing this list again from the corrected reports…')

    def valid_context(self):
        return self.owner.company==self.company and self.owner.app.profile.get('company')==self.company and self.owner.period==self.period and self.owner.reports==self.reports and self.owner._selected_period()==self.period

    def allowed(self):
        if not self.valid_context():
            messagebox.showinfo('Check the current month','The company, dates or reports changed. Reopen Post to Tally for the current files.',parent=self.window);return False
        if not self.owner._allowed():return False
        editor=getattr(self.owner,'data_corrections_window',None)
        if editor is not None and editor.window.winfo_exists()and getattr(editor,'has_unsaved',editor.dirty):
            messagebox.showinfo('Save queued corrections','Save or discard the edited and queued bill corrections before preparing or posting.',parent=editor.window);return False
        review=getattr(self.owner.app,'excel_window',None)
        if review is not None:
            for name in('mapping_window','customer_window'):
                child=getattr(review,name,None)
                if child is not None and child.winfo_exists():
                    messagebox.showinfo('Finish ledger changes','Save or close customer / ledger settings, then check the posting amounts again.',parent=child);return False
        return self.owner._files_current()

    def refresh(self):
        if not self.allowed():return
        if self.buyer_rows:
            self.queue_filter.set('All new bills')
        self.buyer_rows=()
        self.buyer_context=None
        self.bundle=None;self.post_button.state(['disabled'])
        self.render()
        self.prepared_profile=None;self.prepared_mappings=None;self.prepared_port=None
        profile=deepcopy(self.owner.app.profile);mappings=deepcopy(self.owner._mappings());port=self.owner.app.vars['port'].get()
        approved=deepcopy(getattr(self.owner,'session',{}).get('approved_adjustments',{}))
        collection_reviews=deepcopy(getattr(self.owner,'session',{}).get('collection_reviews',[]))
        self.prepared_reviews=deepcopy(collection_reviews)
        self.prepared_adjustments=deepcopy(approved)
        def done(bundle):
            if not self.window.winfo_exists()or not self.valid_context():return
            if profile!=self.owner.app.profile or mappings!=self.owner._mappings()or port!=self.owner.app.vars['port'].get()or collection_reviews!=getattr(self.owner,'session',{}).get('collection_reviews',[]) or approved!=getattr(self.owner,'session',{}).get('approved_adjustments',{}):
                self.note.set('The review, account settings or Tally connection changed. Prepare the amounts again.');return
            self.prepared_profile=deepcopy(profile);self.prepared_mappings=deepcopy(mappings);self.prepared_port=port
            self.owner.result=bundle['check'];self.owner._persist();self.owner.render()
            log=getattr(self.owner,'log_check_result',None)
            if callable(log):log(bundle['check'])
            self.bundle=bundle
            self.render()
        message='Checking Tally totals and remaining bills…'
        self.note.set(message)
        self.owner.app.run_job(message,
            lambda:prepare_posting(profile,mappings,self.reports,self.period,port,approved,progress=getattr(self.owner.app,'report_progress',None),collection_reviews=collection_reviews,transfer_dir=self.owner._data_dir()),done,
            on_error=self.show_job_error)

    def render(self):
        for table in(self.totals,self.table):
            for row in table.get_children():table.delete(row)
        self.visible={}
        from simple_corrections import available
        count=len(available(self.bundle))
        self.quick_button.configure(text='Fix pending bills'+(f' ({count})' if count else ''))
        self.quick_button.state(['!disabled'] if count and not self.posting else ['disabled'])
        self.scope_note.set('Pending and existing bills are excluded.')
        self.post_button.configure(text='Post all ready to Tally')
        self.show_detail()
        if not self.bundle:
            self.post_button.state(['disabled'])
            if self.buyer_rows:
                self.scope_note.set('Buyer edits only. Recheck amounts to enable posting.')
                self.post_button.configure(text='Recheck before posting')
                query=self.search.get().strip().casefold()
                for idx,(reference,day,total,reason) in enumerate(self.buyer_rows):
                    if self.queue_filter.get()=='Ready' or query not in (reference+' '+day+' '+reason).casefold():continue
                    key='buyer-'+str(idx)
                    self.visible[key]=SimpleNamespace(kind='Sales',status='Needs correction',message=reason,
                                                      draft=dict(reference=reference,date=day,total=total))
                    self.table.insert('','end',iid=key,values=(day,'Sales',reference,money(total),'Review buyer'))
            return
        totals=self.bundle['totals']
        for row in totals['rows']:
            self.totals.insert('','end',values=(LABELS[row['field']],)+tuple(money(row[key])for key in('gstr','tally','ready_new','after_posting','remaining')))
        saved={(v.get('date'),ref)for v in self.bundle['check'].get('sales_snapshot',{}).get('vouchers',[])if not v.get('cancelled')and not v.get('optional')for ref in(v.get('reference'),v.get('voucher_number'))if ref}
        for index,item in enumerate(self.bundle['items']):
            if item.status in('Duplicate','Saved','Zero-value bill'):continue
            d=item.draft
            if item.kind=='Sales':
                if(d.get('date'),d.get('reference'))in saved:continue
            if self.queue_filter.get()=='Ready'and item.status!='Ready':continue
            if self.queue_filter.get()=='Needs correction'and item.status=='Ready':continue
            if self.search.get().strip().casefold()not in(' '.join(str(d.get(key,''))for key in('reference','date','party','buyer_name'))+' '+item.message).casefold():continue
            key=str(index);self.visible[key]=item
            label=item.status
            if item.status=='Needs correction':
                from pending_guidance import pending_guide
                label=pending_guide({'reason':item.message})['group_label']
            self.table.insert('','end',iid=key,values=(item.draft.get('date'),item.kind,item.draft.get('reference'),money(item.draft.get('total')),label))
        count=sum(i.status=='Ready' for i in self.bundle['items'])
        hidden=count-sum(i.status=='Ready' for i in self.visible.values())
        if count:self.post_button.configure(text=f'Post all {count} ready entries')
        if hidden:
            self.scope_note.set(f'Ready entries hidden by filters  {hidden}   ·   Posting includes all {count}.')
        ro=self.bundle.get('mappings',{}).get('roundoff')
        recorded=sum((Decimal(str(e['amount']))for v in self.bundle['check'].get('sales_snapshot',{}).get('vouchers',[])if not v.get('cancelled')and not v.get('optional')for e in v.get('entries',[])if e['ledger']==ro),Decimal(0))if ro else None
        self.note.set(f"{totals['ready_sales']} new Sales, {totals.get('ready_journals',0)} advance Journals and {totals['ready_receipts']} Receipts ready. {totals['held_sales']} unposted Sales need attention. {totals.get('existing_review',0)} existing bills need review. {totals.get('zero_sales',0)} zero-value bills need no entry. New round-off {money(totals['ready_roundoff'])}. Tally round-off {money(recorded)}.")
        if self.bundle.get('profile',{}).get('sales_tax_policy',{}).get('mode')=='Tally flat local tax':
            self.note.set(self.note.get()+' Tax follows dated Tally ledger rates. Select a bill to see its checked RoundOff.')
        if not(totals['ready_sales']or totals['ready_receipts']or totals.get('ready_journals'))and totals['held_sales']:
            self.note.set(self.note.get()+' Nothing is ready to post. Select a pending bill to see the required details or account correction.')
        self.post_button.state(['!disabled']if totals['ready_sales']or totals['ready_receipts']or totals.get('ready_journals')else['disabled'])

    def show_detail(self):
        selected=self.table.selection()
        item=self.visible.get(selected[0]) if selected else None
        self.fix_button.state(['!disabled'] if item is not None and not self.posting else ['disabled'])
        lines=[]
        if item is not None:
            d=item.draft
            if self.buyer_rows:
                self.detail.configure(state='normal')
                self.detail.delete('1.0','end')
                self.detail.insert('1.0',d['reference']+'  ·  Confirm this invoice buyer separately.\n'+item.message)
                self.detail.configure(state='disabled')
                return
            from review_guidance import next_step
            lines=[str(d.get('reference','')),item.status,'Next: '+next_step(item),item.message,'Narration: '+str(d.get('narration',''))]
            if item.kind=='Sales' and item.status=='Needs correction' and buyer_issue(item.message):
                lines[2]='Choose Edit / rectify bill to check who was invoiced.'
            from einvoice_details import review_lines
            lines+=review_lines(d,(self.bundle or{}).get('profile',self.owner.app.profile))
            for entry in d.get('entries',[]):lines.append(str(entry['ledger'])+'  '+('Dr '+money(entry['debit'])if entry.get('debit')else'Cr '+money(entry.get('credit'))))
        self.detail.configure(state='normal');self.detail.delete('1.0','end');self.detail.insert('1.0','\n'.join(lines));self.detail.configure(state='disabled')

    def post(self):
        if not self.bundle or not self.allowed():return
        if not self.prepared_settings_current():return
        ready=[i for i in self.bundle['items']if i.status=='Ready']
        if not ready:return
        total=self.bundle['totals'];refs='\n'.join(i.kind+' '+i.draft['reference']+' '+money(i.draft['total'])for i in ready[:18])
        if len(ready)>18:refs+=f'\nPlus {len(ready)-18} more listed ready entries.'
        text=f"Company: {self.company}\n\nPost {total['ready_sales']} Sales, {total.get('ready_journals',0)} advance Journals and {total['ready_receipts']} Receipts?\n\n{refs}\n\nSales debits the full customer amount. A separate Journal debits Room Advance and credits that customer. Receipts record new collections only. Pending bills are excluded. Sales and bill totals follow the checked reports. The selected Tally tax calculation is shown in each bill. Source-proven checkout RoundOff is limited to ₹2 per bill. Tally GST is checked after saving; uncertainty stops the batch. IRN stays pending."
        hidden=len(ready)-sum(i.status=='Ready' for i in self.visible.values())
        if hidden:
            text=f'This will post ALL {len(ready)} ready entries, including {hidden} hidden from the current list.\n\n'+text
        if not messagebox.askyesno('Post this prepared batch to Tally?',text,parent=self.window):return
        if not self.valid_context()or not self.prepared_settings_current():return
        bundle=self.bundle;self.bundle=None;self.post_button.state(['disabled'])
        self.render()
        self.cancel.clear();self.posting=True
        started_at=datetime.now(timezone.utc).isoformat();started=monotonic();saved_count=0
        from tally_client import TallyClient
        data_dir=self.owner._data_dir();client=TallyClient(self.owner.app.vars['port'].get())
        planned={(i.kind,i.draft.get('reference'),i.draft.get('date'))for i in ready}
        completed_approved=set();saved_approved=set()
        def progress(_completed,_count,item):
            nonlocal saved_count
            identity=(item.kind,item.draft.get('reference'),item.draft.get('date'))
            if identity not in planned:return
            completed_approved.add(identity)
            if item.status=='Saved':saved_approved.add(identity)
            saved_count=len(saved_approved)
            elapsed=max(0,monotonic()-started)
            report=getattr(self.owner.app,'report_progress',None)
            message=f'Saved {saved_count} of {len(planned)} approved entries · {int(elapsed)//60}m {int(elapsed)%60}s elapsed. {item.kind} {item.draft.get("reference","")} — {item.status}.'
            remaining=[i for i in ready if(i.kind,i.draft.get('reference'),i.draft.get('date'))not in completed_approved]
            if self.cancel.is_set():message='Stopping after the current entry. '+message
            elif item.status in('Failed','Not processed')or item.parsed.get('gst_review_required'):message+=' Posting needs checking.'
            elif remaining:message+=' Checking next '+remaining[0].kind+' '+str(remaining[0].draft.get('reference',''))+'…'
            if callable(report):report(message)
        def done(items):
            self.posting=False;self.stop_button.state(['disabled'])
            failures=[i for i in items if i.status=='Failed'or i.parsed.get('gst_review_required')or
                ((i.kind,i.draft.get('reference'),i.draft.get('date'))in planned and i.status=='Needs correction')]
            log=getattr(self.owner.app,'record_activity',None)
            if callable(log):
                counts=Counter(i.status for i in items)
                log('Posting result: '+', '.join(str(value)+' '+key for key,value in sorted(counts.items())))
                for item in failures:
                    log('Posting issue: '+item.kind+' '+str(item.draft.get('reference',''))+' | '+item.status+' | '+item.message)
            folder=data_dir/'posting_runs'
            from app import VERSION
            audit={'version':VERSION,'started_at':started_at,'finished_at':datetime.now(timezone.utc).isoformat(),
                'elapsed_seconds':round(monotonic()-started,2),'approved_entries':len(planned),'saved_entries':saved_count,
                'stopped_by_user':self.cancel.is_set(),'company':self.company,'period':self.period,'IRN':'Pending','before_totals':bundle['totals'],
                'rows':[{'kind':i.kind,'reference':i.draft.get('reference'),'date':i.draft.get('date'),'total':i.draft.get('total'),'status':i.status,'message':i.message,'gst_review_required':bool(i.parsed.get('gst_review_required')),'save_timings':i.parsed.get('save_timings',{}),'tax_calculation':i.draft.get('tally_tax_proof',{}).get('calculation')}for i in items]}
            try:
                folder.mkdir(parents=True,exist_ok=True)
                (folder/(datetime.now(timezone.utc).strftime('%Y%m%dT%H%M%S%fZ')+'.json')).write_text(json.dumps(audit,indent=2,ensure_ascii=False),encoding='utf-8')
            except OSError as error:
                record_error=getattr(self.owner.app,'record_error',None)
                if callable(record_error):record_error(type(error),error,error.__traceback__,'Saving the posting report')
                messagebox.showwarning('Could not write the posting report',
                    f'Tally confirmed {saved_count} of {len(planned)} approved entries. The local posting report could not be written. BillBridge will refresh the current Tally totals.\n\n{error}',
                    parent=self.window)
            if failures:messagebox.showwarning('Posting stopped for checking','\n'.join(i.draft.get('reference','')+': '+i.message for i in failures[:4])+'\nCheck existing vouchers before retrying.',parent=self.window)
            elapsed=max(0,monotonic()-started)
            message=('Posting stopped'if self.cancel.is_set()else'Posting finished')+f': {saved_count} of {len(planned)} approved entries saved in {int(elapsed)//60}m {int(elapsed)%60}s. Refreshing totals and pending bills…'
            self.note.set(message)
            report=getattr(self.owner.app,'report_progress',None)
            if callable(report):report(message)
            self.refresh()
        message=f'Posting {len(planned)} approved entries. Checking {ready[0].kind} {ready[0].draft.get("reference","")}…'
        self.note.set(message)
        self.owner.app.run_job(message,lambda:post_ready(bundle,client,data_dir/'posting_history.sqlite3',on_progress=progress,cancel_event=self.cancel),done,
                               on_error=self.show_job_error)
        self.stop_button.state(['!disabled'])

    def show_job_error(self,message):
        self.posting=False
        self.stop_button.state(['disabled'])
        self.bundle=None
        self.render()
        self.note.set('Action stopped. Check amounts and prepare bills again to reconcile any entries already saved.')
        messagebox.showerror('Could not finish',message,parent=self.window)

    def stop(self):
        if not self.posting:return
        self.cancel.set();self.stop_button.state(['disabled'])
        self.note.set('Stopping after the current entry finishes. Its Tally response and checks will complete; remaining entries will not be sent.')
        log=getattr(self.owner.app,'record_activity',None)
        if callable(log):log('Stop requested: finish the current posting request and checks, then stop before the next entry.')

    def same_settings(self):
        session=getattr(self.owner,'session',{})
        return (self.prepared_profile==self.owner.app.profile and self.prepared_mappings==self.owner._mappings()
                and self.prepared_port==self.owner.app.vars['port'].get()
                and self.prepared_reviews==session.get('collection_reviews',[])
                and self.prepared_adjustments==session.get('approved_adjustments',{}))

    def prepared_settings_current(self):
        if self.same_settings():return True
        self.bundle=None;self.render()
        self.note.set('The review, account settings or Tally connection changed. Prepare the amounts again before posting.')
        messagebox.showinfo('Check the updated settings',self.note.get(),parent=self.window)
        return False

    def close(self):
        if self.owner.app.busy:
            self.stop();return
        if getattr(self.owner,'posting_window',None)is self:self.owner.posting_window=None
        if self.window.winfo_exists():self.window.destroy()
