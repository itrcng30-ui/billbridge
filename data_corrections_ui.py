"""Edit one bill in preserved report copies, then recheck before posting."""
from copy import deepcopy
import tkinter as tk
from tkinter import ttk,messagebox

from report_corrections import inspect_bill,save_bill_correction,save_correction_batch,edit_number,validate_pos_edit
from monthly_workflow import check_review_source
from bill_correction_issues import build_bill_guidance

FIELDS=(('gstrate','GST %'),('taxablevalueofinvoice','Taxable amount'),('cgst','CGST'),('sgstutgst','SGST'),('igst','IGST'),('cessamount','Cess'),('othertaxes','Other tax'))

def display(value):return ''if value is None else str(value)


class BillDataWindow:
    def __init__(self,owner,reference=None,day=None):
        self.owner=owner;self.company=owner.company;self.period=deepcopy(owner.period);self.reports=deepcopy(owner.reports)
        self.bill=None;self.line=None;self.payline=None;self.loading=False;self.dirty=False;self.bills={};self.rows={};self.payments={}
        self.queued={}
        self.window=tk.Toplevel(owner.winfo_toplevel());self.window.title('BillBridge - Correct GSTR / XML data')
        width=min(1160,self.window.winfo_screenwidth()-40);height=min(840,self.window.winfo_screenheight()-90)
        self.window.geometry(f'{width}x{height}+{max(0,(self.window.winfo_screenwidth()-width)//2)}+25');self.window.minsize(min(960,width),min(700,height));self.window.protocol('WM_DELETE_WINDOW',self.close)
        self.search=tk.StringVar();self.review_filter=tk.StringVar(value='All bills');self.heading=tk.StringVar(value='Choose a bill on the left.');self.note=tk.StringVar(value='Changes are saved in a new report copy. Tally entries are checked separately.')
        self.issue_status=tk.StringVar(value='Choose a bill to see why it needs attention.');self.issue_headline=tk.StringVar();self.issue_checked=tk.StringVar()
        self.total=tk.StringVar();self.reason=tk.StringVar();self.buyer={k:tk.StringVar()for k in('name','gstin','place_of_supply','registration_type')};self.fields={k:tk.StringVar()for k,_ in FIELDS}
        self.payment_ledger=tk.StringVar();self.payment_amount=tk.StringVar()
        self.exclude_tips_suspense=tk.BooleanVar(value=False)
        self._build();self.load_bills()
        for var in self.fields.values():var.trace_add('write',lambda *_:self.update_line_preview())
        for var in[self.total,self.reason,*self.buyer.values(),*self.fields.values(),self.payment_ledger,self.payment_amount]:var.trace_add('write',lambda *_:self.mark_dirty())
        if self.owner.result.get('checked_at')and any(r.get('needs_review')for r in self.all_bills)and not reference:self.review_filter.set('Needs attention')
        found=next((key for key,row in self.bills.items()if row['invoice']==reference and(not day or row['date']==day)),None)if reference else next(iter(self.bills),None)
        if found is not None:self.bill_table.selection_set(found);self.select_bill()

    def _build(self):
        box=ttk.Frame(self.window,padding=14);box.pack(fill='both',expand=True)
        ttk.Label(box,text='Correct GSTR / XML data',style='Title.TLabel').pack(anchor='w')
        ttk.Label(box,text=self.company+' | '+self.period['from']+' to '+self.period['to'],wraplength=1100).pack(anchor='w',pady=4)
        ttk.Label(box,text='No need to change your IDS reports. Choose a bill and save your correction here. Your original files stay unchanged.',wraplength=1100).pack(anchor='w',pady=(0,8))
        footer=ttk.Frame(box);footer.pack(side='bottom',fill='x',pady=(8,0))
        ttk.Label(footer,text='Your note / action taken (required when saving)').pack(anchor='w')
        ttk.Entry(footer,textvariable=self.reason).pack(fill='x',pady=(2,6))
        buttons=ttk.Frame(footer);buttons.pack(fill='x')
        ttk.Button(buttons,text='Download final GSTR Excel',command=self.download).pack(side='left')
        self.save_button=ttk.Button(buttons,text='Save correction and check',style='Accent.TButton',command=self.save);self.save_button.pack(side='right')
        ttk.Button(buttons,text='Close',command=self.close).pack(side='right',padx=8)
        queuebar=ttk.Frame(footer);queuebar.pack(fill='x',pady=(5,0))
        self.queue_button=ttk.Button(queuebar,text='Queue correction & next bill',command=self.queue_next);self.queue_button.pack(side='left')
        ttk.Button(queuebar,text='Remove this queued edit',command=self.remove_queued).pack(side='left',padx=6)
        self.queue_note=tk.StringVar(value='Queue several corrections, then save them together with one Tally check.')
        ttk.Label(footer,textvariable=self.queue_note,wraplength=1000).pack(anchor='w',pady=3)
        ttk.Label(footer,textvariable=self.note,wraplength=1100).pack(anchor='w',pady=(6,0))
        panes=ttk.Panedwindow(box,orient='horizontal');panes.pack(fill='both',expand=True)
        left=ttk.Frame(panes);right=ttk.Frame(panes);panes.add(left,weight=1);panes.add(right,weight=4)
        ttk.Entry(left,textvariable=self.search).pack(fill='x',pady=(0,6));ttk.Label(left,text='Search bill or customer').pack(anchor='w')
        ttk.Combobox(left,textvariable=self.review_filter,values=('Needs attention','All bills'),state='readonly').pack(fill='x',pady=(4,6))
        bill_list=ttk.Frame(left);bill_list.pack(fill='both',expand=True)
        self.bill_table=ttk.Treeview(bill_list,columns=('bill','status'),show='headings',height=16,selectmode='browse')
        for key,label,width in(('bill','Bill number',170),('status','Issue / status',125)):self.bill_table.heading(key,text=label);self.bill_table.column(key,width=width,minwidth=75)
        scrollbar=ttk.Scrollbar(bill_list,orient='vertical',command=self.bill_table.yview);scrollbar.pack(side='right',fill='y');self.bill_table.configure(yscrollcommand=scrollbar.set)
        self.bill_table.pack(side='left',fill='both',expand=True);self.bill_table.bind('<<TreeviewSelect>>',lambda _:self.select_bill());self.search.trace_add('write',lambda *_:self.render_bills());self.review_filter.trace_add('write',lambda *_:self.render_bills())
        ttk.Label(right,textvariable=self.heading,wraplength=850,font=('Segoe UI',11,'bold')).pack(anchor='w',padx=8,pady=(0,8))
        ttk.Label(right,textvariable=self.issue_status,wraplength=800,font=('Segoe UI',10,'bold')).pack(anchor='w',padx=8,pady=(0,6))
        self.tabs=ttk.Notebook(right);self.tabs.pack(fill='both',expand=True,padx=(8,0));issue=ttk.Frame(self.tabs,padding=8);gstr=ttk.Frame(self.tabs,padding=8);xml=ttk.Frame(self.tabs,padding=8)
        self.gstr_tab=gstr;self.xml_tab=xml
        self.tabs.add(issue,text='Why correction?');self.tabs.add(gstr,text='Sales and GST');self.tabs.add(xml,text='Payments and narration')
        ttk.Label(issue,textvariable=self.issue_headline,wraplength=770).pack(anchor='w',pady=(0,4))
        ttk.Label(issue,textvariable=self.issue_checked,wraplength=770,style='Sub.TLabel').pack(anchor='w',pady=(0,6))
        links=ttk.Frame(issue);links.pack(side='bottom',fill='x',pady=(7,0))
        self.edit_gstr_button=ttk.Button(links,text='Edit Sales and GST',command=lambda:self.tabs.select(gstr));self.edit_gstr_button.pack(side='left')
        self.edit_xml_button=ttk.Button(links,text='Edit payments / narration',command=lambda:self.tabs.select(xml));self.edit_xml_button.pack(side='left',padx=6)
        explanation=ttk.Frame(issue);explanation.pack(fill='both',expand=True)
        explanation.rowconfigure(0,weight=1,minsize=100);explanation.rowconfigure(2,weight=1,minsize=95);explanation.columnconfigure(0,weight=1)
        amount_frame=ttk.Frame(explanation);amount_frame.grid(row=0,column=0,sticky='nsew')
        self.issue_amounts=ttk.Treeview(amount_frame,columns=('label','source','tally','difference'),show='headings',height=6)
        for key,label,width in(('label','Whole-bill amounts',175),('source','GSTR',135),('tally','Tally',135),('difference','Tally minus GSTR',145)):
            self.issue_amounts.heading(key,text=label);self.issue_amounts.column(key,width=width,minwidth=95,anchor='w'if key=='label'else'e')
        issue_y=ttk.Scrollbar(amount_frame,orient='vertical',command=self.issue_amounts.yview);issue_x=ttk.Scrollbar(amount_frame,orient='horizontal',command=self.issue_amounts.xview)
        self.issue_amounts.configure(yscrollcommand=issue_y.set,xscrollcommand=issue_x.set)
        amount_frame.rowconfigure(0,weight=1);amount_frame.columnconfigure(0,weight=1)
        self.issue_amounts.grid(row=0,column=0,sticky='nsew');issue_y.grid(row=0,column=1,sticky='ns');issue_x.grid(row=1,column=0,sticky='ew')
        self.issue_amounts.tag_configure('difference',background='#fff2cc')
        ttk.Label(explanation,text='Detected issue and what to check').grid(row=1,column=0,sticky='w',pady=(7,3))
        text_frame=ttk.Frame(explanation);text_frame.grid(row=2,column=0,sticky='nsew');text_frame.rowconfigure(0,weight=1);text_frame.columnconfigure(0,weight=1)
        self.issue_text=tk.Text(text_frame,height=6,wrap='word',font=('Segoe UI',10),state='disabled',padx=6,pady=6)
        text_y=ttk.Scrollbar(text_frame,orient='vertical',command=self.issue_text.yview);self.issue_text.configure(yscrollcommand=text_y.set)
        self.issue_text.grid(row=0,column=0,sticky='nsew');text_y.grid(row=0,column=1,sticky='ns')
        buyer=ttk.Frame(gstr);buyer.pack(fill='x')
        for n,(key,label)in enumerate((('name','Buyer name'),('gstin','Buyer GSTIN'),('place_of_supply','Place of supply'),('registration_type','Buyer type'))):
            r,c=divmod(n,2);ttk.Label(buyer,text=label).grid(row=2*r,column=c,sticky='w',padx=(0,10));ttk.Entry(buyer,textvariable=self.buyer[key]).grid(row=2*r+1,column=c,sticky='ew',padx=(0,10),pady=(0,6));buyer.columnconfigure(c,weight=1)
        amount=ttk.Frame(gstr);amount.pack(fill='x',pady=(0,7));ttk.Label(amount,text='Full bill total').pack(side='left');ttk.Entry(amount,textvariable=self.total,width=18).pack(side='left',padx=8)
        self.lines=ttk.Treeview(gstr,columns=('item','rate','taxable','cgst','sgst','igst'),show='headings',height=5,selectmode='browse')
        for key,label,width in(('item','Bill item',240),('rate','GST %',60),('taxable','Taxable',110),('cgst','CGST',95),('sgst','SGST',95),('igst','IGST',95)):
            self.lines.heading(key,text=label);self.lines.column(key,width=width,minwidth=50)
        self.lines.pack(fill='both',expand=True);self.lines.bind('<<TreeviewSelect>>',lambda _:self.select_line())
        self.line_heading=tk.StringVar(value='Select the item you want to edit below.')
        ttk.Label(gstr,textvariable=self.line_heading,font=('Segoe UI',10,'bold')).pack(anchor='w',pady=(6,0))
        form=ttk.Frame(gstr);form.pack(fill='x',pady=7)
        for n,(key,label)in enumerate(FIELDS):
            r,c=divmod(n,4);ttk.Label(form,text=label).grid(row=2*r,column=c,sticky='w',padx=(0,8));ttk.Entry(form,textvariable=self.fields[key],width=15).grid(row=2*r+1,column=c,sticky='ew',padx=(0,8),pady=(0,5));form.columnconfigure(c,weight=1)
        ttk.Label(gstr,text='Select a line to edit its amounts. Tax amounts remain exactly as entered; changes are rechecked against Tally.',wraplength=800).pack(anchor='w')
        self.xml_note=tk.StringVar(value='Move a payment between existing accounts or split its modes. The combined payment/advance debit total must stay the same.')
        ttk.Label(xml,textvariable=self.xml_note,wraplength=800).pack(anchor='w',pady=(0,8))
        self.payment_table=ttk.Treeview(xml,columns=('ledger','amount'),show='headings',height=5,selectmode='browse')
        self.payment_table.heading('ledger',text='Payment / advance account');self.payment_table.column('ledger',width=480);self.payment_table.heading('amount',text='Amount');self.payment_table.column('amount',width=160)
        self.payment_table.pack(fill='both',expand=True);self.payment_table.bind('<<TreeviewSelect>>',lambda _:self.select_payment())
        payment=ttk.Frame(xml);payment.pack(fill='x',pady=8)
        self.ledger_box=ttk.Combobox(payment,textvariable=self.payment_ledger,values=sorted(self.owner.app.profile.get('parties',[])),width=38);self.ledger_box.pack(side='left',fill='x',expand=True)
        self.payment_entry=ttk.Entry(payment,textvariable=self.payment_amount,width=15);self.payment_entry.pack(side='left',padx=6)
        self.add_payment_button=ttk.Button(payment,text='Add payment',command=self.add_payment);self.add_payment_button.pack(side='left')
        self.remove_payment_button=ttk.Button(payment,text='Remove selected',command=self.remove_payment);self.remove_payment_button.pack(side='left',padx=(6,0))
        self.offset_check=ttk.Checkbutton(xml,variable=self.exclude_tips_suspense,command=self.mark_dirty)
        ttk.Label(xml,text='Bill narration').pack(anchor='w');self.narration=tk.Text(xml,height=5,wrap='word',font=('Segoe UI',10));self.narration.pack(fill='x',pady=(3,0));self.narration.bind('<<Modified>>',self.narration_changed)

    def mark_dirty(self):
        if not self.loading and self.bill:self.dirty=True

    @property
    def has_unsaved(self):return self.dirty or bool(self.queued)

    def update_queue(self):
        count=len(self.queued)
        self.queue_note.set(f'{count} bill correction(s) queued locally. Save all to keep them and run one Tally check.' if count else
                            'Queue several corrections, then save them together with one Tally check.')
        self.save_button.configure(text=f'Save {count} queued corrections and check' if count else 'Save correction and check')

    def queue_current(self):
        if not self.bill:raise ValueError('Choose a bill first.')
        identity=(self.bill['reference'],self.bill['date'])
        if not self.dirty and identity in self.queued:return
        changes=self.changes();reason=self.reason.get().strip()
        if not reason:raise ValueError('Enter your note / action taken for this correction.')
        self.queued[identity]=dict(reference=identity[0],date=identity[1],changes=deepcopy(changes),reason=reason,
            snapshot=dict(rows=deepcopy(self.rows),payments=deepcopy(self.payments),buyer={k:v.get()for k,v in self.buyer.items()},
                          total=self.total.get(),narration=self.narration.get('1.0','end-1c'),exclude=self.exclude_tips_suspense.get()))
        self.dirty=False;self.update_queue();self.render_bills()
        key=next((k for k,r in self.bills.items()if(r['invoice'],r['date'])==identity),None)
        if key is not None:self.bill_table.selection_set(key)

    def queue_next(self):
        if not self.current_context()or not self.owner._allowed():return
        try:self.queue_current()
        except (ValueError,OSError,KeyError,TypeError)as error:
            messagebox.showerror('Check correction',str(error),parent=self.window);return
        keys=list(self.bills);selected=self.bill_table.selection()
        if selected:
            remaining=keys[keys.index(selected[0])+1:]+keys[:keys.index(selected[0])]
            target=next((k for k in remaining if(self.bills[k]['invoice'],self.bills[k]['date'])not in self.queued),None)
            if target is not None:self.bill_table.selection_set(target);self.bill_table.see(target);self.select_bill()

    def remove_queued(self):
        if not self.bill or not self.current_context()or not self.owner._allowed():return
        if self.dirty:
            messagebox.showinfo('Unsaved changes','Queue or discard the current edited fields before removing a queued correction.',parent=self.window);return
        identity=(self.bill['reference'],self.bill['date'])
        if identity in self.queued:
            del self.queued[identity];self.update_queue();self.bill=None;self.select_bill();self.render_bills()

    def narration_changed(self,_=None):
        if self.narration.edit_modified():self.mark_dirty();self.narration.edit_modified(False)

    def current_context(self):
        try:return self.owner.company==self.company and self.owner.app.profile.get('company')==self.company and self.owner.period==self.period and self.owner._selected_period()==self.period and self.owner.reports==self.reports
        except (AttributeError,ValueError,KeyError):return False

    def load_bills(self):
        from reconciliation import _source_invoices
        rows=[{'invoice':r['invoice'],'date':r['date'],'party':(r.get('buyer')or{}).get('name','')}
              for r in _source_invoices(self.reports['sales']['path'])if self.period['from']<=r['date']<=self.period['to']]
        self.all_bills=sorted(rows,key=lambda r:(r['date'],r['invoice']));self._update_bill_statuses();self.render_bills()

    def _mappings(self):
        if not self.current_context():return{}
        reader=getattr(self.owner,'_mappings',None)
        return reader()if callable(reader)else{}

    def _checked_result(self):
        if not self.current_context():return{}
        result=self.owner.result
        if result.get('company',self.company)!=self.company or result.get('period',self.period)!=self.period:return{}
        return result

    def _update_bill_statuses(self):
        mappings=self._mappings()
        for row in self.all_bills:
            guide=build_bill_guidance(self._checked_result(),self.reports,row['invoice'],row['date'],mappings=mappings)
            row.update(issue_status=guide['status'],needs_review=guide['needs_review'],issue_headline=guide['headline'])

    def render_bills(self):
        for key in self.bill_table.get_children():self.bill_table.delete(key)
        self.bills={};query=self.search.get().casefold().strip()
        for row in self.all_bills:
            if self.review_filter.get()=='Needs attention'and not row.get('needs_review'):continue
            if query and query not in ' '.join(str(row.get(k,''))for k in('invoice','date','party','issue_status','issue_headline')).casefold():continue
            key=str(len(self.bills));self.bills[key]=row;self.bill_table.insert('','end',iid=key,values=(row['invoice'],'Queued edit'if(row['invoice'],row['date'])in self.queued else row['issue_status']))

    def open_bill(self,reference,day=None):
        """Honor the newly selected posting bill when reusing this editor."""
        if not reference:return
        self.search.set('');self.review_filter.set('All bills');self.render_bills()
        found=next((key for key,row in self.bills.items()if row['invoice']==reference and(not day or row['date']==day)),None)
        if found is not None:
            self.bill_table.selection_set(found);self.bill_table.see(found);self.select_bill()

    def select_bill(self):
        selected=self.bill_table.selection()
        if not selected:return
        row=self.bills[selected[0]];identity=(row['invoice'],row['date'])
        if self.bill and identity==(self.bill['reference'],self.bill['date']):return
        if self.dirty and not messagebox.askyesno('Unsaved correction','Discard the unsaved changes and open this bill?',parent=self.window):
            previous=next((key for key,r in self.bills.items()if(r['invoice'],r['date'])==(self.bill['reference'],self.bill['date'])),None)
            if previous is not None:self.bill_table.selection_set(previous)
            else:self.bill_table.selection_remove(*selected)
            return
        if not self.current_context():messagebox.showinfo('Reopen corrections','The month or attached reports changed. Reopen the correction screen.',parent=self.window);return
        try:details=inspect_bill(self.reports,self.period,*identity,profile=self.owner.app.profile)
        except (OSError,ValueError,KeyError,TypeError)as error:
            details={'gstr_rows':[],'buyer':{},'can_edit_xml':False,'xml_error':str(error),'inspection_error':str(error),'xml':{'narration':'','settlements':[]}}
        self.loading=True
        try:
            self.bill={'reference':identity[0],'date':identity[1],'original':deepcopy(details)};self.line=None;self.payline=None
            self.rows={str(i):deepcopy(r)for i,r in enumerate(details['gstr_rows'])};self.payments={str(i):deepcopy(r)for i,r in enumerate(details.get('xml',{}).get('settlements',[]))}
            self.heading.set(identity[0]+' | '+identity[1]);self.reason.set('')
            self.refresh_guidance(update_list=False);self.tabs.select(0)
            for tab in(self.gstr_tab,self.xml_tab):self.tabs.tab(tab,state='disabled'if details.get('inspection_error')else'normal')
            for button in(self.save_button,self.edit_gstr_button,self.edit_xml_button):button.state(['disabled']if details.get('inspection_error')else['!disabled'])
            for key,var in self.buyer.items():var.set(display(details.get('buyer',{}).get(key)))
            first=next(iter(self.rows.values()),{'values':{}});self.total.set(display(first['values'].get('invoicevalue')))
            for var in self.fields.values():var.set('')
            self.narration.configure(state='normal');self.narration.delete('1.0','end');self.narration.insert('1.0',details.get('xml',{}).get('narration',''));self.narration.edit_modified(False)
            editable=details.get('can_edit_xml',False)
            self.exclude_tips_suspense.set(False)
            offset=details.get('xml',{}).get('tips_suspense')
            self.offset_check.pack_forget()
            if offset:
                self.offset_check.configure(text=f'Exclude reviewed TIPS and SUSPENSE ENTRY (₹{offset} each) from this bill')
                self.offset_check.pack(anchor='w',before=self.narration,pady=(0,6))
            for widget in(self.ledger_box,self.payment_entry,self.add_payment_button,self.remove_payment_button):widget.state(['!disabled']if editable else['disabled'])
            self.narration.configure(state='normal'if editable else'disabled')
            self.xml_note.set('Move a payment between existing accounts or split its modes. The combined payment/advance debit total must stay the same.'if editable else details.get('xml_error')or'No matching XML bill. You can still correct the Sales and GST details.')
            queued=self.queued.get(identity)
            if queued:
                saved=queued['snapshot'];self.rows=deepcopy(saved['rows']);self.payments=deepcopy(saved['payments'])
                for key,var in self.buyer.items():var.set(saved['buyer'][key])
                self.total.set(saved['total']);self.reason.set(queued['reason'])
                if editable:self.narration.delete('1.0','end');self.narration.insert('1.0',saved['narration']);self.narration.edit_modified(False)
                self.exclude_tips_suspense.set(saved['exclude'])
            self.render_lines();self.render_payments()
            self.note.set('Edit this report copy, then save and check. Existing Tally vouchers are not posted again.')
            if self.rows:
                from decimal import Decimal
                charged=next((key for key,row in self.rows.items()if any(Decimal(str(row['values'].get(k)or'0'))for k in('taxablevalueofinvoice','cgst','sgstutgst','igst'))),next(iter(self.rows)))
                self.lines.selection_set(charged);self.select_line()
            if self.payments:self.payment_table.selection_set(next(iter(self.payments)));self.select_payment()
            else:self.payment_ledger.set('');self.payment_amount.set('')
        finally:self.loading=False;self.dirty=False

    def refresh_guidance(self,update_list=True):
        if not self.bill:return
        if update_list:
            selected=(self.bill['reference'],self.bill['date']);self._update_bill_statuses();self.render_bills()
            key=next((key for key,row in self.bills.items()if(row['invoice'],row['date'])==selected),None)
            if key is not None:self.bill_table.selection_set(key)
        result=self._checked_result()
        guide=build_bill_guidance(result,self.reports,self.bill['reference'],self.bill['date'],self.bill['original'],self._mappings())
        self.issue_status.set(guide['status']);self.issue_headline.set(guide['headline'])
        self.issue_checked.set('From the last saved Tally check: '+guide['checked_at']if guide.get('checked_at')else'Check with Tally to refresh the explanation. No amount correction is assumed.')
        for key in self.issue_amounts.get_children():self.issue_amounts.delete(key)
        from monthly_ui import money
        from decimal import Decimal,InvalidOperation
        for amount in guide.get('amounts',[]):
            difference=amount.get('difference')
            try:different=difference is not None and Decimal(str(difference))!=0
            except(InvalidOperation,ValueError,TypeError):different=False
            self.issue_amounts.insert('','end',values=(amount['label'],money(amount.get('source')),money(amount.get('tally')),money(difference)),tags=('difference',)if different else())
        parts=[]
        details=self.bill['original']
        if details.get('can_edit_xml'):
            xml=details['xml']
            ledger=self._mappings().get('roundoff')
            recorded=[row['signed_amount'] for row in xml.get('ledger_entries',[]) if ledger and row['ledger']==ledger]
            label=', '.join(recorded) if recorded else 'No mapped RoundOff line found'
            settlements=', '.join(row['ledger']+' '+money(row['amount']) for row in xml['settlements'])
            parts.append('IDS checkout RoundOff: '+label+'\nIDS settlement: '+(settlements or 'Review settlement classification'))
        for item in guide.get('issues',[]):
            parts.append(item['title']+'\n'+item['detail']+'\nWhat to do: '+item['next_step'])
        parts.append('The comparison above is for the whole bill. The Sales and GST tab edits individual item lines.\nYour note below records what you changed; it is separate from the detected issue.')
        self.issue_text.configure(state='normal');self.issue_text.delete('1.0','end');self.issue_text.insert('1.0','\n\n'.join(parts));self.issue_text.configure(state='disabled')

    def render_lines(self):
        for key in self.lines.get_children():self.lines.delete(key)
        for key,row in self.rows.items():
            values=row['values'];self.lines.insert('','end',iid=key,values=tuple(display(values.get(k))for k in('itemdescription','gstrate','taxablevalueofinvoice','cgst','sgstutgst','igst')))

    def flush_line(self):
        if self.line in self.rows:
            for key,var in self.fields.items():
                if key in self.rows[self.line]['values']:self.rows[self.line]['values'][key]=var.get().strip()
            values=self.rows[self.line]['values']
            self.lines.item(self.line,values=tuple(display(values.get(k))for k in('itemdescription','gstrate','taxablevalueofinvoice','cgst','sgstutgst','igst')))

    def select_line(self):
        selected=self.lines.selection()
        if not selected:return
        target=selected[0]
        if target==self.line:return
        self.flush_line();self.line=target;loading=self.loading;self.loading=True
        for key,var in self.fields.items():var.set(display(self.rows[target]['values'].get(key)))
        self.line_heading.set('Editing item: '+display(self.rows[target]['values'].get('itemdescription'))+' (source row '+str(self.rows[target]['row'])+')')
        self.loading=loading

    def update_line_preview(self):
        if self.loading or self.line not in self.rows:return
        self.flush_line()

    def render_payments(self):
        for key in self.payment_table.get_children():self.payment_table.delete(key)
        for key,row in self.payments.items():self.payment_table.insert('','end',iid=key,values=(row['ledger'],row['amount']))

    def flush_payment(self):
        if self.payline in self.payments:
            self.payments[self.payline].update(ledger=self.payment_ledger.get().strip(),amount=self.payment_amount.get().strip())
            row=self.payments[self.payline];self.payment_table.item(self.payline,values=(row['ledger'],row['amount']))

    def select_payment(self):
        selected=self.payment_table.selection()
        if not selected:return
        target=selected[0]
        if target==self.payline:return
        self.flush_payment();self.payline=target;loading=self.loading;self.loading=True
        self.payment_ledger.set(self.payments[target]['ledger']);self.payment_amount.set(display(self.payments[target]['amount']));self.loading=loading

    def add_payment(self):
        if not self.bill or not self.bill['original'].get('can_edit_xml'):return
        self.flush_payment();key=str(max((int(k)for k in self.payments),default=-1)+1)
        self.payments[key]={'index':None,'ledger':'','amount':'0.00'};self.payline=None;self.render_payments();self.payment_table.selection_set(key);self.select_payment();self.dirty=True

    def remove_payment(self):
        if not self.bill or not self.bill['original'].get('can_edit_xml'):return
        selected=self.payment_table.selection()
        if not selected:return
        del self.payments[selected[0]];self.payline=None;self.render_payments();self.dirty=True
        if self.payments:self.payment_table.selection_set(next(iter(self.payments)));self.select_payment()

    def changes(self):
        if not self.bill:raise ValueError('Choose a bill first.')
        if self.bill['original'].get('inspection_error'):raise ValueError('This source bill cannot be edited yet. See Why correction? for the detected issue.')
        self.flush_line();self.flush_payment();old=self.bill['original'];changes={}
        buyer={k:v.get().strip()for k,v in self.buyer.items()if v.get().strip()!=display(old.get('buyer',{}).get(k))}
        if buyer:changes['buyer']=buyer
        original={(r['sheet'],r['row']):r for r in old['gstr_rows']};rows=[]
        for row in self.rows.values():
            before=original[(row['sheet'],row['row'])]['values'];values={k:display(v)for k,v in row['values'].items()if k in dict(FIELDS)and display(v)!=display(before.get(k))}
            if self.total.get().strip()!=display(before.get('invoicevalue')):values['invoicevalue']=self.total.get().strip()
            if values:rows.append({'row':row['row'],'sheet':row['sheet'],'values':values})
        if rows:
            try:
                for edit in rows:
                    for field,raw in edit['values'].items():edit_number(edit['row'],field,raw)
                validate_pos_edit(old.get('module'),self.bill['reference'],[r['values'] for r in original.values()],
                                  [dict(self.rows[k]['values'],invoicevalue=self.total.get().strip()) for k in self.rows])
            except ValueError:
                self.tabs.select(1)
                raise
            changes['gstr_rows']=rows
        xml={};note=self.narration.get('1.0','end-1c')
        if note!=old.get('xml',{}).get('narration',''):xml['narration']=note
        payments=list(self.payments.values())
        if payments!=old.get('xml',{}).get('settlements',[]):
            from decimal import Decimal,InvalidOperation
            for position,payment in enumerate(payments,1):
                if not payment['ledger'].strip():
                    self.tabs.select(self.xml_tab)
                    raise ValueError(f'Payment row {position} needs an account. Choose the account or remove the unused row.')
                try:amount=Decimal(payment['amount'])
                except (InvalidOperation,ValueError):amount=Decimal('NaN')
                if not amount.is_finite() or amount<=0:
                    self.tabs.select(self.xml_tab)
                    raise ValueError(f'Payment row {position} needs a positive amount.')
                from core import _decimal
                try:_decimal(payment['amount'])
                except ValueError as error:
                    self.tabs.select(self.xml_tab)
                    raise ValueError(f'Payment row {position} — {error}') from None
            expected=sum((Decimal(p['amount'])for p in old.get('xml',{}).get('settlements',[])),Decimal('0'))
            actual=sum((Decimal(p['amount'])for p in payments),Decimal('0'))
            if actual!=expected:
                self.tabs.select(self.xml_tab)
                raise ValueError(f'Payment total must remain {expected:.2f}. The edited rows total {actual:.2f}.')
            xml['settlements']=payments
        if self.exclude_tips_suspense.get():
            xml['exclude_tips_suspense']=True
        if xml:changes['xml']=xml
        if not changes:raise ValueError('Change a bill amount, buyer detail, payment account or narration first.')
        return changes

    def save(self):
        if not self.current_context()or not self.owner._allowed():return
        try:
            check_review_source(self.owner._data_dir(),self.company,self.period,self.reports)
            batch=bool(self.queued)
            if batch:
                if self.dirty:self.queue_current()
                updates=[{k:deepcopy(v)for k,v in row.items()if k!='snapshot'}for row in self.queued.values()]
            else:
                changes=self.changes();reason=self.reason.get().strip()
                if not reason:raise ValueError('Enter your note / action taken for this correction.')
            if not self.owner._files_current():return
            self.owner.invalidate_sales_preview()
        except (ValueError,OSError,KeyError,TypeError)as error:messagebox.showerror('Check correction',str(error),parent=self.window);return
        reference,day=self.bill['reference'],self.bill['date'];profile=deepcopy(self.owner.app.profile);reports=deepcopy(self.reports)
        previous_checked=deepcopy(self.owner.result)
        def done(value):
            if not self.current_context():
                messagebox.showinfo('Correction copy saved','The selected month changed. Reopen that month and attach the saved correction copies.',parent=self.window);return
            from approved_decisions import carry_forward
            o=self.owner
            previous=(o.session,o.reports,o.result)
            try:
                check_review_source(o._data_dir(),self.company,self.period,self.reports)
                session=deepcopy(o.session)
                session.setdefault('original_reports',reports)
                session.setdefault('report_corrections',[]).extend(value['corrections']if batch else[value['audit']])
                session['approved_adjustments']=carry_forward(session.get('approved_adjustments',{}),previous_checked)
                o.session,o.reports,o.result=session,value['reports'],{}
                o._persist()
            except Exception as error:
                o.session,o.reports,o.result=previous
                messagebox.showerror('Review unchanged',str(error),parent=self.window)
                return
            self.reports=deepcopy(value['reports'])
            self.queued.clear();self.update_queue();self.owner.render();self.dirty=False
            self.note.set('Correction saved in new report copies. Checking against Tally now…');self.owner.note.set(self.note.get())
            self.bill=None
            self.select_bill()
            posting=getattr(self.owner,'posting_window',None)
            if posting is not None and posting.window.winfo_exists():
                posting.source_corrected();posting.refresh()
            else:self.owner.check()
        job=(lambda:save_correction_batch(reports,self.period,self.company,self.owner._data_dir(),updates,profile=profile))if batch else(
            lambda:save_bill_correction(reports,self.period,self.company,self.owner._data_dir(),reference,day,changes,reason,profile=profile))
        self.owner.app.run_job('Saving the corrected report copies and change history…',job,done)

    def download(self):
        if self.has_unsaved:messagebox.showinfo('Save the correction first','Save the edited and queued corrections and finish the Tally check before downloading the final Excel report.',parent=self.window);return
        if self.current_context():self.owner.export_final_gstr()

    def close(self):
        if self.owner.app.busy:return
        if self.has_unsaved and not messagebox.askyesno('Unsaved correction','Close and discard the unsaved and queued changes?',parent=self.window):return
        if getattr(self.owner,'data_corrections_window',None)is self:self.owner.data_corrections_window=None
        self.window.destroy()
