"""Single in-window receipt, issue, item matching and CAPEX workflow."""
from copy import deepcopy
from decimal import Decimal
from pathlib import Path
import json,tkinter as tk
from settings_ui import dialog_options
from tkinter import ttk,filedialog,messagebox,simpledialog
from stock_workflow import (apply_review_dates,attach_reports,capex_issue_links,defaults,digest,direct_links,freight_reviews,
                            invoice_date_reviews,load_saved_review,prepare,printed_freight,remember,remember_active_review,
                            proportional_freight,reviewed_freight,reviewed_invoice_date,save_freight_review,save_invoice_date_review)
from stock_workflow_tally import ExistingIssueCoverage,IssueCoverageConflict,StockTally
from tally_client import TallyClient
import stock_valuation_ui
import stock_valuation

def charge_details(bill,freight=None):
    lines=[f"{note['sheet']} row {note['row']} | {note['label']} ₹{note['amount']} | Compare GRR ₹{bill['total']} with the supplier invoice."
           for note in bill.get('charge_notes',[]) if note['label']!='FRC' or not freight]
    if freight:
        try:
            approved=reviewed_freight(bill,freight)
            label='Included freight' if approved.get('included') is True else 'Extra freight'
            lines.append(f"{label} ₹{approved['amount']} | {approved['ledger']} | {approved['cost_centre']}")
            lines.append(f"GRR ₹{bill['total']} | Confirmed supplier payable ₹{approved['payable']}")
            if 'item_freight' in approved:
                lines.extend(f"{x['description']} | Included freight ₹{approved['item_freight'][x['id']]}" for x in bill['items'])
        except ValueError as error:lines.append(str(error))
    return lines

def pending_text(totals):
    return (f"Supplier bills {totals['bills']} (₹{totals['bill_amount']})   |   "
            f"Consumption vouchers {totals['consumption']} (₹{totals['consumption_amount']})   |   "
            f"Stock in {totals['stock_in']} / out {totals['stock_out']}")

def save_state(checked,reviewed):
    if not checked or 'pending_totals' not in checked:
        return False,'Check with Tally to see what remains for the selected dates.'
    if not checked['pending']:
        return False,'Selected batch verified. No entries left to post. Open Pending bills & consumption to check the full registers.'
    if checked['shortages']:
        return False,'Entire batch on hold. '+str(checked['shortages'][0])+'   |   See Posting status for details.'
    if checked.get('cost_hold'):return False,'Open Stock valuation and review the issue costs before saving.'
    action='Ready to save' if reviewed else 'Tick the review box to enable Save'
    return bool(reviewed),action+'   |   '+pending_text(checked['pending_totals'])

def posting_status(status,checked):
    if checked and checked.get('shortages') and status=='Ready':
        return 'Batch on hold • stock shortage'
    return status

class StockWorkspace(ttk.Frame):
    def __init__(self,parent,app):
        super().__init__(parent,padding=12);self.app=app;self.batch=None;self.settings={};self.decisions={};self.masters=None;self.plan=None;self.checked=None;self.selected=None;self.rows_by_id={};self.running=False;self.full_audit=None
        bar=ttk.Frame(self);bar.pack(fill='x',pady=(0,4))
        for title,fn in [('Attach two reports',self.attach),('Load saved review',self.saved),
                         ('Pending bills & consumption',self.show_pending_registers),('Backdated entries',self.check_earlier_bills)]:
            ttk.Button(bar,text=title,command=fn,style='Accent.TButton' if fn==self.attach else 'TButton').pack(side='left',padx=(0,7))
        dates=ttk.Frame(self);dates.pack(fill='x',pady=3)
        from closing_stock_ui import open_closing
        from stock_expense_match import open_missing
        ttk.Button(bar,text='Match missing expenses',command=lambda:open_missing(self)).pack(side='left',padx=(0,7))
        tools=ttk.Menubutton(bar,text='Stock tools');tools.pack(side='right')
        self.stock_tools=tk.Menu(tools,tearoff=False)
        tools.configure(menu=self.stock_tools)
        for title,fn in [('Refresh Tally accounts / items',self.refresh_masters),
                         ('Create missing stock items',self.create_items),
                         ('Review repeated bill numbers',self.review_receipt_references),
                         ('Excel closing stock',lambda:open_closing(self))]:
            self.stock_tools.add_command(label=title,command=fn)
        self.review_dates={}
        ttk.Button(dates,text='Stock valuation',command=lambda:stock_valuation_ui.show(self)).pack(side='right',padx=(5,0))
        ttk.Label(dates,text='Review dates').pack(side='left',padx=(3,8))
        for key,label in [('from','From'),('to','To')]:
            var=tk.StringVar();self.review_dates[key]=var
            ttk.Label(dates,text=label).pack(side='left',padx=(0,4))
            ttk.Entry(dates,textvariable=var,width=12).pack(side='left',padx=(0,8))
        ttk.Button(dates,text='Apply dates',command=self.apply_dates).pack(side='left',padx=(0,8))
        ttk.Label(dates,text='YYYY-MM-DD. Leave blank for all dates.',style='Sub.TLabel').pack(side='left')
        self.edited_ids=set()
        self.backdated_status=tk.StringVar()
        audit_label=ttk.Label(self,textvariable=self.backdated_status,wraplength=900,justify='left')
        audit_label.bind('<Configure>',lambda event:audit_label.configure(wraplength=max(1,event.width-4)))
        self.notice=tk.StringVar(value='Attach the Receipt Register and dated consumption / issue register.')
        self.summary=tk.StringVar()
        for variable,font in ((self.notice,('Segoe UI',10)),(self.summary,('Segoe UI',11,'bold'))):
            label=ttk.Label(self,textvariable=variable,font=font,wraplength=900,justify='left')
            label.pack(fill='x',pady=2)
            label.bind('<Configure>',lambda event,widget=label:widget.configure(wraplength=max(1,event.width-4)))
        confirmations=ttk.Frame(self);confirmations.pack(fill='x',pady=(2,3))
        for column in range(3):confirmations.columnconfigure(column,weight=1,uniform='checks')
        def show_audit(*_):
            if self.backdated_status.get():audit_label.pack(fill='x',pady=2,before=confirmations)
            else:audit_label.pack_forget()
        self.backdated_status.trace_add('write',show_audit)
        self.flags={}
        checks=[('confirmed_totals','Invoice totals and freight reviewed'),
                ('gross_cost','Full bill cost, no separate input GST'),
                ('actual_use','Actual use excludes linked CAPEX')]
        for column,(key,title) in enumerate(checks):
            var=tk.BooleanVar();self.flags[key]=var
            ttk.Checkbutton(confirmations,text=title,variable=var,command=self.change_flags).grid(row=0,column=column,sticky='w')
        foot=ttk.Frame(self);foot.pack(side='bottom',fill='x',pady=(5,0))
        ttk.Button(foot,text='Check with Tally',command=self.check,style='Accent.TButton').pack(side='left')
        self.reviewed=tk.BooleanVar()
        ttk.Checkbutton(foot,text='I reviewed the matched accounts, quantities and CAPEX',variable=self.reviewed,command=self.update_save_state).pack(side='left',padx=8)
        self.save_button=ttk.Button(foot,text='Save reviewed batch to Tally',command=self.save)
        self.save_button.pack(side='right')
        self.save_button.state(['disabled'])
        self.pending_summary=tk.StringVar()
        ttk.Label(self,textvariable=self.pending_summary,font=('Segoe UI',10,'bold'),
                  wraplength=900).pack(side='bottom',fill='x',pady=(3,0))
        self.detail=tk.Text(self,height=3,wrap='word',font=('Segoe UI',10),state='disabled')
        detail_scroll=ttk.Scrollbar(self,orient='vertical',command=self.detail.yview)
        self.detail.configure(yscrollcommand=detail_scroll.set)
        detail_frame=ttk.Frame(self)
        detail_frame.pack(side='bottom',fill='x')
        detail_scroll.pack(in_=detail_frame,side='right',fill='y')
        self.detail.pack(in_=detail_frame,side='left',fill='x',expand=True)
        split=ttk.Panedwindow(self,orient='horizontal');split.pack(fill='both',expand=True,pady=8)
        left=ttk.Frame(split);right=ttk.Frame(split,padding=8,width=365);right.pack_propagate(False);split.add(left,weight=4);split.add(right,weight=2)
        def keep_editor_visible(event):
            if event.width<640:return
            try:
                position=split.sashpos(0);bounded=max(300,min(position,event.width-325))
                if bounded!=position:split.sashpos(0,bounded)
            except tk.TclError:pass
        split.bind('<Configure>',keep_editor_visible)
        searchbar=ttk.Frame(left);searchbar.pack(fill='x');ttk.Label(searchbar,text='Find bill, supplier or item').pack(side='left');self.search=tk.StringVar();ttk.Entry(searchbar,textvariable=self.search).pack(side='left',fill='x',expand=True,padx=8);self.search.trace_add('write',lambda *_:self.render())
        self.tabs=ttk.Notebook(left);self.tabs.pack(fill='both',expand=True,pady=5);self.trees={}
        for role,label in [('receipts','Supplier bills & items'),('issues','Consumption & direct issues'),('documents','Posting status')]:
            frame=ttk.Frame(self.tabs);self.tabs.add(frame,text=label)
            if role == 'documents':
                columns = ('document','date','type','status','capex')
                widths = (225,100,100,270,90)
            else:
                columns = ('document','item','qty','value','treatment','status')
                widths = (180,260,75,85,140,220)
            tree=ttk.Treeview(frame,columns=columns,show='headings',selectmode='browse');self.trees[role]=tree
            for key,width in zip(columns,widths):
                tree.heading(key, text='CAPEX ₹' if key == 'capex' else key.title())
                tree.column(key, width=width, minwidth=55, anchor='e' if key in ('qty','value','capex') else 'w')
            y=ttk.Scrollbar(frame,orient='vertical',command=tree.yview);x=ttk.Scrollbar(frame,orient='horizontal',command=tree.xview);tree.configure(yscrollcommand=y.set,xscrollcommand=x.set);tree.grid(row=0,column=0,sticky='nsew');y.grid(row=0,column=1,sticky='ns');x.grid(row=1,column=0,sticky='ew');frame.rowconfigure(0,weight=1);frame.columnconfigure(0,weight=1)
            tree.bind('<<TreeviewSelect>>',lambda event,role=role:self.select(role))
            tree.tag_configure('attention',background='#fff2cf')
        ttk.Label(right,text='Selected line',font=('Segoe UI',11,'bold')).pack(anchor='w');self.line_title=tk.StringVar();ttk.Label(right,textvariable=self.line_title,wraplength=330).pack(anchor='w',pady=5)
        self.fields={};self.boxes={}
        actions=ttk.Frame(self);actions.pack(side='bottom',fill='x',before=split)
        for title,fn in [('Apply line / remember item matches',self.apply_line),('Use expense account for this item group',self.apply_group),('Apply treatment to this whole bill',self.apply_bill)]:
            ttk.Button(actions,text=title,command=fn).pack(side='left',fill='x',expand=True,padx=2,pady=3)
        field_area=ttk.Frame(right);field_area.pack(fill='both',expand=True)
        canvas=tk.Canvas(field_area,highlightthickness=0,background='#f4f7fa');scroll=ttk.Scrollbar(field_area,orient='vertical',command=canvas.yview);canvas.configure(yscrollcommand=scroll.set);canvas.pack(side='left',fill='both',expand=True);scroll.pack(side='right',fill='y')
        field_form=ttk.Frame(canvas);window=canvas.create_window((0,0),window=field_form,anchor='nw')
        field_form.bind('<Configure>',lambda e:canvas.configure(scrollregion=canvas.bbox('all')));canvas.bind('<Configure>',lambda e:canvas.itemconfigure(window,width=e.width))
        for key,title in [('supplier','Supplier account'),('item','Tally stock item / new item name'),('store','Receiving store / source issue store'),('inventory','Inventory account'),('expense','Consumption expense account'),('cost_centre','Tally department / cost centre'),('treatment','This receipt line treatment'),('asset','CAPEX asset account')]:
            ttk.Label(field_form,text=title).pack(anchor='w',pady=(5,1));var=tk.StringVar();box=ttk.Combobox(field_form,textvariable=var,width=30);box.pack(fill='x');self.fields[key]=var;self.boxes[key]=box
            box.configure(postcommand=lambda key=key:self.filter_choices(key))
            if key=='treatment':box.state(['readonly'])
        ttk.Button(field_form,text='Create missing source departments',command=self.create_departments).pack(fill='x',pady=6)
        ttk.Button(field_form,text='Review supplier invoice date',command=self.review_invoice_date).pack(fill='x',pady=3)
        ttk.Button(field_form,text='Review received PO invoice',command=self.review_received_order).pack(fill='x',pady=3)
        ttk.Button(field_form,text='Review freight',command=self.review_freight).pack(fill='x',pady=3)
        ttk.Label(field_form,text='Type part of a name, then open its list to search. Accounts must match an existing Tally account. Apply before changing rows.',wraplength=310).pack(anchor='w',pady=6)
    def context(self):
        p=self.app.profile;s=p.get('posting_history_scope',{})
        if not p.get('company')or s.get('company')!=p['company']or not s.get('company_guid'):raise ValueError('Load the verified company profile first.')
        return p['company'],s['company_guid'],s['id']
    def data(self):
        from app import DATA
        return DATA
    def client(self):
        c,g,s=self.context();return StockTally(TallyClient(self.app.vars['port'].get()),c,g,s,self.data())
    def maps(self):
        p=self.data()/'excel_mappings.json'
        return json.loads(p.read_text(encoding='utf-8')).get(self.context()[0],{})if p.exists()else{}
    def reset(self):
        self.full_audit=None;self.backdated_status.set('')
        review=getattr(self,'backdated_window',None)
        if review is not None and review.winfo_exists():review.destroy()
        self.batch=None;self.masters=None;self.selected=None;self.settings={};self.decisions={};self.invalidate();self.summary.set('');self.notice.set('Attach the receipt and issue registers or load a saved review.')
        for var in self.review_dates.values():var.set('')
        for var in self.flags.values():var.set(False)
        self.render()
    def invalidate(self):
        self.plan=None;self.checked=None;self.reviewed.set(False);self.save_button.state(['disabled'])
        self.update_save_state()
    def update_save_state(self):
        enabled,message=save_state(self.checked,self.reviewed.get())
        self.pending_summary.set(message if self.batch else '')
        shortage=bool(self.checked and self.checked['shortages'])
        self.save_button.configure(text='Save blocked by stock shortage' if shortage else 'Save reviewed batch to Tally')
        self.save_button.state(['!disabled'] if self.batch and enabled else ['disabled'])
    def change_flags(self):
        if self.app.busy:
            for key,var in self.flags.items():var.set(self.decisions.get(key,False))
            return
        if self.batch:
            for key,var in self.flags.items():self.decisions[key]=var.get()
            self.invalidate();self.render()
    def run(self,label,job,done):
        if not self.app.can_start_import():return
        try:context=self.context()
        except Exception as e:self.error(e);return
        self.notice.set(label);self.running=True
        def accept(result):
            self.running=False
            try:
                if self.context()!=context:self.reset();return
                done(result)
            except Exception as e:stopped(str(e))
        def stopped(message):
            self.running=False;self.invalidate();self.render()
            if label=='Reading both reports…':self.backdated_status.set('Backdated comparison incomplete. Attach the current reports again.')
            self.error(message)
        self.app.run_job(label,job,accept,on_error=stopped)
    def error(self,e):self.notice.set(str(e));messagebox.showerror('Stock workflow needs review',str(e),parent=self)
    def attach(self):
        if not self.app.can_start_import():return
        try:
            c,g,s=self.context();a=filedialog.askopenfilename(**dialog_options(self,'imports'),parent=self,title='Choose the first IDS report (receipt or dated issue)',filetypes=[('Excel','*.xlsx')])
            if not a:return
            b=filedialog.askopenfilename(**dialog_options(self,'imports'),parent=self,title='Choose the other IDS report',filetypes=[('Excel','*.xlsx')])
            if not b:return
            date_filter=self.entered_dates()
            from receipt_references import load_reviews
            reference_reviews=load_reviews(self.data(),c,g)
            self.batch=None;self.selected=None;self.full_audit=None;self.backdated_status.set('Checking the full reports for backdated additions…')
            self.invalidate();self.render()
            adapter=self.client()
            def read():
                from stock_backdated import scan
                batch=attach_reports(a,b,c,g,date_filter,**({'receipt_reviews':reference_reviews}if reference_reviews else{}))
                return batch,scan(adapter,batch)
            def loaded(result):
                from stock_backdated import summary
                batch,audit=result;self.full_audit=audit;self.backdated_status.set(summary(audit)+'  Select Pending bills & consumption for the full list.')
                self.accept_batch(batch)
                if not date_filter:self.offer_new_dates()
            self.run('Reading both reports…',read,loaded)
        except Exception as e:self.error(e)
    def review_receipt_references(self):
        from receipt_references_ui import open_review
        open_review(self)
    def entered_dates(self):
        dates={key:var.get().strip() for key,var in self.review_dates.items()}
        return dates if any(dates.values()) else None
    def apply_dates(self,date_filter=None):
        if not self.app.can_start_import():return
        if not self.batch:self.error('Attach the two reports before applying review dates.');return
        dates=date_filter if date_filter is not None else self.entered_dates()
        batch=self.batch
        self.invalidate();self.render()
        self.run('Applying review dates to the attached reports…',
                 lambda:apply_review_dates(batch,dates),
                 lambda selected:self.accept_batch(selected,preserve_matches=True))
    def offer_new_dates(self,conflict=None):
        suggestion=self.client().suggest_new_dates(self.batch)
        if not suggestion:return None
        through,dates=suggestion
        if conflict and conflict.day>through:return None
        start,end=dates['from'],dates['to']
        message=(f"The latest verified posting is dated {through}. These reports also contain later dates.\n\n"
                 f"Review {start} to {end} from the attached files? "
                 "The full report is also checked for backdated additions. Use Backdated entries to review and prepare missing older entries.")
        if self.full_audit:
            from stock_backdated import summary
            message=summary(self.full_audit)+'\n\n'+message
        if conflict:
            notice=(f"{conflict.day} already has verified issues." if isinstance(conflict,ExistingIssueCoverage)
                    else f"{conflict.day} includes a change to an already sent date.")
            message=notice+'\n\n'+message
        if not messagebox.askyesno('Review new dates?',message,parent=self):return False
        self.apply_dates(dates)
        return True
    def coverage_ready(self,plan):
        try:self.client().check_coverage(plan)
        except IssueCoverageConflict as conflict:
            self.invalidate()
            later_dates=self.offer_new_dates(conflict)
            if later_dates is None:
                self.check_earlier_bills(conflict)
            elif not later_dates:
                self.notice.set(str(conflict))
            return False
        return True
    def saved(self):
        if not self.app.can_start_import():return
        try:c,g,s=self.context();self.run('Loading your saved source review…',lambda:load_saved_review(self.data(),c,g),self.accept_batch)
        except Exception as e:self.error(e)
    def show_pending_registers(self):
        if not self.app.can_start_import():return
        if not self.batch:
            self.error('Attach the receipt and dated issue registers or load a saved review first.')
            return
        from stock_pending import compare_registers
        batch=self.batch
        try:
            adapter=self.client()
            suppliers=dict(self.settings.get('suppliers',{}))
            def done(result):
                if self.batch is not batch:return
                from stock_rectify_ui import open_pending
                open_pending(self,adapter,batch,result)
                self.backdated_status.set(f"Full reports checked. Pending supplier bills {len(result['purchases'])}, consumption / return rows {len(result['consumption'])}, differences to verify {len(result['review'])}.")
            self.run('Comparing the full receipt and consumption registers with Tally…',
                     lambda:compare_registers(adapter,batch,suppliers),done)
        except Exception as error:self.error(error)

    def check_earlier_bills(self,conflict=None):
        if not self.app.can_start_import():return
        if not self.batch:self.error('Attach the receipt and dated issue reports first.');return
        adapter=self.client();batch=deepcopy(self.batch)
        def done(result):
            from stock_backdated import summary
            self.full_audit=result;self.backdated_status.set(summary(result));self.open_backdated_review(result)
        from stock_backdated import checked_scan
        self.run('Checking the full reports, backdated entries and Tally references…',lambda:checked_scan(adapter,batch),done)

    def open_backdated_review(self,result):
        from stock_backdated import summary,select_missing
        previous=getattr(self,'backdated_window',None)
        if previous is not None and previous.winfo_exists():previous.destroy()
        window=tk.Toplevel(self);self.backdated_window=window;window.title('BillBridge - Backdated entries')
        window.geometry('1000x650');window.minsize(760,500)
        box=ttk.Frame(window,padding=12);box.pack(fill='both',expand=True)
        ttk.Label(box,text=summary(result),wraplength=930,justify='left').pack(fill='x',pady=(0,8))
        ttk.Label(box,text='Review missing entries is available when there are new entries that pass the checks. Compare changed source records with the existing entries before posting.',wraplength=930).pack(fill='x')
        actions=ttk.Frame(box);actions.pack(side='bottom',fill='x',pady=(8,0))
        def review():
            try:
                if not self.app.can_start_import():return
                if not self.batch or (self.batch['company'],self.batch['guid'])!=(result['full']['company'],result['full']['guid'])or sorted((s['role'],s['sha256'])for s in self.batch['sources'])!=sorted((s['role'],s['sha256'])for s in result['full']['sources']):raise ValueError('The attached reports changed. Check Backdated entries again.')
                from stock_workflow import verify_sources
                verify_sources(self.batch)
                selected=select_missing(result);self.accept_batch(selected);window.destroy()
                self.notice.set('Missing older entries only. Match accounts, review CAPEX and consumption, then Check with Tally. Original posted vouchers are verified again before saving.')
            except Exception as error:messagebox.showerror('Backdated entries need review',str(error),parent=window)
        button=ttk.Button(actions,text='Review missing older entries',command=review);button.pack(side='left')
        if result['uncertain']or not(result['bills']or result['issues']):button.state(['disabled'])
        if result.get('revised_groups'):
            def compare_increases():
                window.destroy()
                self.show_pending_registers()
            ttk.Button(actions,text='Check pending bills and increases',command=compare_increases).pack(side='left',padx=6)
        ttk.Button(actions,text='Close',command=window.destroy).pack(side='right')
        text=tk.Text(box,wrap='word',font=('Segoe UI',10));scroll=ttk.Scrollbar(box,command=text.yview)
        text.configure(yscrollcommand=scroll.set);text.pack(side='left',fill='both',expand=True,pady=8);scroll.pack(side='right',fill='y')
        lines=['MISSING OLDER ENTRIES TO REVIEW']
        for bill in result['bills']:lines.append(f"{bill['date']} | Supplier bill {bill['supplier']} / {bill['invoice']} | ₹{bill['total']}")
        for row in result['issues']:lines.append(f"{row['date']} | {'Return'if row.get('issue_return')else'Consumption'} | {row['store']} / {row['department']} | {row['description']} | {row['quantity']} {row['unit']} | ₹{row['value']}")
        if not(result['bills']or result['issues']):
            if not any(result[key] for key in ('changed','uncompared','uncertain','later_bills','later_issues')):
                lines=['All attached entries are covered by saved posting records.',
                       'Close this window and choose Check with Tally to verify the saved vouchers and view their results.',
                       'Review missing older entries becomes available when additional older entries are found.']
            else:
                lines.append('No missing older entries are ready. Review the details below.')
        if result['changed'] or result['uncompared']:
            lines+=['','CHANGED SOURCE RECORDS AND EXISTING REFERENCES']+result['changed']+result['uncompared']
        if result.get('held_bills') or result.get('held_issues'):
            lines+=['','HELD ENTRIES','Review the changes or existing references for the same date first.']
        for bill in result.get('held_bills',[]):
            lines.append(f"{bill['date']} / {bill['supplier']} / bill {bill['invoice']} / GRR {bill['grr']} / ₹{bill['total']}")
        for row in result.get('held_issues',[]):lines.append(f"Held issue {row['date']} / {row['store']} / {row['description']} / ₹{row['value']}: review this date first.")
        text.insert('1.0','\n'.join(lines));text.configure(state='disabled')
    def review_invoice_date(self):
        if self.app.busy:return
        selected=self.rows_by_id.get(self.selected)
        if not selected or selected[0]!='receipts':
            self.error('Select a supplier receipt line first.');return
        bill=selected[1]
        try:
            prior=self.settings.get('invoice_dates',{}).get(bill['id'],{})
            day=simpledialog.askstring('Verify supplier invoice date',
                    f"{bill['supplier']} / {bill['invoice']}\nGoods receipt {bill['date']}\n\nEnter the date printed on the supplier invoice (YYYY-MM-DD).",
                    initialvalue=prior.get('invoice_date',bill['invoice_date']),parent=self)
            if day is None:return
            evidence=simpledialog.askstring('Supplier invoice evidence','Enter the invoice file name or reference used to check the date.',
                                             initialvalue=prior.get('evidence',''),parent=self)
            if evidence is None:return
            record=save_invoice_date_review(self.data(),self.batch,bill,day.strip(),evidence)
            self.settings.setdefault('invoice_dates',{})[bill['id']]=record
            self.invalidate();self.render();self.select('receipts')
            self.notice.set(f"Supplier invoice date {record['invoice_date']} recorded for {bill['invoice']}. Goods receipt date {bill['date']}.")
        except Exception as e:self.error(e)
    def review_received_order(self):
        if self.app.busy:return
        selected=self.rows_by_id.get(self.selected)
        if not selected or selected[0]!='receipts':self.error('Select a supplier receipt line first.');return
        bill=selected[1]
        try:
            if not messagebox.askyesno('Confirm received PO invoice',f"{bill['supplier']} / {bill['invoice']}\nGRR {bill['grr']} | ₹{bill['total']}\n\nIs this the final supplier invoice, with all listed goods received? A purchase order alone is insufficient.",parent=self):return
            evidence=simpledialog.askstring('Final invoice evidence','Enter the final invoice file name or reference used for this confirmation.',initialvalue=bill['invoice'],parent=self)
            if evidence is None:return
            from stock_workflow import save_received_order_review
            record=save_received_order_review(self.data(),self.batch,bill,evidence,True,True)
            self.settings.setdefault('received_order_reviews',{})[bill['id']]=record
            self.invalidate();self.render();self.notice.set('Final PO invoice and goods receipt confirmed. Check with Tally again before posting.')
        except Exception as error:self.error(error)

    def review_freight(self):
        if self.app.busy:return
        selected=self.rows_by_id.get(self.selected)
        bill=None
        if self.tabs.index('current')==2 and self.batch:
            rows=self.trees['documents'].selection()
            bill=next((b for b in self.batch['bills'] if 'P'+b['id'] in rows),None)
        elif self.tabs.index('current')==0 and selected and selected[0]=='receipts':
            bill=selected[1]
        if bill is None:
            self.error('Select a supplier bill under Posting status or a line under Supplier bills & items.');return
        try:
            amount=printed_freight(bill)
            if not self.masters:raise ValueError('Open Stock tools and refresh Tally accounts / items first.')
            prior=self.settings.get('freight_reviews',{}).get(bill['id'],{})
            payable=simpledialog.askstring('Confirm freight payable',
                f"{bill['supplier']} / {bill['invoice']}\nGRR ₹{bill['total']} | Printed freight ₹{amount:.2f}.\n\nEnter the final supplier payable. Enter the GRR amount if it already includes freight.",
                initialvalue=prior.get('payable',''),parent=self)
            if payable is None:return
            ledgers=self.masters['ledgers']
            candidates=[name for name in ledgers if 'freight' in name.casefold()]
            name=simpledialog.askstring('Freight ledger','Enter the exact existing Tally freight expense ledger.',
                initialvalue=prior.get('ledger',candidates[0] if len(candidates)==1 else ''),parent=self)
            if name is None:return
            name=name.strip()
            if name not in ledgers or ledgers[name].get('parent') in ('Fixed Assets','INVENTORYS','Sundry Creditors'):
                raise ValueError('Choose an existing freight expense ledger.')
            centre=''
            if ledgers[name].get('cost_centres'):
                links=direct_links(self.batch)
                centres={self.decisions['lines'].get(links.get(line['id']),{}).get('cost_centre','') for line in bill['items']}-{''}
                centre=simpledialog.askstring('Freight cost centre','Enter the exact existing Tally cost centre for the freight.',
                    initialvalue=prior.get('cost_centre',next(iter(centres)) if len(centres)==1 else ''),parent=self)
                if centre is None:return
                centre=centre.strip()
                if centre not in self.masters.get('cost_centres',{}):raise ValueError('Choose an existing Tally cost centre.')
            shares=None
            if (Decimal(payable.strip().replace(',',''))==Decimal(bill['total']) and len(bill['items'])>1
                    and any(self.decisions['lines'].get(x['id'],{}).get('treatment')!='CAPEX' for x in bill['items'])):
                shares={}
                suggestions=proportional_freight(bill)
                for row in bill['items']:
                    key=row['id']
                    share=simpledialog.askstring('Review included freight per item',
                        f"{bill['supplier']} / {bill['invoice']}\n{row['description']} | Receipt value ₹{row['value']}\n\n"
                        f"Enter this item's share of ₹{amount:.2f}. The suggested proportional share is ₹{suggestions[key]}.",
                        initialvalue=prior.get('item_freight',{}).get(key,suggestions[key]),parent=self)
                    if share is None:return
                    shares[key]=share.strip().replace(',','')
            record=save_freight_review(self.data(),self.batch,bill,payable,name,centre,shares)
            self.settings.setdefault('freight_reviews',{})[bill['id']]=record
            self.invalidate();self.render();self.select('receipts')
            self.notice.set(f"Freight ₹{record['amount']} reviewed for {bill['invoice']}. Supplier payable ₹{record['payable']}.")
        except Exception as e:self.error(e)
    def accept_batch(self,batch,preserve_matches=False):
        if self.full_audit and sorted((s['role'],s['sha256'])for s in batch['sources'])!=sorted((s['role'],s['sha256'])for s in self.full_audit['full']['sources']):
            self.full_audit=None;self.backdated_status.set('Different source files loaded. Use Backdated entries to compare the full month.')
        settings,decisions=defaults(batch,self.data(),self.maps(),self.masters)
        remember_active_review(self.data(),batch)
        edited=set()
        if preserve_matches:
            edited=self.edited_ids.intersection(decisions['lines'])
            for key in edited:decisions['lines'][key]=self.decisions['lines'][key]
            for bill in batch['bills']:
                supplier=bill['supplier']
                if supplier in self.settings['suppliers']:
                    settings['suppliers'][supplier]=self.settings['suppliers'][supplier]
        self.batch=batch;self.settings=settings;self.decisions=decisions
        self.edited_ids=edited;self.selected=None;self.line_title.set('Select a visible item line.');self.invalidate()
        for key,var in self.flags.items():var.set(self.decisions[key])
        for key,var in self.review_dates.items():var.set(batch.get('date_filter',{}).get(key,''))
        notes=[f"{bill['supplier']} / {bill['invoice']}\n"+'\n'.join(charge_details(bill,self.settings.get('freight_reviews',{}).get(bill['id'])))
               for bill in batch['bills'] if bill.get('charge_notes')]
        self.show_detail('\n\n'.join(notes))
        self.notice.set('Reports loaded. In Stock tools, refresh Tally accounts / items, then select a line.'
                        +(' Review printed charges against the supplier invoices before confirming totals.' if notes else ''))
        self.tabs.select(0);self.render()
    def refresh_masters(self):
        if not self.batch:self.error('Attach reports first.');return
        adapter=self.client()
        def done(m):
            self.masters=m
            # Fill only missing suggestions. Never replace a user's unsaved edit.
            settings,choices=defaults(self.batch,self.data(),self.maps(),m)
            for key,value in settings['suppliers'].items():self.settings['suppliers'].setdefault(key,value)
            for key,value in choices['lines'].items():
                old=self.decisions['lines'].setdefault(key,{})
                for k,v in value.items():
                    if not old.get(k):old[k]=v
                # Prefer the existing exact code/unit item over a suggested
                # new name, but only before a live item was chosen by the user.
                if key not in self.edited_ids and old.get('item')not in{n['name']for n in m['items']}and value.get('item')in{n['name']for n in m['items']}:old['item']=value['item']
            self.invalidate();self.notice.set(f"Loaded {len(m['items'])} stock items and {len(m['ledgers'])} accounts. Match highlighted lines, then Check with Tally.");self.render()
        self.run('Reading current Tally accounts and stock items…',adapter.masters,done)
    def render(self):
        if not hasattr(self,'trees'):return
        for tree in self.trees.values():tree.delete(*tree.get_children())
        self.rows_by_id={}
        self.update_save_state()
        if not self.batch:
            self.summary.set('');self.line_title.set('');self.show_detail('')
            return
        query=self.search.get().casefold();links=direct_links(self.batch);prior=self.selected
        asset_issues=capex_issue_links(self.batch,self.decisions,links)
        grouped_receipts={row for entry in asset_issues.values() for row in entry.get('sources',[])}
        period=self.batch['period'];summary=f"{period['from']} to {period['to']}   |   "
        for b in self.batch['bills']:
            freight=self.settings.get('freight_reviews',{}).get(b['id'])
            try:freight=reviewed_freight(b,freight) if freight else None
            except ValueError:freight=None
            needs_charge_review=any(note['label']!='FRC' or not freight for note in b.get('charge_notes',[]))
            for x in b['items']:
                m=self.decisions['lines'].get(x['id'],{});kind=m.get('treatment','Inventory');status=self.line_status('receipts',b,x,m)
                if x['id']in links:
                    if status=='Matched':status='Direct receipt linked to one issue'
                if x['id'] in grouped_receipts and status=='Matched':
                    status='CAPEX receipt linked to combined issue'
                if freight:status+=' / Included freight reviewed' if freight.get('included') is True else ' / Extra freight reviewed'
                if needs_charge_review:status+=' / Check printed charge'
                text=' '.join([b['supplier'],b['invoice'],x['code'],x['description'],m.get('store',''),kind,m.get('asset',''),m.get('inventory',''),m.get('expense',''),status])
                if not query or query in text.casefold():self.trees['receipts'].insert('','end',iid=x['id'],values=(b['supplier']+' / '+b['invoice'],x['code']+' '+x['description'],x['quantity']+' '+x['unit'],x['value'],kind,status),tags=('attention',)if needs_charge_review or status.startswith(('Choose','New','Refresh'))else())
                self.rows_by_id[x['id']]=('receipts',b,x)
        for x in self.batch['issues']:
            treatment='Return to store'if x.get('issue_return')else'CAPEX use — no expense'if x['id']in asset_issues else'Direct use — linked'if x['id']in links.values()else'Consumption'
            status='CAPEX linked; no expense'if x['id']in asset_issues else self.line_status('issues',None,x,self.decisions['lines'].get(x['id'],{}))
            text=' '.join([x['date'],x['store'],x['department'],x['code'],x['description'],status])
            if not query or query in text.casefold():self.trees['issues'].insert('','end',iid=x['id'],values=(x['date']+' / '+x['store'],x['code']+' '+x['description'],x['quantity']+' '+x['unit'],x['value'],treatment,status+' / '+x['department']),tags=('attention',)if status.startswith(('Choose','New','Refresh'))else())
            self.rows_by_id[x['id']]=('issues',None,x)
        if self.plan:
            for d in self.plan['documents']:
                status='; '.join(d['errors'])or(self.checked or{}).get('statuses',{}).get(d['id'],'Not checked')
                status=posting_status(status,self.checked)
                values = (d['label'], d['date'], d['kind'], status, d.get('capex',''))
                if not query or query in ' '.join(map(str, values)).casefold():
                    self.trees['documents'].insert('', 'end', iid=d['id'], values=values)
            t=self.plan['totals'];summary+=f"Supplier bills ₹{t['purchases']}   |   CAPEX ₹{t['capex']}   |   Inventory receipts ₹{t['inventory_receipts']}   |   Expense issues ₹{t['expenses']}"
            if t.get('freight'):summary+=f"   |   Freight ₹{t['freight']}"
            if t.get('roundoff'):summary+=f"   |   RoundOff ₹{t['roundoff']}"
        else:summary+=f"Supplier receipts ₹{self.batch['supplier_total']}   |   Issue register ₹{self.batch['issue_total']}   |   {len(links)} direct-use links (includes CAPEX)"
        outside=self.batch.get('outside_range')
        if outside:summary+=f"\nOutside this review: {outside['receipts']} receipts and {outside['issues']} issue rows."
        self.summary.set(summary)
        if prior:
            for role in ('receipts','issues'):
                if self.trees[role].exists(prior):self.trees[role].selection_set(prior);break
            else:
                self.selected=None;self.line_title.set('Select a visible item line.')
    def line_status(self,role,b,x,m):
        if not self.masters:return'Refresh Tally lists first'
        ledgers=self.masters['ledgers'];items={z['name']:z for z in self.masters['items']}
        if b and self.settings['suppliers'].get(b['supplier'])not in ledgers:return'Choose supplier account'
        if m.get('treatment')=='CAPEX':return'Matched'if m.get('asset')in ledgers and ledgers[m['asset']]['parent']=='Fixed Assets'else'Choose asset account'
        if m.get('item')not in items:return'New item — create or match'
        if items[m['item']]['unit']!=x['unit']:return'Choose matching unit/item'
        if m.get('store')not in self.masters['stores']:return'Choose store'
        if m.get('inventory')not in ledgers:return'Choose inventory account'
        if role=='issues'and m.get('expense')not in ledgers:return'Choose expense account'
        if role=='issues'and ledgers[m['expense']].get('cost_centres')and m.get('cost_centre')not in self.masters.get('cost_centres',{}):return'Choose department / cost centre'
        return'Matched'
    def filter_choices(self,key):
        m=self.masters or{};values=[]
        if key=='treatment':values=['Inventory','CAPEX']
        elif key=='store':values=sorted(m.get('stores',{}))
        elif key=='item':values=sorted(x['name']for x in m.get('items',[]))
        elif key=='cost_centre':values=sorted(m.get('cost_centres',{}))
        elif key=='supplier':values=sorted(n for n,x in m.get('ledgers',{}).items()if x['parent']=='Sundry Creditors')
        elif key=='asset':values=sorted(n for n,x in m.get('ledgers',{}).items()if x['parent']=='Fixed Assets')
        elif key=='inventory':values=sorted(n for n,x in m.get('ledgers',{}).items()if x['parent']=='INVENTORYS')
        else:values=sorted(n for n,x in m.get('ledgers',{}).items()if x['parent']not in('Sundry Creditors','Fixed Assets','INVENTORYS'))
        term=''if key=='treatment'else self.fields[key].get().casefold();self.boxes[key]['values']=[v for v in values if term in v.casefold()]or values
    def select(self,role):
        tree=self.trees[role];chosen=tree.selection()
        if not chosen:return
        if role=='documents':
            if not self.plan:return
            d=next(x for x in self.plan['documents']if x['id']==chosen[0]);lines=[d['label']+' | '+d['date']]+d['errors']
            for index,s in enumerate(d['steps']):
                lines.append(s['kind']+' | '+s['date']+' | '+s['reference'])
                if index<len(d.get('narrations',[])):lines.append('Narration: '+d['narrations'][index])
                for e in s['entries']:lines.append(('Debit 'if Decimal(e['amount'])<0 else'Credit ')+e['ledger']+' ₹'+format(abs(Decimal(e['amount'])),'.2f'))
                for e in s['entries']:
                    for c in e.get('cost_allocations',[]):lines.append('Department: '+c['name']+' | ₹'+format(abs(Decimal(c['amount'])),'.2f'))
                for x in s['stock']:lines.append(x['item']+' | '+x['quantity']+' '+x['unit']+' | '+x['store']+' | ₹'+x['value'])
            self.show_detail('\n'.join(lines));return
        self.selected=chosen[0];_,b,x=self.rows_by_id[self.selected];m=self.decisions['lines'].get(self.selected,{})
        for key in ('supplier','treatment','asset'):self.boxes[key].state(['!disabled']if b else['disabled'])
        self.boxes['treatment'].state(['readonly']);self.boxes['store'].state(['!readonly']if b else['readonly'])
        self.line_title.set(x['code']+' '+x['description']+'\n'+x['quantity']+' '+x['unit']+' — ₹'+x['value'])
        for key,var in self.fields.items():var.set(self.settings['suppliers'].get(b['supplier'],'')if key=='supplier'and b else m.get(key,''))
        if b and self.selected in direct_links(self.batch):
            linked=direct_links(self.batch)[self.selected];self.fields['cost_centre'].set(self.decisions['lines'].get(linked,{}).get('cost_centre',''))
        details=['Supplier: '+b['supplier']+' / bill '+b['invoice']if b else'Issue department: '+x['department']+' / '+x['date']]
        if b:
            details.append(f"IDS invoice date {b['invoice_date']} | Goods receipt {b['date']}")
            details.append('Receipt / GRR '+b['grr'])
            if b.get('posting_reference'):details.append('Reviewed posting reference '+b['posting_reference']+'; original invoice '+b['invoice'])
            review=self.settings.get('invoice_dates',{}).get(b['id'])
            if review:
                try:details.append('Verified supplier invoice date '+reviewed_invoice_date(b,review))
                except ValueError as e:details.append(str(e))
            details.extend(charge_details(b,self.settings.get('freight_reviews',{}).get(b['id'])))
        details.append('Direct receipts are paired with the supplied issue. No extra issue is generated. CAPEX is excluded from expense and ordinary stock movements.')
        self.show_detail('\n'.join(details))
    def show_detail(self,text):self.detail.configure(state='normal');self.detail.delete('1.0','end');self.detail.insert('1.0',text);self.detail.configure(state='disabled')
    def apply_line(self,whole_bill=False):
        if self.app.busy:return
        if not self.selected or self.selected not in self.rows_by_id:self.error('Select an item line first.');return
        try:
            role,b,x=self.rows_by_id[self.selected];values={k:v.get().strip()for k,v in self.fields.items()};supplier=values.pop('supplier')
            if role=='issues':values.pop('treatment',None);values.pop('asset',None);values['store']=x['store']
            self.decisions['lines'][x['id']]=values
            if b and supplier:self.settings['suppliers'][b['supplier']]=supplier
            department=x['department']if role=='issues'else''
            if b:
                linked=direct_links(self.batch).get(x['id']);department=next((z['department']for z in self.batch['issues']if z['id']==linked),'')
            if department and values.get('cost_centre'):
                self.settings.setdefault('departments',{})[department]=values['cost_centre']
                for z in self.batch['issues']:
                    if z['department']==department:self.decisions['lines'][z['id']]['cost_centre']=values['cost_centre']
            values['_department']=department
            if whole_bill:
                if not b:raise ValueError('Select a supplier bill line to apply its treatment to the bill.')
                for z in b['items']:self.decisions['lines'][z['id']].update(treatment=values.get('treatment','Inventory'),asset=values.get('asset',''))
            # Apply chosen item/account matches to this same code, not other
            # items or future CAPEX bills. Issue source stores remain intact.
            for key,(other_role,other_bill,z)in self.rows_by_id.items():
                if z['code']==x['code']and z['unit']==x['unit']:
                    target=self.decisions['lines'][key];target['item']=values.get('item','')
                    if target.get('store')==values.get('store'):target['inventory']=values.get('inventory','')
                    if target.get('_department',z.get('department',''))==department:target['expense']=values.get('expense','')
                    self.edited_ids.add(key)
            remember(self.data(),self.batch,self.settings,self.decisions);self.invalidate();self.notice.set('Matches saved for this company. Check with Tally again before saving.');self.render()
        except Exception as e:self.error(e)
    def apply_bill(self):self.apply_line(True)
    def apply_group(self):
        if self.app.busy:return
        try:
            if not self.selected or self.selected not in self.rows_by_id:raise ValueError('Select an item line first.')
            expense=self.fields['expense'].get().strip();m=(self.masters or{}).get('ledgers',{})
            if expense not in m or m[expense]['parent']in('Fixed Assets','INVENTORYS','Sundry Creditors'):raise ValueError('Choose an existing expense account first.')
            group=self.rows_by_id[self.selected][2]['code'][:3]
            for key,(role,b,x)in self.rows_by_id.items():
                if x['code'].startswith(group):self.decisions['lines'][key]['expense']=expense
            self.settings.setdefault('expense_groups',{})[group]=expense;remember(self.data(),self.batch,self.settings,self.decisions);self.invalidate();self.notice.set('Expense account remembered for item group '+group+'. Inventory stores and CAPEX are unchanged.');self.render()
        except Exception as e:self.error(e)
    def build_plan(self,issue_values=None):
        if not self.batch or not self.masters:raise ValueError('Attach reports and refresh Tally accounts/items first.')
        c,g,s=self.context()
        if(c,g)!=(self.batch['company'],self.batch['guid']):raise ValueError('Company changed. Reload the reports.')
        reviews=invoice_date_reviews(self.data(),self.batch)
        if reviews:self.settings['invoice_dates']=reviews
        else:self.settings.pop('invoice_dates',None)
        freight=freight_reviews(self.data(),self.batch)
        if freight:self.settings['freight_reviews']=freight
        else:self.settings.pop('freight_reviews',None)
        from stock_workflow import received_order_reviews
        orders=received_order_reviews(self.data(),self.batch)
        if orders:self.settings['received_order_reviews']=orders
        else:self.settings.pop('received_order_reviews',None)
        if self.batch.get('backdated_review'):
            from stock_backdated import prepare_additions
            return prepare_additions(self.batch,self.settings,self.decisions,self.masters,s,issue_values)
        return prepare(self.batch,self.settings,self.decisions,self.masters,s,issue_values)
    def check(self):
        if not self.app.can_start_import():return
        try:
            self.invalidate();self.plan=self.build_plan();self.render()
            from stock_completed import matching,cumulative_plan
            adapter=self.client()
            from stock_reopen import backdated_plan
            completed=(matching(adapter,self.batch)
                       or backdated_plan(adapter,self.batch,self.plan,self.masters)
                       or cumulative_plan(adapter,self.batch,self.plan))
            if not completed and not self.coverage_ready(self.plan):return
            confirmations=[] if completed else self.plan['errors']
            unmatched=[] if completed else[d for d in self.plan['documents'] if d['errors']]
            items=[] if completed else self.plan['missing_items']
            if confirmations or unmatched or items:
                details=list(confirmations)
                details.extend(d['label']+': '+'; '.join(d['errors']) for d in unmatched)
                if items:
                    details.append('Stock items to match or create:')
                    details.extend(x['name']+' | '+x['unit'] for x in items)
                self.show_detail('\n'.join(details));self.tabs.select(2)
                self.notice.set(f"Review before saving. {len(confirmations)} confirmations, {len(unmatched)} documents to match, {len(items)} stock items to match or create.")
                return
            plan=deepcopy(self.plan);batch=deepcopy(self.batch);masters=deepcopy(self.masters)
            settings=deepcopy(self.settings);decisions=deepcopy(self.decisions)
            def verify_plan():
                try:return stock_valuation_ui.prepare_review(adapter,plan,batch,masters,settings,decisions)
                except ExistingIssueCoverage as conflict:return conflict
            def done(result):
                if isinstance(result,ExistingIssueCoverage):
                    self.notice.set(str(result))
                    self.show_detail(str(result))
                    self.tabs.select(2)
                    self.offer_new_dates(result)
                    return
                reviewed_plan,r=result
                if self.build_plan()['signature']!=plan['signature']:raise ValueError('Matches changed during checking; check again.')
                self.plan=reviewed_plan
                self.checked=r;self.render();self.tabs.select(2)
                if r.get('cost_hold'):
                    self.notice.set('Review stock valuation before saving. Choose the costs for this batch.')
                    self.show_detail(stock_valuation.summary(r['stock_rows']))
                    stock_valuation_ui.show(self)
                    return
                if r['pending']==0:
                    from stock_backdated import save_baseline
                    try:save_baseline(adapter,reviewed_plan,batch)
                    except OSError as error:messagebox.showwarning('Saved entries verified','The entries are verified, but the local source comparison could not be saved.\n\n'+str(error),parent=self)
                    self.backdated_status.set('This review is verified. Use Backdated entries to refresh the full report comparison.')
                    verified=r.get('posted_phases',sum(len(d['steps']) for d in reviewed_plan['documents']))
                    self.notice.set(f"{verified} entries already saved and verified. Nothing to save.")
                    self.show_detail('\n'.join(filter(None,[r.get('changed_review'),
                        'Select a row in Posting status to see its verified entry.'])))
                    return
                self.notice.set('Posting is paused because a store would run short. Check the item and date below against earlier supplier receipts, then run Check with Tally again.' if r['shortages'] else 'Ready to post. Review the accounts and quantities, tick the review box below, then choose Save reviewed batch to Tally.')
                self.show_detail('\n'.join(r['shortages'])or f"{r['pending']} new linked entries ready. Quantities checked by day/location; source has no intraday times.")
            self.run('Checking duplicates, saved phases and dated stock…',verify_plan,done)
        except Exception as e:self.error(e)
    def create_items(self):
        if not self.app.can_start_import():return
        try:
            plan=self.build_plan()
            missing=plan['missing_items']
            if not missing:raise ValueError('No missing stock items in the current matched plan.')
            self.show_detail('\n'.join(x['name']+' | '+x['unit']for x in missing));self.update_idletasks()
            if not messagebox.askyesno('Create these stock items?',f"{len(missing)} stock items will be created using the reviewed names and exact units. No opening balances or financial entries.\n\nReview the item list before continuing.",parent=self):return
            adapter=self.client()
            def done(m):self.masters=m;self.invalidate();self.notice.set('Stock item masters verified. Check with Tally again.');self.render()
            self.run('Creating and verifying reviewed stock items…',lambda:adapter.create_items(missing),done)
        except Exception as e:self.error(e)
    def create_departments(self):
        if not self.app.can_start_import():return
        try:
            if not self.batch or not self.masters:raise ValueError('Load reports and refresh Tally lists first.')
            plan=self.build_plan()
            if not self.coverage_ready(plan):return
            asset_ids=set(plan['asset_issue_links']);missing=sorted({x['department']for x in self.batch['issues']if x['id']not in asset_ids and self.decisions['lines'].get(x['id'],{}).get('cost_centre')not in self.masters.get('cost_centres',{})})
            if not missing:raise ValueError('All source departments are already matched.')
            if not messagebox.askyesno('Create these departments?', '\n'.join(missing)+'\n\nCreate these zero-balance cost centres under Primary Cost Category? Existing accounts, vouchers and departments remain unchanged.',parent=self):return
            adapter=self.client()
            def done(m):
                self.masters=m
                for x in self.batch['issues']:
                    normalize=lambda value:''.join(c for c in value.casefold()if c.isalnum())
                    found=[n for n in m['cost_centres']if normalize(n)==normalize(x['department'])]
                    if len(found)==1 and self.decisions['lines'][x['id']].get('cost_centre')not in m['cost_centres']:
                        self.decisions['lines'][x['id']]['cost_centre']=found[0];self.settings.setdefault('departments',{})[x['department']]=found[0]
                remember(self.data(),self.batch,self.settings,self.decisions);self.invalidate();self.notice.set('Department masters verified and matched. Check with Tally again.');self.render()
            self.run('Creating and verifying reviewed department cost centres…',lambda:adapter.create_departments(missing),done)
        except Exception as e:self.error(e)
    def save(self):
        if not self.app.can_start_import():return
        try:
            if self.checked and self.checked['pending']==0:raise ValueError('This batch is already posted and verified.')
            plan=self.build_plan()
            if self.checked and self.checked.get('source_signature',self.checked['signature'])!=plan['signature']:
                self.invalidate();self.render()
                raise ValueError('This batch changed. Check with Tally again before saving.')
            if not self.reviewed.get()or not self.checked or self.checked['shortages']:raise ValueError('Check with Tally and review this exact batch before saving.')
            if self.checked.get('cost_hold'):raise ValueError('Review Stock valuation before saving.')
            if self.plan and self.plan.get('valuation'):
                plan=stock_valuation.costed(plan,self.plan['valuation']['rows'],lambda values:self.build_plan(values))
            if plan['signature']!=self.checked['signature']:raise ValueError('Stock costs changed. Check with Tally again.')
            totals=self.checked['pending_totals']
            if not messagebox.askyesno('Save reviewed stock batch?',f"{self.batch['company']}\n{self.batch['period']['from']} to {self.batch['period']['to']}\n\n"
                    +pending_text(totals).replace('   |   ','\n')+'\n'+self.checked.get('stock_choice','')+'\n\nSave and verify the pending entries?',parent=self):return
            if not self.app.can_start_import():return
            adapter=self.client();source_review=self.batch;batch=deepcopy(self.batch);masters=deepcopy(self.masters);remember(self.data(),batch,self.settings,self.decisions)
            # A stopped save may still have reached Tally. Require a new check
            # before showing counts again or allowing another save.
            self.invalidate();self.plan=plan;self.render()
            def done(r):
                if r.get('full_audit'):
                    from stock_backdated import summary
                    self.full_audit=r['full_audit'];self.backdated_status.set(summary(self.full_audit))
                else:self.backdated_status.set('Posting verified. Use Backdated entries to refresh the full report comparison.')
                self.checked=r['checked'];self.reviewed.set(False);self.render();self.notice.set(f"{r['created_phases']} new linked entries saved and verified. "+('Closing valuation differences need review; see details.'if r['warnings']else'Closing quantities verified. Existing verified entries were skipped.'));self.tabs.select(2);self.show_detail('\n'.join(r['warnings'])or'All new linked entries and closing quantities verified.')
            def save_and_compare():
                result=adapter.save(plan,batch,masters,on_progress=self.app.report_progress,guard=lambda:self.batch is source_review)
                from stock_backdated import scan
                try:result['full_audit']=scan(adapter,batch)
                except (OSError,ValueError)as error:result['warnings'].append('Posting is verified. Refresh Backdated entries to update the full source comparison: '+str(error))
                return result
            self.run('Saving reviewed entries and verifying each phase…',save_and_compare,done)
        except Exception as e:self.error(e)
