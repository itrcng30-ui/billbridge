"""Simple month workspace. Checking and reporting never save Tally vouchers.

SPDX-License-Identifier: MIT
"""
from __future__ import annotations

from copy import deepcopy
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
import calendar
import csv
import hashlib
import json
import re
import tkinter as tk
from settings_ui import dialog_options
from tkinter import filedialog, messagebox, ttk


SALES_ROLES={'sales','settlements','ids_billwise_revenue','native_xml','fo_settlements','pos_tax'}
PURCHASE_ROLES={'invoice','receipts','consumption'}
ROLE_NAMES={'sales':'Sales GSTR','settlements':'POS payments','ids_billwise_revenue':'Bill Wise Revenue',
            'native_xml':'IDS XML narrations / advances','fo_settlements':'FO Settlement Summary','pos_tax':'POS Tax',
            'invoice':'Purchase invoices','receipts':'Receipt Register','consumption':'Consumption'}


def money(value):
    if value is None or value=='':return '—'
    try:
        number=Decimal(str(value));whole,frac=f'{abs(number):.2f}'.split('.')
        tail=whole[-3:];left=whole[:-3];groups=[]
        while left:groups.insert(0,left[-2:]);left=left[:-2]
        return ('−'if number<0 else'')+'₹'+','.join(groups+[tail])+'.'+frac
    except (InvalidOperation,ValueError):return str(value)


def _amount(value):
    try:return Decimal(str(value or '0'))
    except (InvalidOperation,ValueError):return Decimal('0')


def _count(value):
    return len(value)if isinstance(value,(list,tuple,dict,set))else(value or 0)


def _notes(value):
    return '\n'.join(str(x)for x in value)if isinstance(value,list)else str(value or'')


def _stamp(reports):
    result=deepcopy(reports)
    for report in result.values():
        path=Path(report['path'])
        report['sha256']=hashlib.sha256(path.read_bytes()).hexdigest()
    return result


def changed_attachments(reports):
    """Return missing/replaced attachments rather than reusing a stale preview."""
    changed=[]
    for role,report in reports.items():
        path=Path(report.get('path',''))
        try:
            invalid=not path.is_file()or(report.get('sha256')and hashlib.sha256(path.read_bytes()).hexdigest()!=report['sha256'])
            for source in report.get('source_files',[]):
                source_path=Path(source['path'])
                if not source_path.is_file()or hashlib.sha256(source_path.read_bytes()).hexdigest()!=source.get('sha256'):invalid=True
            if invalid:changed.append(ROLE_NAMES.get(role,role))
        except OSError:changed.append(ROLE_NAMES.get(role,role))
    return changed


def prepare_month_advances(profile,mappings,reports,period,port):
    """Refresh the full-year duplicate checks before opening an unapproved list."""
    from advance_receipts import prepare_advance_receipts
    from monthly_workflow import verify_report_files
    from tally_client import TallyClient
    verify_report_files(reports)
    if 'native_xml'not in reports:raise ValueError('Attach the original IDS XML to prepare new room advance receipts.')
    company=profile['company'];client=TallyClient(port)
    if company not in client.companies():raise ValueError('Open the selected company in Tally: '+company)
    start=datetime.strptime(period['from'],'%Y-%m-%d')
    year=start.year if start.month>=4 else start.year-1
    first,last=f'{year}-04-01',f'{year+1}-03-31'
    sales=client.sales_snapshot(company,first,last)
    receipts=client.voucher_snapshot(company,first,last,'Receipt')
    verify_report_files(reports)
    return prepare_advance_receipts(reports['native_xml']['path'],profile,mappings,sales,receipts,period)


class MonthlyWorkspace(ttk.Frame):
    def __init__(self,parent,app):
        super().__init__(parent,padding=12)
        self.app=app
        now=datetime.now()
        self.month=tk.StringVar(value=now.strftime('%Y-%m'))
        self._calendar_month=self.month.get()
        self.cutoff=tk.StringVar(value=str(calendar.monthrange(now.year,now.month)[1]))
        self.company='';self.active_key='';self.session={};self.result={};self.reports={}
        self.period={};self.visible_rows={};self.collection_rows={}
        self.room_rows={}
        self.corrections_window=None
        self.posting_window=None
        self.data_corrections_window=None
        self.einvoice_window=None
        self.einvoice_note=tk.StringVar(value='Future e-invoice checks: open e-Invoice details to confirm buyer addresses and the hotel supply rule.')
        self.note=tk.StringVar(value='Choose a month, upload both reports and check with Tally.')
        self.coverage=tk.StringVar(value='No month opened.')
        self.summary=tk.StringVar(value='No Tally check saved for this month.')
        self.report_issue=tk.StringVar()
        self.search=tk.StringVar();self.filter=tk.StringVar(value='Sales')
        self.collection_filter=tk.StringVar(value='All modes')
        self.collection_search=tk.StringVar()
        self.collection_date=tk.StringVar(value='All dates')
        self.company_text=tk.StringVar(value='Load your Tally company profile to start.')
        self.collection_card_vars={mode:tk.StringVar(value=mode+'\n—')for mode in('Cash','UPI','Card','Gateway','Credit')}
        self.collection_breakdown_vars={mode:tk.StringVar(value='')for mode in('Cash','UPI','Card','Gateway','Credit')}
        self.card_vars={name:tk.StringVar(value='—')for name in('Sales','Receipts','Credit Notes','IRN pending')}
        self._build()
        self.month.trace_add('write',lambda *_:self.month_changed())

    def _build(self):
        choose=ttk.Frame(self);choose.pack(fill='x',pady=(0,5))
        self.log_button=getattr(self.app,'activity_button',None)
        if self.log_button is None:
            self.log_button=ttk.Button(choose,text='Activity log',command=lambda:self.app.open_error_log())
            self.log_button.pack(side='right')
        tools=ttk.Menubutton(choose,text='Sales tools');tools.pack(side='right')
        self.tools_menu=tk.Menu(tools,tearoff=False);tools.configure(menu=self.tools_menu)
        groups=(
            (('Correct bill data in bulk',self.open_data_corrections),('Customer / ledger matches',self.open_sales),('OTA Review',self.open_ota_review),
             ('Review e-Invoices',self.open_einvoice_review),('e-Invoice details',self.open_einvoice_details)),
            (('Sales amount comparison',lambda:self.open_extra_tab(2)),('POS room postings',lambda:self.open_extra_tab(4))),
            (('Final GSTR Excel',self.export_final_gstr),('Export report',self.export_report)))
        for index,group in enumerate(groups):
            if index:self.tools_menu.add_separator()
            for label,action in group:self.tools_menu.add_command(label=label,command=action)
        ttk.Label(choose,text='Month').pack(side='left')
        year=datetime.now().year
        months=[f'{y}-{m:02}'for y in range(year-3,year+4)for m in range(1,13)]
        ttk.Combobox(choose,textvariable=self.month,values=months,width=10).pack(side='left',padx=(6,14))
        ttk.Label(choose,text='Through day').pack(side='left')
        ttk.Spinbox(choose,from_=1,to=31,textvariable=self.cutoff,width=4).pack(side='left',padx=(6,10))
        ttk.Button(choose,text='Open month',command=self.open_month).pack(side='left')
        self.transfer_button=ttk.Button(choose,text='Guest transfers',command=self.open_guest_transfers)
        self.transfer_button.pack(side='right',padx=8)
        actions=ttk.Frame(self);actions.pack(fill='x',pady=(3,7))
        for label,action,style in (
            ('1. Upload GSTR + XML',self.attach,'TButton'),
            ('2. Check with Tally',self.check,'TButton'),
            ('3. Review / post new bills',self.open_posting,'Accent.TButton')):
            ttk.Button(actions,text=label,command=action,style=style).pack(side='left',padx=(0,7))
        self.period_label=tk.StringVar(value='No month opened')
        ttk.Label(actions,textvariable=self.period_label,style='Sub.TLabel').pack(side='right')
        def status_line(var,**opts):
            label=ttk.Label(self,textvariable=var,wraplength=900,justify='left',**opts)
            label.pack(fill='x',pady=(3,0))
            label.bind('<Configure>',lambda e:label.configure(wraplength=max(1,e.width-3)))
        status_line(self.report_issue,foreground='#854d0e')
        ttk.Label(self,textvariable=self.note,wraplength=1100,style='Sub.TLabel').pack(side='bottom',anchor='w')
        self.tabs=ttk.Notebook(self);self.tabs.pack(fill='both',expand=True,pady=(4,8))
        bills=ttk.Frame(self.tabs,padding=10);collections=ttk.Frame(self.tabs,padding=10);totals=ttk.Frame(self.tabs,padding=10);reports=ttk.Frame(self.tabs,padding=10)
        self.tabs.add(bills,text='Bills and pending items');self.tabs.add(collections,text='Collections');self.tabs.add(totals,text='IDS vs Tally totals');self.tabs.add(reports,text='Attached reports')
        self.room_tab=ttk.Frame(self.tabs,padding=10);self.tabs.add(self.room_tab,text='POS to room postings')
        self.tabs.hide(totals);self.tabs.hide(self.room_tab)
        self.room_note=tk.StringVar(value='Attach GSTR + XML and check to see original POS room postings and their final checkout bills.')
        ttk.Label(self.room_tab,textvariable=self.room_note,wraplength=1080).pack(anchor='w',pady=(0,8))
        self.room_search=tk.StringVar()
        rf=ttk.Frame(self.room_tab);rf.pack(fill='x',pady=(0,8))
        ttk.Label(rf,text='Find POS / checkout bill').pack(side='left')
        ttk.Entry(rf,textvariable=self.room_search).pack(side='left',fill='x',expand=True,padx=8)
        self.room_table=self._table(self.room_tab,('date','original','amount','checkout','checkout_date','status'),
            [('date','POS date',90),('original','Original POS bill',190),('amount','Room posting amount',150),('checkout','Final GSTR bill',190),('checkout_date','Checkout date',110),('status','Room posting status',240)],height=7)
        self.room_detail=tk.Text(self.room_tab,height=4,wrap='word',state='disabled',font=('Segoe UI',10));self.room_detail.pack(side='bottom',fill='x',pady=(5,0),before=self.room_table.master)
        self.room_table.bind('<<TreeviewSelect>>',lambda _:self.room_posting_details())
        self.room_search.trace_add('write',lambda *_:self.render_room_postings())
        cards=ttk.Frame(bills);cards.pack(fill='x')
        for col,name in enumerate(self.card_vars):
            card=ttk.LabelFrame(cards,text=' '+('Tally Sales awaiting IRN'if name=='IRN pending'else name)+' ',padding=(8,4));card.grid(row=0,column=col,sticky='ew',padx=(0,9));cards.columnconfigure(col,weight=1)
            ttk.Label(card,textvariable=self.card_vars[name],font=('Segoe UI',13,'bold')).pack(anchor='w')
        ttk.Label(bills,textvariable=self.summary,wraplength=865,justify='left').pack(anchor='w',pady=(5,6))
        filters=ttk.Frame(bills);filters.pack(fill='x',pady=(0,8))
        ttk.Combobox(filters,textvariable=self.filter,values=['Sales','Not posted','Source buyer review','Tally GST errors','Receipts','Credit Notes','GST pending','Registered IRN review','Buyer details pending','All entries'],state='readonly',width=24).pack(side='left')
        ttk.Entry(filters,textvariable=self.search).pack(side='left',fill='x',expand=True,padx=8)
        ttk.Label(filters,text='Search bill, name or date',style='Sub.TLabel').pack(side='left')
        self.edit_bill_button=ttk.Button(filters,text='Edit / rectify bill',command=self.edit_selected_bill,style='Accent.TButton')
        self.edit_bill_button.pack(side='right',padx=(8,0))
        self.buyer_button=ttk.Button(filters,text='Fix buyer',command=self.fix_selected_buyer)
        self.buyer_button.pack(side='right',padx=(8,0))
        self.buyer_button.state(['disabled'])
        self.table=self._table(bills,('date','kind','invoice','party','total','status'),
            [('date','Date',90),('kind','Type',85),('invoice','Bill / reference',190),('party','Buyer / account',210),('total','Amount',110),('status','Result',220)])
        self.table.bind('<<TreeviewSelect>>',lambda _:self.bill_details())
        self.table.bind('<Double-1>',self.open_bill_row)
        self.table.bind('<Return>',lambda _:self.edit_selected_bill())
        self.detail=tk.Text(bills,height=4,wrap='word',state='disabled',font=('Segoe UI',10))
        self.detail.pack(side='bottom',fill='x',pady=(5,0),before=self.table.master)
        for var in(self.filter,self.search):var.trace_add('write',lambda *_:self.render_bills())
        self.collection_note=tk.StringVar(value='Attach payment reports to see how bills were settled.')
        self.collection_summary_line=tk.StringVar()
        ttk.Label(collections,textvariable=self.collection_summary_line,wraplength=855,justify='left',
                  font=('Segoe UI',10,'bold')).pack(anchor='w',pady=(0,5))
        collection_cards=ttk.Frame(collections);collection_cards.pack(fill='x',pady=(0,6))
        for col,mode in enumerate(self.collection_card_vars):
            collection_cards.columnconfigure(col,weight=1,uniform='collection')
            ttk.Button(collection_cards,textvariable=self.collection_card_vars[mode],command=lambda selected=mode:self.pick_collection_mode(selected)).grid(row=0,column=col,sticky='ew',padx=(0,6))
        bar=ttk.Frame(collections);bar.pack(fill='x',pady=(0,6))
        self.collection_date_box=ttk.Combobox(bar,textvariable=self.collection_date,values=['All dates'],state='readonly',width=12)
        self.collection_date_box.pack(side='left',padx=(0,8))
        self.totals_toggle=ttk.Button(bar,text='Payment totals',command=self.toggle_collection_totals)
        self.totals_toggle.pack(side='left')
        ttk.Button(bar,text='Advance receipts / save',command=self.open_advances).pack(side='right')
        ttk.Button(bar,text='Export collections CSV',command=self.export_collections).pack(side='right',padx=8)
        self.payment_totals=ttk.Frame(collections)
        self.payment_entries=ttk.Frame(collections)
        self.payment_entries.pack(fill='both',expand=True)
        ttk.Label(self.payment_totals,textvariable=self.collection_note,wraplength=855,justify='left').pack(anchor='w',pady=(0,6))
        breakdown=ttk.Frame(self.payment_totals);breakdown.pack(fill='x',pady=(0,4))
        for col,(mode,var) in enumerate(self.collection_breakdown_vars.items()):
            breakdown.columnconfigure(col,weight=1,uniform='mode')
            ttk.Label(breakdown,text=mode,font=('Segoe UI',10,'bold')).grid(row=0,column=col,sticky='w')
            ttk.Label(breakdown,textvariable=var,wraplength=165,style='Sub.TLabel').grid(row=1,column=col,sticky='nw',padx=(0,6))
        self.collection_totals=self._table(self.payment_totals,('category','source','tally','difference'),
            [('category','Mode',180),('source','IDS amount',170),('tally','Tally accounting',170),('difference','Difference',170)],height=4)
        cf=ttk.Frame(self.payment_entries);cf.pack(fill='x',pady=(0,5))
        ttk.Combobox(cf,textvariable=self.collection_filter,values=['All modes','Cash','UPI','Card','Gateway','Credit','Other','Room transfer','Advance applied','Uncollected'],state='readonly',width=20).pack(side='left')
        ttk.Label(cf,text='Find bill or account',style='Sub.TLabel').pack(side='left',padx=(12,6))
        ttk.Entry(cf,textvariable=self.collection_search).pack(side='left',fill='x',expand=True)
        self.collection_detail=tk.StringVar(value='Select a bill for its payment source and matching details.')
        detail_box=ttk.Frame(self.payment_entries);detail_box.pack(side='bottom',fill='x',pady=(5,0))
        self.payment_detail=tk.Text(detail_box,height=3,wrap='word',state='disabled',font=('Segoe UI',10))
        details_scroll=ttk.Scrollbar(detail_box,command=self.payment_detail.yview)
        self.payment_detail.configure(yscrollcommand=details_scroll.set)
        details_scroll.pack(side='right',fill='y')
        self.payment_detail.pack(fill='x',expand=True)
        def updated(*_):
            self.payment_detail.configure(state='normal')
            self.payment_detail.delete('1.0','end')
            self.payment_detail.insert('1.0',self.collection_detail.get())
            self.payment_detail.configure(state='disabled')
        self.collection_detail.trace_add('write',updated)
        updated()
        self.collection_table=self._table(self.payment_entries,('date','kind','invoice','category','source','tally','status'),
            [('date','Date',85),('kind','Collection type',115),('invoice','Bill / reference',170),('category','Mode',100),('source','IDS amount',110),('tally','Tally amount',110),('status','Result',200)],height=5)
        self.collection_table.bind('<<TreeviewSelect>>',lambda _:self.collection_details())
        for var in(self.collection_filter,self.collection_search,self.collection_date):var.trace_add('write',lambda *_:self.render_collections())
        self.totals_note=tk.StringVar(value='Check this month with Tally to compare the linked Sales amounts.')
        ttk.Label(totals,textvariable=self.totals_note,wraplength=1080).pack(anchor='w',pady=(0,10))
        self.amount_table=self._table(totals,('amount','source','tally','difference'),
            [('amount','Amount',300),('source','Full GSTR report',190),('tally','Tally linked Sales',190),('difference','Tally minus GSTR',190)])
        ttk.Label(reports,text='Main files: GSTR Output Tax Excel for sales/GST, and IDS XML for settlement accounts, narration and verified new advances. Use the same dates.',wraplength=1080).pack(anchor='w',pady=(0,8))
        ttk.Button(reports,text='Add supporting report',command=lambda:self.attach(add=True)).pack(anchor='w',pady=(0,8))
        ttk.Label(reports,textvariable=self.coverage,wraplength=880,style='Sub.TLabel').pack(anchor='w')
        ttk.Label(reports,textvariable=self.einvoice_note,wraplength=880,style='Sub.TLabel').pack(anchor='w',pady=(2,4))
        self.report_table=self._table(reports,('role','filename','period'),[('role','Report',200),('filename','File',450),('period','Dates / status',280)])
        ttk.Label(reports,text='The two main files cover verified POS payments and hotel settlements, including customer credit and advances applied. GSTR supplies revenue and GST.\nIf a bill needs attention, select it to see the missing or conflicting details. Supporting reports are optional for investigating those bills.\nPurchases use a separate supplier invoice / Receipt Register; Consumption is optional.',wraplength=1080,style='Sub.TLabel').pack(anchor='w',pady=10)

    @staticmethod
    def _table(parent,columns,specs,height=8):
        frame=ttk.Frame(parent);frame.pack(fill='both',expand=True)
        table=ttk.Treeview(frame,columns=columns,show='headings',height=height,selectmode='browse')
        for key,label,width in specs:table.heading(key,text=label);table.column(key,width=width,minwidth=70,anchor='e'if key in('total','source','tally','difference')else'w')
        vertical=ttk.Scrollbar(frame,command=table.yview);horizontal=ttk.Scrollbar(frame,orient='horizontal',command=table.xview)
        table.configure(yscrollcommand=vertical.set,xscrollcommand=horizontal.set)
        frame.rowconfigure(0,weight=1);frame.columnconfigure(0,weight=1)
        table.grid(row=0,column=0,sticky='nsew');vertical.grid(row=0,column=1,sticky='ns');horizontal.grid(row=1,column=0,sticky='ew')
        return table

    def _data_dir(self):
        from app import DATA
        return DATA

    def _allowed(self):return self.app.can_start_import()

    def open_guest_transfers(self):
        from guest_transfer_ui import open_transfers
        open_transfers(self)

    def open_einvoice_details(self):
        from einvoice_ui import open_details
        open_details(self)

    def open_einvoice_review(self):
        from einvoice_review_ui import EInvoiceReviewWindow
        existing = getattr(self, 'einvoice_review_window', None)
        if existing and existing.window.winfo_exists():
            existing.window.lift()
            return
        self.check(after_check=lambda: setattr(self, 'einvoice_review_window', EInvoiceReviewWindow(self)))

    def show_unposted(self):
        self.tabs.select(0);self.filter.set('Not posted');self.search.set('')

    def open_extra_tab(self,index):
        self.tabs.tab(index,state='normal');self.tabs.select(index)

    def month_changed(self):
        """Keep full-month selection valid across shorter months and leap years."""
        value=self.month.get().strip()
        if not re.fullmatch(r'\d{4}-\d{2}',value):return
        try:
            year,month=map(int,value.split('-'));last=calendar.monthrange(year,month)[1]
            previous_year,previous_month=map(int,self._calendar_month.split('-'))
            previous_last=calendar.monthrange(previous_year,previous_month)[1]
            selected=int(self.cutoff.get())if self.cutoff.get().strip()else None
            if selected is not None and(selected==previous_last or selected>last):self.cutoff.set(str(last))
            self._calendar_month=value
        except (ValueError,calendar.IllegalMonthError):return

    def tally_setup(self):
        action=getattr(self.app,'connection_settings',None)
        if callable(action):action()
        else:messagebox.showinfo('Tally setup','Use Settings to load the company profile and check the Tally connection.',parent=self)

    def _selected_period(self):
        from monthly_workflow import month_period
        if not re.fullmatch(r'\d{4}-\d{2}',self.month.get().strip()):raise ValueError('Choose a month as YYYY-MM, for example 2026-10.')
        year,month=map(int,self.month.get().split('-'))
        return month_period(year,month,self.cutoff.get().strip()or None)

    def refresh_profile(self):
        """Clear the previous company's data before loading this company's month."""
        company=str(self.app.profile.get('company',''))
        if company==self.company and self.active_key:return
        self.company=company;self.active_key='';self.session={};self.result={};self.reports={};self.period={}
        self.render()
        if company:self.open_month(quiet=True)

    def open_month(self,quiet=False):
        if not quiet and not self._allowed():return
        if not self.app.profile.get('company'):return
        try:
            selected=self._selected_period();key=selected['from'][:7]
            from monthly_workflow import load_month
            data=load_month(self._data_dir(),self.app.profile['company'],key)or{}
            # An unchanged month restores its saved cutoff. An explicit different
            # cutoff starts a fresh check while retaining this month's reports.
            if quiet and data.get('period'):
                selected=data['period'];self.cutoff.set(str(int(selected['to'][-2:])))
            self.company=self.app.profile['company'];self.active_key=key;self.period=selected
            self.reports=deepcopy(data.get('reports',{}));self.session=deepcopy(data)
            self.result=deepcopy(data.get('result',{}))if data.get('period')==selected else{}
            self.search.set('');self.collection_search.set('');self.filter.set('Sales')
            self.render()
            self.note.set('Saved check loaded. Choose Check with Tally to refresh it.'if self.result else'Attach reports for this month, then choose Check with Tally.')
        except (OSError,ValueError,TypeError,KeyError)as exc:
            self.session={};self.result={};self.reports={};self.period={};self.active_key='';self.render()
            if not quiet:messagebox.showerror('Open month',str(exc),parent=self)
            else:self.note.set('Could not restore this month: '+str(exc))

    def _ensure_month(self):
        if not self._allowed():return False
        try:selected=self._selected_period()
        except ValueError as exc:messagebox.showinfo('Choose month',str(exc),parent=self);return False
        if not self.active_key or self.company!=self.app.profile['company']or selected!=self.period:
            self.open_month()
        return bool(self.active_key and self.period==selected)

    def _persist(self):
        from monthly_workflow import save_month
        data=deepcopy(self.session)
        data.update(period=self.period,reports=self.reports,result=self.result)
        save_month(self._data_dir(),self.company,self.active_key,data)
        self.session=data

    def attach(self,add=False):
        if not self._ensure_month():return
        if add and not self._files_current():return
        paths=filedialog.askopenfilenames(**dialog_options(self,'imports'),parent=self,title='Add supporting report' if add else 'Select GSTR Output Tax Excel and IDS XML together',filetypes=[('IDS reports','*.xlsx *.xml')])
        if not paths:return
        period=deepcopy(self.period);previous=deepcopy(self.reports)if add else{}
        session=deepcopy(self.session);company=self.company;scope=self.app.profile.get('posting_history_scope',{})
        guid=scope.get('company_guid','');base=self._data_dir()
        def job():
            from sales_source_history import attach_sources
            from monthly_workflow import LaterSalesDate
            try:
                result=attach_sources(paths,period,base,company,guid,session,previous)
            except LaterSalesDate as error:
                return {'later_sales_date':error.observed['to']}
            updated={role:report for role,report in result['reports'].items()if role not in previous or report!=previous[role]}
            result['reports']={**previous,**_stamp(updated)}
            return result
        def done(value):
            if self.company!=company or self._selected_period()!=self.period or self.period['from']!=period['from']:
                return
            if 'later_sales_date' in value:
                end=value['later_sales_date']
                if messagebox.askyesno('Extend the sales review?',f"The selected GSTR includes bills through {end}. Extend this review through that date and use the same files?",parent=self):
                    period['to']=end
                    self.app.run_job('Reading this month’s IDS reports…',job,done)
                return
            if period!=self.period:
                self.period=deepcopy(period)
                self.cutoff.set(str(int(period['to'][-2:])))
            # New attachments invalidate every old preview and saved check.
            self.invalidate_sales_preview()
            from approved_decisions import carry_forward
            decisions=carry_forward(self.session.get('approved_adjustments',{}),self.result)
            self.reports=value['reports'];self.result={};self.session['approved_adjustments']=decisions
            self.session.setdefault('report_corrections',[]).extend(value.get('corrections',[]))
            self._persist();self.render()
            warnings=_notes(value.get('warnings',[]))
            support=[]
            if 'sales'in self.reports and 'native_xml'not in self.reports:
                if 'settlements'not in self.reports:support.append('POS payment report for bill collections')
                if 'ids_billwise_revenue'not in self.reports:support.append('Bill Wise Revenue for hotel bills and advances applied')
            self.note.set(f'{len(self.reports)} reports attached. Choose Check with Tally.'+(' Add under Attached reports when needed: '+ '; '.join(support)+'.'if support else'')+(' '+warnings if warnings else''))
        self.app.run_job('Reading this month’s IDS reports…',job,done)

    def _files_current(self):
        changed=changed_attachments(self.reports)
        if changed:
            self.result={};self.render()
            self.note.set('The attached files changed. Attach the current exports again before using this month’s check.')
            try:self._persist()
            except OSError:pass
            messagebox.showinfo('Attach updated reports','These reports changed or are missing: '+', '.join(changed)+'. Attach the current exports again before checking or saving.',parent=self)
            return False
        return True

    def check(self, after_check=None):
        if not self._ensure_month()or not self._files_current():return
        if 'sales'not in self.reports:
            messagebox.showinfo('Attach GSTR','Attach the GSTR Output Tax Report for the Sales and collection check. Use Purchases & consumption for inventory.',parent=self);return
        profile=deepcopy(self.app.profile);reports=deepcopy(self.reports);period=deepcopy(self.period)
        approved=deepcopy(self.session.get('approved_adjustments',{}));mappings=self._mappings()
        collection_reviews=deepcopy(self.session.get('collection_reviews',[]))
        port=self.app.vars['port'].get()
        def job():
            from monthly_workflow import check_month
            return check_month(profile,mappings,reports,period,port=port,approved_adjustments=approved,progress=getattr(self.app,'report_progress',None),collection_reviews=collection_reviews,transfer_dir=self._data_dir())
        def done(result):
            if profile!=self.app.profile or period!=self.period or reports!=self.reports or collection_reviews!=self.session.get('collection_reviews',[]):
                self.note.set('The company or reports changed. Check the selected month again.');return
            refresh=getattr(self.app,'refresh_master_profile',None)
            if result.get('refreshed_profile')and callable(refresh):refresh(deepcopy(result['refreshed_profile']))
            self.result=result;self._persist();self.render()
            self.log_check_result(result)
            coverage=result.get('report_coverage',{})
            self.note.set('Check saved. Attach XML for the full GSTR dates to complete missing payment and narration checks. No entries were saved.'if coverage.get('needs_attention')else'Check saved. Choose Review / post new bills to see what is ready. IRN generation stays pending.')
            if result.get('source_alerts'):
                from source_alerts import alert_popup_text
                messagebox.showwarning('Check IDS tax before posting',alert_popup_text(result['source_alerts']),parent=self)
            if after_check is not None:
                after_check()
        self.app.run_job('Checking this month with Tally. No entries are being saved…',job,done)

    def log_check_result(self,result):
        log=getattr(self.app,'record_activity',None)
        if not callable(log):return
        log('Month '+self.period.get('from','')+' to '+self.period.get('to','')+': '+str(result.get('dashboard',{})))
        coverage=result.get('report_coverage',{})
        for note in result.get('refreshed_mapping_notes',[]):log('Existing account match: '+note)
        if coverage.get('needs_attention'):log('Report evidence: '+coverage.get('note',''))
        for row in result.get('correction_review',[]):
            if row.get('status')!='Ready':log('Bill '+str(row.get('reference',''))+' | '+str(row.get('status',''))+' | '+str(row.get('message',''))+' | Next: '+str(row.get('next_step','')))

    def _mappings(self):
        from mapping_settings import clean_mappings
        try:
            data=json.loads((self._data_dir()/'excel_mappings.json').read_text(encoding='utf-8'))
            return clean_mappings(data.get(self.app.profile['company'],{}))
        except (OSError,ValueError,TypeError):return{}

    def invalidate_sales_preview(self):
        """A changed source or pending decision needs a freshly checked list."""
        previous=getattr(self.app,'excel_window',None)
        if previous is not None and previous.window.winfo_exists():
            if previous.busy:raise ValueError('Finish the current Sales action first.')
            previous.dispose();self.app.excel_window=None

    def open_corrections(self):
        if not self._ensure_month():return
        previous=self.corrections_window
        if previous is not None and previous.window.winfo_exists():
            previous.refresh()
            if previous.window.winfo_exists():previous.window.lift();return
        from corrections_ui import CorrectionsWindow
        self.corrections_window=CorrectionsWindow(self)

    def open_data_corrections(self,reference=None,day=None):
        if not self._ensure_month()or not self._files_current():return
        if 'sales'not in self.reports:
            messagebox.showinfo('Upload GSTR first','Upload your GSTR Output Tax Excel and IDS XML for this month first.',parent=self);return
        previous=self.data_corrections_window
        if previous is not None and previous.window.winfo_exists():
            if previous.current_context():
                if reference:previous.open_bill(reference,day)
                previous.window.deiconify();previous.window.lift();return
            if getattr(previous,'has_unsaved',previous.dirty) and not messagebox.askyesno('Open current reports?','The previous reports have changed. Discard the unsaved and queued edits and open the current bill?',parent=self):return
            previous.window.destroy()
        from data_corrections_ui import BillDataWindow
        self.data_corrections_window=BillDataWindow(self,reference,day)

    def open_ota_review(self):
        if not self._ensure_month()or not self._files_current():return
        from ota_ui import open_ota_review
        open_ota_review(self)

    def open_sales(self):
        if not self._ensure_month()or not self._files_current():return
        reports={k:deepcopy(v)for k,v in self.reports.items()if k in SALES_ROLES}
        if 'sales'not in reports:messagebox.showinfo('Attach Sales reports','Attach this month’s GSTR Output Tax Excel and IDS XML first.',parent=self);return
        self.app.open_sales_excel();owner=self.app.excel_window
        if owner is None:return
        if not owner.can_replace():return
        owner.accept_result({'report_batch':reports});owner.show()
        owner.note.set('Reports loaded from your monthly workspace. Check with Tally, review ready Sales/Receipts, and save checked entries. Return here and refresh the month after saving.')
        return owner

    def open_posting(self):
        if not self._ensure_month()or not self._files_current():return
        if not {'sales','native_xml'}<=set(self.reports):
            messagebox.showinfo('Upload GSTR + XML','Attach GSTR Output Tax Excel and IDS XML for the same dates first.',parent=self);return
        previous=self.posting_window
        if previous is not None and previous.window.winfo_exists():
            if previous.posting or getattr(self.app,'busy',False):
                previous.window.lift()
                return
            if previous.valid_context():
                previous.window.deiconify()
                previous.window.lift()
                if not previous.bundle or not previous.same_settings() or previous.bundle.get('check') is not self.result:
                    previous.refresh()
                return
            previous.close()
        from posting_ui import PostingWindow
        self.posting_window=PostingWindow(self);self.posting_window.refresh()

    def open_purchase(self):
        if not self._ensure_month()or not self._files_current():return
        reports={k:deepcopy(v)for k,v in self.reports.items()if k in PURCHASE_ROLES}
        self.app.open_purchase_excel();owner=self.app.purchase_excel_window
        if owner is None:return
        if reports:
            if not owner.can_replace():return
            owner.accept_result({'purchase_batch':reports})
        owner.show()

    def open_advances(self):
        if not self._ensure_month()or not self._files_current():return
        if 'native_xml'not in self.reports:
            messagebox.showinfo('Attach IDS XML','Attach the original IDS XML for this month to prepare new room advance receipts.',parent=self);return
        previous=getattr(self.app,'bulk_window',None)
        if previous is not None and previous.window.winfo_exists()and previous.items:
            if not messagebox.askyesno('Prepare a fresh receipt list?','Replace the current bulk review list with a fresh room-advance check? Saved entries remain in Tally.',parent=self):return
        profile=deepcopy(self.app.profile);mappings=self._mappings()
        reports=deepcopy(self.reports);period=deepcopy(self.period);port=self.app.vars['port'].get()
        def job():return prepare_month_advances(profile,mappings,reports,period,port)
        def done(items):
            if profile!=self.app.profile or period!=self.period or reports!=self.reports:
                self.note.set('The company or reports changed. Prepare the advance list again.');return
            if not self._files_current():return
            from bulk_ui import BulkWindow
            current=getattr(self.app,'bulk_window',None)
            if current is not None and current.window.winfo_exists():current.dispose()
            owner=BulkWindow(self.app,kind='Receipt',title='New room advance receipts',
                steps='1. View receipt details   2. Mark selected checked   3. Save checked receipts',review_only=True)
            self.app.bulk_window=owner;owner.items=items;owner.render();owner.show()
            ready=sum(item.status=='Ready'for item in items)
            owner.note.set(f'{ready} new advance receipt(s) ready to check. Existing advances are shown as duplicates. Review amounts and payment accounts, then mark selected checked and save. Return to your month and Check with Tally after saving.'if items else'No room advance controls were found in the IDS XML for the selected dates. Check the month, last day and attached XML.')
            self.note.set('Advance review opened. Save checked receipts there, then choose Check with Tally here to update collection totals.')
        self.app.run_job('Checking original room advances and existing Tally entries. No entries are being saved…',job,done)

    def render(self):
        transfer_rows=self.result.get('guest_transfers',{}).get('rows',[])
        from guest_transfer_ui import pending_count
        pending=pending_count(transfer_rows)
        self.transfer_button.configure(text='Guest transfers'+(f' ({pending} to review)' if pending else ''))
        from einvoice_details import enabled,policy
        from einvoice_review import pending_irn_counts, pending_tally_vouchers
        if enabled(self.app.profile):
            settings=policy(self.app.profile)
            self.einvoice_note.set('Future registered-buyer checks enabled · '+str(len(settings.get('buyers',{})))+' confirmed billing records. Hotel Place of Supply stays separate from buyer State.')
        else:self.einvoice_note.set('Future e-invoice checks need setup: open e-Invoice details, confirm billing records and enable checks before posting new registered invoices.')
        self.company_text.set(self.company or self.app.profile.get('company','')or'Load your Tally company profile to start.')
        selected=(self.period['from']+' to '+self.period['to'])if self.period else'No month opened.'
        coverage=self.result.get('coverage_note','')
        self.period_label.set(selected)
        self.coverage.set(selected+('\n'+str(coverage)if coverage else''))
        d=self.result.get('dashboard',{})
        self.card_vars['Sales'].set(str(_count(d.get('sales_saved')))+'  ·  '+money(d.get('sales_total'))if d else'—')
        self.card_vars['Receipts'].set(str(_count(d.get('receipts_saved')))+'  ·  '+money(d.get('receipt_total'))if d else'—')
        self.card_vars['Credit Notes'].set(str(_count(d.get('credit_notes')))+'  ·  '+money(d.get('credit_total'))if d else'—')
        irn = pending_irn_counts(self.result)
        tally_pending = pending_tally_vouchers(self.result)
        self.card_vars['IRN pending'].set(str(len(tally_pending)) if tally_pending is not None else 'Refresh')
        if d:
            stamp=self.result.get('checked_at','')
            try:stamp=datetime.fromisoformat(stamp).astimezone().strftime('%d %b, %I:%M %p')
            except ValueError:pass
            self.summary.set(f"{_count(d.get('source_bills'))} source bills · {_count(d.get('zero_bills'))} zero-value · {_count(d.get('gst_pending'))} GST pending · {_count(d.get('address_pending'))} buyer details pending. Checked {stamp}.")
            if 'b2c_sales'in d:self.summary.set(self.summary.get()+f" {_count(d['b2c_sales'])} unregistered / B2C bills need no e-invoice.")
            if 'native_gst_pending'in d:
                summary = (f"{d.get('not_saved',0)} not posted · {d.get('native_gst_pending',0)} Tally GST errors · "
                           f"{d.get('source_buyer_pending',0)} source buyer reviews · {irn['registered']} registered IRN reviews.")
                if irn['buyer']:
                    summary += f" {irn['buyer']} of the pending Sales are under Source buyer review."
                if irn['other']:
                    summary += f" {irn['other']} registered bills need a GST or amount check first."
                self.summary.set(summary)
        else:self.summary.set('No Tally check saved for this period. Attach reports, then choose Check with Tally.')
        coverage=self.result.get('report_coverage',{})
        self.report_issue.set(coverage.get('note','')if coverage.get('needs_attention')else'')
        if self.result and self.result.get('sales_snapshot',{}).get('vouchers')==[]:
            self.report_issue.set(('Tally currently has no Sales entries for these dates. Missing bills are not saved yet; this alone does not mean the GSTR data is wrong. '+self.report_issue.get()).strip())
        for item in self.report_table.get_children():self.report_table.delete(item)
        for role,report in self.reports.items():
            info=report.get('info',{});p=info.get('observed_period')or info.get('period')or{}
            if not p:p=coverage.get('gstr_period'if role=='sales'else'xml_period',{})if role in('sales','native_xml')else{}
            dates=(p.get('from')or p.get('date_from')or'')+' to '+(p.get('to')or p.get('date_to')or'')
            if dates==' to ':dates=info.get('month','Dates checked with source')
            name=Path(report.get('path','')).name+(' (BillBridge correction)'if report.get('corrected_copy')else'')
            support=report.get('source_support',{})
            if support.get('primary_names'):
                name=', '.join(support['primary_names'])
                if support.get('reused_vouchers'):name+=' + '+str(support['reused_vouchers'])+' earlier bill(s)'
            self.report_table.insert('','end',values=(ROLE_NAMES.get(role,role),name,dates))
        self.render_bills();self.render_collections();self.render_amounts();self.render_room_postings()
        correction=self.corrections_window
        if correction is not None and correction.window.winfo_exists():correction.refresh()
        editor=getattr(self,'data_corrections_window',None)
        if editor is not None and editor.window.winfo_exists():editor.refresh_guidance()

    def render_amounts(self):
        for item in self.amount_table.get_children():self.amount_table.delete(item)
        summary=self.result.get('comparison',{}).get('summary',{})
        source=summary.get('source_totals')or summary.get('linked_source_totals',{});tally=summary.get('tally_totals')or summary.get('linked_tally_totals',{})
        labels=[('revenue','Net revenue'),('service_charges','Service charge'),('taxable','Taxable value including service charge'),
                ('cgst','CGST'),('sgst','SGST'),('igst','IGST'),('cess','Cess'),('other_taxes','Other tax'),('gross','Invoice total')]
        for key,label in labels:
            a=source.get(key);b=tally.get(key);difference=None
            if a is not None and b is not None:
                try:difference=Decimal(str(b))-Decimal(str(a))
                except (InvalidOperation,ValueError):pass
            self.amount_table.insert('','end',iid=key,values=(label,money(a),money(b),money(difference)))
        if source and tally:
            self.totals_note.set('Full GSTR targets compared with Tally Sales linked to those bill numbers. Missing bills remain in the difference until resolved. Credit Notes are separate and cover the selected calendar month.'+(' '+str(self.result['coverage_note'])if self.result.get('coverage_note')else''))
        else:self.totals_note.set('Check this month with Tally to compare the linked Sales amounts. Missing and unmatched bills remain separate from these totals.')

    def render_room_postings(self):
        for item in self.room_table.get_children():self.room_table.delete(item)
        data=self.result.get('room_postings',{});rows=data.get('rows',[]);self.room_rows={}
        query=self.room_search.get().strip().casefold()
        for row in rows:
            if query and query not in json.dumps(row,ensure_ascii=False).casefold():continue
            index=str(len(self.room_rows));self.room_rows[index]=row
            self.room_table.insert('','end',iid=index,values=(row.get('date',''),row.get('original_bill',''),money(row.get('amount')),row.get('checkout_bill',''),row.get('checkout_date',''),row.get('status','')))
        if rows:self.room_note.set(f'{len(rows)} original POS room postings. These are tracking records, with no separate Sales or Receipt voucher. The final GSTR checkout bill supplies sales and GST once; new advances and payments are separate Receipts.'+(' Refresh Tally for current status.'if self.result.get('support_note')else''))
        else:self.room_note.set('No POS room postings in this check. Attach GSTR + XML and check again. Room transfers are never counted as new sales, cash or advances received.')
        self.room_detail.configure(state='normal');self.room_detail.delete('1.0','end');self.room_detail.insert('1.0','Select an original POS room bill to see its checkout link and exact IDS narration.');self.room_detail.configure(state='disabled')

    def room_posting_details(self):
        selected=self.room_table.selection()
        if not selected:return
        row=self.room_rows[selected[0]]
        parts=[row.get('original_bill',''),row.get('status',''),row.get('reason',''),
            'Final GSTR bill: '+(row.get('checkout_bill')or'Awaiting checkout'),
            'Room posting amount: '+money(row.get('amount')),
            'Tracking only. No separate Sales or Receipt is created from this POS room posting.',
            'Exact IDS narration:',row.get('narration','')]
        self.room_detail.configure(state='normal');self.room_detail.delete('1.0','end');self.room_detail.insert('1.0','\n'.join(str(p)for p in parts if p));self.room_detail.configure(state='disabled')

    def render_bills(self):
        for item in self.table.get_children():self.table.delete(item)
        self.buyer_reasons={}
        self.buyer_button.state(['disabled'])
        self.edit_bill_button.state(['!disabled'])
        self.visible_rows={};mode=self.filter.get();query=self.search.get().casefold().strip()
        from ota_registry import load_companies,company_index,label_key
        from einvoice_review import pending_irn_group
        channels=company_index(load_companies(self._data_dir(),self.company)['companies'])
        reviews_by_bill={}
        for review in self.result.get('correction_review',[]):
            reviews_by_bill.setdefault((review.get('reference'),review.get('date')),[]).append(review)
        for row in self.result.get('rows',[]):
            kind=row.get('kind','Sales')
            if mode=='Sales'and kind!='Sales':continue
            if mode=='Receipts'and kind!='Receipt':continue
            if mode=='Credit Notes'and kind!='Credit Note':continue
            if mode=='GST pending'and not row.get('gst_pending'):continue
            if mode=='Not posted'and(kind!='Sales'or row.get('entries')or str(row.get('status','')).startswith('Saved')or row.get('status')=='Zero-value bill'):continue
            if mode=='Source buyer review'and not row.get('source_buyer_pending'):continue
            if mode=='Tally GST errors'and not row.get('native_gst_pending'):continue
            if mode in ('IRN pending','Registered IRN review') and pending_irn_group(row)!='registered':continue
            if mode=='Buyer details pending' and (not row.get('address_pending') or pending_irn_group(row)!='registered'):continue
            if query and query not in json.dumps(row,ensure_ascii=False).casefold():continue
            index=str(len(self.visible_rows));self.visible_rows[index]=row
            label='Source buyer differs — already posted'if row.get('source_buyer_pending')and not row.get('native_gst_pending')else row.get('status','')
            reviews=reviews_by_bill.get((row.get('invoice'),row.get('date')),[])
            if kind=='Sales'and not row.get('entries')and len(reviews)==1:
                from pending_guidance import pending_guide
                review=reviews[0]
                held=row.get('status')=='Pending by your choice'
                guide=pending_guide({'reason':review.get('message',''),'review_ready':review.get('status')=='Ready','held':held})
                label=('Kept pending · 'if held else'Not posted · ')+guide['group_label']
                if guide['action']=='fix_buyer' and review.get('status')=='Needs correction' and not str(row.get('status','')).startswith('Saved'):
                    self.buyer_reasons[index]=review['message']
            party=str(row.get('party')or'');channel='OTA'if label_key(party)in channels else''
            self.table.insert('','end',iid=index,values=(row.get('date',''),kind,row.get('invoice',row.get('reference','')),party+(' · '+channel if channel else''),money(row.get('total')),label))
        self._set_detail('Select a bill to see its amount checks and pending details.')

    def _set_detail(self,text):
        self.detail.configure(state='normal');self.detail.delete('1.0','end');self.detail.insert('1.0',text);self.detail.configure(state='disabled')

    def edit_selected_bill(self):
        selected=self.table.selection()
        row=self.visible_rows.get(selected[0]) if selected else None
        if row is None:
            self.open_data_corrections()
        elif row.get('kind','Sales')=='Sales' and row.get('invoice') and row.get('date'):
            review=next((r for r in self.result.get('correction_review',[]) if r.get('reference')==row['invoice'] and r.get('date')==row['date']),{})
            if 'issued folio tax review required' in review.get('message','').casefold():
                self.open_posting()
                if self.posting_window is not None and self.posting_window.valid_context():
                    self.posting_window.queue_filter.set('All new bills')
                    self.posting_window.search.set(row['invoice'])
                return
            self.open_data_corrections(row['invoice'],row['date'])

    def open_bill_row(self,event):
        key=self.table.identify_row(event.y)
        if key in self.visible_rows:
            self.table.selection_set(key)
            if key in self.buyer_reasons:self.fix_selected_buyer()
            else:self.edit_selected_bill()

    def fix_selected_buyer(self):
        selected=self.table.selection()
        if selected and selected[0] in self.buyer_reasons:
            from bill_buyer_ui import open_bill_buyer
            row=self.visible_rows[selected[0]]
            open_bill_buyer(self,row['invoice'],row['date'],self.buyer_reasons[selected[0]])

    def bill_details(self):
        selected=self.table.selection()
        self.buyer_button.state(['!disabled'] if selected and selected[0] in self.buyer_reasons else ['disabled'])
        row=self.visible_rows.get(selected[0]) if selected else None
        self.edit_bill_button.state(['!disabled'] if row is None or (row.get('kind','Sales')=='Sales' and row.get('invoice') and row.get('date')) else ['disabled'])
        if not selected:return
        row=self.visible_rows[selected[0]]
        parts=[row.get('invoice',row.get('reference','')),row.get('status',''),_notes(row.get('notes',row.get('reasons','')))]
        if row.get('kind','Sales')=='Sales'and not row.get('entries'):
            for review in self.result.get('correction_review',[]):
                if review.get('reference')==row.get('invoice')and review.get('date')==row.get('date'):
                    parts+=['Posting check: '+str(review.get('status','')),'Next: '+str(review.get('next_step','')),str(review.get('message',''))]
        from ota_buyers import ota_label
        from ota_registry import load_companies
        if ota_label(row.get('party'),load_companies(self._data_dir(),self.company)['companies']):parts.append('Channel: OTA. Invoice buyer, GSTIN and registration are retained from the source; the channel tag does not change tax treatment.')
        if row.get('source_buyer_pending'):parts.append('Already posted. The source buyer differs from Tally; review the buyer details without reposting this bill.')
        if row.get('native_gst_pending'):parts.append('Tally reports a GST error on this saved voucher.')
        if row.get('gst_pending')and 'native_gst_pending'not in row:parts.append('GST review pending. Run Check with Tally for the current classification.')
        for flag,label in(('irn_pending','IRN generation pending for you.'),('address_pending','Buyer address/PIN details need completion.')):
            if row.get(flag):parts.append(label)
        if row.get('entries'):
            parts.append('Saved ledger entries:')
            for entry in row['entries']:
                if 'amount'in entry:
                    value=_amount(entry['amount']);side='Dr'if value<0 else'Cr';amount=abs(value)
                else:
                    debit=_amount(entry.get('debit'));credit=_amount(entry.get('credit'));side='Dr'if debit else'Cr';amount=debit or credit
                parts.append(str(entry.get('ledger',''))+'  '+side+' '+money(amount))
        support=row.get('bill_support',{})
        if support:
            parts.append('Sales and GST amount source: GSTR.')
            for payment in support.get('settlements',[]):
                parts.append(str(payment.get('category',''))+': IDS '+money(payment.get('source_amount'))+'; Tally '+money(payment.get('tally_amount'))+' — '+str(payment.get('status','')))
                if payment.get('note'):parts.append(payment['note'])
            for receipt in support.get('receipt_references',[]):
                parts.append('Receipt '+str(receipt.get('voucher_number')or receipt.get('reference'))+'  '+money(receipt.get('total'))+'  '+str(receipt.get('status','')))
            for journal in support.get('journal_references',[]):
                parts.append('Advance Journal '+str(journal.get('voucher_number')or journal.get('reference'))+'  '+money(journal.get('total'))+' — Room Advance Dr / '+str(journal.get('party',''))+' Cr')
            parts.append('IDS narration: '+str(support.get('narration_status','')))
            if support.get('narration'):parts.append(support['narration'])
        self._set_detail('\n'.join(x for x in parts if x))

    def toggle_collection_totals(self):
        if self.payment_entries.winfo_manager():
            self.payment_entries.pack_forget()
            self.payment_totals.pack(fill='both',expand=True)
            self.totals_toggle.configure(text='Show bill list')
        else:
            self.payment_totals.pack_forget()
            self.payment_entries.pack(fill='both',expand=True)
            self.totals_toggle.configure(text='Payment totals')

    def pick_collection_mode(self,mode):
        if self.payment_totals.winfo_manager():self.toggle_collection_totals()
        self.collection_filter.set(mode)

    def render_collections(self):
        for table in(self.collection_totals,self.collection_table):
            for item in table.get_children():table.delete(item)
        data=self.result.get('collections',{});totals=data.get('totals',{})
        days=sorted(set(data.get('daily',{}))|{row['date']for row in data.get('rows',[])if row.get('date')})
        self.collection_date_box.configure(values=['All dates']+days)
        day=self.collection_date.get()
        if day!='All dates'and day not in days:
            self.collection_date.set('All dates');return
        if day!='All dates':
            daily=data.get('daily',{}).get(day)
            if daily is None:
                daily={category:{'source_amount':'0.00','tally_amount':'0.00'}for category in totals}
                for row in data.get('rows',[]):
                    if row.get('date')!=day:continue
                    values=daily.setdefault(row.get('category','Other'),{'source_amount':'0.00','tally_amount':'0.00'})
                    for key in('source_amount','tally_amount'):values[key]=str(_amount(values[key])+_amount(row.get(key)))
            totals={category:dict(values,difference=None if category=='Room transfer'else str(_amount(values.get('tally_amount'))-_amount(values.get('source_amount'))))for category,values in daily.items()}
        invoice_totals=data.get('invoice_totals',data.get('totals',{}))
        advance_totals=data.get('advance_receipt_totals',{})
        if day!='All dates':
            invoice_totals=self._collection_daily_totals(data,day,'invoice_daily','Bill settlement')
            advance_totals=self._collection_daily_totals(data,day,'advance_receipt_daily','New advance')
        controls=data.get('advance_receipt_controls',{})
        native_available=bool(controls.get('native_available'))
        for mode,var in self.collection_card_vars.items():
            var.set(mode+'\n'+money(totals.get(mode,{}).get('source_amount')))
            if mode=='Credit':self.collection_breakdown_vars[mode].set('Credit sales billed; not money received.')
            else:
                bill=money(invoice_totals.get(mode,{}).get('source_amount','0.00'))
                advance=money(advance_totals.get(mode,{}).get('source_amount','0.00'))
                self.collection_breakdown_vars[mode].set('Bills '+bill+' + new advances '+advance if native_available else'Linked bill settlements '+bill)
        for category,values in totals.items():
            self.collection_totals.insert('','end',values=(category,money(values.get('source_amount')),money(values.get('tally_amount')),money(values.get('difference'))))
        received=data.get('received_totals',{})if day=='All dates'else{key:str(sum((_amount(totals.get(mode,{}).get(key))for mode in('Cash','UPI','Card','Gateway')),Decimal('0')))for key in('source_amount','tally_amount')}
        headline='Credit is billed on account, not money received. Advances applied are separate.'
        if native_available:
            scope='Collections including new advance receipts'
            pending=int(controls.get('pending_vouchers')or 0)
            if pending:headline+=f' {pending} new advance receipt(s) need a Tally match in this period.'
        else:
            scope='Linked bill settlements only'
            headline+=(' Check with Tally again to include new advances from the attached IDS XML.'if'native_xml'in self.reports else' Attach IDS XML and check again to include new advance receipts.')
        if received:headline=(scope+(' on '+day if day!='All dates'else'')+': IDS '+money(received.get('source_amount',received.get('source')))+'; Tally '+money(received.get('tally_amount',received.get('tally')))+'. ')+headline
        self.collection_note.set(headline)
        partial=bool(data['missing_supporting_reports'])if'missing_supporting_reports'in data else('sales'in self.reports and ('settlements'not in self.reports or'ids_billwise_revenue'not in self.reports))
        if partial:
            self.collection_note.set('Partial collection check: supporting payment / Bill Wise reports are missing. Amounts below cover supported rows only. '+headline)
        line='Check with Tally to compare collections.'
        if received:
            source=money(received.get('source_amount',received.get('source')))
            tally=money(received.get('tally_amount',received.get('tally')))
            prefix='Supported rows only  |  ' if partial else ''
            line=f'{prefix}IDS {source}   ·   Tally {tally}   ·   Credit excluded'
            if not native_available:line+='   ·   Advances unavailable'
            elif pending:line+=f'   ·   {pending} advance receipts to check'
        self.collection_summary_line.set(line)
        self.collection_rows={};mode=self.collection_filter.get();query=self.collection_search.get().strip().casefold()
        for row in data.get('rows',[]):
            if day!='All dates'and row.get('date')!=day:continue
            if mode!='All modes'and row.get('category')!=mode:continue
            if query and query not in json.dumps(row,ensure_ascii=False).casefold():continue
            index=str(len(self.collection_rows));self.collection_rows[index]=row
            self.collection_table.insert('','end',iid=index,values=(row.get('date',''),row.get('collection_type','Bill settlement'),row.get('invoice',''),row.get('category',''),money(row.get('source_amount')),money(row.get('tally_amount')),row.get('status','')))
        self.collection_detail.set('Select an entry for its source and Tally matching details.')

    @staticmethod
    def _collection_daily_totals(data,day,daily_key,collection_type):
        daily=data.get(daily_key,{}).get(day)
        if daily is not None:return daily
        daily={}
        for row in data.get('rows',[]):
            if row.get('date')!=day or row.get('collection_type','Bill settlement')!=collection_type:continue
            values=daily.setdefault(row.get('category','Other'),{'source_amount':'0.00','tally_amount':'0.00'})
            for key in('source_amount','tally_amount'):values[key]=str(_amount(values[key])+_amount(row.get(key)))
        return daily

    def collection_details(self):
        selected=self.collection_table.selection()
        if not selected:return
        row=self.collection_rows[selected[0]]
        self.collection_detail.set(row.get('invoice','')+' · '+row.get('collection_type','Bill settlement')+' · '+row.get('category','')+' · '+row.get('status','')+'\n'+_notes(row.get('notes',''))+('\nTally account: '+row['ledger']if row.get('ledger')else''))

    def export_report(self):
        if not self.result:messagebox.showinfo('Check first','Check this month with Tally before exporting its report.',parent=self);return
        path=filedialog.asksaveasfilename(**dialog_options(self,'exports'),parent=self,title='Save monthly report',defaultextension='.html',initialfile='BillBridge-'+self.active_key+'.html',filetypes=[('HTML report','*.html')])
        if not path:return
        try:
            from monthly_workflow import export_month_report
            export_month_report(dict(self.session,result=self.result,reports=self.reports,period=self.period),Path(path))
            self.note.set('Monthly report saved: '+Path(path).name)
        except (OSError,ValueError)as exc:messagebox.showerror('Export report',str(exc),parent=self)

    def export_final_gstr(self):
        if not self._ensure_month()or not self._files_current()or not self._allowed():return
        editor=getattr(self,'data_corrections_window',None)
        if editor is not None and editor.window.winfo_exists()and getattr(editor,'has_unsaved',editor.dirty):
            messagebox.showinfo('Save the correction first','Save your current bill correction, then download the final Excel report.',parent=editor.window);return
        if 'sales'not in self.reports:
            messagebox.showinfo('Upload GSTR first','Attach the GSTR Output Tax Excel for this month first.',parent=self);return
        path=filedialog.asksaveasfilename(**dialog_options(self,'exports'),parent=self,title='Download final GSTR Excel for checking',defaultextension='.xlsx',initialfile='Final-GSTR-'+self.active_key+'.xlsx',filetypes=[('Excel report','*.xlsx')])
        if not path:return
        from monthly_workflow import check_month
        from final_gstr_export import export_final_gstr
        profile=deepcopy(self.app.profile);reports=deepcopy(self.reports);period=deepcopy(self.period);mappings=self._mappings();data=deepcopy(self.session);port=self.app.vars['port'].get();company=self.company
        def job():
            checked=check_month(profile,mappings,reports,period,port,approved_adjustments=data.get('approved_adjustments',{}),collection_reviews=data.get('collection_reviews',[]),transfer_dir=self._data_dir())
            data.update(company=company,period=period,reports=reports,result=checked)
            export_final_gstr(data,Path(path),data.get('report_corrections',[]))
            return checked
        def done(checked):
            if self.reports==reports and self.period==period:
                self.result=checked;self._persist();self.render()
            self.note.set('Final GSTR Excel saved: '+Path(path).name+'. Remaining differences are listed inside.')
            messagebox.showinfo('Final GSTR Excel saved','Saved '+Path(path).name+' with all source bills, the latest Tally check and pending corrections.',parent=self)
        self.app.run_job('Checking Tally and preparing the final GSTR Excel report…',job,done)

    def export_collections(self):
        data=self.result.get('collections',{})
        if not data:messagebox.showinfo('Check first','Check this month with Tally to prepare its collection report.',parent=self);return
        path=filedialog.asksaveasfilename(**dialog_options(self,'exports'),parent=self,title='Save collection details',defaultextension='.csv',initialfile='Collections-'+self.active_key+'.csv',filetypes=[('CSV for Excel','*.csv')])
        if not path:return
        from comparison_ui import safe_cell
        try:
            with Path(path).open('w',encoding='utf-8-sig',newline='')as stream:
                writer=csv.writer(stream)
                def write(values):writer.writerow([safe_cell(value)for value in values])
                write(['Company',self.company]);write(['From',self.period['from'],'To',self.period['to']]);write([])
                write(['Scope','Bill settlements plus new advance receipts'if data.get('advance_receipt_controls',{}).get('native_available')else'Linked bill settlements only; attach IDS XML and check again for new advances'])
                write(['Mode','IDS amount','Tally accounting','Difference','IDS bill settlements','IDS new advances','Tally bill settlements','Tally new advances'])
                for mode,values in data.get('totals',{}).items():
                    bills=data.get('invoice_totals',data.get('totals',{})).get(mode,{})
                    advances=data.get('advance_receipt_totals',{}).get(mode,{})
                    write([mode,values.get('source_amount',''),values.get('tally_amount',''),values.get('difference',''),bills.get('source_amount','0.00'),advances.get('source_amount','0.00'),bills.get('tally_amount','0.00'),advances.get('tally_amount','0.00')])
                write([]);write(['Reference','Date','Collection type','Mode','IDS amount','Tally amount','Result','Notes'])
                for row in data.get('rows',[]):write([row.get('invoice',''),row.get('date',''),row.get('collection_type','Bill settlement'),row.get('category',''),row.get('source_amount',''),row.get('tally_amount',''),row.get('status',''),_notes(row.get('notes',''))])
                if data.get('excluded_native_controls'):
                    write([]);write(['Excluded IDS XML controls','Date','Payments','Reason'])
                    for row in data['excluded_native_controls']:write([row.get('invoice',''),row.get('date',''),json.dumps(row.get('payment_amounts',{}),ensure_ascii=False),row.get('reason','')])
            self.note.set('Collection details saved: '+Path(path).name)
        except OSError as exc:messagebox.showerror('Export collections',str(exc),parent=self)

    def help(self):
        messagebox.showinfo('BillBridge guide',
            'Sales & collections\nChoose the month and last day. Upload GSTR for sales and GST, and the IDS XML for payments, advances and room transfers. Choose Check with Tally, then Review / post new bills.\n\n'
            'Select a row and choose Edit / rectify bill, or use Sales tools → Correct bill data in bulk for several bills. A source correction leaves existing Tally vouchers unchanged. Guest transfers checks receiving folios. Sales tools includes OTA, e-Invoices and Final GSTR Excel.\n\n'
            'Purchases & consumption\nAttach the receipt and issue registers. Review bill values, freight, stock and CAPEX before saving. Check Pending bills and Backdated entries for exceptions.\n\n'
            'Reports includes hotel costing, the trial balance, MIS and creditor reports. Use Settings for the company profile, Tally connection, startup tab, report folders and billing setup. Tools has opening stock, photo and Excel imports.\n\nIRN generation remains pending for you.',parent=self)
