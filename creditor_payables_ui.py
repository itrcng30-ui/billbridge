"""Pending payables view. Reads Tally and exports a local CSV only."""
import csv
from datetime import date
from decimal import Decimal
from pathlib import Path
from tempfile import NamedTemporaryFile
import tkinter as tk
from settings_ui import dialog_options
from tkinter import ttk, filedialog, messagebox

from creditor_payables import filtered, read_payables
from tally_client import TallyClient

SUPPLIERS = [('supplier','Supplier',290),('payable','Ledger payable (₹)',150),
             ('advance','Supplier advance (₹)',150),('bills','Open refs',80),
             ('bill_balance','Bill report net (₹)',150),('difference','Unmatched balance (₹)',165),
             ('status','Allocation check',245)]
BILLS = [('supplier','Supplier',220),('reference','Bill / opening reference',180),
         ('date','Tally bill date',105),('due','Due date',105),('balance','Outstanding (₹)',140),
         ('due_status','Due status',125),('days','Days overdue',100),
         ('kind','Reference type',170),('status','Allocation check',240)]
MODES = ('All suppliers','Payable suppliers','Needs allocation review','Overdue bills',
         'Due within 7 days','Missing due dates','Supplier advances')
EXPLANATION = ('Ledger payable is the amount owed on each supplier account. Advances are shown separately. '
               'Bill amounts and ageing may include payments or credits that have not been allocated. '
               'Review unmatched balances before making payment. Opening references are carried-forward balances, not new invoices.')


def export_csv(report, rows, fields, path, description):
    """Atomic local snapshot; protect text from spreadsheet formula evaluation."""
    path = Path(path)
    def safe(value):
        if value is None:
            return ''
        if isinstance(value, Decimal):
            return format(value, '.2f')
        if isinstance(value, date):
            return value.isoformat()
        if isinstance(value, str) and (value.lstrip().startswith(('=', '+', '-', '@')) or value.startswith(('\t','\r','\n'))):
            return "'" + value
        return value
    temp = None
    try:
        with NamedTemporaryFile('w', encoding='utf-8-sig', newline='', dir=path.parent, suffix='.tmp', delete=False) as out:
            temp = Path(out.name)
            writer = csv.writer(out)
            for values in [('Pending payables — creditors', description),('Company', report['company']),
                           ('Balance date', report['asof']),('Read from Tally', report['checked']),
                           ('Company bill-wise tracking', report['billwise']),
                           ('All supplier ledger payables', report['totals']['payable']),
                           ('All supplier advances / debit balances', report['totals']['advance']),
                           ('Sundry Creditors net control', report['control']),
                           ('Report note', EXPLANATION),('Displayed rows', len(rows))]:
                writer.writerow([safe(v) for v in values])
            writer.writerow([])
            writer.writerow([title for _, title, _ in fields])
            for row in rows:
                writer.writerow([safe(max(row.get(name),0) if name == 'days' and row.get(name) is not None else row.get(name)) for name, _, _ in fields])
        temp.replace(path)
    finally:
        if temp and temp.exists():
            temp.unlink()


class PayablesWindow(tk.Toplevel):
    def __init__(self, owner):
        super().__init__(owner)
        self.owner, self.app = owner, owner.app
        self.report = None
        self.loaded_context = None
        self.generation = 0
        self.rows = {'suppliers': [], 'bills': []}
        self.title('BillBridge — Pending Payables — Creditors')
        self.geometry('1200x740'); self.minsize(920,620)
        box = ttk.Frame(self, padding=14); box.pack(fill='both', expand=True)
        ttk.Label(box, text='Pending Payables — Creditors', style='Title.TLabel').pack(anchor='w')
        self.company = tk.StringVar(value=self.app.profile.get('company','Load your Tally company profile.'))
        ttk.Label(box, textvariable=self.company, style='Sub.TLabel', wraplength=870).pack(anchor='w', pady=(4,8))
        bar = ttk.Frame(box); bar.pack(fill='x')
        self.asof = tk.StringVar(value=date.today().isoformat())
        ttk.Label(bar, text='Balance as at').pack(side='left')
        ttk.Entry(bar, textvariable=self.asof, width=13).pack(side='left', padx=8)
        self.refresh_button = ttk.Button(bar, text='Refresh from Tally', command=self.refresh, style='Accent.TButton')
        self.refresh_button.pack(side='left')
        ttk.Label(bar, text='YYYY-MM-DD · Includes earlier unpaid bills').pack(side='left', padx=12)
        self.summary = tk.StringVar(value='Choose a balance date and refresh to read current supplier balances.')
        label=ttk.Label(box, textvariable=self.summary, font=('Segoe UI',11,'bold'),wraplength=870)
        label.pack(fill='x',pady=(12,4));label.bind('<Configure>', lambda e: label.configure(wraplength=max(e.width-8,1)))
        self.notice = tk.StringVar(value=EXPLANATION)
        notice=ttk.Label(box,textvariable=self.notice,wraplength=870,justify='left')
        notice.pack(fill='x',pady=(0,8));notice.bind('<Configure>', lambda e: notice.configure(wraplength=max(e.width-8,1)))
        filters=ttk.Frame(box); filters.pack(fill='x',pady=(0,8))
        self.search = tk.StringVar(); self.mode=tk.StringVar(value=MODES[0]); self.supplier=tk.StringVar()
        ttk.Label(filters,text='Find supplier / bill').pack(side='left')
        ttk.Entry(filters,textvariable=self.search,width=28).pack(side='left',padx=8,fill='x',expand=True)
        ttk.Combobox(filters,textvariable=self.mode,values=MODES,state='readonly',width=25).pack(side='left')
        ttk.Button(filters,text='Show all suppliers',command=self.clear_filter).pack(side='left',padx=(8,0))
        foot=ttk.Frame(box);foot.pack(side='bottom',fill='x',pady=(8,0))
        self.export_button=ttk.Button(foot,text='Download displayed table (CSV)',command=self.export)
        self.export_button.pack(side='right');self.export_button.state(['disabled'])
        ttk.Button(foot,text='Close',command=self.destroy).pack(side='right',padx=8)
        self.displayed=tk.StringVar();ttk.Label(foot,textvariable=self.displayed).pack(side='left')
        self.detail=tk.StringVar(value='Double-click a supplier to view its bill references.')
        line=ttk.Label(box,textvariable=self.detail,wraplength=870,justify='left')
        line.pack(side='bottom',fill='x',pady=5);line.bind('<Configure>',lambda e:line.configure(wraplength=max(e.width-8,1)))
        self.tabs=ttk.Notebook(box);self.tabs.pack(fill='both',expand=True)
        self.trees={};self.tab_keys={}
        for name,title,fields in [('suppliers','Supplier balances',SUPPLIERS),('bills','Bills & credit references',BILLS)]:
            page=ttk.Frame(self.tabs);self.tabs.add(page,text=title);self.tab_keys[str(page)]=name
            tree=ttk.Treeview(page,columns=[f[0] for f in fields],show='headings',selectmode='browse')
            for field,heading,width in fields:
                tree.heading(field,text=heading)
                tree.column(field,width=width,minwidth=70,stretch=field in ('supplier','status'),anchor='e' if field in ('payable','advance','bills','bill_balance','difference','balance','days') else 'w')
            y=ttk.Scrollbar(page,command=tree.yview);x=ttk.Scrollbar(page,orient='horizontal',command=tree.xview)
            tree.configure(yscrollcommand=y.set,xscrollcommand=x.set)
            tree.grid(row=0,column=0,sticky='nsew');y.grid(row=0,column=1,sticky='ns');x.grid(row=1,column=0,sticky='ew')
            page.rowconfigure(0,weight=1);page.columnconfigure(0,weight=1)
            tree.tag_configure('review',background='#fff2d6')
            tree.bind('<<TreeviewSelect>>',lambda e,n=name:self.select(n))
            self.trees[name]=tree
        self.trees['suppliers'].bind('<Double-1>',self.show_supplier)
        self.tabs.bind('<<NotebookTabChanged>>',lambda e:self.counts())
        self.asof.trace_add('write',lambda *_:self.invalidate())
        for var in (self.search,self.mode,self.supplier):var.trace_add('write',lambda *_:self.render())
        self.port_trace=self.app.vars['port'].trace_add('write',lambda *_:self.invalidate())
        self.bind('<Destroy>',self.on_destroy,add='+')

    def on_destroy(self,event):
        if event.widget is self:
            self.generation+=1
            self.app.vars['port'].trace_remove('write',self.port_trace)

    def context(self):
        return (*self.owner.context(),self.asof.get().strip())

    def invalidate(self):
        self.generation+=1;self.report=None;self.loaded_context=None
        for tree in self.trees.values():tree.delete(*tree.get_children())
        self.rows={'suppliers':[],'bills':[]}
        self.summary.set('Date or connection changed. Refresh from Tally.')
        self.notice.set(EXPLANATION);self.detail.set('');self.displayed.set('')
        self.export_button.state(['disabled'])

    def refresh(self):
        if not self.app.can_start_import():return
        try:
            context=self.context();asof=date.fromisoformat(context[-1]);self.invalidate();generation=self.generation
            self.summary.set('Reading supplier balances and bill references from Tally…')
            def done(report):
                if not self.winfo_exists() or self.generation!=generation:return
                if self.context()!=context:self.invalidate();return
                self.report=report;self.loaded_context=context;self.render()
            def error(reason):
                if self.winfo_exists():
                    self.invalidate();self.summary.set('Could not refresh pending payables.');self.notice.set(str(reason))
            self.app.run_job('Reading supplier payables from Tally…',
                             lambda:read_payables(TallyClient(context[3]),context[0],context[1],asof),done,on_error=error)
        except Exception as exc:
            self.invalidate();self.summary.set('Could not refresh pending payables.');self.notice.set(str(exc))

    def render(self):
        if not self.report:return
        try:
            if self.context()!=self.loaded_context:self.invalidate();return
        except ValueError:
            self.invalidate();return
        report=self.report;total=report['totals']
        self.summary.set(f"Supplier payables ₹{total['payable']:,.2f}  |  Advances / debit balances ₹{total['advance']:,.2f}\n"
                         f"Net Sundry Creditors ₹{report['control']:,.2f}  |  {total['review_suppliers']} suppliers need allocation review")
        notes=f"As at {report['asof'].isoformat()} · Read {report['checked']}\n"+EXPLANATION
        if report['billwise']!='yes':notes+=' Tally company bill-wise tracking is off or unavailable. Ledger balances remain visible.'
        if report['excluded_bills']:notes+=f" {report['excluded_bills']} references outside Sundry Creditors are excluded."
        self.notice.set(notes)
        suppliers,bills=filtered(report,self.search.get(),self.mode.get(),self.supplier.get())
        self.rows={'suppliers':suppliers,'bills':bills}
        for name,fields in [('suppliers',SUPPLIERS),('bills',BILLS)]:
            tree=self.trees[name];tree.delete(*tree.get_children())
            for i,row in enumerate(self.rows[name]):
                values=[]
                for field,_,_ in fields:
                    value=row.get(field)
                    if field=='days' and value is not None:value=max(0,value)
                    values.append('' if value is None else format(value,',.2f') if isinstance(value,Decimal) else value.isoformat() if isinstance(value,date) else value)
                tree.insert('','end',iid=str(i),values=values,tags=('review',) if row['review'] else ())
        self.export_button.state(['!disabled']);self.counts()
        self.detail.set('Supplier filter: '+self.supplier.get() if self.supplier.get() else
                        'Double-click a supplier to view its bill references. No entries or payments are posted by this report.')

    def counts(self):
        if not self.report:return
        name=self.tab_keys.get(self.tabs.select(),'suppliers');rows=self.rows[name]
        if name=='suppliers':
            total=sum((r['payable'] for r in rows),Decimal(0))
            self.displayed.set(f'{len(rows)} suppliers shown · Ledger payable ₹{total:,.2f}')
        else:self.displayed.set(f'{len(rows)} references shown · Check supplier allocations')

    def clear_filter(self):
        self.search.set('');self.mode.set(MODES[0]);self.supplier.set('')

    def select(self,name):
        selection=self.trees[name].selection()
        if not selection:return
        row=self.rows[name][int(selection[0])]
        if name=='suppliers':
            self.detail.set(f"{row['supplier']} | Ledger net ₹{row['net']:,.2f} | Bill report net ₹{row['bill_balance']:,.2f} | "
                            f"Unmatched ₹{row['difference']:,.2f} | {row['status']}. A difference can reflect unapplied payments, credits or missing bill allocations.")
        else:self.detail.set(f"{row['supplier']} | {row['reference']} | {row['due_status']} | {row['status']}. Compare with the supplier ledger before payment.")

    def show_supplier(self,event=None):
        selected=self.trees['suppliers'].selection()
        if selected:
            name=self.rows['suppliers'][int(selected[0])]['supplier']
            self.search.set('');self.mode.set(MODES[0]);self.supplier.set(name);self.tabs.select(1)

    def export(self):
        if not self.report or not self.app.can_start_import():return
        try:
            if self.context()!=self.loaded_context:self.invalidate();return
            name=self.tab_keys[self.tabs.select()];fields=SUPPLIERS if name=='suppliers' else BILLS
            path=filedialog.asksaveasfilename(**dialog_options(self,'exports'),parent=self,title='Save supplier payables report',defaultextension='.csv',
                 initialfile=f'Pending Payables {self.report["asof"].isoformat()} - {name}.csv',filetypes=[('CSV for Excel','*.csv')])
            if not path:return
            if not self.report or self.context()!=self.loaded_context:
                self.invalidate();return
            # Company/profile files must never be overwritten by a report download.
            from app import DATA
            target=Path(path).resolve()
            if target.is_relative_to(DATA.resolve()) or target.suffix.lower()!='.csv':
                raise ValueError('Choose a .csv report outside BillBridge user_data.')
            export_csv(self.report,self.rows[name],fields,target,
                       f'{name} | {self.mode.get()} | Search: {self.search.get()} | Supplier: {self.supplier.get() or "All"}')
            self.detail.set('Report saved: '+str(target))
        except Exception as exc:messagebox.showerror('Pending payables',str(exc),parent=self)
