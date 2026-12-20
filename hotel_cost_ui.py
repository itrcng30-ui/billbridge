"""Policy, period inputs and drill-down for management costing."""
from pathlib import Path
import tkinter as tk
from settings_ui import dialog_options
from tkinter import ttk, filedialog, messagebox, simpledialog
from hotel_costing import CostSettings, CATEGORIES, costing, key
from hotel_cost_export import TOTALS, POLICY, EXTRAS, BOOKED, ACCOUNTS, export_costing
from hotel_measures import INPUTS
from hotel_revenue import REVENUE_COLUMNS, SOURCE_FIELDS, read_costing_revenue, revenue_rows


MEASURE_COLUMNS = (('metric','Measure','text'),('display','Result','text'),
                   ('cost','Amount or count','number'),('input','Divided by','text'),
                   ('base','Sales or count','number'),('reason','Notes','text'))
BOOKED_COLUMNS = tuple(
    (key,{'base_label':'Sales basis','base':'Net sales ₹','ratio':'Cost % of net sales'}.get(key,label),kind)
    for key,label,kind in BOOKED if key in {'category','total','base_label','base','ratio','note'})


def grid(parent, columns):
    frame=ttk.Frame(parent);frame.pack(fill='both',expand=True)
    tree=ttk.Treeview(frame,columns=[c[0] for c in columns],show='headings',selectmode='browse')
    for name,label,kind in columns:
        tree.heading(name,text=label)
        tree.column(name,width=155 if kind=='text' else 115,minwidth=65,anchor='w' if kind=='text' else 'e')
    scroll=ttk.Scrollbar(frame,command=tree.yview)
    horizontal=ttk.Scrollbar(frame,orient='horizontal',command=tree.xview)
    tree.configure(yscrollcommand=scroll.set,xscrollcommand=horizontal.set)
    tree.grid(row=0,column=0,sticky='nsew');scroll.grid(row=0,column=1,sticky='ns');horizontal.grid(row=1,column=0,sticky='ew')
    frame.rowconfigure(0,weight=1);frame.columnconfigure(0,weight=1)
    return tree


class HotelCostWindow(tk.Toplevel):
    def __init__(self,parent,report,data):
        super().__init__(parent);self.title('Hotel costing');self.transient(parent.winfo_toplevel())
        width=min(1160,self.winfo_screenwidth()-48)
        height=min(750,self.winfo_screenheight()-95)
        self.geometry(f'{width}x{height}');self.minsize(min(820,width),min(height,500))
        self.report=dict(report);self.data=Path(data);self.store=CostSettings(data,report)
        self.protocol('WM_DELETE_WINDOW',self.destroy)
        page=ttk.Frame(self,padding=12);page.pack(fill='both',expand=True)
        self.summary=tk.StringVar();self.measures=tk.StringVar()
        ttk.Label(page,text=f"{report['company']}  |  {report['period']['start']} to {report['period']['end']}  |  {report['mode']}").pack(anchor='w')
        ttk.Label(page,textvariable=self.measures,font=('Segoe UI',11,'bold'),wraplength=790,justify='left').pack(anchor='w',pady=(6,3))
        ttk.Label(page,textvariable=self.summary,wraplength=790,justify='left').pack(anchor='w',pady=(0,3))
        bar=ttk.Frame(page);bar.pack(side='bottom',fill='x',pady=(6,0))
        ttk.Button(bar,text='Download costing workbook',command=self.download).pack(side='right')
        # Keep all report sections accessible without a row of overflowing tabs.
        nav=ttk.Frame(page);nav.pack(fill='x',pady=(6,2))
        ttk.Label(nav,text='Costing section').pack(side='left')
        self.section=ttk.Combobox(nav,width=30,state='readonly')
        self.section.pack(side='left',padx=8)
        self.pages={}
        self.section.bind('<<ComboboxSelected>>',self.select_section)
        content=ttk.Frame(page);content.pack(fill='both',expand=True)
        def tab(title):
            frame=ttk.Frame(content,padding=(0,5))
            self.pages[title]=frame
            return frame
        if report['mode']=='Posted history':
            whole=tab('Booked costs')
            self.account_note=tk.StringVar(value='Loading booked costs for the selected dates…')
            controls=ttk.Frame(whole);controls.pack(fill='x')
            ttk.Label(controls,textvariable=self.account_note,wraplength=580).pack(side='left')
            ttk.Button(controls,text='Refresh from Tally',command=self.load_accounts).pack(side='right')
            self.booked=grid(whole,BOOKED_COLUMNS)
            self.booked.column('category',width=220)
            self.booked.column('ratio',width=135)
        revenue=tab('Night report revenue')
        revenue_controls=ttk.Frame(revenue);revenue_controls.pack(fill='x',pady=(0,6))
        self.revenue_note=tk.StringVar()
        ttk.Label(revenue_controls,textvariable=self.revenue_note,wraplength=570).pack(side='left',fill='x',expand=True)
        self.attach_revenue_button=ttk.Button(revenue_controls,text='Attach night report',command=self.attach_revenue)
        self.attach_revenue_button.pack(side='right')
        self.revenue=grid(revenue,REVENUE_COLUMNS)
        self.revenue.column('label',width=320)
        self.revenue.column('source',width=270)
        self.kpis=grid(tab('Booked measures'),MEASURE_COLUMNS)
        self.advanced=grid(tab('Advanced costing'),MEASURE_COLUMNS)
        for tree in (self.kpis,self.advanced):
            tree.column('metric',width=295);tree.column('display',width=115);tree.column('reason',width=300)
        summary=tab('Stock costs')
        self.stock_note=tk.StringVar()
        ttk.Label(summary,textvariable=self.stock_note,wraplength=790,justify='left').pack(anchor='w',pady=(0,6))
        self.totals=grid(summary,TOTALS)
        items=tab('Item details');self.item_filter=tk.StringVar(value='All')
        filters=ttk.Frame(items);filters.pack(fill='x')
        ttk.Label(filters,text='Category').pack(side='left')
        self.filter_box=ttk.Combobox(filters,textvariable=self.item_filter,state='readonly');self.filter_box.pack(side='left',padx=8)
        self.filter_box.bind('<<ComboboxSelected>>',lambda _:self.show_items())
        self.items=grid(items,[('category','Category','text'),('date','Date','text'),('description','Item','text'),('department','Department','text'),('unit','Unit','text'),('net_qty','Net quantity','qty'),('net_value','Net cost ₹','money'),('included','Included','text')])
        policy=tab('Hotel policy')
        ttk.Label(policy,text='Choose a row and its cost category. Rows with an IDS group apply to that group across the department.').pack(anchor='w')
        edit=ttk.Frame(policy);edit.pack(side='bottom',fill='x',pady=5)
        self.category=ttk.Combobox(edit,width=26);self.category.pack(side='left')
        ttk.Button(edit,text='Save category',command=self.assign).pack(side='left',padx=8)
        self.policy=grid(policy,POLICY);self.policy.bind('<<TreeviewSelect>>',self.select_rule)
        inputs=tab('Period figures')
        self.inputs_note=tk.StringVar()
        ttk.Label(inputs,textvariable=self.inputs_note,wraplength=850).pack(anchor='w',pady=5)
        self.inputs={};self.input_fields={}
        form=ttk.Frame(inputs);form.pack(anchor='w')
        for i,label in enumerate(INPUTS):
            line=ttk.Frame(form);line.grid(row=i%7,column=i//7,sticky='w',padx=6,pady=4)
            ttk.Label(line,text=label,width=23).pack(side='left')
            self.inputs[label]=tk.StringVar()
            self.input_fields[label]=ttk.Entry(line,textvariable=self.inputs[label],width=16)
            self.input_fields[label].pack(side='left')
        ttk.Button(inputs,text='Save period inputs',command=self.save_inputs).pack(anchor='w',pady=4)
        if report['mode']=='Posted history':
            ledgers=tab('Tally ledgers')
            edit_ledger=ttk.Frame(ledgers);edit_ledger.pack(fill='x')
            ttk.Label(edit_ledger,text='Selected ledger category').pack(side='left')
            self.account_category=ttk.Combobox(edit_ledger,width=25);self.account_category.pack(side='left',padx=6)
            ttk.Button(edit_ledger,text='Save category',command=self.assign_account).pack(side='left')
            self.accounts=grid(ledgers,ACCOUNTS)
            self.accounts.bind('<<TreeviewSelect>>',self.select_account)
        extra=tab('Additional costs')
        ttk.Label(extra,text='Enter costs outside stock consumption. Use a unique reference for each cost.',wraplength=720).pack(anchor='w')
        edit=ttk.Frame(extra);edit.pack(side='bottom',fill='x',pady=6)
        self.extra_category=ttk.Combobox(edit,width=15);self.desc=ttk.Entry(edit,width=22);self.amount=ttk.Entry(edit,width=12)
        for label,widget in [('Category',self.extra_category),('Reference',self.desc),('Amount ₹',self.amount)]:
            ttk.Label(edit,text=label).pack(side='left');widget.pack(side='left',padx=(2,8))
        ttk.Button(edit,text='Save cost',command=self.save_extra).pack(side='left')
        ttk.Button(edit,text='Remove selected',command=self.remove_extra).pack(side='left',padx=5)
        self.extras=grid(extra,EXTRAS);self.extras.bind('<<TreeviewSelect>>',self.select_extra)
        self.section.configure(values=list(self.pages))
        self.section.current(0)
        self.select_section()
        self.refresh()
        if report['mode']=='Posted history':self.after_idle(self.load_accounts)

    def select_section(self,_event=None):
        selected=self.pages.get(self.section.get())
        if selected is None:return
        for page in self.pages.values():
            if page!=selected:page.pack_forget()
        selected.pack(fill='both',expand=True)

    def attach_revenue(self):
        parent=self.master
        if not parent._allowed():return
        path=filedialog.askopenfilename(**dialog_options(self,'imports'),parent=self,title='Select the IDS night report',
                                        filetypes=[('Excel workbook','*.xlsx')])
        if not path:return
        period=self.report['period']
        day=simpledialog.askstring('Night report business date',
            'Enter the business date closed by this night report (YYYY-MM-DD).',
            initialvalue=period['end'],parent=self)
        if day is None:return
        def done(snapshot):
            if self.winfo_exists():self.change(lambda:self.store.save_revenue(snapshot))
        def error(message):
            if self.winfo_exists():messagebox.showerror('Night report revenue',str(message),parent=self)
        parent.app.run_job('Checking night report dates and revenue totals…',
                           lambda:read_costing_revenue(path,period,day.strip()),done,on_error=error)

    def load_accounts(self):
        from hotel_accounts import period_accounts
        from tally_client import TallyClient
        parent=self.master;ctx=parent.context();dates=self.report['period']
        if ctx[:2]!=(self.report['company'],self.report['guid']):return
        def done(accounts):
            if self.winfo_exists() and parent.context()==ctx:
                self.report['accounts']=accounts;self.refresh()
        def error(message):
            if self.winfo_exists():
                prefix='Showing last read. ' if 'accounts' in self.report else ''
                self.account_note.set(prefix+str(message)+'  Use Refresh from Tally to retry.')
        parent.app.run_job('Reading whole-hotel costs from Tally…',
            lambda:period_accounts(TallyClient(ctx[3]),ctx[0],ctx[1],dates['start'],dates['end']),done,on_error=error)

    def select_account(self,_):
        if self.accounts.selection():
            row=self.result['hotel']['records'][int(self.accounts.selection()[0])]
            self.account_category.set(row['category'] if row['side']=='Expense' else '')

    def assign_account(self):
        if not self.accounts.selection():return
        row=self.result['hotel']['records'][int(self.accounts.selection()[0])]
        if row['side']!='Expense':return
        label=self.account_category.get().strip()
        if label:self.change(lambda:self.store.set('policy',{key('Tally ledger',row['ledger']):label}))

    def fill(self,tree,rows):
        tree.delete(*tree.get_children())
        for i,row in enumerate(rows):
            values=[]
            for k in tree['columns']:
                val=row.get(k)
                if k in ('share','booked_pct','ratio') and val is not None:val=f'{val:.2%}'
                elif k in ('per_room','base','cost','total','credit','debit','amount','net') and val is not None:val=f'{val:,.2f}'
                values.append(val if val is not None else '')
            tree.insert('','end',iid=str(i),values=values)

    def refresh(self):
        rules,inputs,extras=self.store.read()
        self.report['night_revenue']=self.store.revenue()
        self.result=costing(self.report,rules,inputs,extras);r=self.result
        hotel=r['hotel']
        revenue=hotel['revenue']
        totals=[]
        if revenue:
            totals.append(f"Night report revenue ₹{hotel['hotel_revenue']:,.2f}")
            self.revenue_note.set(f"{revenue['source']}  |  {revenue['basis']}  |  {revenue['start']} to {revenue['end']}")
        else:
            self.revenue_note.set('Attach the IDS night report to bring in net revenue for these dates.')
        self.attach_revenue_button.configure(text='Replace night report' if revenue else 'Attach night report')
        self.fill(self.revenue,revenue_rows(revenue,hotel['booked_sales']) if revenue else [])
        if hotel['checked']:totals.append(f"Booked hotel expenses ₹{hotel['cost']:,.2f}")
        self.summary.set('    |    '.join(totals))
        food=next((m for m in hotel['metrics'] if m['metric']=='Food cost %'),None)
        if food and food['result'] is not None:
            self.measures.set(f"Booked food cost {food['result']:.2%}    |    ₹{food['cost']:,.2f} ÷ ₹{food['base']:,.2f} net food sales")
        elif food:
            detail='Enter net food sales in Period figures.' if food['base'] is None else 'Net food sales are zero.'
            self.measures.set(f'Booked food cost pending. {detail}')
        elif self.report['mode']=='Posted history':
            detail='No food expense ledgers are in this period.' if hotel['checked'] else 'Waiting for Tally. Refresh from the Booked costs tab if needed.'
            self.measures.set(f'Booked food cost pending. {detail}')
        else:
            self.measures.set('Booked food cost is available in Posted history. Review this batch under Stock costs.')
        stock_status=f"Stock and entered costs ₹{r['total']:,.2f}    |    {r['unassigned']} to classify    |    {r['held']} held"
        stock_food=next((group for group in r['categories'] if group['category']=='Food'),None)
        if stock_food and food:
            difference=stock_food['total']-food['cost']
            stock_status+=f"\nFood in this stock review ₹{stock_food['total']:,.2f}    |    Stock review less booked food cost ₹{difference:,.2f}"
        self.stock_note.set(stock_status)
        def measure(m):
            if m['result'] is None:return 'Pending'
            if m['kind']=='quantity':return f"{m['result']:,.2f}"
            return f"{m['result']:.2%}" if m['kind']=='percent' else f"₹{m['result']:,.2f}"
        self.fill(self.kpis,[dict(m,display=measure(m)) for m in hotel['metrics']] if hotel['checked'] else [])
        self.fill(self.advanced,[dict(m,display=measure(m)) for m in hotel['advanced']])
        if hasattr(self,'booked'):
            self.fill(self.booked,hotel['totals']);self.fill(self.accounts,hotel['records'])
            self.account_category['values']=sorted({l['category'] for l in hotel['records'] if l['side']=='Expense'})
            if hotel['checked']:
                self.account_note.set('Tally sales ₹'+format(hotel['booked_sales'] or 0,',.2f')+'    |    Last read '+hotel['checked'][:19].replace('T',' '))
        categories=sorted(set(CATEGORIES)|set(rules.values())|{x['category'] for x in r['extras']})
        self.category['values']=categories;self.extra_category['values']=categories
        self.filter_box['values']=('All',*sorted({x['category'] for x in r['details']}))
        if self.item_filter.get() not in self.filter_box['values']:self.item_filter.set('All')
        self.fill(self.totals,r['categories']);self.fill(self.policy,r['mappings']);self.fill(self.extras,r['extras']);self.show_items()
        self.inputs_note.set(
            'Room revenue and total hotel revenue come from the attached night report. Enter department splits and operating figures for the same dates.'
            if revenue else 'Use net revenue and operating figures for the selected dates. Leave unknown figures blank.')
        linked_fields=SOURCE_FIELDS if revenue else ()
        for label,v in self.inputs.items():
            linked=label in linked_fields
            v.set(hotel['inputs'].get(label,'') if linked else inputs.get(label,''))
            self.input_fields[label].configure(state='readonly' if linked else 'normal')

    def show_items(self):
        category=self.item_filter.get()
        self.fill(self.items,[x for x in self.result['details'] if category=='All' or x['category']==category])

    def select_rule(self,_):
        if self.policy.selection():
            self.category.set(self.result['mappings'][int(self.policy.selection()[0])]['category'])

    def assign(self):
        if not self.policy.selection() or not self.category.get().strip():
            messagebox.showinfo('Hotel policy','Select a ledger and department and enter its category.',parent=self);return
        row=self.result['mappings'][int(self.policy.selection()[0])]
        self.change(lambda:self.store.assign(row['expense'],row['department'],self.category.get(),row.get('item_group','')))

    def change(self,operation):
        try:operation();self.refresh()
        except Exception as e:messagebox.showerror('Hotel costing',str(e),parent=self)

    def save_inputs(self):
        linked_fields=SOURCE_FIELDS if self.report['night_revenue'] else ()
        self.change(lambda:self.store.save_inputs({k:v.get() for k,v in self.inputs.items() if k not in linked_fields}))

    def select_extra(self,_):
        if self.extras.selection():
            row=self.result['extras'][int(self.extras.selection()[0])]
            self.extra_category.set(row['category'])
            for widget,field in [(self.desc,'description'),(self.amount,'amount')]:
                widget.delete(0,'end');widget.insert(0,str(row[field]))

    def save_extra(self):
        if not self.amount.get().strip():
            messagebox.showinfo('Additional costs','Enter the amount for this cost.',parent=self);return
        self.change(lambda:self.store.extra(self.extra_category.get(),self.desc.get(),self.amount.get()))

    def remove_extra(self):
        if self.extras.selection():
            r=self.result['extras'][int(self.extras.selection()[0])]
            if messagebox.askyesno('Remove cost',f"Remove {r['description']} from this report?",parent=self):
                self.change(lambda:self.store.extra(r['category'],r['description'],''))

    def download(self):
        path=filedialog.asksaveasfilename(**dialog_options(self,'exports'),parent=self,defaultextension='.xlsx',filetypes=[('Excel workbook','*.xlsx')],
                                         initialfile='Hotel-costing-'+self.report['period']['start']+'-to-'+self.report['period']['end']+'.xlsx')
        if not path:return
        try:
            if Path(path).resolve().is_relative_to(self.data.resolve()):raise ValueError('Choose a folder outside BillBridge settings.')
            export_costing(self.report,self.result,path)
            messagebox.showinfo('Hotel costing','Workbook saved to '+path,parent=self)
        except Exception as e:messagebox.showerror('Hotel costing',str(e),parent=self)
