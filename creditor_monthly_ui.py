"""Fill the user's monthly creditor workbook without posting to Tally."""
from datetime import date,timedelta
from decimal import Decimal
import hashlib,json
from pathlib import Path
import tkinter as tk
from settings_ui import dialog_options
from tkinter import ttk,filedialog,messagebox

from creditor_monthly import read_month
from creditor_template import inspect_template,make_plan,export_template,fingerprint
from tally_client import TallyClient

class CreditorMonthlyWindow(tk.Toplevel):
    def __init__(self,owner):
        super().__init__(owner);self.owner=owner;self.app=owner.app
        self.report=self.template=self.plan=self.loaded=None;self.generation=0;self.choices={}
        self.title('BillBridge — Monthly creditor summary');self.geometry('1200x760');self.minsize(940,650)
        box=ttk.Frame(self,padding=14);box.pack(fill='both',expand=True)
        ttk.Label(box,text='Monthly creditor summary',style='Title.TLabel').pack(anchor='w')
        self.template_path=tk.StringVar();self.month=tk.StringVar(value=(date.today().replace(day=1)-timedelta(days=1)).strftime('%Y-%m'))
        self.notice=tk.StringVar(value='Choose your existing workbook. BillBridge fills one month in a new copy and keeps the other sheets unchanged.')
        line=ttk.Label(box,textvariable=self.notice,wraplength=900,justify='left');line.pack(fill='x',pady=6)
        line.bind('<Configure>',lambda e:line.configure(wraplength=max(1,e.width-6)))
        bar=ttk.Frame(box);bar.pack(fill='x',pady=5)
        ttk.Label(bar,text='Workbook').pack(side='left');ttk.Entry(bar,textvariable=self.template_path).pack(side='left',fill='x',expand=True,padx=8)
        ttk.Button(bar,text='Choose Excel template',command=self.browse).pack(side='left')
        bar=ttk.Frame(box);bar.pack(fill='x',pady=5)
        ttk.Label(bar,text='Completed month').pack(side='left');ttk.Entry(bar,textvariable=self.month,width=10).pack(side='left',padx=8)
        ttk.Button(bar,text='Check month with Tally',style='Accent.TButton',command=self.load).pack(side='left')
        ttk.Label(bar,text='YYYY-MM · Opening + additions − TDS − debits − paid = closing').pack(side='left',padx=10)
        self.summary=tk.StringVar();summary=ttk.Label(box,textvariable=self.summary,font=('Segoe UI',10,'bold'),wraplength=900)
        summary.pack(fill='x',pady=8);summary.bind('<Configure>',lambda e:summary.configure(wraplength=max(1,e.width-6)))
        foot=ttk.Frame(box);foot.pack(side='bottom',fill='x',pady=(8,0))
        ttk.Button(foot,text='Close',command=self.destroy).pack(side='right')
        self.save=ttk.Button(foot,text='Download month in same Excel format',command=self.export,style='Accent.TButton')
        self.save.pack(side='right',padx=8);self.save.state(['disabled'])
        mapping=ttk.Frame(box);mapping.pack(side='bottom',fill='x',pady=5)
        ttk.Label(mapping,text='Selected row → Tally supplier').pack(side='left')
        self.ledger=tk.StringVar();self.ledger_box=ttk.Combobox(mapping,textvariable=self.ledger,width=55)
        self.ledger_box.pack(side='left',fill='x',expand=True,padx=8)
        ttk.Button(mapping,text='Apply match',command=self.apply_match).pack(side='left')
        self.detail=tk.StringVar(value='Unmatched active Tally suppliers are included in an Additional creditors section.')
        detail=ttk.Label(box,textvariable=self.detail,wraplength=900,justify='left');detail.pack(side='bottom',fill='x',pady=6)
        detail.bind('<Configure>',lambda e:detail.configure(wraplength=max(1,e.width-6)))
        self.tabs=ttk.Notebook(box);self.tabs.pack(fill='both',expand=True);self.trees={}
        for name,title in [('matched','Template suppliers'),('extras','Additional creditors')]:
            page=ttk.Frame(self.tabs);self.tabs.add(page,text=title)
            tree=ttk.Treeview(page,columns=('label','supplier','opening','additions','paid','closing','match'),show='headings',selectmode='browse')
            for field,label,width in [('label','Template name',220),('supplier','Tally supplier',240),('opening','Opening (₹)',115),
                                      ('additions','Month credits (₹)',135),('paid','Paid (₹)',115),('closing','Closing (₹)',115),('match','Match',240)]:
                tree.heading(field,text=label);tree.column(field,width=width,minwidth=75,anchor='e' if field in ('opening','additions','paid','closing') else 'w')
            y=ttk.Scrollbar(page,command=tree.yview);x=ttk.Scrollbar(page,orient='horizontal',command=tree.xview)
            tree.configure(yscrollcommand=y.set,xscrollcommand=x.set);tree.grid(row=0,column=0,sticky='nsew');y.grid(row=0,column=1,sticky='ns');x.grid(row=1,column=0,sticky='ew')
            page.rowconfigure(0,weight=1);page.columnconfigure(0,weight=1);tree.tag_configure('review',background='#fff2d6');self.trees[name]=tree
        self.trees['matched'].bind('<<TreeviewSelect>>',lambda e:self.select())
        try:
            saved=json.loads(self.settings_path().read_text(encoding='utf-8'))
            self.template_path.set(saved.get('path',''));self.choices=saved.get('choices',{})
        except (OSError,ValueError,KeyError):pass
        for var in (self.month,self.template_path):var.trace_add('write',lambda *_:self.invalidate())
        self.port_trace=self.app.vars['port'].trace_add('write',lambda *_:self.invalidate())
        self.bind('<Destroy>',self.on_destroy,add='+')

    def settings_path(self):
        company,guid,*_=self.owner.context()
        from app import DATA
        key=hashlib.sha256(json.dumps([company,guid]).encode()).hexdigest()[:24]
        return DATA/'creditor_templates'/f'{key}.json'

    def remember(self):
        path=self.settings_path();path.parent.mkdir(parents=True,exist_ok=True)
        tmp=path.with_suffix('.tmp');tmp.write_text(json.dumps(dict(path=self.template_path.get(),choices=self.choices),ensure_ascii=False,indent=2),encoding='utf-8');tmp.replace(path)

    def on_destroy(self,event):
        if event.widget is self:
            self.generation+=1;self.app.vars['port'].trace_remove('write',self.port_trace)

    def context(self):return (*self.owner.context(),self.template_path.get().strip(),self.month.get().strip())

    def invalidate(self):
        self.generation+=1;self.report=self.plan=self.template=self.loaded=None;self.save.state(['disabled'])
        for tree in self.trees.values():tree.delete(*tree.get_children())
        self.summary.set('Check this month before downloading.');self.detail.set('')

    def browse(self):
        path=filedialog.askopenfilename(**dialog_options(self,'imports'),parent=self,title='Choose creditor summary template',filetypes=[('Excel workbook','*.xlsx')])
        if path:self.template_path.set(path)

    def load(self):
        if not self.app.can_start_import():return
        try:
            context=self.context();choices=dict(self.choices);self.invalidate();generation=self.generation
            self.summary.set('Reading the monthly creditor accounts and checking the workbook…')
            def job():
                template=inspect_template(context[4],context[5]);report=read_month(TallyClient(context[3]),context[0],context[1],context[5])
                return template,report,make_plan(template,report,choices)
            def done(result):
                if not self.winfo_exists() or self.generation!=generation:return
                if self.context()!=context:self.invalidate();return
                self.template,self.report,self.plan=result;self.loaded=context;self.remember();self.render()
            self.app.run_job('Reading monthly supplier accounts…',job,done,on_error=self.error)
        except Exception as exc:self.error(str(exc))

    def error(self,reason):
        if self.winfo_exists():self.invalidate();self.notice.set(str(reason))

    def render(self):
        if not self.plan:return
        if self.context()!=self.loaded:self.invalidate();return
        t=self.report['totals']
        self.summary.set(f"{self.report['month']} · Opening ₹{t['opening']:,.2f} + credits ₹{t['additions']:,.2f} − booked TDS ₹{t['tds']:,.2f}\n"
                         f"Debits ₹{t['debits']:,.2f} · Paid ₹{t['paid']:,.2f} · Closing ₹{t['closing']:,.2f} · Matches Sundry Creditors")
        self.notice.set(('Creates '+self.template['target_sheet']+' from '+self.template['source_sheet']+'. ' if self.template['create'] else 'Fills '+self.template['target_sheet']+'. ')+
                        'Other sheets and their formulas stay unchanged. Opening balance replaces the unverified earlier-month split. TDS uses posted amounts.')
        for name in self.trees:self.trees[name].delete(*self.trees[name].get_children())
        for i,row in enumerate(self.plan['matched']):
            r=row['record'];values=[row['label'],row['supplier']]+[format(r[k],',.2f') if r else '' for k in ('opening','additions','paid','closing')]+[row['match']]
            self.trees['matched'].insert('','end',iid=str(i),values=values,tags=('review',) if not r else ())
        for i,r in enumerate(self.plan['extras']):
            self.trees['extras'].insert('','end',iid=str(i),values=['Additional creditor',r['supplier']]+[format(r[k],',.2f')for k in ('opening','additions','paid','closing')]+['Included under native Tally name'])
        self.ledger_box.configure(values=sorted(r['supplier']for r in self.report['records']))
        self.save.state(['!disabled'])
        self.detail.set(f"{sum(bool(r['record']) for r in self.plan['matched'])} template names matched. {len(self.plan['extras'])} additional active creditors included. Select a row to change its match.")

    def select(self):
        selected=self.trees['matched'].selection()
        if not selected or not self.plan:return
        row=self.plan['matched'][int(selected[0])];self.ledger.set(row['supplier'])
        self.detail.set(row['label']+' — '+row['match'])

    def apply_match(self):
        if not self.plan or not self.app.can_start_import():return
        try:
            if self.context()!=self.loaded:self.invalidate();return
            selected=self.trees['matched'].selection()
            if not selected:return
            label=self.plan['matched'][int(selected[0])]['label'];choices=dict(self.choices)
            if self.ledger.get().strip():choices[label]=self.ledger.get().strip()
            else:choices.pop(label,None)
            plan=make_plan(self.template,self.report,choices)
            self.choices=choices;self.plan=plan;self.remember();self.render()
        except Exception as exc:messagebox.showerror('Supplier match',str(exc),parent=self)

    def export(self):
        if not self.plan or not self.app.can_start_import():return
        try:
            if self.context()!=self.loaded:self.invalidate();return
            path=filedialog.asksaveasfilename(**dialog_options(self,'exports'),parent=self,title='Save completed creditor workbook',defaultextension='.xlsx',
                 initialfile=f'Creditors Summary - {self.report["month"]} - BillBridge.xlsx',filetypes=[('Excel workbook','*.xlsx')])
            if not path:return
            if not self.plan or self.context()!=self.loaded:self.invalidate();return
            from app import DATA
            if Path(path).resolve().is_relative_to(DATA.resolve()):raise ValueError('Save the report outside BillBridge user_data.')
            plan=self.plan;reviewed_context=self.loaded
            def done(result):
                if self.winfo_exists() and self.context()==reviewed_context:
                    # Next month must start from this completed copy, so the
                    # month just filled is retained in the yearly workbook.
                    self.template_path.set(str(result));self.remember()
                    self.notice.set('Workbook saved. This completed copy will be used for the next month. Other monthly sheets are unchanged.')
                    self.detail.set('Completed workbook saved: '+str(result))
            self.app.run_job('Saving monthly creditor workbook…',lambda:export_template(plan,path),done,on_error=self.error)
        except Exception as exc:messagebox.showerror('Monthly creditor summary',str(exc),parent=self)
