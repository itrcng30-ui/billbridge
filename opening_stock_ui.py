"""One searchable opening-stock workspace; Tally checking is read-only."""
from datetime import date
from pathlib import Path
import json
import tkinter as tk
from tkinter import ttk,filedialog,messagebox
from opening_stock import prepare_opening,save_opening,opening_path,check_tally

class OpeningStockWorkspace(ttk.Frame):
    def __init__(self,parent,app):
        super().__init__(parent,padding=16);self.app=app;self.opening=None
        ttk.Label(self,text='Opening stock',style='Title.TLabel').pack(anchor='w')
        ttk.Label(self,text='Prior-month closing quantities and values become the next month opening. Existing balances must be checked first.',wraplength=1050).pack(anchor='w',pady=(4,10))
        top=ttk.Frame(self);top.pack(fill='x')
        self.day=tk.StringVar(value=date.today().replace(day=1).isoformat())
        ttk.Label(top,text='Opening date').pack(side='left')
        ttk.Entry(top,textvariable=self.day,width=13).pack(side='left',padx=8)
        ttk.Button(top,text='Load saved opening',command=self.refresh).pack(side='left',padx=5)
        ttk.Button(top,text='Attach store Excel files',command=self.attach).pack(side='left',padx=5)
        ttk.Button(top,text='Check with Tally',command=self.check).pack(side='left',padx=5)
        self.notice=tk.StringVar(value='Choose the opening month and attach the store files.')
        ttk.Label(self,textvariable=self.notice,wraplength=1080).pack(anchor='w',pady=10)
        self.totals=tk.Text(self,height=8,wrap='word',font=('Segoe UI',10));self.totals.pack(fill='x');self.totals.configure(state='disabled')
        bar=ttk.Frame(self);bar.pack(fill='x',pady=8)
        ttk.Label(bar,text='Find item / code / store').pack(side='left')
        self.search=tk.StringVar();ttk.Entry(bar,textvariable=self.search,width=45).pack(side='left',padx=8)
        self.search.trace_add('write',lambda *_:self.render_rows())
        area=ttk.Frame(self);area.pack(fill='both',expand=True)
        cols=('store','code','description','unit','quantity','printed_rate','value')
        self.rows=ttk.Treeview(area,columns=cols,show='headings')
        for key,width in zip(cols,(175,110,340,55,85,85,100)):
            self.rows.heading(key,text=key.replace('_',' ').title())
            self.rows.column(key,width=width,minwidth=50,anchor='e'if key in('quantity','printed_rate','value')else'w')
        y=ttk.Scrollbar(area,orient='vertical',command=self.rows.yview);x=ttk.Scrollbar(area,orient='horizontal',command=self.rows.xview)
        self.rows.configure(yscrollcommand=y.set,xscrollcommand=x.set)
        self.rows.grid(row=0,column=0,sticky='nsew');y.grid(row=0,column=1,sticky='ns');x.grid(row=1,column=0,sticky='ew')
        area.rowconfigure(0,weight=1);area.columnconfigure(0,weight=1)
        self.day.trace_add('write',lambda *_:self.invalidate())

    def context(self):
        profile=self.app.profile;scope=profile.get('posting_history_scope',{})
        if scope.get('company')!=profile.get('company')or not scope.get('company_guid'):raise ValueError('Load a profile with the verified company identity first.')
        return profile['company'],scope['company_guid'],self.day.get()

    def invalidate(self):
        self.opening=None;self.render_rows();self.set_text('');self.notice.set('Opening date changed. Load or attach this month opening.')

    def set_text(self,text):
        self.totals.configure(state='normal');self.totals.delete('1.0','end');self.totals.insert('1.0',text);self.totals.configure(state='disabled')

    def refresh(self):
        from app import DATA
        self.invalidate()
        try:
            c,g,d=self.context();p=opening_path(DATA,c,g,d)
            if not p.exists():self.notice.set('No opening is saved for this company and date. Attach the store files.');return
            opening=json.loads(p.read_text(encoding='utf-8'))
            if (opening.get('company'),opening.get('company_guid'),opening.get('opening_date'))!=(c,g,d):raise ValueError('Saved opening belongs to another company or date.')
            self.opening=opening;self.render()
        except Exception as e:self.notice.set(str(e))

    def attach(self):
        from app import DATA
        if self.app.busy:return
        try:
            c,g,d=self.context()
            paths=filedialog.askopenfilenames(parent=self,title='Choose opening stock store reports',filetypes=[('Excel stock reports','*.xlsx')])
            if not paths:return
            opening=prepare_opening(paths,c,g,d)
            if not opening['valid']:raise ValueError('\n'.join(opening['errors']))
            save_opening(DATA,opening);self.opening=opening;self.render()
        except Exception as e:messagebox.showerror('Opening stock needs review',str(e),parent=self)

    def render(self):
        o=self.opening
        if not o:return
        self.notice.set(o['company']+' | '+o['opening_date']+' | '+o['tally_status'])
        self.set_text('\n'.join(f["store"]+': ₹'+f['total']+' ('+str(sum(float(r['quantity'])>0 for r in f['rows']))+' stock lines)'for f in o['files'])+'\nAttached stores total: ₹'+o['total']+'\n'+o['coverage'])
        self.render_rows()

    def render_rows(self):
        if not hasattr(self,'rows'):return
        self.rows.delete(*self.rows.get_children())
        query=self.search.get().casefold()
        for f in self.opening.get('files',[])if self.opening else[]:
            for r in f['rows']:
                if query and query not in' '.join(str(v)for v in r.values()).casefold():continue
                self.rows.insert('','end',values=[r[k]for k in self.rows['columns']])

    def check(self):
        if not self.app.can_start_import():return
        try:
            if not self.opening:raise ValueError('Load or attach an opening first.')
            c,g,d=self.context();opening=self.opening
            if(c,g,d)!=(opening['company'],opening['company_guid'],opening['opening_date']):raise ValueError('Company or opening date changed. Load this opening again.')
            from tally_client import TallyClient
            port=self.app.vars['port'].get()
            def done(result):
                if self.context()!=(c,g,d)or self.opening is not opening:return
                lines=['Tally check as at '+result['as_of']+': item tracking '+('enabled'if result['inventory_enabled']else'disabled')+', '+str(result['item_count'])+' item masters.']
                for r in result['ledger_comparison']:lines.append(r['store']+': source ₹'+r['source']+'; Tally ₹'+str(r['tally'])+'; difference ₹'+str(r['difference']))
                lines.append(result['status']);self.set_text('\n'.join(lines));self.notice.set('Checked only. No Tally entries saved. Resolve differences and setup before activating opening stock.')
            def stopped(message):
                self.notice.set('Check stopped. Confirm the Tally connection and run Check with Tally again.')
                self.set_text(message)
                messagebox.showerror('Opening stock check',message,parent=self)
            self.set_text('')
            self.notice.set('Checking opening stock with Tally…')
            self.app.run_job('Checking opening stock with Tally',lambda:check_tally(opening,TallyClient(port)),done,on_error=stopped)
        except Exception as e:messagebox.showerror('Opening stock check',str(e),parent=self)
