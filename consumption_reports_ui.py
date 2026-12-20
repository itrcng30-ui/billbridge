"""Downloadable consumption/expense and ABC analysis workspace."""
from copy import deepcopy
from datetime import date
from pathlib import Path
import tkinter as tk
from settings_ui import dialog_options
from tkinter import ttk,filedialog,messagebox

from consumption_reports import current_review,posted_history,verify_posted,filtered,tables,period
from consumption_report_export import CONFIG


class ConsumptionReportsWorkspace(ttk.Frame):
    def __init__(self,parent,app):
        super().__init__(parent,padding=12);self.app=app;self.report=None;self.base_report=None;self.loaded_context=None;self.current=None
        heading=ttk.Frame(self);heading.pack(fill='x')
        from mis_trial_ui import monthly_trial
        self.cost_window=None
        self.payables_window=None
        self.creditor_monthly_window=None
        actions=[('Trial balance & MIS',lambda:monthly_trial(self)),
                 ('Hotel costing',self.hotel_costing),
                 ('Pending payables',self.pending_payables),
                 ('Monthly creditors Excel',self.monthly_creditors)]
        self.report_actions={}
        for column,(label,fn) in enumerate(actions):
            heading.columnconfigure(column,weight=1,uniform='reports')
            button=ttk.Button(heading,text=label,command=fn)
            button.grid(row=0,column=column,sticky='ew',padx=(0,6))
            self.report_actions[label]=button
        self.payables_button=self.report_actions['Pending payables']
        ttk.Label(self,text='Consumption analysis',font=('Segoe UI',12,'bold')).pack(anchor='w',pady=(12,1))
        self.mode=tk.StringVar(value='Posted history');self.start=tk.StringVar();self.end=tk.StringVar()
        source=ttk.Frame(self);source.pack(fill='x',pady=5)
        ttk.Label(source,text='Source').pack(side='left')
        ttk.Combobox(source,textvariable=self.mode,values=('Posted history','Current review'),state='readonly',width=18).pack(side='left',padx=6)
        for label,var in(('From',self.start),('To',self.end)):
            ttk.Label(source,text=label).pack(side='left',padx=(6,3));ttk.Entry(source,textvariable=var,width=12).pack(side='left')
        ttk.Button(source,text='Load report',command=self.load,style='Accent.TButton').pack(side='left',padx=10)
        self.verify_button=ttk.Button(source,text='Verify with Tally',command=self.verify)
        self.verify_button.pack(side='left');self.verify_button.state(['disabled'])
        self.expense=tk.StringVar(value='All');self.department=tk.StringVar(value='All');self.search=tk.StringVar()
        filters=ttk.Frame(self);filters.pack(fill='x',pady=4)
        ttk.Label(filters,text='Expense ledger').pack(side='left')
        self.expense_box=ttk.Combobox(filters,textvariable=self.expense,values=('All',),state='readonly',width=25);self.expense_box.pack(side='left',padx=5)
        ttk.Label(filters,text='Department').pack(side='left')
        self.department_box=ttk.Combobox(filters,textvariable=self.department,values=('All',),state='readonly',width=22);self.department_box.pack(side='left',padx=5)
        ttk.Label(filters,text='Item or store').pack(side='left');ttk.Entry(filters,textvariable=self.search).pack(side='left',fill='x',expand=True,padx=5)
        self.summary=tk.StringVar();ttk.Label(self,textvariable=self.summary,font=('Segoe UI',10,'bold'),wraplength=870).pack(fill='x',pady=5)
        self.notice=tk.StringVar();notice=ttk.Label(self,textvariable=self.notice,wraplength=950,justify='left');notice.pack(fill='x',pady=(0,5))
        notice.bind('<Configure>',lambda event:notice.configure(wraplength=max(1,event.width-4)))
        footer=ttk.Frame(self);footer.pack(side='bottom',fill='x',pady=(8,0))
        self.excel_button=ttk.Button(footer,text='Download Excel',command=lambda:self.export('xlsx'));self.excel_button.pack(side='right')
        self.csv_button=ttk.Button(footer,text='Export table as CSV',command=lambda:self.export('csv'));self.csv_button.pack(side='right',padx=8)
        self.a=tk.StringVar(value='70');self.b=tk.StringVar(value='90')
        ttk.Label(footer,text='ABC targets    A').pack(side='left')
        ttk.Entry(footer,textvariable=self.a,width=4).pack(side='left',padx=3);ttk.Label(footer,text='%   B').pack(side='left')
        ttk.Entry(footer,textvariable=self.b,width=4).pack(side='left',padx=3);ttk.Label(footer,text='%').pack(side='left')
        self.detail=tk.Text(self,height=3,wrap='word',state='disabled',font=('Segoe UI',10));self.detail.pack(side='bottom',fill='x',pady=(5,0))
        self.tabs=ttk.Notebook(self);self.tabs.pack(fill='both',expand=True);self.trees={};self.visible={};self.tab_keys={}
        for key,title in(('details','Items & expense ledgers'),('abc','ABC analysis'),('ledger','Expense totals')):
            frame=ttk.Frame(self.tabs);self.tabs.add(frame,text=title);self.tab_keys[str(frame)]=key
            fields=CONFIG[key][1];tree=ttk.Treeview(frame,columns=tuple(x[0]for x in fields),show='headings')
            for name,label,kind in fields:
                tree.heading(name,text=label);tree.column(name,width=170 if kind=='text' else 120,minwidth=75,anchor='e'if kind in('money','qty','percent','number')else'w')
            y=ttk.Scrollbar(frame,command=tree.yview);x=ttk.Scrollbar(frame,orient='horizontal',command=tree.xview)
            tree.configure(yscrollcommand=y.set,xscrollcommand=x.set);tree.grid(row=0,column=0,sticky='nsew');y.grid(row=0,column=1,sticky='ns');x.grid(row=1,column=0,sticky='ew');frame.rowconfigure(0,weight=1);frame.columnconfigure(0,weight=1)
            tree.tag_configure('held',background='#fff2cf');tree.bind('<<TreeviewSelect>>',lambda _,key=key:self.show_detail(key));self.trees[key]=tree
        for var in(self.mode,self.start,self.end):var.trace_add('write',lambda *_:self.invalidate())
        for var in(self.expense,self.department,self.search,self.a,self.b):var.trace_add('write',lambda *_:self.render())
        self.reset()

    def context(self):
        profile=self.app.profile;scope=profile.get('posting_history_scope',{})
        if not profile.get('company')or scope.get('company')!=profile['company']or not scope.get('company_guid'):raise ValueError('Load the verified company profile first.')
        return profile['company'],scope['company_guid'],scope['id'],self.app.vars['port'].get()

    def data(self):
        from app import DATA
        return DATA

    def reset(self):
        if self.creditor_monthly_window is not None and self.creditor_monthly_window.winfo_exists():
            self.creditor_monthly_window.destroy()
        if self.payables_window is not None and self.payables_window.winfo_exists():
            self.payables_window.destroy()
        today=date.today();self.start.set(today.replace(day=1).isoformat());self.end.set(today.isoformat())
        self.expense.set('All');self.department.set('All');self.search.set('');self.invalidate()
        self.notice.set('Choose dates and Load report. Posted history shows recorded source figures until checked read-only with Tally.')

    def invalidate(self):
        if self.cost_window is not None and self.cost_window.winfo_exists():
            self.cost_window.destroy()
        self.report=None;self.base_report=None;self.loaded_context=None;self.current=None
        if not hasattr(self,'trees'):return
        for tree in self.trees.values():tree.delete(*tree.get_children())
        self.visible={};self.summary.set('Load a report for the current company and dates.');self._detail('')
        for button in(self.excel_button,self.csv_button,self.verify_button):button.state(['disabled'])

    def _allowed(self):return self.app.can_start_import()

    def pending_payables(self):
        if not self._allowed():return
        if self.payables_window is not None and self.payables_window.winfo_exists():
            self.payables_window.lift();return
        from creditor_payables_ui import PayablesWindow
        self.payables_window=PayablesWindow(self)

    def monthly_creditors(self):
        if not self._allowed():return
        if self.creditor_monthly_window is not None and self.creditor_monthly_window.winfo_exists():
            self.creditor_monthly_window.lift();return
        from creditor_monthly_ui import CreditorMonthlyWindow
        self.creditor_monthly_window=CreditorMonthlyWindow(self)

    def hotel_costing(self):
        if not self._allowed():return
        if self.report is None:
            self.load(after_load=self.hotel_costing);return
        if self.cost_window is not None and self.cost_window.winfo_exists():
            self.cost_window.lift();return
        from hotel_cost_ui import HotelCostWindow
        self.cost_window=HotelCostWindow(self,self.report,self.data())

    def load(self,after_load=None):
        if not self._allowed():return
        try:
            context=self.context();start,end=self.start.get().strip(),self.end.get().strip();period(start,end)
            mode=self.mode.get();data=self.data();batch=choices=None
            if mode=='Current review':
                workspace=self.app.stock_workflow
                if not workspace.batch:raise ValueError('Attach the receipt and issue reports in Purchases & consumption first.')
                batch=deepcopy(workspace.batch);choices=deepcopy(workspace.decisions)
                if(batch['company'],batch['guid'])!=context[:2]:raise ValueError('The current review belongs to another company.')
            self.invalidate();self.notice.set('Building the consumption report from local source records…')
            def job():
                if mode=='Current review':return current_review(batch,choices,start,end)
                from stock_workflow_tally import StockTally
                return posted_history(StockTally(None,context[0],context[1],context[2],data),start,end)
            def done(report):
                if self.context()!=context:return
                self.report=report;self.base_report=deepcopy(report);self.loaded_context=context
                self.expense_box['values']=('All',)+tuple(sorted({r['expense']for r in report['rows']if r['expense']}))
                self.department_box['values']=('All',)+tuple(sorted({r['department']for r in report['rows']if r['department']}))
                self.expense.set('All');self.department.set('All');self.search.set('');self.render()
                if after_load:after_load()
            self.app.run_job('Building item consumption and ABC reports…',job,done,on_error=self.error)
        except Exception as error:self.error(str(error))

    def verify(self):
        if not self._allowed()or not self.base_report:return
        try:
            context=self.context()
            if context!=self.loaded_context:raise ValueError('Company or connection changed. Reload this report.')
            if self.cost_window is not None and self.cost_window.winfo_exists():
                self.cost_window.destroy()
            from stock_workflow_tally import StockTally
            from tally_client import TallyClient
            adapter=StockTally(TallyClient(context[3]),context[0],context[1],context[2],self.data())
            base=deepcopy(self.base_report);self.report=deepcopy(base);self.render();self.notice.set('Checking existing vouchers only. No Tally changes will be sent.')
            def done(result):
                if self.context()==context:self.report=result;self.render()
            self.app.run_job('Reading posted consumption vouchers from Tally…',lambda:verify_posted(base,adapter),done,on_error=self.error)
        except Exception as error:self.error(str(error))

    def render(self):
        if not hasattr(self,'trees')or not self.report:return
        try:
            report=filtered(self.report,self.expense.get(),self.department.get(),self.search.get());result=tables(report,self.a.get(),self.b.get())
        except Exception as error:
            for tree in self.trees.values():tree.delete(*tree.get_children())
            self.current=None;self.notice.set(str(error));self.excel_button.state(['disabled']);self.csv_button.state(['disabled']);return
        self.current=report;self.visible={}
        for key,tree in self.trees.items():
            tree.delete(*tree.get_children());self.visible[key]={}
            for index,row in enumerate(result[key]):
                values=[]
                for field,label,kind in CONFIG[key][1]:
                    value=row.get(field)
                    values.append(''if value is None else format(value*100,'.2f')+'%'if kind=='percent'else format(value,'.2f')if kind=='money'else format(value,'f')if kind=='qty'else str(value))
                iid=str(index);self.visible[key][iid]=row
                tree.insert('','end',iid=iid,values=values,tags=('held',)if row.get('eligible')is False or row.get('verification')in('Needs Tally review','Not verified')else())
        self.summary.set(f"Included issue value ₹{result['issued']:,.2f}  |  Returns ₹{result['returned']:,.2f}  |  Net consumption ₹{result['net']:,.2f}  |  {result['held_rows']} held rows (excluded)")
        state=('Current review: proposed item mappings; this is not confirmation of posting.'if report['mode']=='Current review'else
               'Posted history: recorded source amounts; not checked against current Tally data.'if not report['verified_at']else'Live Tally check: '+report['verified_at'])
        if result['held_rows']:state+=f" Review held rows before relying on totals. Held original value ₹{result['held_value']:,.2f}; {result['unknown_value_rows']} row(s) have unknown value."
        if report['notes']:state+=' '+' '.join(report['notes'])
        self.notice.set(state);self.excel_button.state(['!disabled']);self.csv_button.state(['!disabled'])
        self.verify_button.state(['!disabled']if report['mode']=='Posted history'and report['documents']else['disabled'])
        self._detail('ABC ranks positive net consumption after returns. A includes the item crossing its target; B includes the item crossing its target. Quantities remain separate by unit.')

    def _detail(self,value):
        self.detail.configure(state='normal');self.detail.delete('1.0','end');self.detail.insert('1.0',value);self.detail.configure(state='disabled')

    def show_detail(self,key):
        selected=self.trees[key].selection()
        if not selected:return
        row=self.visible.get(key,{}).get(selected[0])
        if row:self._detail(' | '.join(label+': '+str(row.get(field,''))for field,label,kind in CONFIG[key][1]if row.get(field)is not None and row.get(field)!=''))

    def export(self,kind):
        if not self._allowed()or not self.current:return
        try:
            context=self.context()
            if context!=self.loaded_context:raise ValueError('Company or connection changed. Reload the report before downloading.')
            extension='.xlsx'if kind=='xlsx'else'.csv';report=deepcopy(self.current);a,b=self.a.get(),self.b.get()
            name='Consumption-ABC-'+report['period']['start']+'-to-'+report['period']['end']+extension
            path=filedialog.asksaveasfilename(**dialog_options(self,'exports'),parent=self,title='Download consumption report',defaultextension=extension,initialfile=name,filetypes=[('Excel workbook','*.xlsx')]if kind=='xlsx'else[('CSV report','*.csv')])
            if not path:return
            if Path(path).resolve().is_relative_to(self.data().resolve()):raise ValueError('Save the report in Documents or Downloads, outside BillBridge settings.')
            from consumption_report_export import export_excel,export_csv
            table=self.tab_keys[self.tabs.select()]
            job=(lambda:export_excel(report,path,a,b))if kind=='xlsx'else(lambda:export_csv(report,path,table,a,b))
            self.app.run_job('Writing the consumption report download…',job,lambda _:self.notice.set('Report saved: '+str(Path(path))),on_error=self.error)
        except Exception as error:self.error(str(error))

    def error(self,message):
        self.notice.set('Report stopped: '+str(message));messagebox.showerror('Consumption report',str(message),parent=self)
