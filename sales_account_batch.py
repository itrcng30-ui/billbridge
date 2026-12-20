"""Review repeated missing customer matches once; no Tally writes."""
from collections import defaultdict
from copy import deepcopy
import json
import tkinter as tk
from tkinter import ttk,messagebox

from pending_guidance import pending_guide
from customer_ledgers import read_masters,refreshed_profile,identify_customers,customer_match_errors
from company_checks import check_company
from tally_client import TallyClient
from einvoice_ui import save_profile_if_current


def grouped_accounts(reviews):
    groups=defaultdict(set)
    for row in reviews:
        if row.get('status')!='Needs correction':continue
        guide=pending_guide({'reason':row.get('message','')})
        if guide['action']=='account_batch':groups[guide['account']].add((row['reference'],row['date']))
    return [{'name':name,'bills':sorted(bills)}for name,bills in sorted(groups.items())]


def apply_choices(mappings,choices,customers,masters,profile):
    revised=deepcopy(mappings);by_source={r['name']:r for r in customers};by_name={r['name']:r for r in masters}
    for source,target in choices.items():
        if source not in by_source:raise ValueError('Review this account in Customer / ledger settings: '+source)
        if target not in by_name or by_name[target]['parent']!='Sundry Debtors':
            raise ValueError('Choose an existing Sundry Debtors account for '+source+'. Create it in Customers if missing.')
        errors=customer_match_errors(by_source[source],by_name[target],profile)
        if errors:raise ValueError(source+': '+'; '.join(errors))
        revised.setdefault('native_ledger_aliases',{})[source]=target
        revised.setdefault('parties',{})[source]=target
    return revised


def open_account_batch(owner):
    if not owner._ensure_month()or not owner._files_current():return
    current=getattr(owner,'account_batch_window',None)
    if current is not None and current.winfo_exists():current.lift();return
    owner.account_batch_window=AccountBatchWindow(owner)
    owner.account_batch_window.load()


class AccountBatchWindow(tk.Toplevel):
    def __init__(self,owner):
        super().__init__(owner.winfo_toplevel());self.owner=owner;self.profile=deepcopy(owner.app.profile)
        self.company=owner.company;self.period=deepcopy(owner.period);self.reports=deepcopy(owner.reports)
        self.port=owner.app.vars['port'].get();self.mappings=deepcopy(owner._mappings());self.rows=grouped_accounts(owner.result.get('correction_review',[]))
        self.choices={};self.loaded=None;self.title('BillBridge — Match repeated customer accounts');self.geometry('1000x620');self.minsize(850,560)
        box=ttk.Frame(self,padding=16);box.pack(fill='both',expand=True)
        ttk.Label(box,text='Match repeated customer accounts',style='Title.TLabel').pack(anchor='w')
        self.note=tk.StringVar(value='Reading current Tally customers…')
        ttk.Label(box,textvariable=self.note,wraplength=900).pack(fill='x',pady=8)
        bottom=ttk.Frame(box);bottom.pack(side='bottom',fill='x',pady=8)
        self.save_button=ttk.Button(bottom,text='Save all matches and check',command=self.save,style='Accent.TButton');self.save_button.pack(side='right');self.save_button.state(['disabled'])
        ttk.Button(bottom,text='Close',command=self.destroy).pack(side='right',padx=8)
        ttk.Button(bottom,text='Create missing customer / ledger settings',command=owner.open_sales).pack(side='left')
        form=ttk.Frame(box);form.pack(side='bottom',fill='x',pady=8)
        self.target=tk.StringVar();self.combo=ttk.Combobox(form,textvariable=self.target,width=60);self.combo.pack(side='left',fill='x',expand=True)
        ttk.Button(form,text='Keep this match',command=self.choose).pack(side='left',padx=8)
        ttk.Label(box,text='Select an account, choose its existing Tally debtor, then keep the match. Save all after reviewing the list.\nOne match covers all bills using that IDS name; sales and GST checks remain in place.',wraplength=900).pack(side='bottom',fill='x',pady=6)
        frame=ttk.Frame(box);frame.pack(fill='both',expand=True)
        self.table=ttk.Treeview(frame,columns=('source','count','bills','target'),show='headings',selectmode='browse')
        for key,title,width in [('source','IDS customer',260),('count','Bills',55),('bills','Affected bills',260),('target','Selected Tally debtor',300)]:
            self.table.heading(key,text=title);self.table.column(key,width=width,minwidth=50)
        scroll=ttk.Scrollbar(frame,command=self.table.yview);scroll.pack(side='right',fill='y');self.table.configure(yscrollcommand=scroll.set)
        horizontal=ttk.Scrollbar(frame,orient='horizontal',command=self.table.xview);horizontal.pack(side='bottom',fill='x');self.table.configure(xscrollcommand=horizontal.set)
        self.table.pack(fill='both',expand=True);self.table.bind('<<TreeviewSelect>>',lambda _:self.select())
        self.render()

    def current(self):
        return(self.owner.company==self.company and self.owner.app.profile==self.profile and self.owner.period==self.period
               and self.owner._selected_period()==self.period and self.owner.reports==self.reports
               and self.owner._mappings()==self.mappings and self.owner.app.vars['port'].get()==self.port)

    def load(self):
        if not self.owner._allowed():return
        if not self.rows:self.note.set('No repeated missing customer-account holds in the last check. Check with Tally first.');return
        def job():
            client=TallyClient(self.port);guid=self.profile.get('posting_history_scope',{}).get('company_guid')
            if not guid:raise ValueError('Open the current company profile before matching accounts.')
            check_company(client,self.company,guid);masters=read_masters(client,self.company)
            profile=refreshed_profile(self.profile,masters)
            customers=identify_customers(self.reports['sales']['path'],self.reports['native_xml']['path'],profile,self.mappings,masters)
            check_company(client,self.company,guid);return masters,profile,customers
        def done(value):
            if not self.winfo_exists()or not self.current():return
            self.loaded=value;self.combo.configure(values=sorted(r['name']for r in value[0]if r['parent']=='Sundry Debtors'))
            self.note.set(f'{len(self.rows)} account names affect {sum(len(r["bills"])for r in self.rows)} bills. Choose each match once. No entries are posted here.')
            self.save_button.state(['!disabled'])
        self.owner.app.run_job('Reading customer accounts for the selected bills…',job,done,on_error=lambda text:self.note.set(text)if self.winfo_exists()else None)

    def render(self):
        self.table.delete(*self.table.get_children())
        for index,row in enumerate(self.rows):self.table.insert('','end',iid=str(index),values=(row['name'],len(row['bills']),', '.join(ref for ref,day in row['bills']),self.choices.get(row['name'],'')))

    def select(self):
        selected=self.table.selection()
        if selected:
            name=self.rows[int(selected[0])]['name'];self.target.set(self.choices.get(name,''))

    def choose(self):
        if not self.loaded or not self.current()or not self.owner._allowed():return
        selected=self.table.selection()
        if not selected:return
        name=self.rows[int(selected[0])]['name'];target=self.target.get().strip()
        try:
            if target:apply_choices(self.mappings,{name:target},self.loaded[2],self.loaded[0],self.loaded[1]);self.choices[name]=target
            else:self.choices.pop(name,None)
            self.render();self.table.selection_set(selected[0]);self.note.set(f'{len(self.choices)} account match(es) ready to save together.')
        except ValueError as exc:messagebox.showerror('Check account match',str(exc),parent=self)

    def save(self):
        if not self.loaded or not self.current()or not self.owner._allowed()or not self.owner._files_current():return
        if not self.choices:messagebox.showinfo('Choose account matches','Select and keep at least one account match first.',parent=self);return
        try:
            revised=apply_choices(self.mappings,self.choices,self.loaded[2],self.loaded[0],self.loaded[1])
            self.owner.invalidate_sales_preview();path=self.owner._data_dir()/'excel_mappings.json';before=path.read_bytes()if path.exists()else None
            data=json.loads(before.decode('utf-8-sig'))if before else{}
            from mapping_settings import clean_mappings
            if clean_mappings(data.get(self.company,{}))!=self.mappings:raise ValueError('Saved matches changed. Reopen this screen.')
            merged=deepcopy(data.get(self.company,{}));merged.update(revised);data[self.company]=merged
            save_profile_if_current(path,before,data)
        except (OSError,ValueError)as exc:messagebox.showerror('Save matches',str(exc),parent=self);return
        self.destroy();posting=getattr(self.owner,'posting_window',None)
        if posting is not None and posting.window.winfo_exists():posting.refresh()
        else:self.owner.check()
