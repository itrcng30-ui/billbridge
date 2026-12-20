"""Small customer chooser embedded in the two-file Sales workflow."""
from copy import deepcopy
import json
import tkinter as tk
from tkinter import ttk,messagebox
from customer_ledgers import read_masters,refreshed_profile,identify_customers,create_customer,customer_match_errors
from tally_client import TallyClient


def open_customers(owner):
    if not owner.action_allowed():return
    if not owner.sales_path or not owner.native_xml_path:
        messagebox.showinfo('Upload two files','Upload GSTR Output Tax Excel and IDS XML first.',parent=owner.window);return
    if owner.mapping_window is not None and owner.mapping_window.winfo_exists():
        messagebox.showinfo('Save ledger settings','Save or close Ledger settings first.',parent=owner.window);return
    existing=getattr(owner,'customer_window',None)
    if existing is not None and existing.winfo_exists():existing.lift();return
    port=owner.app.vars['port'].get();profile=deepcopy(owner.profile);mappings=deepcopy(owner.mappings)
    gstr,xml=owner.sales_path,owner.native_xml_path
    def job():
        masters=read_masters(TallyClient(port),profile['company'])
        updated=refreshed_profile(profile,masters)
        rows=identify_customers(gstr,xml,updated,mappings,masters)
        return {'customer_review':{'masters':masters,'profile':updated,'rows':rows}}
    owner.start('Identifying customers in Tally. No ledgers are being created…',job)


def apply_profile(owner,profile):
    from app import DATA
    DATA.mkdir(parents=True,exist_ok=True)
    target=DATA/'profile.json';temporary=target.with_suffix('.tmp')
    temporary.write_text(json.dumps(profile,ensure_ascii=False,indent=2),encoding='utf-8');temporary.replace(target)
    owner.profile=deepcopy(profile);owner.app.load_profile(deepcopy(profile))
    owner.items=[];owner.render();owner.clear_comparison()


def show_customers(owner,data):
    apply_profile(owner,data['profile'])
    w=owner.customer_window=tk.Toplevel(owner.window);w.title('BillBridge - Customers');w.geometry('980x650');w.minsize(850,580)
    w.transient(owner.window);w.grab_set()
    box=ttk.Frame(w,padding=18);box.pack(fill='both',expand=True)
    ttk.Label(box,text='Identify / create customer ledgers',style='Title.TLabel').pack(anchor='w')
    ttk.Label(box,text='Choose a customer below. Use an existing ledger, create a separate customer, or leave it pending.\nCreating a customer does not post bills or generate IRNs.',wraplength=920).pack(anchor='w',pady=8)
    table_frame=ttk.Frame(box);table_frame.pack(fill='both',expand=True)
    table=ttk.Treeview(table_frame,columns=('name','status','gst','ledger'),show='headings',height=8)
    for col,label,width in [('name','IDS customer',260),('status','Status',155),('gst','GSTIN from GSTR',160),('ledger','Existing Tally ledger',270)]:table.heading(col,text=label);table.column(col,width=width)
    scroll=ttk.Scrollbar(table_frame,command=table.yview);scroll.pack(side='right',fill='y')
    table.configure(yscrollcommand=scroll.set);table.pack(fill='both',expand=True)
    for index,row in enumerate(data['rows']):table.insert('','end',iid=str(index),values=(row['name'],row['status'],row['gstin'],row['existing']))
    fields=ttk.Frame(box);fields.pack(fill='x',pady=12)
    variables={k:tk.StringVar() for k in ('name','gstin','state','country','existing')}
    for i,(key,label) in enumerate((('name','New ledger name'),('gstin','GSTIN'),('state','Buyer State'),('country','Country'))):
        ttk.Label(fields,text=label).grid(row=i//2,column=(i%2)*2,sticky='w',padx=5,pady=4)
        ttk.Entry(fields,textvariable=variables[key],width=31).grid(row=i//2,column=(i%2)*2+1,sticky='ew',padx=5,pady=4)
    ttk.Label(fields,text='Existing customer').grid(row=2,column=0,sticky='w',padx=5)
    customers=[m['name'] for m in data['masters'] if m['parent']=='Sundry Debtors']
    ttk.Combobox(fields,textvariable=variables['existing'],values=sorted(customers,key=str.casefold),state='readonly',width=60).grid(row=2,column=1,columnspan=3,sticky='ew',padx=5,pady=7)
    note=tk.StringVar(value='Select a customer. GSTIN and State are proposed from your files; check them before Create.')
    ttk.Label(box,textvariable=note,wraplength=920).pack(anchor='w',pady=5)
    def selected():return data['rows'][int(table.selection()[0])] if table.selection() else None
    def choose(_=None):
        row=selected()
        if row:
            for key,var in variables.items():var.set(row.get(key,''))
            note.set(row['error'] or ('Existing GSTIN: '+', '.join(row['same_gstin']) if row['same_gstin'] else str(len(row['references']))+' linked bills. Group: Sundry Debtors. Opening balance: 0. Address/PIN remain for IRN review.'))
    table.bind('<<TreeviewSelect>>',choose)
    def remember(row,name):
        owner.mappings.setdefault('native_ledger_aliases',{})[row['name']]=name
        owner.mappings.setdefault('parties',{})[row['name']]=name
        if not owner.save_mappings():return False
        owner.note.set('Customer match saved. Choose Check with Tally to prepare the bills again.');return True
    def use_existing():
        row=selected();name=variables['existing'].get()
        if not row or name not in customers:return
        errors=customer_match_errors(row,next(m for m in data['masters']if m['name']==name),data['profile'])
        if errors:
            messagebox.showerror('Check buyer GST settings','\n'.join(errors),parent=w);return
        if remember(row,name):w.destroy()
    def create():
        row=selected()
        if not row:return
        if row['error']:messagebox.showerror('Review customer',row['error'],parent=w);return
        proposal={k:variables[k].get().strip() for k in ('name','gstin','state','country')};proposal['registration']=row['registration'];proposal['effective_from']=row['effective_from']
        from customer_ledgers import ledger_xml
        try:ledger_xml(owner.profile['company'],proposal)
        except ValueError as e:messagebox.showerror('Review customer',str(e),parent=w);return
        text=f"Company: {owner.profile['company']}\n\nCustomer: {proposal['name']}\nGroup: Sundry Debtors\nGSTIN: {proposal['gstin'] or 'Unregistered'}\nState / Country: {proposal['state']} / {proposal['country']}\nDetails effective from first source bill: {proposal['effective_from']}\nOpening balance: 0\n\nCreate this one new customer ledger in Tally?"
        if not messagebox.askyesno('Create customer in Tally?',text,parent=w):return
        port=owner.app.vars['port'].get();profile=deepcopy(owner.profile)
        w.destroy()
        def job():
            masters=create_customer(TallyClient(port),profile['company'],proposal)
            return {'customer_created':{'profile':refreshed_profile(profile,masters),'source_name':row['name'],'name':proposal['name']}}
        owner.start('Creating the selected customer and checking it in Tally…',job)
    buttons=ttk.Frame(box);buttons.pack(fill='x',pady=8)
    ttk.Button(buttons,text='Use existing ledger',command=use_existing).pack(side='left')
    ttk.Button(buttons,text='Create separate customer in Tally',command=create).pack(side='left',padx=8)
    ttk.Button(buttons,text='Leave pending / close',command=w.destroy).pack(side='right')
    if data['rows']:table.selection_set('0');choose()


def accept_customer_result(owner,value):
    if 'customer_review' in value:show_customers(owner,value['customer_review']);return True
    if 'customer_created' in value:
        data=value['customer_created'];apply_profile(owner,data['profile'])
        owner.mappings.setdefault('native_ledger_aliases',{})[data['source_name']]=data['name']
        owner.mappings.setdefault('parties',{})[data['source_name']]=data['name'];owner.save_mappings()
        owner.note.set('Customer created and checked in Tally: '+data['name']+'. Choose Check with Tally to prepare the bills again.')
        return True
    return False
