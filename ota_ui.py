"""Review OTA payer labels without changing amounts or posting vouchers."""
from copy import deepcopy
import tkinter as tk
from tkinter import ttk,messagebox

from ota_buyers import plan_ota_buyers,save_ota_buyers
from ota_registry import load_companies
from ota_management_ui import OtaCompaniesFrame


def open_ota_review(owner):
    if not owner._allowed():return
    reports=deepcopy(owner.reports);period=deepcopy(owner.period);company=owner.company
    settings=load_companies(owner._data_dir(),company)
    def done(plan):
        if owner.reports!=reports or owner.period!=period or owner.company!=company:return
        window=tk.Toplevel(owner.winfo_toplevel());window.title('BillBridge - OTA Review')
        window.geometry('1040x680');window.minsize(850,560)
        tabs=ttk.Notebook(window);tabs.pack(fill='both',expand=True,padx=10,pady=10)
        box=ttk.Frame(tabs,padding=16);tabs.add(box,text='OTA Review')
        def settings_changed():
            window.destroy();open_ota_review(owner)
        manager=OtaCompaniesFrame(tabs,owner,settings_changed);tabs.add(manager,text='Manage OTA companies')
        ttk.Label(box,text='OTA channel tags and invoice buyer review',style='Title.TLabel',wraplength=990).pack(anchor='w')
        ttk.Label(box,text='An OTA tag identifies the booking channel. Keep the actual invoice buyer and GSTIN. Change a bill to guest / B2C only after confirming that the guest is the unregistered invoice recipient.',wraplength=990).pack(anchor='w',pady=8)
        tagged=plan.get('tagged_only',[])
        if tagged:
            names=', '.join(sorted({r['name']for r in tagged}))
            ttk.Label(box,text=names+' — OTA (tag only). '+str(len(tagged))+' bill(s); buyer GST details preserved. These bills are excluded from the buyer-correction selection.',wraplength=990).pack(anchor='w',pady=5)
        rows=plan['candidates']
        displayed=rows+[dict(r,name=r.get('name')or', '.join(r['names']),gstin=', '.join(r['gstins']),
            xml_guest_name='OTA channel tag'if group=='tagged_only'else('Already B2C'if group=='already_unregistered'else r['reason']))
            for group in('tagged_only','already_unregistered','blocked')for r in plan.get(group,[])]
        ttk.Label(box,text=f"{len(rows)} OTA-labelled registered bills to review. {len(plan['already_unregistered'])} recognised booking labels already B2C. Other registered buyer details are preserved.",wraplength=990).pack(anchor='w',pady=5)
        foot=ttk.Frame(box);foot.pack(side='bottom',fill='x')
        def resize_text(event):
            for parent in (box,foot):
                for widget in parent.winfo_children():
                    if isinstance(widget,ttk.Label):widget.configure(wraplength=max(300,event.width-20))
        box.bind('<Configure>',resize_text)
        confirmed=tk.BooleanVar(value=False)
        ttk.Checkbutton(foot,text='I confirm these are unregistered guest bills; the OTA is only the paying agent.',variable=confirmed).pack(anchor='w',pady=6)
        ttk.Label(foot,text='This saves a separate report copy. Existing Tally vouchers are not altered here. Review their buyer details separately; never post them a second time.',wraplength=990).pack(anchor='w',pady=6)
        buttons=ttk.Frame(foot);buttons.pack(fill='x')
        search=tk.StringVar();search_bar=ttk.Frame(box);search_bar.pack(fill='x',pady=4)
        ttk.Label(search_bar,text='Search bill or OTA').pack(side='left');ttk.Entry(search_bar,textvariable=search).pack(side='left',fill='x',expand=True,padx=8)
        table_box=ttk.Frame(box);table_box.pack(fill='both',expand=True)
        table_box.rowconfigure(0,weight=1);table_box.columnconfigure(0,weight=1)
        table=ttk.Treeview(table_box,columns=('date','bill','label','guest','gstin'),show='headings',selectmode='extended',height=12)
        for key,label,width in(('date','Date',95),('bill','Full bill number',200),('label','OTA booking label',200),('guest','Guest / review status',230),('gstin','Current buyer GSTIN',180)):
            table.heading(key,text=label);table.column(key,width=width,minwidth=75)
        table.grid(row=0,column=0,sticky='nsew')
        y=ttk.Scrollbar(table_box,command=table.yview);y.grid(row=0,column=1,sticky='ns')
        x=ttk.Scrollbar(table_box,orient='horizontal',command=table.xview);x.grid(row=1,column=0,sticky='ew')
        table.configure(yscrollcommand=y.set,xscrollcommand=x.set)
        def render():
            table.delete(*table.get_children());query=search.get().strip().casefold()
            for n,row in enumerate(displayed):
                values=(row['date'],row['reference'],row['name'],row.get('xml_guest_name')or'Confirm invoice buyer',row['gstin'])
                if not query or query in ' '.join(values).casefold():table.insert('','end',iid=str(n),values=values)
        search.trace_add('write',lambda *_:render());render()
        ttk.Button(buttons,text='Select eligible bills',command=lambda:table.selection_set([key for key in table.get_children()if int(key)<len(rows)])).pack(side='left')
        ttk.Button(buttons,text='Close',command=window.destroy).pack(side='right')
        def save():
            if not owner._allowed()or owner.reports!=reports or owner.period!=period or owner.company!=company or owner.app.profile.get('company')!=company:return
            if any(int(i)>=len(rows)for i in table.selection()):
                messagebox.showinfo('Review invoice buyer','Select eligible buyer-review bills. Channel-tag and source-review rows retain their buyer details.',parent=window);return
            selected=[deepcopy(rows[int(i)])for i in table.selection()]
            if not selected or not confirmed.get():
                messagebox.showinfo('Confirm the guest buyer','Select the OTA-labelled bills and confirm that their actual guest is unregistered. Genuine company GSTINs must stay.',parent=window);return
            if not messagebox.askyesno('Save these buyer corrections?',f'Change only buyer GSTIN / registration on {len(selected)} report-copy bills? Amounts and Tally entries will not change.',parent=window):return
            window.destroy();owner.invalidate_sales_preview()
            def saved(value):
                if owner.company!=company or owner.period!=period or owner.reports!=reports:return
                owner.reports=value['reports'];owner.result={}
                owner.session.setdefault('report_corrections',[]).append(value['audit'])
                owner._persist();owner.render();owner.check()
            owner.app.run_job('Saving reviewed OTA guest-buyer report copies…',
                lambda:save_ota_buyers(reports,period,company,owner._data_dir(),selected,
                    'User confirmed OTA is paying agent; actual selected guests are unregistered. Genuine buyer GSTINs retained.',confirmed_ota_payer=True),saved)
        button=ttk.Button(buttons,text='Save selected buyer report copies',command=save,style='Accent.TButton');button.pack(side='right',padx=8)
        if not rows:button.state(['disabled'])
    if not reports.get('sales'):
        done(dict(candidates=[],tagged_only=[],already_unregistered=[],blocked=[]))
    else:
        owner.app.run_job('Checking OTA booking labels and actual buyer details…',lambda:plan_ota_buyers(reports,period,settings['companies'],base_dir=owner._data_dir(),company=company),done)
