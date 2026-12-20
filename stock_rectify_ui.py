"""Select a register difference or a saved BillBridge voucher for correction."""
import tkinter as tk
from tkinter import ttk, messagebox, simpledialog
from decimal import Decimal
from stock_backdated import checked_scan, select_missing
from stock_workflow import apply_review_dates, freight_reviews
from stock_rectify import included_document, rectify_included, read_entry, modify_narration


def _review_increases(parent, day, review, prepare):
    """Compare the revised register with posted issues before preparing additions."""
    dialog=tk.Toplevel(parent)
    dialog.title('BillBridge - Review increases')
    dialog.transient(parent)
    dialog.geometry('1030x540')
    dialog.minsize(750,410)
    panel=ttk.Frame(dialog,padding=12)
    panel.pack(fill='both',expand=True)
    def amount(value):
        return f"₹{Decimal(value):,.2f}"
    def pair(row):
        return f"{row['quantity']} {row['unit']}   /   {amount(row['value'])}"
    splits=review['splits']
    ttk.Label(panel,text=f"{day}    |    {len(splits)} increased issues    |    Additional value {amount(review['extra_total'])}",
              font=('Segoe UI',12,'bold')).pack(anchor='w')
    ttk.Label(panel,text='Check each revised total against the earlier issue. Only the increase on each line will be included.',
              wraplength=730).pack(anchor='w',pady=(3,8))
    controls=ttk.Frame(panel)
    controls.pack(side='bottom',fill='x',pady=(8,0))
    confirmed=tk.BooleanVar(dialog,value=False)
    def proceed():
        if not confirmed.get():return
        dialog.destroy()
        prepare()
    ttk.Button(controls,text='Cancel',command=dialog.destroy).pack(side='right')
    confirm=ttk.Button(controls,text='Prepare for review',command=proceed,state='disabled')
    confirm.pack(side='right',padx=8)
    ttk.Label(controls,text='No entries will be posted or changed in Tally.').pack(side='left')
    ttk.Checkbutton(panel,text='I confirm the revised totals include the earlier issues. Use only the increases on these lines.',
                    variable=confirmed,command=lambda:confirm.state(['!disabled'] if confirmed.get() else ['disabled'])).pack(side='bottom',anchor='w')
    summary=(f"New issue rows {review['new_count']}  ({amount(review['new_total'])})   +   "
             f"Increases {len(splits)}  ({amount(review['extra_total'])})   =   Total issues {amount(review['issue_total'])}\n"
             f"Supplier bills in this review    {review['bill_count']}  ({amount(review['bill_total'])})")
    ttk.Label(panel,text=summary,wraplength=720).pack(side='bottom',anchor='w',pady=(5,7))
    line=tk.StringVar(dialog,value='Select a row to see the full item and reference.')
    ttk.Label(panel,textvariable=line,wraplength=720).pack(side='bottom',anchor='w',pady=(6,0))
    table=ttk.Frame(panel)
    table.pack(fill='both',expand=True)
    columns=(('item','Item',300),('department','Department',150),('original','Previously posted',166),
             ('current','Revised total',166),('delta','Additional',166))
    items=ttk.Treeview(table,columns=[k for k,_,_ in columns],show='headings',selectmode='browse')
    for key,title,width in columns:
        align='w' if key in ('item','department') else 'e'
        items.heading(key,text=title,anchor=align)
        items.column(key,width=width,anchor=align,stretch=key=='item',minwidth=155 if key=='item' else width)
    y=ttk.Scrollbar(table,command=items.yview)
    x=ttk.Scrollbar(table,orient='horizontal',command=items.xview)
    items.configure(yscrollcommand=y.set,xscrollcommand=x.set)
    y.pack(side='right',fill='y')
    x.pack(side='bottom',fill='x')
    items.pack(fill='both',expand=True)
    for i,split in enumerate(splits):
        row=split['current']
        items.insert('','end',iid=str(i),values=(row['code']+' '+row['description'],row['department'],
                     pair(split['original']),pair(row),pair(split['delta'])))
    def details(*_):
        if not items.selection():return
        row=splits[int(items.selection()[0])]['current']
        line.set('   |   '.join([row['store'],row['department'],row['reference'] or 'No reference',row['code']+' '+row['description']]))
    items.bind('<<TreeviewSelect>>',details)
    dialog.bind('<Escape>',lambda _:dialog.destroy())
    dialog.grab_set()


def open_pending(ws, adapter, batch, report):
    window=tk.Toplevel(ws)
    window.title('BillBridge - Pending bills & consumption')
    window.geometry('1020x610')
    full=report['full']
    increases=report.get('increase_reviews',{})
    summary=(f"{report['period']['from']} to {report['period']['to']}    |    "
             f"{len(report['purchases'])} pending bills    |    {len(report['consumption'])} pending issue / return rows"
             f"    |    {len(report['review'])} differences")
    ttk.Label(window,text=summary,padding=8).pack(anchor='w')
    bar=ttk.Frame(window,padding=6)
    bar.pack(fill='x')
    show=tk.BooleanVar(window)
    query=tk.StringVar(window)
    ttk.Checkbutton(bar,text='Show posted Tally entries',variable=show).pack(side='left')
    ttk.Label(bar,text='Find bill, item or voucher').pack(side='left',padx=(18,5))
    ttk.Entry(bar,textvariable=query).pack(side='left',fill='x',expand=True)
    actions=ttk.Frame(window,padding=6)
    actions.pack(side='bottom',fill='x')
    detail=tk.Text(window,height=7,wrap='word',font=('Segoe UI',10))
    detail.pack(side='bottom',fill='x',padx=8)
    frame=ttk.Frame(window,padding=6)
    frame.pack(fill='both',expand=True)
    tree=ttk.Treeview(frame,columns=('status','entry'),show='headings',selectmode='browse')
    tree.heading('status',text='Status')
    tree.heading('entry',text='Date / document / amount')
    tree.column('status',width=125,stretch=False)
    y=ttk.Scrollbar(frame,command=tree.yview)
    tree.configure(yscrollcommand=y.set)
    y.pack(side='right',fill='y')
    tree.pack(fill='both',expand=True)
    rows={}
    posted=report['posted']
    differences={p['difference']:p for p in posted if 'difference' in p}
    rows_to_show=[]
    for section,title in [('purchases','Pending purchase'),('consumption','Pending issue'),('review','Needs review')]:
        for message in report[section]:
            rows_to_show.append((title,message,report['source_actions'].get(message),differences.get(message)))
    for p in posted:
        d=p['doc']
        step=d['steps'][p['index']]
        label=f"{step['date']}  |  {d['label']}  |  {step['kind']} {p['number']}  |  {step['reference']}"
        if step['party']:
            amount=next((e['amount'] for e in step['entries'] if e['ledger']==step['party']),None)
            if amount:label+='  |  ₹'+amount
        rows_to_show.append(('Saved voucher',label,None,p))
    def selection():
        return rows.get(next(iter(tree.selection()),''))
    def review_day(row):
        source=row[2] if row else None
        if source and source[2] in ('held','changed issues','increase') and source[0] in increases:
            return source[0]
        if not row and len(increases)==1:return next(iter(increases))
        return None
    def display(message):
        detail.configure(state='normal')
        detail.delete('1.0','end')
        detail.insert('1.0',message)
        detail.configure(state='disabled')
    def selected(*_):
        row=selection()
        day=review_day(row)
        if increases:
            review_button.state(['!disabled'] if day else ['disabled'])
        hint='Select an entry.' if rows else 'No entries in this view. Select “Show posted Tally entries” to find a saved voucher.'
        if increases and not row:
            hint='Compare the earlier and revised totals before preparing any additional issues.' if day else 'Select a held entry or increased issue for the date you want to review.'
        message=row[1] if row else hint
        if day:
            message=f"{day}    |    {len(increases[day]['splits'])} increased issues. Choose Review increases to prepare this date.\n\n"+message
        display(message)
        saved=row[3] if row else None
        amend.state(['!disabled'] if saved and 'difference' not in saved else ['disabled'])
        rectify.state(['!disabled'] if row and (row[2] or saved or row[0]=='Needs review') else ['disabled'])
    def refresh(*_):
        tree.delete(*tree.get_children())
        rows.clear()
        for row in rows_to_show:
            if (row[0]=='Saved voucher' and not show.get()) or query.get().casefold() not in row[1].casefold():continue
            iid=tree.insert('','end',values=(row[0],row[1].splitlines()[0]))
            rows[iid]=row
        selected()
    def ready():
        if not ws.app.can_start_import():return False
        if ws.batch is not batch or ws.context()[:2]!=(adapter.company,adapter.guid) or ws.client().scope!=adapter.scope:
            window.destroy()
            ws.error('The active company or review changed. Open Pending bills & consumption again.')
            return False
        return True
    def finished(message):
        ws.settings['freight_reviews']=freight_reviews(ws.data(),batch)
        ws.invalidate()
        ws.render()
        if window.winfo_exists():window.destroy()
        ws.show_pending_registers()
        messagebox.showinfo('Tally entry verified',message,parent=ws)
    def review_increases():
        day=review_day(selection())
        if not day or not ready():return
        review=increases[day]
        token=review['token']
        def prepare():
            if not window.winfo_exists() or not ready():return
            from stock_increases import prepare_review
            def loaded(result):
                if not window.winfo_exists() or not ready():return
                ws.accept_batch(result,preserve_matches=True)
                window.destroy()
                ws.search.set('')
                ws.tabs.select(1)
                ws.notice.set(f"{day} prepared for review. In Stock tools, refresh Tally accounts / items. Match highlighted accounts and select Check with Tally.")
            ws.run('Rechecking the registers and existing Tally entries…',
                   lambda:prepare_review(adapter,batch,day,token),loaded)
        _review_increases(window,day,review,prepare)
    def modify():
        if not ready():return
        p=selection()[3]
        doc,i,proof=p['doc'],p['index'],p['proof']
        def edit(node):
            if not window.winfo_exists() or not ready():return
            marker=adapter.marker(doc,i)
            body=(node.findtext('NARRATION') or '').replace(marker,'').strip(' |\r\n')
            value=simpledialog.askstring('Modify Tally entry',f"{doc['label']} — {doc['steps'][i]['kind']} {p['number']}\nEdit voucher narration",initialvalue=body,parent=window)
            if value is None or value==body:return
            if messagebox.askyesno('Save to the existing voucher?',f"{doc['date']}  |  {doc['label']}  |  {p['number']}\n\n{value}",parent=window):
                ws.run('Updating the existing voucher narration…',lambda:modify_narration(adapter,doc,i,proof,node,value),
                       lambda number:finished('Updated narration on voucher '+number+'.'))
        ws.run('Reading the selected Tally voucher…',lambda:read_entry(adapter,doc,i,proof),edit)
    def correct():
        if not ready():return
        _,description,source,p=selection()
        if p:
            bill,doc=p['bill'],p['doc']
            if not bill or not doc.get('freight') or doc.get('freight_included'):
                messagebox.showinfo('Rectify selected',description+'\n\nUse Modify Tally entry to edit a verified narration. Financial corrections here support freight entered twice on a single inventory item.',parent=window)
                return
            try:
                prior=freight_reviews(ws.data(),dict(full,bills=[bill]))[bill['id']]
                original=dict(prior,payable=str(Decimal(bill['total'])+Decimal(prior['amount'])))
                original.pop('included',None)
                new,review=included_document(adapter,bill,doc,original)
            except (ValueError,KeyError) as error:
                ws.error(error)
                return
            summary=(f"{doc['label']}  |  {doc['date']}\n\nSupplier payable  ₹{original['payable']} → ₹{review['payable']}\n"
                     f"Stock inward value  ₹{doc['steps'][1]['stock'][0]['value']} → ₹{new['steps'][1]['stock'][0]['value']}\n"
                     f"Freight included  ₹{review['amount']}  {review['cost_centre']}\n\nApply to the existing purchase and inward vouchers?")
            if messagebox.askyesno('Rectify included freight',summary,parent=window):
                ws.run('Correcting and verifying both Tally vouchers…',lambda:rectify_included(adapter,full,bill,doc),
                       lambda _:finished('Verified corrected purchase and stock inward for '+bill['invoice']+'.'))
            return
        if not source:
            window.destroy()
            ws.check_earlier_bills()
            return
        day,identity,kind=source
        if kind in ('held','changed issues','increase') and day in increases:
            review_increases()
            return
        if kind=='increase':
            display('Refresh Pending bills & consumption to check the latest issue totals.')
            return
        if kind=='held':
            reasons=[message for message in report['review']
                     if report['source_actions'].get(message,('',))[0]==day or day in message]
            display(description+'\n\n'+'\n'.join(reasons or ['Open Backdated entries to review the original vouchers for '+day+'.']))
            return
        if kind in ('changed purchase','changed issues'):
            show.set(True)
            query.set(next((b['invoice'] for b in full['bills'] if b['id']==identity),day) if kind=='changed purchase' else day+' / '+identity)
            display(description)
            return
        if kind=='review':
            window.destroy()
            ws.check_earlier_bills()
            return
        role='receipts' if kind=='purchases' else 'issues'
        def prepare():
            if report['through'] and day<=report['through']:
                scan=checked_scan(adapter,full)
                key='bills' if role=='receipts' else 'issues'
                if not any(r['id']==identity for r in scan[key]):
                    raise ValueError('This row is held for review or has already been posted. Check Backdated entries.')
                # Retain related goods receipts and issues for the date.
                for k in ('bills','issues'):scan[k]=[r for r in scan[k] if r['date']==day]
                return select_missing(scan)
            return apply_review_dates(full,{'from':day,'to':day})
        def focus(result):
            window.destroy()
            ws.accept_batch(result,preserve_matches=True)
            ws.search.set('')
            ws.tabs.select(0 if role=='receipts' else 1)
            iid=next(b['items'][0]['id'] for b in result['bills'] if b['id']==identity) if role=='receipts' else identity
            tree=ws.trees[role]
            tree.selection_set(iid)
            tree.see(iid)
            ws.select(role)
        ws.run('Preparing the selected register date for review…',prepare,focus)
    if increases:
        review_button=ttk.Button(actions,text='Review increases',command=review_increases)
        review_button.pack(side='left',padx=(0,6))
    rectify=ttk.Button(actions,text='Rectify selected',command=correct)
    rectify.pack(side='left')
    amend=ttk.Button(actions,text='Modify Tally entry',command=modify)
    amend.pack(side='left',padx=6)
    ttk.Button(actions,text='Close',command=window.destroy).pack(side='right')
    tree.bind('<<TreeviewSelect>>',selected)
    query.trace_add('write',refresh)
    show.trace_add('write',refresh)
    refresh()
    return window

