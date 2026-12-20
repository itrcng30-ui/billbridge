"""Dated comparison and an explicit, batch-only cost choice."""
from decimal import Decimal as D
from copy import deepcopy
import tkinter as tk
from tkinter import ttk,messagebox
import stock_valuation as sv
from stock_workflow_tally import pending_totals

def prepare_review(adapter,plan,batch,masters,settings,decisions):
    from stock_workflow import prepare
    from stock_backdated import prepare_additions
    fn=prepare_additions if batch.get('backdated_review') else prepare
    build=lambda values:fn(batch,settings,decisions,masters,adapter.scope,values)
    current=sv.restore(adapter,plan,build)
    reviewed,r=adapter.check_review(current,batch,masters)
    if r['pending'] and not r['shortages']:
        r['source_signature']=plan['signature']
        if reviewed.get('valuation'):
            r.update(stock_rows=reviewed['valuation']['rows'],stock_choice='Previously reviewed stock costs')
        else:
            rows=sv.preview(adapter,reviewed,r['pending_keys'])
            if rows:
                r['stock_rows']=rows
                if sv.choices(rows) or any(not row['release'] for row in rows):
                    r['cost_hold']=True
                else:r['stock_choice']='Register and stock costs match'
    return reviewed,r

def select(ws,use_stock):
    checked=ws.checked
    if not checked or not checked.get('cost_hold'):raise ValueError('Check this batch again.')
    base=ws.build_plan()
    if base['signature']!=checked['source_signature']:raise ValueError('Matches changed. Check with Tally again.')
    rows=checked['stock_rows']
    if use_stock and (not sv.choices(rows) or any(not r['release'] for r in rows)):
        raise ValueError('A stock cost could not be confirmed. Check the affected rows.')
    chosen=sv.costed(base,rows,lambda values:ws.build_plan(values)) if use_stock else base
    pending=set(map(tuple,checked['pending_keys']))
    totals=pending_totals(s for d in chosen['documents'] for i,s in enumerate(d['steps']) if (d['id'],i) in pending)
    checked.update(cost_hold=False,pending_totals=totals,signature=chosen['signature'],
                   stock_choice='Reviewed stock costs' if use_stock else 'Register costs')
    ws.plan=chosen
    ws.reviewed.set(False)
    ws.render()
    ws.notice.set(checked['stock_choice']+' selected for this batch. Review the totals before saving.')
    ws.show_detail(sv.summary(rows)+'\n'+checked['stock_choice']+' selected. Check with Tally again to change this choice.')

def show(ws):
    try:
        adapter=ws.client()
        checked=ws.checked or {}
        rows=checked.get('stock_rows',[])
        period=ws.plan['period'] if rows else None
        records=sorted(sv.scope_folder(adapter).glob('*.json'),reverse=True)
        if not rows and not records:
            messagebox.showinfo('Stock valuation','Check with Tally to compare pending issues. Saved comparisons will appear here.',parent=ws)
            return
        dialog=tk.Toplevel(ws)
        dialog.title('BillBridge   •   Stock valuation')
        dialog.transient(ws.winfo_toplevel())
        dialog.geometry(f'{min(1200,dialog.winfo_screenwidth()-60)}x{min(650,dialog.winfo_screenheight()-100)}')
        body=ttk.Frame(dialog,padding=14)
        body.pack(expand=True,fill='both')
        title=tk.StringVar()
        total=tk.StringVar()
        detail=tk.StringVar()
        page=[0]
        header=ttk.Frame(body)
        header.pack(fill='x')
        ttk.Label(header,textvariable=title,font=('Segoe UI',12,'bold')).pack(side='left')
        ttk.Label(body,textvariable=total,font=('Segoe UI',10,'bold')).pack(anchor='w',pady=(8,3))
        ttk.Label(body,text='Difference = register cost less stock released. A positive amount means the register cost is higher.').pack(anchor='w')
        bar=ttk.Frame(body)
        bar.pack(fill='x',side='bottom',pady=(8,0))
        ttk.Button(bar,text='Close',command=dialog.destroy).pack(side='right')
        ttk.Label(body,textvariable=detail,wraplength=880).pack(anchor='w',side='bottom',pady=6)
        grid=ttk.Frame(body)
        grid.pack(fill='both',expand=True,pady=8)
        names=['Item','Store','Quantity','Register ₹','Stock release ₹','Difference ₹','Review']
        tree=ttk.Treeview(grid,columns=names,show='headings',selectmode='browse')
        for i,(name,width) in enumerate(zip(names,[285,145,95,98,113,105,218])):
            align='e' if 2<=i<=5 else 'w'
            tree.column(name,width=width,anchor=align,stretch=i in (0,6),minwidth=min(width,115))
            tree.heading(name,text=name,anchor=align)
        for orient,attach in [('vertical','y'),('horizontal','x')]:
            scroll=ttk.Scrollbar(grid,orient=orient,command=getattr(tree,attach+'view'))
            tree.configure(**{attach+'scrollcommand':scroll.set})
            scroll.grid(row=int(attach=='x'),column=int(attach=='y'),sticky='ns' if attach=='y' else 'ew')
        tree.grid(row=0,column=0,sticky='nsew')
        grid.rowconfigure(0,weight=1)
        grid.columnconfigure(0,weight=1)
        tree.tag_configure('attention',foreground='#8D4400',background='#FFF4DD')
        live=[]
        def pick():
            if not tree.selection():return
            r=live[int(tree.selection()[0])]
            note=r.get('note') or r.get('basis') or ''
            if r.get('rate'):note+='   •   Pooled rate ₹'+r['rate']
            label='Proposed' if rows and page[0]==0 else 'Booked'
            amount=r['release'] if label=='Proposed' and ws.plan.get('valuation') else r['booked']
            detail.set(f"{r['day']}   |   {r['item']}   |   {r['store']}   |   {label} ₹{amount}   "+note)
        tree.bind('<<TreeviewSelect>>',lambda event:pick())
        def apply(use):
            try:
                select(ws,use)
                dialog.destroy()
            except Exception as e:messagebox.showerror('Stock valuation',str(e),parent=dialog)
        buttons=[]
        if checked.get('cost_hold'):
            for text,use in [('Use verified stock costs',True),('Keep register costs',False)]:
                if use and (not sv.choices(rows) or any(not r['release'] for r in rows)):continue
                buttons.append(ttk.Button(bar,text=text,command=lambda choice=use:apply(choice)))
        next_button=ttk.Button(header,text='Older',command=lambda:display(page[0]+1))
        prev_button=ttk.Button(header,text='Newer',command=lambda:display(page[0]-1))
        next_button.pack(side='right')
        prev_button.pack(side='right',padx=6)
        def display(index):
            current=bool(rows and index==0)
            if current:
                data=dict(rows=rows,period=period,label=checked.get('stock_choice') or 'Before posting · choose a cost basis')
            else:
                try:data=sv.read_file(records[index-int(bool(rows))],adapter)
                except Exception as e:
                    messagebox.showerror('Stock valuation',str(e),parent=dialog)
                    return
            page[0]=index
            prev_button.configure(state='normal' if index else 'disabled')
            next_button.configure(state='normal' if index+1<len(records)+bool(rows) else 'disabled')
            for button in buttons:
                if current:button.pack(side='left',padx=(0,8))
                else:button.pack_forget()
            dates=data['period']
            title.set(dates['from']+(' to '+dates['to'] if dates['from']!=dates['to'] else '')+'   |   '+data['label'])
            live[:]=sorted(data['rows'],key=lambda r:(bool(r['release']),-abs(D(r['difference'] or 0))))
            tree.delete(*tree.get_children())
            fmt=lambda a:f'{D(a):,.2f}' if a!='' else 'Review'
            for i,r in enumerate(live):
                flag=not r['release'] or D(r['difference'])
                reason=r.get('note') or r.get('basis') or ('Check rate and freight' if flag else 'Matched')
                tree.insert('','end',iid=str(i),values=(r['item'],r['store'],str(r['quantity'])+' '+r['unit'],fmt(r['source']),
                            fmt(r['release']),fmt(r['difference']),reason),tags=('attention',) if flag else ())
            known=[r for r in live if r['release']]
            total.set(sv.summary(live)+f"   |   Register ₹{sum(D(r['source']) for r in known):,.2f}   |   Stock release ₹{sum(D(r['release']) for r in known):,.2f}")
            if live:tree.selection_set('0');pick()
        display(0)
        dialog.grab_set()
    except Exception as e:ws.error(e)
