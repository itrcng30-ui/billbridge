"""Excel closing stock comparison and correction review."""
from datetime import date,timedelta
import json
import tkinter as tk
from tkinter import ttk,filedialog,simpledialog,messagebox
from closing_stock import prepare, review_path, save_review


def open_closing(ws):
    try:
        company,guid,_=ws.context()
        path=review_path(ws)
        saved=json.loads(path.read_text(encoding='utf-8')) if path.is_file() else None
        if saved and (saved['company'],saved['guid'])!=(company,guid):
            raise ValueError('Saved closing belongs to a different company.')
    except Exception as error:
        ws.error(str(error))
        return
    win=tk.Toplevel(ws)
    win.title('BillBridge — Excel closing stock')
    win.geometry('1180x630')
    bar=ttk.Frame(win,padding=8);bar.pack(fill='x')
    note=tk.StringVar(value='Choose the Excel closing reports and confirm their closing date.')
    summary=tk.StringVar()
    status=tk.StringVar()
    only=tk.BooleanVar(value=True)
    frame=ttk.Frame(win);frame.pack(fill='both',expand=True,padx=8)
    cols=('store','code','description','unit','excel_qty','tally_qty','excel_value','tally_value','value_change','action')
    tree=ttk.Treeview(frame,columns=cols,show='headings')
    for key,title,width in zip(cols,('Store','Code','Item','Unit','Excel qty','Tally qty','Excel ₹','Tally ₹','Change ₹','Review'),(135,92,245,48,75,75,92,92,90,180)):
        tree.heading(key,text=title);tree.column(key,width=width,stretch=False)
    tree.grid(row=0,column=0,sticky='nsew');frame.rowconfigure(0,weight=1);frame.columnconfigure(0,weight=1)
    for axis,orient,pos,sticky in [('y','vertical',(0,1),'ns'),('x','horizontal',(1,0),'ew')]:
        sc=ttk.Scrollbar(frame,orient=orient,command=getattr(tree,axis+'view'))
        sc.grid(row=pos[0],column=pos[1],sticky=sticky);tree.configure(**{axis+'scrollcommand':sc.set})
    def render():
        tree.delete(*tree.get_children());status.set('')
        if not saved:return
        note.set(company+'   |   Closing '+saved['date']+'   |   Saved comparison')
        summary.set('\n'.join(f"{r['store']}    Excel ₹{r['excel']}    Tally ₹{r['tally']}    Excel less Tally ₹{r['change']}" for r in saved['totals']))
        for i,r in enumerate(saved['rows']):
            if only.get() and r['action']=='Matched':continue
            tree.insert('', 'end',iid=str(i),values=[r[k] for k in cols])
    def detail(event=None):
        if not tree.selection():return
        r=saved['rows'][int(tree.selection()[0])]
        info=[r['source'],r['action'], 'Tally item: '+(r['item'] or 'unconfirmed')]
        if r['action'] not in ('Confirm item mapping','Confirm stock unit'):
            info.append('Quantity change to reach Excel: '+r['qty_change']+' '+r['unit'])
        else:info.append('Tally unit: '+(r['tally_unit'] or 'unknown'))
        if r['other_stores']:info.append('Confirm source location: '+', '.join(r['other_stores']))
        if r['action']=='Review valuation':info.append('Verify the valuation and freight against the source invoice.')
        if r['action']=='Check item absent from Excel':info.append('Confirm zero closing quantity with the store.')
        status.set('   |   '.join(info))
    def check(new):
        nonlocal saved
        if ws.app.busy:return
        if ws.context()[:2]!=(company,guid):
            messagebox.showinfo('Excel closing stock','Reopen for the current company.',parent=win);return
        if new:
            paths=filedialog.askopenfilenames(parent=win,title='Select Excel closing reports, one per store',filetypes=[('Excel workbook','*.xlsx')])
            if not paths:return
            day=simpledialog.askstring('Excel closing stock','Closing date printed or confirmed for all selected reports (YYYY-MM-DD)',parent=win,initialvalue=(date.today().replace(day=1)-timedelta(days=1)).isoformat())
            if not day:return
        elif saved:
            paths=[s['path'] for s in saved['sources']];day=saved['date']
        else:return
        adapter=ws.client()
        def done(result):
            nonlocal saved
            save_review(path,result);saved=result
            if win.winfo_exists():render()
        ws.run('Comparing Excel closing with Tally…',lambda:prepare(adapter,paths,day.strip()),done)
    ttk.Button(bar,text='Select closing Excel files',command=lambda:check(True)).pack(side='left')
    ttk.Button(bar,text='Recheck with Tally',command=lambda:check(False)).pack(side='left',padx=5)
    ttk.Checkbutton(bar,text='Differences only',variable=only,command=render).pack(side='left')
    ttk.Label(bar,textvariable=note).pack(side='left',padx=10)
    ttk.Label(win,textvariable=summary,padding=6).pack(before=frame,anchor='w')
    ttk.Label(win,textvariable=status,wraplength=1080,padding=8).pack(fill='x')
    tree.bind('<<TreeviewSelect>>',detail)
    render()
