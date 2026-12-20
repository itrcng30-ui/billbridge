"""Local review of separate supplier bills with a repeated invoice number."""
from pathlib import Path
import tkinter as tk
from tkinter import ttk,filedialog,messagebox
from ids_receipts import inspect_receipts
from receipt_references import groups,legacy_grrs,load_reviews,make_review,resolve,save_review

class ReceiptReferencesWindow:
    def __init__(self,owner,path,info):
        self.owner=owner;self.path=Path(path);self.info=info
        self.company,self.guid,_=owner.context();self.pending=groups(info)
        self.window=tk.Toplevel(owner);self.window.title('BillBridge - Review repeated bill numbers')
        self.window.geometry('920x570');self.window.minsize(740,480);self.window.transient(owner.winfo_toplevel())
        box=ttk.Frame(self.window,padding=16);box.pack(fill='both',expand=True)
        ttk.Label(box,text='Separate bills using the same invoice number',style='Title.TLabel').pack(anchor='w')
        ttk.Label(box,text='Confirm from the original bills. One GRR keeps the original posting reference. Each additional bill uses its invoice number plus GRR. Amounts and original invoice numbers are retained.',wraplength=850).pack(fill='x',pady=8)
        self.choice=tk.StringVar();self.original=tk.StringVar();self.confirm=tk.BooleanVar()
        self.group_box=ttk.Combobox(box,textvariable=self.choice,state='readonly',values=[self.label(b)for b in self.pending])
        self.group_box.pack(fill='x');self.group_box.bind('<<ComboboxSelected>>',lambda _:self.show())
        frame=ttk.Frame(box);frame.pack(fill='both',expand=True,pady=10)
        self.table=ttk.Treeview(frame,columns=('grr','date','items','amount'),show='headings',height=6)
        for key,label,width in (('grr','Receipt / GRR',145),('date','Receipt date',110),('items','Items',380),('amount','Amount',110)):
            self.table.heading(key,text=label);self.table.column(key,width=width,minwidth=80,anchor='e'if key=='amount'else'w')
        scroll=ttk.Scrollbar(frame,command=self.table.yview);self.table.configure(yscrollcommand=scroll.set)
        self.table.pack(side='left',fill='both',expand=True);scroll.pack(side='right',fill='y')
        ttk.Label(box,text='GRR that keeps the original reference (retain any previously posted bill)').pack(anchor='w')
        self.original_box=ttk.Combobox(box,textvariable=self.original,state='readonly');self.original_box.pack(anchor='w',pady=5)
        ttk.Checkbutton(box,text='I checked these are separate supplier bills.',variable=self.confirm).pack(anchor='w',pady=7)
        self.note=tk.StringVar();ttk.Label(box,textvariable=self.note,wraplength=850).pack(fill='x',pady=4)
        actions=ttk.Frame(box);actions.pack(fill='x')
        ttk.Button(actions,text='Save reference review',command=self.save).pack(side='left')
        ttk.Button(actions,text='Close',command=self.window.destroy).pack(side='right')
        if self.pending:self.group_box.current(0);self.show()

    @staticmethod
    def label(bills):return bills[0]['supplier_name']+' / '+bills[0]['bill_number']+' / '+bills[0]['bill_date']

    def selected(self):return self.pending[self.group_box.current()]

    def show(self):
        bills=self.selected();self.confirm.set(False)
        for key in self.table.get_children():self.table.delete(key)
        for b in bills:
            self.table.insert('','end',values=(b['receipt_number'],b['receipt_date'],', '.join(x['description']for x in b['items']),'₹'+b['local_value_total']))
        self.original_box.configure(values=[b['receipt_number']for b in bills]);self.original.set('')
        records=load_reviews(self.owner.data(),self.company,self.guid)
        old=next((r for r in records if r['identity']==[bills[0][k]for k in ('supplier_code','bill_number','bill_date')]),None)
        if old:self.original.set(old['original_grr'])
        else:
            known=legacy_grrs(self.owner.data(),self.company,self.guid,[bills[0][k]for k in ('supplier_code','bill_number','bill_date')])
            if len(known)==1:self.original.set(next(iter(known)))
        self.note.set('Choose the GRR retaining the original reference. Existing posting identities must stay the same.')

    def save(self):
        try:
            if self.owner.context()[:2]!=(self.company,self.guid):raise ValueError('The selected company changed. Reopen this review.')
            if not self.owner.app.can_start_import():return
            if not self.confirm.get():raise ValueError('Confirm these are separate supplier bills first.')
            fresh=inspect_receipts(self.path)
            bills=next((b for b in groups(fresh)if self.label(b)==self.choice.get()),None)
            if bills!=self.selected():raise ValueError('The source report changed. Close this review and select the current report again.')
            record=make_review(bills,self.company,self.guid,self.original.get())
            existing=load_reviews(self.owner.data(),self.company,self.guid)
            candidates=[r for r in existing if r['identity']!=record['identity']]+[record]
            resolve(fresh,candidates,self.company,self.guid)
            save_review(self.owner.data(),record)
            self.owner.invalidate();self.note.set('Separate-bill references saved. Attach the two reports again, then Check with Tally before reviewing entries.')
        except (OSError,ValueError,KeyError)as error:messagebox.showerror('Review receipt references',str(error),parent=self.window)

def open_review(owner):
    if not owner.app.can_start_import():return
    try:
        owner.context()
        path=filedialog.askopenfilename(parent=owner,title='Choose Receipt Register with repeated bill numbers',filetypes=[('Excel','*.xlsx')])
        if not path:return
        info=inspect_receipts(path)
        if not groups(info):messagebox.showinfo('Receipt references','This report has no repeated supplier bill/date groups.',parent=owner);return
        ReceiptReferencesWindow(owner,path,info)
    except (OSError,ValueError,KeyError)as error:owner.error(error)
