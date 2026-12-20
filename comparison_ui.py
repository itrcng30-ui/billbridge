"""A read-only IDS versus Tally report window and local report export."""
from __future__ import annotations
import csv
import tkinter as tk
from decimal import Decimal,InvalidOperation
from pathlib import Path
from tkinter import filedialog,messagebox,ttk

METRICS=[('taxable','Net sales including service charges'),('revenue','Net revenue'),('service_charges','Service charges'),('cgst','CGST'),('sgst','SGST'),('igst','IGST'),('cess','CESS'),('other_taxes','Other taxes'),('gross','Invoice / party debit total')]
MATCHED={'Matched','Matched with round-off'}
CONTROL_METRICS=[('net_amount','Settlement after advance'),('gross','Charges before advance'),('revenue','Bill revenue and room clearing'),('service_charges','Service charges'),('cgst','CGST'),('sgst','SGST'),('advances','Advances applied'),('paidout','Paid out'),('vat','VAT'),('others','Others')]

def money(value):
    if value is None or value=='':return '—'
    try:return f'{Decimal(str(value)):,.2f}'
    except (InvalidOperation,ValueError):return str(value)

def safe_cell(value):
    text=str(value or '')
    return "'"+text if text.startswith(('=','+','-','@','\t','\r')) else text

def export_comparison_csv(report,path):
    with open(path,'w',encoding='utf-8-sig',newline='') as stream:
        writer=csv.writer(stream)
        writer.writerow(['Invoice','Date','Status']+[label+' '+side for key,label in METRICS for side in ('IDS','Tally','Difference')]+['Reasons'])
        for row in report.get('rows',[])+report.get('tally_only',[]):
            values=[row.get('invoice',''),row.get('date',''),row.get('status','')]
            for key,_ in METRICS:
                values.extend((row.get(side) or {}).get(key,'') for side in ('source','tally','differences'))
            values.append('; '.join(row.get('reasons',[])))
            writer.writerow([safe_cell(value) for value in values])
        if report.get('billwise'):
            writer.writerow([])
            writer.writerow(['Hotel bill controls. Separate from the primary GSTR net sales and tax comparison.'])
            writer.writerow(['Invoice','Date','Status']+[label+' '+side for key,label in CONTROL_METRICS for side in ('IDS','Tally','Difference')]+['Reasons'])
            for row in report['billwise'].get('rows',[]):
                values=[row.get('invoice') or row.get('short_bill',''),row.get('date',''),row.get('status','')]
                for key,_ in CONTROL_METRICS:values.extend((row.get(side) or {}).get(key,'') for side in ('source','tally','differences'))
                values.append('; '.join(row.get('reasons',[])))
                writer.writerow([safe_cell(value) for value in values])
        if report.get('support_checks'):
            writer.writerow([]);writer.writerow(['Supporting report checks'])
            for note in report['support_checks']:writer.writerow([safe_cell(note)])
        if report.get('voucher_audit'):
            writer.writerow([]);writer.writerow(['Voucher type checks','Reference','Date','Review note'])
            for row in report['voucher_audit']['rows']:
                writer.writerow([safe_cell(v) for v in (row['kind'],row['reference'],row['date'],'; '.join(row['reasons']))])


class ComparisonWindow:
    def __init__(self,owner,report):
        self.owner=owner;self.report=report
        self.window=tk.Toplevel(owner.window)
        self.window.title('BillBridge - IDS and Tally check')
        self.window.geometry('1240x850');self.window.minsize(1030,730)
        self.window.protocol('WM_DELETE_WINDOW',self.window.withdraw)
        outer=ttk.Frame(self.window,padding=16);outer.pack(fill='both',expand=True)
        ttk.Label(outer,text='IDS and Tally check',style='Title.TLabel').pack(anchor='w')
        period=report['period'];company=report.get('company',owner.profile['company'])
        ttk.Label(outer,text=f"{company}\n{period['from']} to {period['to']}    Differences = Tally minus IDS",wraplength=1170).pack(anchor='w',pady=(5,8))
        summary=report['summary'];matches=summary['matched']+summary['matched_with_roundoff']
        needs=summary['source_invoices']-matches-summary['missing_in_tally']
        ttk.Label(outer,text=f"{matches} matched     {summary['missing_in_tally']} missing in Tally     {needs} need checking     {summary['tally_only']} Tally only",font=('Segoe UI',12,'bold')).pack(anchor='w',pady=(0,7))
        if report.get('billwise'):
            control=report['billwise']['summary']
            ttk.Label(outer,text=f"Hotel bill controls: {control['matched']} of {control['bills']} match. GSTR net sales and tax differences still require their own check.",wraplength=1170).pack(anchor='w',pady=(0,7))
        controls=ttk.Frame(outer);controls.pack(fill='x')
        ttk.Label(controls,text='Show').pack(side='left')
        self.filter=tk.StringVar(value='Needs checking')
        choices=['Needs checking','All IDS bills','Matched','Missing in Tally','Tally only','Payments without GSTR']
        if report.get('billwise'):choices.append('Hotel bill controls')
        ttk.Combobox(controls,textvariable=self.filter,values=choices,state='readonly',width=24).pack(side='left',padx=8)
        self.filter.trace_add('write',lambda *_:self.render())
        ttk.Button(controls,text='Export full comparison',command=self.export_csv).pack(side='right')
        ttk.Button(controls,text='Open IDS workbook',command=self.open_source).pack(side='right',padx=8)
        panel=ttk.Frame(outer);panel.pack(fill='both',expand=True,pady=(10,8))
        columns=('invoice','date','ids','tally','cgst','sgst','gross','status')
        self.table=ttk.Treeview(panel,columns=columns,show='headings',height=10)
        for name,label,width in [('invoice','Invoice number',190),('date','Date',95),('ids','IDS net sales',120),('tally','Tally net sales',120),('cgst','CGST diff.',105),('sgst','SGST diff.',105),('gross','Total diff.',105),('status','Result',190)]:
            self.table.heading(name,text=label);self.table.column(name,width=width,minwidth=75,anchor='e' if name in ('ids','tally','cgst','sgst','gross') else 'w')
        scroll=ttk.Scrollbar(panel,command=self.table.yview);self.table.configure(yscrollcommand=scroll.set)
        scroll.pack(side='right',fill='y');self.table.pack(fill='both',expand=True)
        self.table.tag_configure('match',foreground='#087e78');self.table.tag_configure('attention',foreground='#925000')
        self.table.bind('<<TreeviewSelect>>',lambda _:self.details())
        self.detail=tk.Text(outer,height=10,wrap='word',font=('Consolas',10),bg='white',relief='flat',padx=10,pady=8)
        self.detail.pack(fill='x')
        ttk.Label(outer,text='Comparison only. No vouchers are created or changed. Full hotel folios and room-transfer details may still be required.',style='Sub.TLabel',wraplength=1170).pack(anchor='w',pady=(7,0))
        self.visible={};self.render();self.totals_detail()

    def set_detail(self,text):
        self.detail.configure(state='normal');self.detail.delete('1.0','end');self.detail.insert('1.0',text);self.detail.configure(state='disabled')

    def totals_detail(self):
        summary=self.report['summary']
        source=summary.get('matched_source_totals',{});tally=summary.get('matched_tally_totals',{})
        text=f"IDS: {summary['source_invoices']} invoices. Tally: {summary['tally_sales_in_period']} sales vouchers in this period.\n"
        text+='Amounts below cover matched invoices only. Missing bills, hotel clearing and Tally-only bills still need review.\n\n'
        text+='                                      IDS matched       Tally matched\n'
        for key,label in METRICS:
            if key in ('taxable','cgst','sgst','igst'):text+=f'{label:<35} {money(source.get(key)):>15} {money(tally.get(key)):>20}\n'
        if self.report.get('support_checks'):text+='\n'+'\n'.join(self.report['support_checks'])+'\n'
        text+='\nSelect a bill to see every tax head and its explanation.'
        self.set_detail(text)

    def render(self):
        for item in self.table.get_children():self.table.delete(item)
        self.visible={};mode=self.filter.get()
        self.table.heading('ids',text='IDS bill revenue' if mode=='Hotel bill controls' else 'IDS net sales')
        self.table.heading('tally',text='Tally bill control' if mode=='Hotel bill controls' else 'Tally net sales')
        if mode=='Hotel bill controls':
            for index,original in enumerate(self.report.get('billwise',{}).get('rows',[])):
                row=dict(original,_billwise=True)
                row['invoice']=row.get('invoice') or row.get('short_bill','')
                self.add_row(index,row)
        elif mode=='Payments without GSTR':
            for index,payment in enumerate(self.report.get('unmatched_payments',[])):
                row={'invoice':payment.get('outlet','')+' '+payment.get('short_bill',''),'date':payment.get('date',''),'status':payment.get('classification',''),'payment':payment,
                     'reasons':['No matching full GSTR tax invoice. A room-transfer payment is not an additional guessed tax invoice.']}
                self.add_row(index,row)
        else:
            rows=self.report.get('tally_only',[]) if mode=='Tally only' else self.report.get('rows',[])
            for index,row in enumerate(rows):
                status=row['status']
                if mode=='Needs checking' and status in MATCHED:continue
                if mode=='Matched' and status not in MATCHED:continue
                if mode=='Missing in Tally' and status!='Missing in Tally':continue
                self.add_row(index,row)

    def add_row(self,index,row):
        key=str(index);source=row.get('source') or {};tally=row.get('tally') or {};diff=row.get('differences') or {}
        metric='revenue' if row.get('_billwise') else 'taxable'
        self.visible[key]=row
        self.table.insert('','end',iid=key,values=(row.get('invoice',''),row.get('date',''),money(source.get(metric)),money(tally.get(metric)),money(diff.get('cgst')),money(diff.get('sgst')),money(diff.get('gross')),row.get('status','')),tags=('match' if row.get('status') in MATCHED|{'Bill-wise controls matched'} else 'attention',))

    def details(self):
        selected=self.table.selection()
        if not selected:return
        row=self.visible[selected[0]]
        text=f"{row.get('invoice','')}  {row.get('date','')}  {row.get('status','')}\n"
        if row.get('source') or row.get('tally'):
            text+='                                      IDS              Tally          Difference\n'
            for key,label in (CONTROL_METRICS if row.get('_billwise') else METRICS):
                text+=f"{label:<34} {money((row.get('source') or {}).get(key)):>14} {money((row.get('tally') or {}).get(key)):>17} {money((row.get('differences') or {}).get(key)):>16}\n"
            tally=row.get('tally') or {}
            text+=f"Tally discount: {money(tally.get('discount'))}    Round-off: {money(tally.get('roundoff'))}\n"
        if row.get('_billwise'):
            text+='\nHotel controls include room-clearing credits. They do not replace the GSTR comparison.\n'
            text+=row.get('gstr_tax_comparison',{}).get('note','')+'\n'
            for head in ('cgst','sgst'):
                tally=row.get('tally') or {}
                text+=f"Tally {head.upper()} credits: {money(tally.get(head+'_credit'))}; debits: {money(tally.get(head+'_debit'))}\n"
        if row.get('billwise'):
            text+='\nHotel bill control: '+row['billwise'].get('status','')+'. '+row.get('status_explanation','')+'\n'
        if row.get('payment'):
            payment=row['payment'];text+='Payment total: '+money(payment.get('net'))+'\n'
            for part in payment.get('payments',[]):
                text+=f"  {part.get('mode','')}  {part.get('ledger','')}  {money(part.get('amount'))}\n"
        text+='\n'+'\n'.join(row.get('reasons',[]))
        self.set_detail(text)

    def open_source(self):
        path=self.report.get('source_path',self.owner.sales_path)
        if not path:return
        import os
        try:os.startfile(path)
        except OSError as error:messagebox.showerror('Open workbook',str(error),parent=self.window)

    def export_csv(self):
        path=filedialog.asksaveasfilename(parent=self.window,title='Export the full IDS/Tally comparison',initialfile='IDS-Tally-comparison.csv',defaultextension='.csv',filetypes=[('CSV report','*.csv')])
        if not path:return
        try:export_comparison_csv(self.report,path)
        except OSError as error:messagebox.showerror('Export report',str(error),parent=self.window)

    def dispose(self):
        if self.window.winfo_exists():self.window.destroy()
