"""A local Excel upload and review list for final supplier invoices.

The purchase preview makes no Tally requests. Saving uses the shared explicit
review, duplicate check and confirmed-voucher workflow in BulkWindow.
"""
from __future__ import annotations

import copy
import json
import re
from datetime import date
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk

from bulk_ui import BulkWindow
from bulk_core import BatchItem,approve_item,save_reviewed
from purchase_excel import inspect_purchase, prepare_purchases
from mapping_settings import clean_mappings


PURCHASE_KEYS=('supplier_aliases','purchase_ledgers','purchase_ledger','purchase_mode','purchase_tax_ledgers','receipt_final_total_confirmed','inventory_groups','consumption_expenses')
STOCK_NOTICE='Match each item group to an inventory ledger and a consumption expense ledger.'
MODE_LABELS={
    '':'Choose treatment when the Excel contains tax amounts',
    'gross':'Full invoice total to the purchase / store ledger',
    'split':'Taxable amount and separate input GST ledgers',
}
RECEIPT_HOLD='Confirm final supplier bill totals and item-group inventory ledgers before posting.'


def classify_purchase_report(path):
    """Inspect displayed headers using public, read-only workbook access."""
    from openpyxl import load_workbook
    workbook=load_workbook(path,read_only=True,data_only=True)
    values=[]
    try:
        for sheet in workbook.worksheets:
            values.extend(str(value or '').strip() for row in sheet.iter_rows(min_row=1,max_row=10,values_only=True) for value in row if value is not None)
    finally:workbook.close()
    keys=[''.join(char for char in value.casefold() if char.isalnum()) for value in values]
    has=lambda text:any(text in value for value in keys)
    receipts=has('receiptregister') and has('itemcode') and has('localvalue')
    month=any(re.search(r'\b(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s*[-/]?\s*20\d{2}\b',value,re.I) for value in values)
    consumption=has('itemcode') and has('description') and has('uom') and (has('qty') or has('quantity')) and has('value') and has('summary') and month
    if receipts and consumption:raise ValueError('This workbook mixes receipt and consumption layouts. Export each IDS report into a separate Excel file.')
    return 'receipts' if receipts else ('consumption' if consumption else 'invoice')


def inspect_purchase_batch(paths):
    """One primary report plus optional consumption support, without posting."""
    reports={}
    for path in paths:
        role=classify_purchase_report(path)
        if role in reports:raise ValueError('Select only one '+('consumption summary' if role=='consumption' else 'primary purchase report')+' at a time.')
        if role in ('invoice','receipts') and any(key in reports for key in ('invoice','receipts')):
            raise ValueError('Select one primary report: final supplier invoices OR the IDS Receipt Register. You may attach one Consumption summary too.')
        if role=='receipts':
            from ids_receipts import inspect_receipts
            info=inspect_receipts(path)
        elif role=='consumption':
            from ids_consumption import inspect_consumption
            info=inspect_consumption(path)
        else:info=inspect_purchase(path)
        reports[role]={'path':str(path),'info':info}
    return reports


def receipt_review_items(path,info,on_progress=None,cancel_event=None):
    """Display receipt controls; a local-value receipt never becomes a voucher."""
    items=[];bills=info.get('bills',[])
    for index,bill in enumerate(bills,1):
        if cancel_event is not None and cancel_event.is_set():break
        draft={'kind':'Purchase','reference':str(bill.get('bill_number','') or ''),'date':str(bill.get('bill_date','') or ''),
               'reference_date':str(bill.get('bill_date','') or ''),'party':str(bill.get('supplier_name','') or ''),
               'total':str(bill.get('local_value_total','') or ''),'entries':[],'persisted_view':'Invoice Voucher View'}
        reasons=[RECEIPT_HOLD]+[str(error) for error in bill.get('errors',[])]
        item=BatchItem(path=str(path),kind='Purchase',draft=draft,text=json.dumps(bill,ensure_ascii=False,indent=2,default=str),status='Needs correction',message=' '.join(reasons),parsed={'inventory_required':True,'entries_complete':False,'entries_review_required':True,'source':copy.deepcopy(bill),'source_summary':RECEIPT_HOLD})
        items.append(item)
        if on_progress:on_progress(index,len(bills),item)
    return items


def apply_receipt_comparison_status(items,report):
    """Posting eligibility requires one uniquely absent supplier invoice."""
    index={}
    for row in report.get('rows',[]):
        key=(str(row.get('supplier_name','')),str(row.get('bill_number','')),str(row.get('bill_date','')))
        index.setdefault(key,[]).append(row)
    for item in items:
        source=item.parsed.get('source',{})
        # Inventory parser keeps its original receipt bill under source.
        bill=source.get('bill',source) if isinstance(source,dict) else {}
        key=(str(bill.get('supplier_name','')),str(bill.get('bill_number',item.draft.get('reference',''))),str(bill.get('bill_date',item.draft.get('date',''))))
        rows=index.get(key,[])
        item.reviewed=False;item._review_signature=''
        if len(rows)==1 and rows[0].get('status')=='No matching bill in period':continue
        if len(rows)==1 and rows[0].get('status')=='Local value agrees':
            item.status='Duplicate';item.message='This supplier bill is already in Tally. Check the existing voucher.'
        else:
            item.status='Needs correction'
            item.message='Check the existing purchase comparison before entry. '+('; '.join(str(row.get('status','')) for row in rows) if rows else 'No unique supplier invoice comparison row.')
        item.parsed['requires_tally_manual']=True
        item.parsed['comparison_status']='Purchase comparison needs review'


class PurchaseExcelWindow(BulkWindow):
    def __init__(self,app):
        self.purchase_path=''
        self.receipts_path=''
        self.receipts_info={}
        self.consumption_path=''
        self.consumption_info={}
        self.receipt_comparison=None
        self.info={}
        self.mappings={}
        self.files_label=tk.StringVar(value='Upload final supplier invoices: one complete invoice per row.')
        self.mapping_window=None
        self.source_window=None
        self.mapping_vars={}
        super().__init__(app,kind='Purchase',excel=True)
        self.button(self.buttons[0].master,'Source checks',self.show_source_checks).pack(side='left',padx=8)
        self.button(self.buttons[0].master,'Prepare consumption',self.open_consumption).pack(side='left')
        self.window.title('BillBridge - Purchase Excel')
        self.load_mappings()
        self.note.set('Upload Purchase Excel, prepare the bill list, then review and save checked bills. '+STOCK_NOTICE)

    def mappings_path(self):
        from app import DATA
        return DATA/'excel_mappings.json'

    def load_mappings(self):
        try:
            data=json.loads(self.mappings_path().read_text(encoding='utf-8'))
            company=clean_mappings(data.get(self.profile['company'],{})) if isinstance(data,dict) else {}
            self.mappings={key:copy.deepcopy(company[key]) for key in PURCHASE_KEYS if key in company} if isinstance(company,dict) else {}
            if 'purchase_issue_policy' in company:
                self.mappings['purchase_issue_policy'] = company['purchase_issue_policy']
        except (OSError,ValueError,TypeError):self.mappings={}

    def save_mappings(self):
        """Merge only purchase settings, preserving current sales settings."""
        path=self.mappings_path()
        try:
            data=json.loads(path.read_text(encoding='utf-8')) if path.exists() else {}
            if not isinstance(data,dict):data={}
            company=data.get(self.profile['company'],{})
            if not isinstance(company,dict):company={}
            for key in PURCHASE_KEYS:
                if key in self.mappings:company[key]=copy.deepcopy(self.mappings[key])
            data[self.profile['company']]=company
            path.parent.mkdir(parents=True,exist_ok=True)
            temporary=path.with_suffix('.purchase.tmp')
            temporary.write_text(json.dumps(data,ensure_ascii=False,indent=2),encoding='utf-8')
            temporary.replace(path)
            return True
        except (OSError,ValueError) as exc:
            messagebox.showwarning('Remember purchase settings',f'Could not remember these settings: {exc}',parent=self.window)
            return False

    def action_allowed(self):
        windows=(getattr(self.app,'bulk_window',None),getattr(self.app,'excel_window',None),getattr(self.app,'purchase_excel_window',None),getattr(self.app,'consumption_window',None))
        if self.busy or self.app.busy or any(window is not None and window is not self and window.busy for window in windows):
            messagebox.showinfo('Another action is running','Let the current action finish first.',parent=self.window)
            return False
        if self.app.bulk_review_target is not None:
            messagebox.showinfo('Finish checking this bill','Return the current entry to its list before changing Purchase Excel or its settings.',parent=self.window)
            return False
        return True

    def can_replace(self):
        return self.action_allowed() and (not self.items or messagebox.askyesno('Prepare a new purchase list?','Replace this preview and its check marks? Bills already saved remain in Tally.',parent=self.window))

    def clear_consumption_preview(self):
        child=getattr(self.app,'consumption_window',None)
        if child is not None and getattr(child,'owner',None) is self:
            child.dispose();self.app.consumption_window=None

    def choose_files(self):
        if not self.can_replace():return
        if self.mapping_window is not None and self.mapping_window.winfo_exists():
            self.mapping_window.lift()
            messagebox.showinfo('Finish supplier settings','Save or close the ledger settings before changing uploaded reports.',parent=self.mapping_window);return
        paths=filedialog.askopenfilenames(parent=self.window,title='Upload supplier invoices or IDS Receipt Register, with optional Consumption summary',filetypes=[('Excel workbook','*.xlsx')])
        if not paths:return
        self.start('Reading the purchase reports on this computer…',lambda:{'purchase_batch':inspect_purchase_batch(paths)})

    def choose_folder(self):
        self.choose_files()

    def choose_revenue(self):
        if self.action_allowed():messagebox.showinfo('Purchase reports',STOCK_NOTICE+' Upload the final supplier invoice register here. A GRN or purchase order alone is not a final invoice.',parent=self.window)

    def update_files_label(self):
        if self.receipts_path or self.consumption_path:
            paths=[path for path in (self.purchase_path,self.receipts_path,self.consumption_path) if path]
            self.files_label.set('Attached: '+', '.join(Path(path).name for path in paths));return
        period=self.info.get('period',{})
        dates=('  |  '+period.get('from','')+' to '+period.get('to','')) if period.get('from') else ''
        self.files_label.set((Path(self.purchase_path).name if self.purchase_path else 'No Purchase Excel selected')+dates)

    def accept_result(self,value):
        if isinstance(value,dict) and 'purchase_batch' in value:
            self.clear_consumption_preview()
            reports=value['purchase_batch']
            self.receipt_comparison=None
            self.purchase_path=reports.get('invoice',{}).get('path','');self.info=reports.get('invoice',{}).get('info',{})
            self.receipts_path=reports.get('receipts',{}).get('path','');self.receipts_info=reports.get('receipts',{}).get('info',{})
            self.consumption_path=reports.get('consumption',{}).get('path','');self.consumption_info=reports.get('consumption',{}).get('info',{})
            self.buttons[1].configure(text='2. Check purchases with Tally' if self.receipts_path else '2. Prepare purchase bills')
            self.items=[];self.render();self.update_files_label()
            if self.receipts_path:
                self.info={'format':'ids_receipts','supplier_keys':sorted({str(bill.get('supplier_name','')) for bill in self.receipts_info.get('bills',[]) if bill.get('supplier_name')},key=str.casefold)}
                self.note.set(f"Receipt Register read: {len(self.receipts_info.get('bills',[]))} supplier bills; local value {self.receipts_info.get('total','')}. "+RECEIPT_HOLD+' Choose Check purchases with Tally. Source checks shows the controls.')
            elif self.purchase_path:
                self.accept_result({'purchase_inspection':self.info,'path':self.purchase_path})
            else:self.note.set('Consumption summary attached. Match item group accounts in Ledger settings, then choose Prepare consumption.')
            if self.consumption_path:self.note.set(self.note.get()+f" Consumption: {self.consumption_info.get('month','')}, value {self.consumption_info.get('total','')}. Use Prepare consumption after checking group accounts.")
        elif isinstance(value,dict) and 'receipt_comparison' in value:
            self.receipt_comparison=value['receipt_comparison'];self.items=sorted(value.get('items',[]),key=lambda item:0 if item.status=='Ready' else 1);self.render()
            ready=sum(item.status=='Ready' for item in self.items)
            self.note.set(f'Purchase check completed. {ready} missing bills have complete inventory drafts to review. Source checks shows existing bills and differences. No Tally entries were changed.')
            self.show_source_checks()
        elif isinstance(value,dict) and 'purchase_inspection' in value:
            self.purchase_path=value['path'];self.info=value['purchase_inspection']
            self.items=[];self.render();self.update_files_label()
            summary=self.info.get('summary',{})
            text=f"Workbook read: {summary.get('rows',0)} rows, {self.info.get('bill_count',0)} supplier invoices."
            if summary.get('invoice_total'):text+=' Invoice total: '+str(summary['invoice_total'])+'.'
            if self.info.get('stock_layout'):text+=' '+STOCK_NOTICE+' Stock rows are held until the store posting method is confirmed.'
            text+=' Use Ledger settings to match supplier names and choose tax treatment, then Prepare purchase bills. No Tally data was read or changed.'
            self.note.set(text)
        else:
            super().accept_result(value)
            ready=sum(item.status=='Ready' for item in self.items)
            stock=sum(bool(item.parsed.get('inventory_required')) for item in self.items)
            text=f'{len(self.items)} purchase bill rows prepared; {ready} ready to check. Review the original invoices and save only checked bills.'
            if stock:text+=f' {stock} stock rows held. '+STOCK_NOTICE
            self.note.set(text+' Preparing this list does not read or change Tally.')

    def prepare_workbook(self):
        if self.receipts_path:
            if not self.can_replace():return
            path=self.receipts_path;info=copy.deepcopy(self.receipts_info)
            self.items=[];self.render()
            self.start('Preparing held receipt rows for checking. No Tally entries will be prepared…',lambda:receipt_review_items(path,info,self.progress,self.cancel))
            return
        if not self.purchase_path:
            if not self.action_allowed():return
            if self.consumption_path:self.show_source_checks()
            messagebox.showinfo('Purchase invoices needed','A consumption summary cannot create purchase or department expense entries. Upload final supplier invoices or the IDS Receipt Register.',parent=self.window);return
        if not self.can_replace():return
        if self.mapping_window is not None and self.mapping_window.winfo_exists():
            self.mapping_window.lift()
            messagebox.showinfo('Save settings first','Save your purchase settings before preparing the bill list.',parent=self.mapping_window);return
        profile=copy.deepcopy(self.profile);mappings=copy.deepcopy(self.mappings);path=self.purchase_path
        # The user is moving to store-first purchases. Historical supplier
        # patterns may be department expenses and must not select the ledger.
        profile.setdefault('defaults',{}).setdefault('Purchase',{})['party']={}
        self.items=[];self.render()
        self.start('Preparing purchase bills. Tally will only be contacted when saving checked bills…',lambda:prepare_purchases(path,profile,mappings,on_progress=self.progress,cancel_event=self.cancel))

    def compare_tally(self):
        if self.receipts_path:
            if not self.can_replace():return
            if self.mapping_window is not None and self.mapping_window.winfo_exists():
                self.mapping_window.lift()
                messagebox.showinfo('Save supplier matches first','Save the supplier matches before checking purchases.',parent=self.mapping_window);return
            info=copy.deepcopy(self.receipts_info);profile=copy.deepcopy(self.profile);mappings=copy.deepcopy(self.mappings)
            path=self.receipts_path;port=self.app.vars['port'].get();period=info.get('period',{})
            if not period.get('from') or not period.get('to'):
                messagebox.showinfo('Check receipt dates','A complete receipt date range is required before reading Tally.',parent=self.window);return
            self.items=[];self.render();self.receipt_comparison=None
            def job():
                from tally_client import TallyClient
                from purchase_reconciliation import compare_receipts
                from inventory_import import prepare_receipt_purchases
                client=TallyClient(port)
                if profile['company'] not in client.companies():raise ValueError('Open the exact target company in Tally first: '+profile['company'])
                snapshot=client.purchase_snapshot(profile['company'],period['from'],period['to'])
                report=compare_receipts(info,profile,snapshot,mappings)
                items=prepare_receipt_purchases(info,profile,mappings)
                apply_receipt_comparison_status(items,report)
                return {'receipt_comparison':report,'items':items}
            self.start('Reading Tally purchases to compare with receipt local values. No entries will be changed…',job)
            return
        # Purchase has no reconciliation reader yet. Its toolbar is labelled
        # Prepare purchase bills; do not claim that this action checks live Tally.
        self.prepare_workbook()

    def configure_mappings(self):
        if not self.action_allowed():return
        if not self.purchase_path and not self.receipts_path and not self.consumption_path:
            messagebox.showinfo('Upload Purchase Excel','Upload the final supplier invoice workbook first.',parent=self.window);return
        if self.mapping_window is not None and self.mapping_window.winfo_exists():self.mapping_window.lift();return
        self.mapping_window=window=tk.Toplevel(self.window)
        window.title('Purchase Excel - Ledger settings')
        window.geometry('940x710');window.minsize(800,600)
        outer=ttk.Frame(window,padding=16);outer.pack(fill='both',expand=True)
        ttk.Label(outer,text='Purchase settings',style='Title.TLabel').pack(anchor='w')
        ttk.Label(outer,text='Choose existing Tally ledgers. The Receipt Register groups its item rows into supplier bills automatically.',wraplength=880).pack(anchor='w',pady=(4,10))
        form=ttk.Frame(outer);form.pack(fill='x');form.columnconfigure(1,weight=1)
        self.ledger_var=tk.StringVar(value=self.mappings.get('purchase_ledger',''))
        choices=['']+self.profile.get('ledgers',[])
        self.mode_var=tk.StringVar(value=MODE_LABELS.get(self.mappings.get('purchase_mode',''),MODE_LABELS['']))
        self.receipt_total_var=tk.BooleanVar(value=self.mappings.get('receipt_final_total_confirmed') is True)
        if self.receipts_path:
            ttk.Label(form,text='Match suppliers and item groups below. Confirm the displayed GRR total is the final supplier bill total before preparing store purchases.',wraplength=880).grid(row=0,column=0,columnspan=2,sticky='w',pady=5)
            ttk.Checkbutton(form,text='The Receipt Register GRR total is the final supplier invoice amount.',variable=self.receipt_total_var).grid(row=1,column=0,columnspan=2,sticky='w',pady=5)
        elif self.purchase_path:
            ttk.Label(form,text='Default purchase / store ledger').grid(row=0,column=0,sticky='w',padx=(0,12),pady=5)
            ttk.Combobox(form,textvariable=self.ledger_var,values=choices,width=50).grid(row=0,column=1,sticky='ew',pady=5)
            ttk.Label(form,text='Tax treatment').grid(row=1,column=0,sticky='w',padx=(0,12),pady=5)
            ttk.Combobox(form,textvariable=self.mode_var,values=list(MODE_LABELS.values()),state='readonly',width=55).grid(row=1,column=1,sticky='ew',pady=5)
        ttk.Label(outer,text='Receipt item values go to inventory ledgers. Consumption transfers each item group from inventory to its expense ledger. No department split is required. Old department expense defaults are not reused.',wraplength=880,style='Sub.TLabel').pack(anchor='w',pady=(6,10))
        notebook=ttk.Notebook(outer);notebook.pack(fill='both',expand=True)
        self.mapping_vars={}
        tabs=[('Suppliers','supplier_aliases',self.info.get('supplier_keys',[])),('Purchase categories','purchase_ledgers',self.info.get('ledger_keys',[])),('Separate input GST','purchase_tax_ledgers',self.info.get('tax_heads',[]))]
        if self.receipts_path or not self.purchase_path:tabs=tabs[:1]
        for title,category,keys in tabs:
            frame=ttk.Frame(notebook);notebook.add(frame,text=title)
            canvas=tk.Canvas(frame,highlightthickness=0,bg='#f4f7fa')
            scroll=ttk.Scrollbar(frame,orient='vertical',command=canvas.yview)
            body=ttk.Frame(canvas,padding=8);inner=canvas.create_window((0,0),window=body,anchor='nw')
            body.bind('<Configure>',lambda _,c=canvas:c.configure(scrollregion=c.bbox('all')))
            canvas.bind('<Configure>',lambda event,c=canvas,i=inner:c.itemconfigure(i,width=event.width))
            canvas.configure(yscrollcommand=scroll.set);scroll.pack(side='right',fill='y');canvas.pack(fill='both',expand=True)
            body.columnconfigure(1,weight=1)
            if not keys:ttk.Label(body,text='No matches needed in this section.').grid(row=0,column=0,sticky='w')
            for row,key in enumerate(keys):
                ttk.Label(body,text=str(key),wraplength=380).grid(row=row,column=0,sticky='w',padx=(0,12),pady=5)
                value=self.mappings.get(category,{}).get(key,'')
                var=tk.StringVar(value=value)
                ttk.Combobox(body,textvariable=var,values=choices,width=42).grid(row=row,column=1,sticky='ew',pady=5)
                self.mapping_vars[(category,key)]=var
        if self.receipts_path or self.consumption_path:
            groups=self.source_group_codes()
            group_frame=ttk.Frame(notebook,padding=10);notebook.add(group_frame,text='Item group accounts')
            canvas=tk.Canvas(group_frame,highlightthickness=0,bg='#f4f7fa');scroll=ttk.Scrollbar(group_frame,command=canvas.yview)
            body=ttk.Frame(canvas);inner=canvas.create_window((0,0),window=body,anchor='nw')
            body.bind('<Configure>',lambda _,c=canvas:c.configure(scrollregion=c.bbox('all')))
            canvas.bind('<Configure>',lambda event,c=canvas,i=inner:c.itemconfigure(i,width=event.width))
            canvas.configure(yscrollcommand=scroll.set);scroll.pack(side='right',fill='y');canvas.pack(fill='both',expand=True)
            for col,label in enumerate(('Item group','Tally inventory ledger','Tally consumption expense')):ttk.Label(body,text=label,font=('Segoe UI',10,'bold')).grid(row=0,column=col,sticky='w',padx=5,pady=5)
            for row,code in enumerate(groups,1):
                label=next((group.get('group',code) for group in self.consumption_info.get('groups',[]) if str(group.get('group','')).startswith(code)),code)
                ttk.Label(body,text=label,wraplength=220).grid(row=row,column=0,sticky='w',padx=5,pady=5)
                for col,category in enumerate(('inventory_groups','consumption_expenses'),1):
                    var=tk.StringVar(value=self.mappings.get(category,{}).get(code,''))
                    options=['']+self.profile['inventory_ledgers'] if category=='inventory_groups' and self.profile.get('inventory_ledgers') else choices
                    ttk.Combobox(body,textvariable=var,values=options,width=35).grid(row=row,column=col,sticky='ew',padx=5,pady=5)
                    self.mapping_vars[(category,code)]=var
        ttk.Label(outer,text=STOCK_NOTICE,foreground='#925000',wraplength=880).pack(anchor='w',pady=(10,4))
        ttk.Button(outer,text='Save settings',style='Accent.TButton',command=self.apply_mappings).pack(anchor='e')

    def apply_mappings(self):
        if not self.action_allowed():return
        revised=copy.deepcopy(self.mappings)
        if self.purchase_path:revised['purchase_ledger']=self.ledger_var.get().strip()
        mode=next((key for key,label in MODE_LABELS.items() if label==self.mode_var.get()),None)
        if mode is None:
            messagebox.showerror('Choose tax treatment','Choose one of the listed tax treatments.',parent=self.mapping_window);return
        if self.purchase_path:revised['purchase_mode']=mode
        if self.receipts_path:revised['receipt_final_total_confirmed']=self.receipt_total_var.get()
        for (category,key),var in self.mapping_vars.items():revised.setdefault(category,{})[key]=var.get().strip()
        values=[revised.get('purchase_ledger','')]+[value for category in ('supplier_aliases','purchase_ledgers','purchase_tax_ledgers','inventory_groups','consumption_expenses') for value in revised.get(category,{}).values()]
        unknown=next((value for value in values if value and value not in self.profile.get('ledgers',[])),None)
        if unknown:
            messagebox.showerror('Choose an existing ledger','Tally ledger not found: '+unknown,parent=self.mapping_window);return
        if revised!=self.mappings and not self.can_replace():return
        self.mappings=revised;saved=self.save_mappings()
        self.clear_consumption_preview()
        self.items=[];self.render();self.receipt_comparison=None
        self.mapping_window.destroy();self.mapping_window=None
        action='Check purchases with Tally' if self.receipts_path else 'Prepare purchase bills'
        self.note.set(('Purchase settings saved for this company.' if saved else 'Purchase settings applied for this session; they could not be remembered.')+' Choose '+action+'. No Tally entries have been created.')

    def edit_selected(self):
        if not self.action_allowed():return
        selected=self.selected_items()
        if any(item.parsed.get('inventory_required') for item in selected):
            messagebox.showinfo('Stock setup needed',STOCK_NOTICE+' These rows cannot be changed into expense-only entries here.',parent=self.window);return
        super().edit_selected()

    def mark_selected(self):
        if self.action_allowed():super().mark_selected()

    def source_group_codes(self):
        from inventory_import import item_group_code
        codes=set()
        for bill in self.receipts_info.get('bills',[]):
            for item in bill.get('items',[]):
                code=item_group_code(item.get('item_code',''))
                if code:codes.add(code)
        for group in self.consumption_info.get('groups',[]):
            code=item_group_code(group.get('group',''))
            if code:codes.add(code)
        for row in self.consumption_info.get('rows',[]):
            code=item_group_code(row.get('group') or row.get('item_code',''))
            if code:codes.add(code)
        return sorted(codes)

    def open_consumption(self):
        if not self.action_allowed():return
        if not self.consumption_path:
            messagebox.showinfo('Attach Consumption Excel','Upload the IDS Consumption summary with the purchase reports first.',parent=self.window);return
        if self.mapping_window is not None and self.mapping_window.winfo_exists():
            self.mapping_window.lift();messagebox.showinfo('Save group accounts first','Save the inventory and consumption expense ledger matches first.',parent=self.mapping_window);return
        child=getattr(self.app,'consumption_window',None)
        if child is not None and child.window.winfo_exists() and child.owner is not self:
            child.dispose();child=None
        if child is None or not child.window.winfo_exists():
            child=ConsumptionReviewWindow(self);self.app.consumption_window=child
        child.show();child.choose_files()

    def show_source_checks(self):
        """Display report controls and traceability without editable amounts."""
        if self.source_window is not None and self.source_window.winfo_exists():self.source_window.destroy()
        self.source_window=window=tk.Toplevel(self.window)
        window.title('Purchase Excel - Source checks');window.geometry('950x700')
        outer=ttk.Frame(window,padding=16);outer.pack(fill='both',expand=True)
        ttk.Label(outer,text='Source report checks',style='Title.TLabel').pack(anchor='w')
        lines=['Read-only source checks. These reports do not create vouchers.','']
        if self.receipt_comparison is not None:
            report=self.receipt_comparison
            lines+=['RECEIPT GRR VALUES VERSUS TALLY PURCHASES','The comparison basis is receipt GRR value versus Tally invoice/party total. Ledger settings records whether you confirmed this as the final supplier invoice amount.',json.dumps(report.get('summary',{}),ensure_ascii=False,indent=2,default=str),'Bill | Date | Supplier | Receipt GRR value | Tally gross | Difference | Status']
            for row in report.get('rows',[]):
                lines.append(' | '.join(str(row.get(key,'') or '') for key in ('bill_number','bill_date','supplier_name','local_value','tally_gross','difference','status')))
                if row.get('reasons'):lines.append('  '+'; '.join(str(reason) for reason in row['reasons']))
            lines+=['Notes:',json.dumps(report.get('notes',[]),ensure_ascii=False,indent=2,default=str),'']
        if self.receipts_path:
            info=self.receipts_info
            period=info.get('period',{})
            lines+=['RECEIPT REGISTER',Path(self.receipts_path).name,'Receipt dates: '+str(period.get('from',''))+' to '+str(period.get('to','')),f"Supplier bills: {len(info.get('bills',[]))}",f"Receipt total: {info.get('total','')}",f"Item, supplier and grand controls agree: {info.get('valid',False)}",'Final bill total confirmed: '+str(self.mappings.get('receipt_final_total_confirmed') is True)]
            lines.extend(str(error) for error in info.get('errors',[]))
            lines+=['Printed round-off notes are retained separately. Source item values are not replaced by rounded rate calculations.','']
        if self.consumption_path:
            info=self.consumption_info
            lines+=['CONSUMPTION SUMMARY',Path(self.consumption_path).name,'Month: '+str(info.get('month','')),'Value total: '+str(info.get('total','')),'Control totals agree: '+str(info.get('valid',False)),'Enter the confirmed cutoff when preparing consumption. Each item group transfers inventory to its mapped expense ledger; no department split is used.','Group | Source value | Control agrees']
            lines.extend(str(group.get('group',''))+' | '+str(group.get('declared_total',''))+' | '+str(group.get('valid',False)) for group in info.get('groups',[]))
            lines.extend(str(error) for error in info.get('errors',[]));lines.append('')
        if not self.receipts_path and not self.consumption_path:
            lines+=['Final supplier invoice workbook: '+(Path(self.purchase_path).name if self.purchase_path else 'not selected'),json.dumps(self.info.get('summary',{}),ensure_ascii=False,indent=2,default=str)]
        text=tk.Text(outer,wrap='word',font=('Consolas',10),bg='white',relief='flat',padx=10,pady=10)
        scroll=ttk.Scrollbar(outer,command=text.yview);text.configure(yscrollcommand=scroll.set)
        scroll.pack(side='right',fill='y');text.pack(fill='both',expand=True,pady=10)
        text.insert('1.0','\n'.join(lines));text.configure(state='disabled')
        ttk.Button(outer,text='Close',command=window.destroy).pack(anchor='e')

    def dispose(self):
        child=getattr(self.app,'consumption_window',None)
        if child is not None and getattr(child,'owner',None) is self:
            child.dispose();self.app.consumption_window=None
        if self.mapping_window is not None and self.mapping_window.winfo_exists():self.mapping_window.destroy()
        if self.source_window is not None and self.source_window.winfo_exists():self.source_window.destroy()
        super().dispose()


class ConsumptionReviewWindow(BulkWindow):
    """A separate Journal queue; it never uses the supplier bill editor."""
    def __init__(self,owner):
        self.owner=owner
        self.files_label=tk.StringVar(value='Choose the confirmed last date included in the consumption report.')
        super().__init__(owner.app,kind='Journal',excel=True)
        self.window.title('BillBridge - Consumption by item group')
        self.buttons[0].configure(text='Confirm report cutoff')
        self.check_button.configure(text='Prepare consumption')
        self.table.heading('number',text='Monthly reference')
        self.table.heading('party',text='Accounting entry')
        self.note.set('Expense debit / inventory credit by item group. Review the cutoff, mappings and prior stock adjustments before saving.')

    def choose_files(self):
        if self.busy or not self.owner.action_allowed():return
        if self.items and not messagebox.askyesno('Replace consumption preview?','Replace the current consumption preview and its check mark? Saved entries remain in Tally.',parent=self.window):return
        month=self.owner.consumption_info.get('month','')
        cutoff=simpledialog.askstring('Confirm consumption cutoff',f'Report month: {month}\nWhat is the last date included in this report?\nUse YYYY-MM-DD. This date becomes the Journal date.',parent=self.window)
        if cutoff is None:return
        from inventory_import import prepare_consumption
        item=prepare_consumption(copy.deepcopy(self.owner.consumption_info),copy.deepcopy(self.profile),copy.deepcopy(self.owner.mappings),cutoff.strip())
        self.items=[item];self.render()
        self.files_label.set('Source: '+Path(self.owner.consumption_path).name+'   Confirmed cutoff: '+cutoff.strip())
        self.table.selection_set(item.id);self.selected_details()
        self.note.set(item.message)

    def compare_tally(self):self.choose_files()
    def choose_folder(self):self.choose_files()
    def configure_mappings(self):
        if self.busy:return
        self.owner.show();self.owner.configure_mappings()

    def edit_selected(self):
        if self.busy:return
        items=self.selected_items()
        if not items:return
        lines=[items[0].message,'']
        for entry in items[0].draft.get('entries',[]):
            lines.append(entry['ledger']+'   Dr '+(entry.get('debit') or '0.00')+'   Cr '+(entry.get('credit') or '0.00'))
        messagebox.showinfo('Consumption accounting lines','\n'.join(lines),parent=self.window)

    def selected_details(self):
        selected=self.selected_items()
        if not selected:return
        item=selected[0]
        lines=[f"{item.draft.get('period_from','')} through {item.draft.get('period_to','')}: {item.message}"]
        for entry in item.draft.get('entries',[]):lines.append(entry['ledger']+'   Dr '+(entry.get('debit') or '0.00')+'   Cr '+(entry.get('credit') or '0.00'))
        if len(lines)>5:lines=lines[:5]+['Use Edit / check one bill to see every accounting line.']
        self.detail.set('\n'.join(lines))

    def mark_selected(self):
        if self.busy or not self.owner.action_allowed():return
        items=[item for item in self.selected_items() if item.status=='Ready' and item.draft]
        if not items:
            messagebox.showinfo('Check group accounts first','Select the ready consumption entry after its cutoff and item group accounts are complete.',parent=self.window);return
        draft=items[0].draft
        if not messagebox.askyesno('Confirm stock method and report period',f"Period: {draft['period_from']} to {draft['period_to']}\nConsumption value: {draft['total']}\n\nHave you checked the source, cutoff and every item-group account, and confirmed these costs are not already expensed through purchases or opening/closing stock adjustments?\n\nThis monthly reference can be saved once. A revised export needs a separate Tally review.",parent=self.window):return
        try:
            for item in items:approve_item(item,item.draft,self.profile)
        except ValueError as error:messagebox.showerror('Consumption needs correction',str(error),parent=self.window)
        self.render()
