"""BillBridge: local bill OCR, accounting review, and explicit Tally save."""
from __future__ import annotations

import json
import queue
import sys
import threading
import traceback
import tkinter as tk
from decimal import Decimal, InvalidOperation
from pathlib import Path
from datetime import datetime
from tkinter import filedialog, messagebox, ttk

from core import build_xml, learn_profile, parse_bill_text, validate_draft
from tally_client import TallyClient

RESOURCE = Path(__file__).resolve().parent
BASE = Path(sys.executable).resolve().parent if getattr(sys,'frozen',False) else RESOURCE
DATA = BASE / 'user_data'
VERSION = '0.11.133-community.1'


class BillBridgeApp:
    def __init__(self, root, autoload=True):
        self.root = root
        self.root.report_callback_exception=self.report_callback_error
        self.profile = {}
        self.scanned = {}
        self.source_file = ''
        self.last_suggested_party = ''
        self.last_entry_date = ''
        self.bulk_window = None
        self.excel_window = None
        self.purchase_excel_window = None
        self.consumption_window = None
        self.bulk_review_target = None
        self.bulk_review_callback = None
        self.busy = False
        self.events = queue.Queue()
        self.job_done = None
        self.job_error = None
        self.root.title(f'BillBridge {VERSION} | IDS to Tally')
        width=min(1280,max(800,root.winfo_screenwidth()-48))
        height=min(865,max(580,root.winfo_screenheight()-90))
        self.root.geometry(f'{width}x{height}')
        self.root.minsize(min(width,960),min(height,660))
        self.style = ttk.Style(root)
        self.style.theme_use('clam')
        self.style.configure('.', font=('Segoe UI', 10))
        self.style.configure('TFrame', background='#f4f7fa')
        self.style.configure('TLabel', background='#f4f7fa', foreground='#182a3a')
        self.style.configure('Title.TLabel', font=('Segoe UI', 16, 'bold'))
        self.style.configure('Sub.TLabel', foreground='#526676')
        self.style.configure('TButton', padding=(9,5),background='#ffffff',bordercolor='#c8d6df',
                             lightcolor='#ffffff',darkcolor='#ffffff',foreground='#18384b',focuscolor='#14746f')
        self.style.map('TButton',background=[('disabled','#eff3f6'),('pressed','#d6e7ec'),('active','#e7f3f4')],
                       foreground=[('disabled','#728393')])
        self.style.configure('TCheckbutton',background='#f4f7fa',foreground='#203646',padding=(2,3))
        self.style.configure('TMenubutton',background='#e5eff3',foreground='#173e52',padding=(9,5))
        self.style.configure('Header.TFrame',background='#163448')
        self.style.configure('Brand.TLabel',background='#163448',foreground='white',font=('Segoe UI',14,'bold'))
        self.style.configure('Company.TLabel',background='#163448',foreground='#deebf2',font=('Segoe UI',10))
        self.style.configure('Header.TButton',background='#22485e',foreground='white',
                             bordercolor='#426479',lightcolor='#22485e',darkcolor='#22485e')
        self.style.map('Header.TButton',background=[('active','#30607c')])
        self.style.configure('TButton',anchor='center')
        self.style.configure('Accent.TButton', background='#066d68', foreground='white',
                             bordercolor='#066d68',lightcolor='#066d68',darkcolor='#066d68')
        self.style.map('Accent.TButton',foreground=[('disabled','#f4f7fa')])
        self.style.map('Accent.TButton', background=[('disabled','#819c9f'),('active','#055a56')])
        self.style.configure('Treeview', rowheight=29, font=('Segoe UI', 10))
        self.style.configure('Treeview.Heading', font=('Segoe UI', 10, 'bold'))
        self.style.configure('TNotebook',background='#f4f7fa',borderwidth=0)
        self.style.configure('TNotebook.Tab',padding=(11,7),background='#e6edf2',font=('Segoe UI',10))
        self.style.configure('Main.TNotebook.Tab',padding=(17,9),font=('Segoe UI',10,'bold'))
        self.style.map('Main.TNotebook.Tab',background=[('selected','#066d68'),('active','#d8e8ec')],
                       foreground=[('selected','#ffffff'),('!selected','#17384c')])
        self.style.map('TNotebook.Tab',background=[('selected','#ffffff'),('active','#e1eeed')],foreground=[('selected','#086d68')])
        self.style.configure('TLabelframe',background='#f4f7fa',bordercolor='#d4dfe5')
        self.style.configure('TLabelframe.Label',background='#f4f7fa',foreground='#425866',font=('Segoe UI',10,'bold'))
        self.style.configure('TEntry',padding=5,fieldbackground='#ffffff')
        self.style.configure('TCombobox',padding=5)
        self.style.configure('Treeview',background='#ffffff',fieldbackground='#ffffff',borderwidth=0)
        self.style.map('Treeview',background=[('selected','#d8eeeb')],foreground=[('selected','#143c3a')])
        self.style.configure('Treeview.Heading',background='#e7eef2',foreground='#344e5d',padding=(8,7))
        self.vars = {key: tk.StringVar() for key in ('date','reference_date','reference','party','ledger','total','narration','voucher_number','party_gstin','place_of_supply','gst_registration_type','port','kind','view')}
        self.vars['kind'].set('Purchase')
        self.vars['port'].set('9000')
        self.vars['view'].set('Invoice Voucher View')
        self.checked = tk.BooleanVar(value=False)
        self.company_label = tk.StringVar(value='Choose Settings → Load Tally profile to start')
        self.status = tk.StringVar(value='Ready. No entries are saved automatically.')
        self.balance_label = tk.StringVar(value='Debit 0.00    Credit 0.00    Difference 0.00')
        self.notice = tk.StringVar(value='1  Attach Excel    2  Check against Tally    3  Save checked entries')
        self._build()
        from settings_ui import SettingsWorkspace
        self.settings=SettingsWorkspace(self.main_tabs,self,DATA,VERSION,autoload=autoload)
        self.main_tabs.add(self.settings,text='Settings')
        self.extra_tabs=(self.photo_tab,self.stock_opening)
        for page,label in zip(self.extra_tabs,('Bill entry / photo / PDF','Opening stock')):
            self.main_tabs.add(page,text=label)
            self.main_tabs.hide(page)
            self.utilities.add_command(label=label,command=lambda page=page:self.show_workspace(page))
        self.main_tabs.bind('<<NotebookTabChanged>>',self.hide_inactive_tools,add='+')
        self.utilities.add_separator()
        self.utilities.add_command(label='Sales Excel import',command=self.open_sales_excel)
        self.utilities.add_command(label='Supplier invoice Excel',command=self.monthly.open_purchase)
        self.utilities.add_separator()
        self.utilities.add_command(label='How to use BillBridge',command=self.monthly.help)
        for key,var in self.vars.items():
            var.trace_add('write', lambda *_,field=key: self.header_changed(field))
        self.root.protocol('WM_DELETE_WINDOW',self.close)
        self.poll_id=self.root.after(100, self._drain)
        candidates = [DATA / 'profile.json', BASE / 'TallyBillBridge-private-profile.json', BASE.parent / 'TallyBillBridge-private-profile.json'] if autoload else []
        for path in candidates:
            if path.exists():
                try:
                    self.load_profile(json.loads(path.read_text(encoding='utf-8-sig')))
                    break
                except Exception as exc:
                    self.record_error(type(exc),exc,exc.__traceback__)
                    self.status.set('Could not load '+path.name+'. Choose your company profile again. See Error / activity log for details.')
                    break

        if autoload:
            from settings_ui import SECTIONS
            self.main_tabs.select(SECTIONS.index(self.preferences['start']))

    def _build(self):
        header=ttk.Frame(self.root,style='Header.TFrame',padding=(14,6))
        header.pack(fill='x')
        ttk.Label(header,text='BillBridge',style='Brand.TLabel').pack(side='left')
        tools=ttk.Menubutton(header,text='Tools')
        tools.pack(side='right')
        self.utilities=tk.Menu(tools,tearoff=False)
        tools.configure(menu=self.utilities)
        self.activity_button=ttk.Button(header,text='Activity log',command=self.open_error_log,style='Header.TButton')
        self.activity_button.pack(side='right',padx=9)
        ttk.Label(header,textvariable=self.company_label,style='Company.TLabel',anchor='w').pack(side='left',fill='x',expand=True,padx=18)
        self.main_tabs=ttk.Notebook(self.root,style='Main.TNotebook')
        self.main_tabs.pack(fill='both',expand=True)
        monthly_tab=ttk.Frame(self.main_tabs)
        photo_tab=ttk.Frame(self.main_tabs)
        self.main_tabs.add(monthly_tab,text='Sales & collections')
        self.photo_tab=photo_tab
        from monthly_ui import MonthlyWorkspace
        self.monthly=MonthlyWorkspace(monthly_tab,self)
        self.monthly.pack(fill='both',expand=True)
        from opening_stock_ui import OpeningStockWorkspace
        self.stock_opening=OpeningStockWorkspace(self.main_tabs,self)
        from stock_workflow_ui import StockWorkspace
        self.stock_workflow=StockWorkspace(self.main_tabs,self)
        self.main_tabs.add(self.stock_workflow,text='Purchases & consumption')
        from consumption_reports_ui import ConsumptionReportsWorkspace
        self.consumption_reports=ConsumptionReportsWorkspace(self.main_tabs,self)
        self.main_tabs.add(self.consumption_reports,text='Reports')
        outer=ttk.Frame(photo_tab,padding=18)
        outer.pack(fill='both',expand=True)
        top=ttk.Frame(outer)
        top.pack(fill='x')
        ttk.Label(top,text='Bill entry',style='Title.TLabel').pack(side='left')
        ttk.Button(top,text='More options',command=self.show_options).pack(side='right')
        step=ttk.Frame(outer)
        step.pack(fill='x',pady=(10,0))
        ttk.Button(step,text='Attach purchase photo / PDF',style='Accent.TButton',command=self.open_purchase_bill).pack(side='left')
        ttk.Button(step,text='Import several bills',command=self.open_purchase_bulk).pack(side='left',padx=8)
        ttk.Button(step,text='View original file',command=self.view_original).pack(side='left')
        ttk.Button(step,text='New bill',command=self.clear).pack(side='right')
        self.source_label=tk.StringVar(value='Attach a supplier bill or enter its details below. Use More options for GST and accounting lines.')
        ttk.Label(outer,textvariable=self.source_label,style='Sub.TLabel').pack(anchor='w',pady=(5,10))

        details=ttk.LabelFrame(outer,text='  Bill details  ',padding=12)
        details.pack(fill='x')
        details.columnconfigure(1,weight=1)
        details.columnconfigure(3,weight=1)
        self.party_box=self.ledger_box=None
        basic=[('Bill number','reference',0,0),('Bill date','date',0,2),('Supplier / customer','party',1,0),('Total amount','total',1,2),('Category in Tally','ledger',2,0),('Short description','narration',2,2)]
        for label,key,row,col in basic:
            ttk.Label(details,text=label).grid(row=row,column=col,sticky='w',padx=(0,12),pady=6)
            if key in ('party','ledger'):
                widget=ttk.Combobox(details,textvariable=self.vars[key],width=31)
                if key=='party':
                    self.party_box=widget
                    widget.bind('<<ComboboxSelected>>',lambda _:self.party_selected())
                    widget.bind('<FocusOut>',lambda _:self.party_focus_out())
                else:
                    self.ledger_box=widget
                    widget.bind('<<ComboboxSelected>>',lambda _:self.auto_prepare())
            else:
                widget=ttk.Entry(details,textvariable=self.vars[key],width=29)
                if key=='total':widget.bind('<FocusOut>',lambda _:self.auto_prepare())
            widget.grid(row=row,column=col+1,sticky='ew',padx=(0,18),pady=6)
        ttk.Label(details,text='Bill date format: YYYY-MM-DD. Check the amount against the original.',style='Sub.TLabel').grid(row=3,column=0,columnspan=4,sticky='w',pady=(4,0))

        review=ttk.LabelFrame(outer,text='  Review and save  ',padding=10)
        review.pack(fill='both',expand=True,pady=(12,8))
        self.summary=tk.StringVar(value='Your Tally entry will appear here after the bill is read.')
        ttk.Label(review,textvariable=self.summary,wraplength=1000,justify='left',font=('Segoe UI',10)).pack(anchor='nw',fill='both',expand=True)
        self.attention=tk.StringVar(value='')
        self.attention_label=ttk.Label(review,textvariable=self.attention,wraplength=930,foreground='#925000')
        self.attention_label.pack(anchor='w',pady=(8,3))
        ttk.Checkbutton(review,text='I checked this against my bill.',variable=self.checked).pack(anchor='w',pady=(8,8))
        buttons=ttk.Frame(review)
        buttons.pack(fill='x')
        self.save_button=ttk.Button(buttons,text='Save to Tally',style='Accent.TButton',command=self.save)
        self.save_button.pack(side='right')
        self.bulk_return_button=ttk.Button(buttons,text='Return checked entry to list',style='Accent.TButton',command=self.return_bulk_review)
        self.bulk_cancel_button=ttk.Button(buttons,text='Return without checking',command=self.clear)
        ttk.Label(outer,textvariable=self.status,style='Sub.TLabel',wraplength=930).pack(anchor='w',pady=(3,0))

        self.options_window=tk.Toplevel(self.root)
        self.options_window.title('BillBridge - More options')
        self.options_window.geometry('1120x760')
        self.options_window.minsize(950,650)
        self.options_window.protocol('WM_DELETE_WINDOW',self.options_window.withdraw)
        self.options_window.withdraw()
        advanced=ttk.Frame(self.options_window,padding=18)
        advanced.pack(fill='both',expand=True)
        settings=ttk.Frame(advanced)
        settings.pack(fill='x')
        ttk.Label(settings,text='GST and accounting lines',style='Title.TLabel').pack(side='left')
        ttk.Button(settings,text='Export XML',command=self.export).pack(side='right')
        form=ttk.Frame(advanced)
        form.pack(fill='x',pady=10)
        for col in (1,3,5):form.columnconfigure(col,weight=1)
        specs=[('Invoice date','reference_date',0,0),('Tally voucher no.','voucher_number',0,2),('Entry format','view',0,4),('Party GSTIN','party_gstin',1,0),('Place of supply','place_of_supply',1,2),('GST registration','gst_registration_type',1,4)]
        for label,key,row,col in specs:
            ttk.Label(form,text=label).grid(row=row,column=col,sticky='w',padx=(0,7),pady=5)
            if key in ('view','gst_registration_type'):
                values=['Invoice Voucher View','Accounting Voucher View'] if key=='view' else ['','Regular','Composition','Unregistered/Consumer','e-Commerce Operator']
                widget=ttk.Combobox(form,textvariable=self.vars[key],values=values,state='readonly',width=21)
            else:widget=ttk.Entry(form,textvariable=self.vars[key],width=21)
            widget.grid(row=row,column=col+1,sticky='ew',padx=(0,14),pady=5)
        panes=ttk.Panedwindow(advanced,orient='horizontal')
        panes.pack(fill='both',expand=True,pady=10)
        left,right=ttk.Frame(panes),ttk.Frame(panes)
        panes.add(left,weight=2);panes.add(right,weight=3)
        ttk.Label(left,text='Text from the bill',font=('Segoe UI',11,'bold')).pack(anchor='w')
        self.ocr_text=tk.Text(left,wrap='word',font=('Consolas',10),bg='white',fg='#233746',relief='flat',padx=10,pady=10)
        self.ocr_text.pack(fill='both',expand=True,pady=7)
        ttk.Button(left,text='Read pasted text',command=self.read_paste).pack(anchor='w')
        ttk.Label(right,text='Accounting lines',font=('Segoe UI',11,'bold')).pack(anchor='w')
        ttk.Button(right,text='Prepare lines again',command=self.prepare_lines).pack(anchor='w',pady=7)
        self.lines=ttk.Treeview(right,columns=('ledger','debit','credit','is_party'),show='headings',selectmode='browse',height=7)
        for name,width in [('ledger',230),('debit',85),('credit',85),('is_party',65)]:
            self.lines.heading(name,text='Party' if name=='is_party' else name.title())
            self.lines.column(name,width=width,minwidth=55,anchor='w' if name=='ledger' else 'e')
        self.lines.pack(fill='both',expand=True)
        self.lines.bind('<<TreeviewSelect>>',self.select_line)
        ttk.Label(right,textvariable=self.balance_label,font=('Segoe UI',10,'bold')).pack(anchor='e',pady=8)
        edit=ttk.Frame(right)
        edit.pack(fill='x')
        edit.columnconfigure(0,weight=1)
        self.edit_ledger=ttk.Combobox(edit,width=26)
        self.edit_ledger.grid(row=0,column=0,sticky='ew',padx=(0,6))
        self.edit_debit=ttk.Entry(edit,width=11);self.edit_debit.grid(row=0,column=1,padx=3)
        self.edit_credit=ttk.Entry(edit,width=11);self.edit_credit.grid(row=0,column=2,padx=3)
        for col,label in enumerate(('Ledger','Debit','Credit')):ttk.Label(edit,text=label).grid(row=1,column=col,sticky='w')
        self.edit_is_party=tk.BooleanVar(value=False)
        ttk.Checkbutton(edit,text='Party, settlement or advance',variable=self.edit_is_party).grid(row=2,column=0,columnspan=3,sticky='w',pady=7)
        actions=ttk.Frame(right);actions.pack(fill='x')
        ttk.Button(actions,text='Add',command=lambda:self.edit_line(False)).pack(side='left')
        ttk.Button(actions,text='Update',command=lambda:self.edit_line(True)).pack(side='left',padx=6)
        ttk.Button(actions,text='Remove',command=self.remove_line).pack(side='left')
        ttk.Button(advanced,text='Done - back to bill',style='Accent.TButton',command=self.options_window.withdraw).pack(anchor='e',pady=(5,0))

    def show_workspace(self,page):
        if self.busy:return
        self.main_tabs.tab(page,state='normal')
        self.main_tabs.select(page)

    def hide_inactive_tools(self,_event=None):
        # Keep widget state and in-progress reviews even when a secondary tab is hidden.
        active=self.main_tabs.select()
        for page in self.extra_tabs:
            if str(page)!=active and self.main_tabs.tab(page,'state')!='hidden':
                self.main_tabs.hide(page)

    def connection_settings(self):
        self.show_workspace(self.settings)
        self.settings.port_entry.focus_set()

    def show_options(self):
        if self.busy:return
        self.options_window.deiconify()
        self.options_window.lift()

    def import_is_busy(self):
        return any(window is not None and window.busy for window in (self.bulk_window,self.excel_window,self.purchase_excel_window,self.consumption_window))

    def can_start_import(self):
        if self.busy:return False
        if self.import_is_busy():
            messagebox.showinfo('Import is running','Let the current import action finish first.');return False
        if self.bulk_review_target is not None:
            messagebox.showinfo('Finish checking this entry','Return this checked entry to its list first. Choose New bill to cancel its current check.');return False
        if not self.profile:
            messagebox.showinfo('Load profile','Load your Tally profile first.');return False
        return True

    def purchase_input(self):
        if not self.can_start_import():return False
        if self.vars['kind'].get()!='Purchase':
            self.clear()
            self.vars['kind'].set('Purchase')
            self.vars['view'].set('Invoice Voucher View')
        return True

    def open_purchase_bill(self):
        if self.purchase_input():
            self.show_workspace(self.photo_tab)
            self.open_bill()

    def open_purchase_bulk(self):
        if self.purchase_input():self.open_bulk()

    def open_sales_excel(self):
        if not self.can_start_import():return
        from excel_ui import ExcelImportWindow
        if self.excel_window is not None and self.excel_window.window.winfo_exists() and self.excel_window.profile!=self.profile:
            if self.excel_window.items and not messagebox.askyesno('Use the updated Tally profile?', 'The company or ledger profile changed. Replace the old Excel preview and prepare a new list for the current profile?'):return
            self.excel_window.dispose();self.excel_window=None
        if self.excel_window is None or not self.excel_window.window.winfo_exists():
            self.excel_window=ExcelImportWindow(self)
        self.excel_window.show()

    def open_purchase_excel(self):
        if not self.can_start_import():return
        from purchase_ui import PurchaseExcelWindow
        if self.purchase_excel_window is not None and self.purchase_excel_window.window.winfo_exists() and self.purchase_excel_window.profile!=self.profile:
            if self.purchase_excel_window.items and not messagebox.askyesno('Use the updated Tally profile?', 'The company or ledger profile changed. Replace the old Purchase Excel preview and prepare a new list for the current profile?'):return
            self.purchase_excel_window.dispose();self.purchase_excel_window=None
        if self.purchase_excel_window is None or not self.purchase_excel_window.window.winfo_exists():
            self.purchase_excel_window=PurchaseExcelWindow(self)
        self.purchase_excel_window.show()

    def open_bulk(self):
        if self.busy:return
        if self.vars['kind'].get()!='Purchase':
            messagebox.showinfo('Sales use Excel','Use Sales Excel to import sales entries. Photos and PDFs are available for Purchase only.');return
        if self.import_is_busy():
            messagebox.showinfo('Import is running','Let the current import action finish first.');return
        if self.bulk_review_target is not None:
            messagebox.showinfo('Finish checking this bill','Return this checked bill to the bulk list first. Choose New bill to cancel its current check.');return
        if not self.profile:messagebox.showinfo('Load profile','Load your Tally profile first.');return
        from bulk_ui import BulkWindow
        if self.bulk_window is not None and self.bulk_window.window.winfo_exists() and self.bulk_window.profile!=self.profile:
            if self.bulk_window.items and not messagebox.askyesno('Use the updated Tally profile?', 'The company or ledger profile changed. Replace the old Purchase preview and prepare a new list for the current profile?'):return
            self.bulk_window.dispose();self.bulk_window=None
        if self.bulk_window is None or not self.bulk_window.window.winfo_exists():
            self.bulk_window=BulkWindow(self)
        elif not self.bulk_window.busy and self.bulk_window.kind!=self.vars['kind'].get():
            if not self.bulk_window.items or messagebox.askyesno('Start a new bulk list?',f"The current list is {self.bulk_window.kind}. Start a new {self.vars['kind'].get()} list? Existing saved entries stay in Tally."):
                self.bulk_window.dispose()
                self.bulk_window=BulkWindow(self)
        self.bulk_window.show()

    def review_bulk_item(self,item,profile,callback):
        if self.busy:return
        self.show_workspace(self.photo_tab)
        if self.profile==profile:
            self.clear()
        else:
            self.load_profile(profile)
        self.vars['kind'].set(item.kind)
        self.scanned=item.parsed
        draft=item.draft
        for key in self.vars:
            if key in ('ledger','port','view','kind'):continue
            self.vars[key].set(str(draft.get(key,'') or ''))
        self.vars['view'].set(draft.get('persisted_view') or ('Invoice Voucher View' if item.kind=='Purchase' else 'Accounting Voucher View'))
        candidate=item.parsed.get('ledger','')
        if not candidate:
            candidate=next((x['ledger'] for x in draft.get('entries',[]) if not x.get('is_party',x.get('ledger')==draft.get('party'))),'')
        self.vars['ledger'].set(candidate)
        self.last_suggested_party=draft.get('party','')
        self.source_file=item.path
        self.source_label.set(Path(item.path).name+' - checking '+item.kind+' entry')
        self.ocr_text.delete('1.0','end');self.ocr_text.insert('1.0',item.text)
        self.clear_lines()
        for entry in draft.get('entries',[]):
            self.lines.insert('','end',values=(entry['ledger'],entry.get('debit',''),entry.get('credit',''),'Yes' if entry.get('is_party',entry['ledger']==draft.get('party')) else 'No'))
        self.balance()
        self.attention.set(item.message if len(item.message)<=650 else item.message[:650]+'… Full notes are shown with the source text in More options.')
        self.bulk_review_target=item
        self.bulk_review_callback=callback
        self.save_button.pack_forget()
        self.bulk_return_button.pack(side='right')
        self.bulk_cancel_button.pack(side='right',padx=8)
        self.status.set('Check this entry, tick the review box, then return it to its list.')
        self.root.deiconify();self.root.lift()

    def return_bulk_review(self):
        if self.busy or self.bulk_review_target is None:return
        try:
            draft=self.checked_draft()
            self.bulk_review_callback(self.bulk_review_target,draft)
            self.bulk_review_target=None;self.bulk_review_callback=None
            self.bulk_return_button.pack_forget();self.bulk_cancel_button.pack_forget();self.save_button.pack(side='right')
            self.checked.set(False)
            self.status.set('Entry returned to its list. It has not been saved to Tally.')
        except Exception as exc:messagebox.showerror('Check this bill',str(exc))

    def view_original(self):
        if self.busy:return
        if not self.source_file or not Path(self.source_file).is_file():
            messagebox.showinfo('Open a bill','Open a bill first.');return
        import os
        try:os.startfile(self.source_file)
        except OSError as exc:messagebox.showerror('View original',str(exc))

    def party_selected(self):
        self.suggest_ledger()
        self.auto_prepare()

    def party_focus_out(self):
        if self.vars['party'].get()!=self.last_suggested_party:
            self.party_selected()

    def auto_prepare(self):
        if self.busy:return
        if self.lines.get_children():return
        if all(self.vars[k].get().strip() for k in ('party','ledger','total')):
            self.prepare_lines(quiet=True)

    def load_profile(self, profile):
        if not profile.get('company') or not profile.get('ledgers'):
            raise ValueError('Profile must include a company and its exact ledger names.')
        self.profile = profile
        self.clear()
        self.company_label.set(profile['company'])
        ledgers = sorted(profile['ledgers'],key=str.casefold)
        parties = sorted(profile.get('parties',ledgers),key=str.casefold)
        self.party_box.configure(values=parties)
        self.ledger_box.configure(values=ledgers)
        self.edit_ledger.configure(values=ledgers)
        self.status.set('Ready for bill entry.')
        if hasattr(self,'monthly'):self.monthly.refresh_profile()
        if hasattr(self,'stock_opening'):self.stock_opening.refresh()
        if hasattr(self,'stock_workflow'):self.stock_workflow.reset()
        if hasattr(self,'consumption_reports'):self.consumption_reports.reset()

    def refresh_master_profile(self,profile):
        """Refresh existing accounts without discarding another tab's review."""
        if profile.get('company')!=self.profile.get('company'):raise ValueError('Refreshed accounts belong to another company.')
        self.profile=profile;self.checked.set(False)
        ledgers=sorted(profile['ledgers'],key=str.casefold);parties=sorted(profile.get('parties',ledgers),key=str.casefold)
        self.party_box.configure(values=parties);self.ledger_box.configure(values=ledgers);self.edit_ledger.configure(values=ledgers)
        DATA.mkdir(parents=True,exist_ok=True);target=DATA/'profile.json';temporary=target.with_suffix('.tmp')
        temporary.write_text(json.dumps(profile,ensure_ascii=False,indent=2),encoding='utf-8');temporary.replace(target)

    def choose_profile(self):
        if self.busy:return
        if self.import_is_busy():
            messagebox.showinfo('Import is running','Let the current import action finish before changing the Tally profile.');return
        filename = filedialog.askopenfilename(title='Choose a Tally XML export or BillBridge profile',filetypes=[('Tally XML / profile','*.xml *.json')])
        if not filename:return
        def job():
            if filename.lower().endswith('.json'):
                return json.loads(Path(filename).read_text(encoding='utf-8-sig'))
            return learn_profile(filename)
        def done(profile):
            self.load_profile(profile)
            DATA.mkdir(exist_ok=True)
            (DATA/'profile.json').write_text(json.dumps(profile,ensure_ascii=False,indent=2),encoding='utf-8')
        self.run_job('Learning the selected Tally file…',job,done)

    def open_bill(self):
        if self.busy:return
        if self.vars['kind'].get()!='Purchase':
            messagebox.showinfo('Sales use Excel','Use Sales Excel to import sales entries. Photos and PDFs are available for Purchase only.');return
        if self.import_is_busy():
            messagebox.showinfo('Import is running','Let the current import action finish first.');return
        if not self.profile:
            messagebox.showinfo('Load profile','Load a Tally XML file or profile first.');return
        filename=filedialog.askopenfilename(title='Open one Purchase bill',filetypes=[('Purchase bills','*.pdf *.jpg *.jpeg *.png *.bmp *.tif *.tiff'),('Text','*.txt')])
        if not filename:return
        self.clear()
        self.source_file=filename
        self.source_label.set(Path(filename).name)
        def job():
            from pdf_text import read_bill
            return read_bill(filename)
        def done(text):
            self.ocr_text.delete('1.0','end')
            self.ocr_text.insert('1.0',text)
            self.apply_text(text)
        self.run_job('Reading the bill on this computer…',job,done)

    def read_paste(self):
        if self.busy:return
        if self.vars['kind'].get()!='Purchase':
            messagebox.showinfo('Sales use Excel','Sales entries come from Sales Excel. Pasted bill text is available for Purchase only.');return
        if not self.profile:messagebox.showinfo('Load profile','Load your Tally profile first.');return
        self.apply_text(self.ocr_text.get('1.0','end'))

    def apply_text(self,text):
        self.clear_lines()
        self.vars['voucher_number'].set('')
        self.scanned=parse_bill_text(text,self.profile,self.vars['kind'].get())
        for key in ('date','reference','party','ledger','total','narration'):
            self.vars[key].set(self.scanned.get(key,'') or '')
        self.vars['reference_date'].set(self.scanned.get('reference_date') or self.scanned.get('date','') or '')
        if self.vars['kind'].get()=='Sales' and self.profile.get('sales_invoice_as_voucher_number'):
            self.vars['voucher_number'].set(self.scanned.get('reference','') or '')
        if self.scanned.get('party_gstin'):self.vars['party_gstin'].set(self.scanned['party_gstin'])
        self.suggest_ledger()
        warnings=self.scanned.get('warnings',[])
        self.attention.set(' '.join(warnings))
        self.auto_prepare()
        self.status.set('Bill read. Check the details and the original, then tick the review box.')

    def mode_changed(self):
        self.clear_lines()
        self.vars['voucher_number'].set('')
        self.vars['view'].set('Invoice Voucher View' if self.vars['kind'].get()=='Purchase' else 'Accounting Voucher View')
        if self.ocr_text.get('1.0','end').strip():self.apply_text(self.ocr_text.get('1.0','end'))
        else:self.suggest_ledger()

    def suggest_ledger(self):
        party=self.vars['party'].get()
        self.last_suggested_party=party
        mode=self.vars['kind'].get()
        candidate=self.scanned.get('ledger','') if self.scanned.get('party')==party else ''
        candidate=candidate or self.profile.get('defaults',{}).get(mode,{}).get('party',{}).get(party,'')
        self.vars['ledger'].set(candidate)
        self.vars['party_gstin'].set(self.profile.get('party_gstins',{}).get(party,''))
        self.vars['place_of_supply'].set(self.profile.get('party_states',{}).get(party,self.profile.get('state','')))
        self.vars['gst_registration_type'].set(self.profile.get('party_registration_types',{}).get(party,''))

    @staticmethod
    def money(value):
        try:
            number=Decimal(str(value).strip().replace(',',''))
            if not number.is_finite():raise InvalidOperation
            fixed=number.quantize(Decimal('0.01'))
            if number!=fixed:raise InvalidOperation
            return fixed
        except (InvalidOperation,ValueError):
            raise ValueError('Enter a valid amount with at most two decimal places.')

    def prepare_lines(self,quiet=False):
        if self.busy:return
        try:
            party,ledger=self.vars['party'].get().strip(),self.vars['ledger'].get().strip()
            if party not in self.profile.get('ledgers',[]) or ledger not in self.profile.get('ledgers',[]):
                raise ValueError('Choose the exact existing party and expense/revenue ledger names.')
            if party==ledger:raise ValueError('Party and expense/revenue ledgers must differ.')
            total=self.money(self.vars['total'].get())
            if total<=0:raise ValueError('Bill total must be greater than zero.')
            rows=[]
            if self.scanned.get('entries_complete') and self.scanned.get('entries'):
                original_party=self.scanned.get('party','')
                original_ledger=self.scanned.get('ledger') or next((entry['ledger'] for entry in self.scanned['entries'] if not entry.get('is_party',entry['ledger']==original_party)),'')
                if total!=self.money(self.scanned.get('total','0')) or ledger!=original_ledger:
                    raise ValueError('This Excel bill has separate accounting amounts. Use Edit accounting details to correct every line; its tax or inventory split will not be replaced by one total.')
                rows=[(party if entry.get('is_party',entry['ledger']==original_party) and entry['ledger']==original_party else entry['ledger'],entry.get('debit',''),entry.get('credit',''),'Yes' if entry.get('is_party',entry['ledger']==original_party) else 'No') for entry in self.scanned['entries']]
                self.clear_lines()
                for row in rows:self.lines.insert('','end',values=row)
                self.balance();self.status.set('Original Excel accounting splits preserved. Check each line before approval.')
                return
            if self.vars['kind'].get()=='Purchase':
                rows=[(ledger,str(total),'','No'),(party,'',str(total),'Yes')]
                note='Purchase draft uses the full bill total as expense, following your learned pattern. Check input-tax treatment for this bill.'
            else:
                if self.scanned.get('entries_complete'):
                    if total!=self.money(self.scanned.get('total','0')):
                        raise ValueError('The total changed. Use More options to update the separate sales amounts before saving.')
                    if ledger!=self.scanned.get('ledger',ledger):
                        raise ValueError('This sales bill has separate categories. Use More options to change its accounting lines.')
                    rows=[]
                    for entry in self.scanned['entries']:
                        is_party=entry.get('is_party',entry['ledger']==self.scanned.get('party'))
                        name=party if is_party and entry['ledger']==self.scanned.get('party') else entry['ledger']
                        rows.append((name,entry.get('debit',''),entry.get('credit',''),'Yes' if is_party else 'No'))
                    self.clear_lines()
                    for row in rows:self.lines.insert('','end',values=row)
                    self.balance()
                    self.status.set('Separate sales amounts have been read from the bill. Check each amount before saving.')
                    return
                if self.scanned.get('entries_review_required'):
                    raise ValueError('The sales amounts need checking. Open More options and enter the separate categories shown on the bill.')
                tax_rows=[]
                for key in ('cgst','sgst','igst'):
                    tax=self.money(self.scanned.get(key,'') or '0')
                    if tax>0:
                        matches=[x for x in self.profile['ledgers'] if x.casefold()==key]
                        if len(matches)!=1:raise ValueError(f'Choose the correct {key.upper()} ledger manually; no exact match was found.')
                        tax_rows.append((matches[0],'',str(tax),'No'))
                revenue=total-sum((self.money(x[2]) for x in tax_rows),Decimal('0'))
                if revenue<=0:raise ValueError('Tax amounts must be less than the bill total.')
                rows=[(party,str(total),'','Yes'),(ledger,'',str(revenue),'No')]+tax_rows
                note='Check all Sales splits. Mark party, settlement and advance lines Yes. Party debits must total the bill; discounts and round-off are No.'
            self.clear_lines()
            for row in rows:self.lines.insert('', 'end', values=row)
            self.balance()
            self.status.set(note)
        except Exception as exc:
            self.attention.set(str(exc))
            if not quiet:messagebox.showerror('Check bill details',str(exc))

    def clear_lines(self):
        for row in self.lines.get_children():self.lines.delete(row)
        self.balance()

    def select_line(self,_=None):
        selected=self.lines.selection()
        if not selected:return
        values=self.lines.item(selected[0],'values')
        for widget,value in zip((self.edit_ledger,self.edit_debit,self.edit_credit),values[:3]):
            widget.delete(0,'end');widget.insert(0,value)
        self.edit_is_party.set(len(values)>3 and values[3]=='Yes')

    def edit_line(self,replace):
        if self.busy:return
        values=(self.edit_ledger.get().strip(),self.edit_debit.get().strip(),self.edit_credit.get().strip(),'Yes' if self.edit_is_party.get() else 'No')
        if values[0] not in self.profile.get('ledgers',[]):messagebox.showerror('Ledger name','Choose an existing ledger.');return
        if replace:
            selected=self.lines.selection()
            if not selected:return
            self.lines.item(selected[0],values=values)
        else:self.lines.insert('','end',values=values)
        self.balance()

    def remove_line(self):
        if self.busy:return
        for row in self.lines.selection():self.lines.delete(row)
        self.balance()

    def balance(self):
        self.checked.set(False)
        try:
            rows=[self.lines.item(x,'values') for x in self.lines.get_children()]
            debit=sum((self.money(x[1] or '0') for x in rows),Decimal('0'))
            credit=sum((self.money(x[2] or '0') for x in rows),Decimal('0'))
            self.balance_label.set(f'Debit {debit:,.2f}    Credit {credit:,.2f}    Difference {debit-credit:,.2f}')
            if hasattr(self,'summary'):
                if not rows:
                    self.summary.set('Open a bill to prepare its Tally entry.');return
                charges=[x for x in rows if x[3]!='Yes']
                parts=[f"{x[0]}   |   {self.money(x[1] or x[2]):,.2f}"+(' (adjustment)' if x[1] and self.vars['kind'].get()=='Sales' else '') for x in charges[:6]]
                if len(charges)>6:parts.append(f'+ {len(charges)-6} more lines in More options')
                parts.append('Balanced - ready for your check.' if debit==credit else f'Check amounts: difference {abs(debit-credit):,.2f}')
                self.summary.set('\n'.join(parts))
        except Exception:self.balance_label.set('Check the amounts in each posting line.')

    def draft(self):
        result={key:var.get().strip() for key,var in self.vars.items() if key not in ('ledger','port','view')}
        if self.bulk_review_target is not None:
            from copy import deepcopy
            original=self.bulk_review_target.draft
            if original.get('invoice_hold_source'):result['invoice_hold_source']=deepcopy(original['invoice_hold_source'])
            if original.get('advance_sales_split'):
                for key in('advance_sales_split','advance_split_proof','linked_advance_adjustment_reference'):
                    result[key]=deepcopy(original[key])
            if original.get('xml_credit_proof'):
                for key in ('xml_credit_proof','buyer_name','buyer_state','buyer_country','verify_gst_after_save','buyer_correction_note','source_warnings','narration'):
                    if key in original:result[key]=deepcopy(original[key])
        if self.bulk_review_target is not None and self.bulk_review_target.draft.get('xml_hotel_proof'):
            from copy import deepcopy
            result['xml_hotel_proof']=deepcopy(self.bulk_review_target.draft['xml_hotel_proof'])
            for key in ('buyer_name','buyer_state','buyer_country','verify_gst_after_save','linked_sales_reference','linked_sales_date','linked_sales_draft','receipt_source','receipt_payment_ledgers','consolidated_pos_references'):
                if key in self.bulk_review_target.draft:result[key]=deepcopy(self.bulk_review_target.draft[key])
            result['narration']=self.bulk_review_target.draft['narration']
        if self.bulk_review_target is not None and self.bulk_review_target.draft.get('xml_payment_proof'):
            from copy import deepcopy
            result['xml_payment_proof']=deepcopy(self.bulk_review_target.draft['xml_payment_proof'])
        if self.bulk_review_target is not None and self.bulk_review_target.draft.get('linked_receipt_reference'):
            result['linked_receipt_reference']=self.bulk_review_target.draft['linked_receipt_reference']
            result['verify_gst_after_save']=self.bulk_review_target.draft.get('verify_gst_after_save',False)
            for key in ('buyer_name','buyer_state','buyer_country'):
                if key in self.bulk_review_target.draft:result[key]=self.bulk_review_target.draft[key]
        result['persisted_view']=self.vars['view'].get()
        result['entries']=[]
        for row in self.lines.get_children():
            values=self.lines.item(row,'values')
            result['entries'].append({'ledger':values[0],'debit':values[1],'credit':values[2],'is_party':values[3]=='Yes'})
        return result

    def checked_draft(self):
        if not self.lines.get_children():
            was_checked=self.checked.get()
            self.auto_prepare()
            if was_checked and self.lines.get_children():
                raise ValueError('The entry was prepared from your changes. Check the amounts shown, then tick the review box again.')
        draft=self.draft()
        errors=validate_draft(draft,self.profile)
        if errors:raise ValueError('\n'.join(errors))
        if not self.checked.get():raise ValueError('Check the original bill and posting lines, then tick the review box.')
        return draft

    def export(self):
        if self.busy:return
        try:
            draft=self.checked_draft()
            xml=build_xml(draft,self.profile)
            filename=filedialog.asksaveasfilename(title='Save Tally import XML',defaultextension='.xml',filetypes=[('Tally XML','*.xml')],initialfile='bill-for-tally.xml')
            if not filename:return
            Path(filename).write_bytes(xml)
            self.status.set('XML exported. Import it once into the named Tally company; an exported file is not proof of posting.')
        except Exception as exc:messagebox.showerror('Cannot export',str(exc))

    def check_connection(self):
        if self.busy:return
        if self.import_is_busy():
            messagebox.showinfo('Import is running','Let the current import action finish before checking another Tally connection.');return
        try:client=TallyClient(self.vars['port'].get())
        except Exception as exc:messagebox.showerror('Connection',str(exc));return
        company=self.profile.get('company','')
        def done(companies):
            self.status.set('Connected. Your profile company is open in Tally.' if company in companies else 'Tally is reachable. Open the exact company selected in your profile.')
        self.run_job('Checking the local Tally connection…',client.companies,done)

    def save(self):
        if self.busy:return
        if self.import_is_busy():
            messagebox.showinfo('Import is running','Let the import action finish before saving another entry.');return
        if self.bulk_review_target is not None:
            self.return_bulk_review();return
        try:
            draft=self.checked_draft()
            client=TallyClient(self.vars['port'].get())
            review=self.summary.get()
            if not messagebox.askyesno('Save this bill?',f"{self.profile['company']}\n\n{draft['kind']} bill: {draft['reference']}\nDate: {draft['date']}\nSupplier / customer: {draft['party']}\nTotal: {self.money(draft['total']):,.2f}\n\n{review}\n\nSave this entry in Tally now?"):return
            DATA.mkdir(exist_ok=True)
            profile=json.loads(json.dumps(self.profile))
            def job():return client.save(draft,profile,DATA/'posting_history.sqlite3')
            def stopped(message):
                self.status.set('Save stopped. Check this voucher in Tally before trying again.')
                messagebox.showerror('Could not finish saving',message+'\n\nCheck the Tally Day Book before trying this voucher again.',parent=self.root)
            def done(result):
                self.checked.set(False)
                if result.get('gst_verified') is False:
                    self.status.set('Saved in Tally, but GST details need checking before more entries are posted.')
                    messagebox.showwarning('Saved - GST review needed','The voucher was saved. Check its GST details in Tally before posting more bills.\n\n'+'\n'.join(result.get('verification_warnings',[])))
                    return
                self.status.set('Saved: Tally confirmed one new voucher. Check it in Day Book before processing the next bill.')
                messagebox.showinfo('Saved to Tally','Tally confirmed one new voucher. Verify its ledger and tax details in Day Book.')
            self.checked.set(False)
            self.run_job('Checking company and duplicates, then saving this reviewed voucher…',job,done,on_error=stopped)
        except Exception as exc:messagebox.showerror('Cannot save',str(exc))

    def clear(self):
        if self.busy:return
        owner=getattr(self.bulk_review_callback,'__self__',None) if self.bulk_review_target is not None else None
        self.bulk_review_target=None;self.bulk_review_callback=None
        if hasattr(self,'bulk_return_button'):
            self.bulk_return_button.pack_forget();self.bulk_cancel_button.pack_forget();self.save_button.pack(side='right')
        for key,var in self.vars.items():
            if key not in ('kind','port','view'):var.set('')
        self.clear_lines()
        self.ocr_text.delete('1.0','end')
        self.scanned={}
        self.source_file=''
        if hasattr(self,'source_label'):self.source_label.set('Attach a supplier bill or enter its details below. Use More options for GST and accounting lines.')
        if hasattr(self,'attention'):self.attention.set('')
        self.status.set('Ready for the next bill.')
        if owner is not None and hasattr(owner,'show'):owner.show()

    def run_job(self,label,fn,done,*,on_error=None):
        if self.busy:return
        self.busy=True
        self.job_done=done
        self.job_error=on_error
        self.job_stage=label
        self.record_activity('Started: '+label)
        self.status.set(label)
        self.root.configure(cursor='watch')
        self.disabled_widgets=[]
        def freeze(widget):
            for child in widget.winfo_children():
                monthly=getattr(self,'monthly',None)
                posting=getattr(monthly,'posting_window',None)
                if child is self.activity_button or child is getattr(monthly,'log_button',None)or child is getattr(posting,'log_button',None)or child is getattr(posting,'stop_button',None)or child is getattr(self,'log_window',None):continue
                if isinstance(child,(ttk.Button,ttk.Entry,ttk.Combobox,ttk.Checkbutton,ttk.Menubutton)):
                    previous=child.state()
                    self.disabled_widgets.append((child,previous))
                    child.state(['disabled'])
                elif isinstance(child,tk.Text):
                    self.disabled_widgets.append((child,child.cget('state')))
                    child.configure(state='disabled')
                freeze(child)
        freeze(self.root)
        def worker():
            try:self.events.put((True,fn()))
            except Exception as exc:
                self.record_error(type(exc),exc,exc.__traceback__,getattr(self,'job_stage',label))
                self.events.put((False,str(exc)))
        threading.Thread(target=worker,daemon=True).start()

    def report_progress(self,message):
        """Queue worker progress; only the UI thread updates widgets."""
        self.job_stage=str(message)
        counter=__import__('re').search(r'Verifying prepared bill (\d+) of (\d+)',str(message))
        if counter is None or int(counter[1])in(1,int(counter[2]))or int(counter[1])%25==0:self.record_activity(str(message))
        self.events.put(('progress',str(message)))

    def _drain(self):
        try:
            ok,value=self.events.get_nowait()
            while ok=='progress':
                if self.busy:
                    self.status.set(value)
                    stock=getattr(self,'stock_workflow',None)
                    if stock is not None and stock.running:stock.notice.set(value)
                    if hasattr(self,'monthly'):
                        self.monthly.note.set(value)
                        posting=getattr(self.monthly,'posting_window',None)
                        if posting is not None and posting.window.winfo_exists():posting.note.set(value)
                ok,value=self.events.get_nowait()
            self.busy=False
            on_error=self.job_error
            self.job_error=None
            self.root.configure(cursor='')
            for widget,state in self.disabled_widgets:
                if not widget.winfo_exists():continue
                if isinstance(widget,tk.Text):widget.configure(state=state)
                else:
                    widget.state(['!disabled'])
                    widget.state(state)
            if ok:
                self.record_activity('Completed: '+getattr(self,'job_stage','Action'))
                self.job_stage='No action running.'
                self.status.set('Completed. Ready for the next action.')
                if hasattr(self,'monthly'):self.monthly.note.set('Completed. Ready for the next action.')
                try:self.job_done(value)
                except Exception as exc:
                    if on_error is None:self.report_callback_error(type(exc),exc,exc.__traceback__)
                    else:
                        self.record_error(type(exc),exc,exc.__traceback__,'Finishing the action')
                        on_error(str(exc))
            else:
                failed_stage=self.job_stage
                self.job_stage='Action stopped. '+value
                posting=getattr(getattr(self,'monthly',None),'posting_window',None)
                if posting is not None and posting.posting:
                    posting.posting=False;posting.stop_button.state(['disabled'])
                self.status.set('Action stopped. '+value)
                stock=getattr(self,'stock_workflow',None)
                if stock is not None and stock.running:
                    stock.running=False
                    if failed_stage=='Reading both reports…':
                        stock.notice.set('Reports could not be loaded. Check the named workbook and attach the two reports again.')
                    elif failed_stage=='Applying review dates to the attached reports…':
                        stock.notice.set('Review dates could not be applied. Check the dates or reattach the reports.')
                    else:
                        stock.notice.set('Stopped: '+value+' Check with Tally before continuing. Verified entries remain saved.')
                if hasattr(self,'monthly'):self.monthly.note.set('Check stopped. '+value)
                if on_error is not None:on_error(value)
                else:messagebox.showerror('Could not finish',value)
        except queue.Empty:pass
        except Exception as exc:
            self.busy=False
            self.report_callback_error(type(exc),exc,exc.__traceback__)
        finally:
            if self.root.winfo_exists():self.poll_id=self.root.after(100,self._drain)

    @staticmethod
    def record_error(error_type,error,tb,stage=''):
        details=f'[{datetime.now().astimezone().isoformat(timespec="seconds")}] BillBridge {VERSION}'+(' | '+stage if stage else'')+'\n'+''.join(traceback.format_exception(error_type,error,tb))
        try:
            DATA.mkdir(parents=True,exist_ok=True)
            with (DATA/'application-errors.log').open('a',encoding='utf-8') as stream:stream.write(details+'\n')
        except OSError:pass

    @staticmethod
    def record_activity(message):
        try:
            DATA.mkdir(parents=True,exist_ok=True)
            with (DATA/'activity.log').open('a',encoding='utf-8')as stream:
                stream.write(f'[{datetime.now().astimezone().isoformat(timespec="seconds")}] {message}\n')
        except OSError:pass

    def open_error_log(self):
        previous=getattr(self,'log_window',None)
        if previous is not None and previous.winfo_exists():previous.lift();return
        self.log_window=tk.Toplevel(self.root);self.log_window.title('BillBridge - Error / activity log')
        self.log_window.geometry('920x650');self.log_window.minsize(650,450)
        box=ttk.Frame(self.log_window,padding=14);box.pack(fill='both',expand=True)
        ttk.Label(box,text='Error / activity log',style='Title.TLabel').pack(anchor='w')
        ttk.Label(box,text='Recent steps and errors are recorded on this computer. Save this log when reporting a problem.',wraplength=850).pack(anchor='w',pady=6)
        actions=ttk.Frame(box);actions.pack(side='bottom',fill='x',pady=(8,0))
        frame=ttk.Frame(box);frame.pack(fill='both',expand=True)
        self.log_text=tk.Text(frame,wrap='word',state='disabled',font=('Consolas',10));self.log_text.pack(side='left',fill='both',expand=True)
        scroll=ttk.Scrollbar(frame,command=self.log_text.yview);scroll.pack(side='right',fill='y');self.log_text.configure(yscrollcommand=scroll.set)
        def refresh():
            parts=['BillBridge '+VERSION,'Current step: '+getattr(self,'job_stage','No action running.'),
                   'Posting record: '+str(self.profile.get('posting_history_scope',{}).get('label','Existing local history'))]
            for name,title in(('activity.log','Recent activity'),('application-errors.log','Errors and details')):
                path=DATA/name
                try:content=path.read_text(encoding='utf-8',errors='replace')[-250000:]
                except OSError:content='No records yet.'
                parts.extend(['\n'+title+'\n'+'='*45,content])
            self.log_text.configure(state='normal');self.log_text.delete('1.0','end');self.log_text.insert('1.0','\n'.join(parts));self.log_text.configure(state='disabled')
        def save():
            refresh()
            path=filedialog.asksaveasfilename(parent=self.log_window,title='Save error / activity log',defaultextension='.txt',initialfile='BillBridge-error-log.txt',filetypes=[('Text log','*.txt')])
            if path:
                try:Path(path).write_text(self.log_text.get('1.0','end-1c'),encoding='utf-8')
                except OSError as error:messagebox.showerror('Could not save log',str(error),parent=self.log_window)
        ttk.Button(actions,text='Refresh',command=refresh).pack(side='left')
        ttk.Button(actions,text='Save log',command=save).pack(side='left',padx=8)
        ttk.Button(actions,text='Close',command=self.log_window.destroy).pack(side='right')
        refresh()

    def report_callback_error(self,error_type,error,tb):
        self.record_error(error_type,error,tb)
        self.status.set('Action stopped: '+str(error))
        messagebox.showerror('BillBridge could not finish this action',str(error)+'\n\nYour current list is retained. Details were recorded locally for troubleshooting.',parent=self.root)

    def header_changed(self,key):
        self.checked.set(False)
        if key=='date':
            current=self.vars['date'].get()
            if self.vars['reference_date'].get() in ('',self.last_entry_date):
                self.vars['reference_date'].set(current)
            self.last_entry_date=current
        if key=='party':
            for metadata in ('party_gstin','place_of_supply','gst_registration_type'):
                self.vars[metadata].set('')
        if key in ('party','ledger','total','kind') and hasattr(self,'lines'):
            self.clear_lines()

    def close(self):
        posting=getattr(getattr(self,'monthly',None),'posting_window',None)
        if self.busy and posting is not None and getattr(posting,'posting',False):
            posting.stop()
            messagebox.showinfo('Stopping after current entry','The current entry and its Tally checks will finish, then posting will stop. Close BillBridge after that.',parent=self.root)
            return
        if self.busy or self.import_is_busy():
            messagebox.showinfo('Please wait','Let the current action finish before closing BillBridge.')
        else:
            editor=getattr(getattr(self,'monthly',None),'data_corrections_window',None)
            simple=getattr(posting,'simple_window',None)
            if ((editor is not None and editor.window.winfo_exists() and getattr(editor,'has_unsaved',editor.dirty))
                    or (simple is not None and simple.window.winfo_exists() and simple.pending)):
                if not messagebox.askyesno('Unsaved bill correction','Discard all unsaved and queued bill corrections and close BillBridge?',parent=self.root):return
            if self.bulk_window is not None:self.bulk_window.dispose()
            if self.excel_window is not None:self.excel_window.dispose()
            if self.purchase_excel_window is not None:self.purchase_excel_window.dispose()
            if self.consumption_window is not None:self.consumption_window.dispose()
            self.root.after_cancel(self.poll_id)
            self.root.destroy()


if __name__=='__main__':
    import argparse
    arguments=argparse.ArgumentParser(description='BillBridge local Purchase and Sales entry review')
    arguments.add_argument('--self-check-output',type=Path,help='Run offline diagnostics and write a JSON report')
    arguments.add_argument('--self-check-bill',type=Path,help='Optional synthetic bill for the offline OCR diagnostic')
    options=arguments.parse_args()
    if options.self_check_output:
        from diagnostics import run_self_check
        raise SystemExit(run_self_check(options.self_check_output,options.self_check_bill))
    else:
        root=tk.Tk()
        app=BillBridgeApp(root)
        root.mainloop()
