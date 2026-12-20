"""Local Excel selection, explicit ledger matching and bill-wise sales review."""
from __future__ import annotations
import copy
import json
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from bulk_ui import BulkWindow
from excel_import import inspect_workbook, prepare_excel
from mapping_settings import clean_mappings


def apply_comparison_status(items,report):
    """Only a uniquely missing GSTR invoice remains eligible as a new entry."""
    by_key={}
    for row in report.get('rows',[]):by_key.setdefault((row.get('invoice'),row.get('date')),[]).append(row)
    for item in items:
        key=(item.draft.get('reference'),item.draft.get('date'))
        rows=by_key.get(key,[])
        if not key[0]:continue  # Unlinked payment drafts are already held.
        item.reviewed=False;item._review_signature=''
        if len(rows)==1 and rows[0].get('status')=='Missing in Tally':continue
        item.parsed['comparison_status']='; '.join(row.get('status','') for row in rows) or 'No unique comparison'
        if len(rows)==1 and(rows[0].get('status') in ('Matched','Matched with round-off')or rows[0].get('tally_tax_retained')):
            item.status='Duplicate';item.message='Already in Tally. '+rows[0]['status']+'.'
        else:
            item.status='Needs correction'
            item.message='Check the existing bill in the comparison before making an entry. '+('; '.join(row.get('status','') for row in rows) if rows else 'No unique GSTR comparison row.')
        item.parsed['requires_tally_manual']=True


class ExcelImportWindow(BulkWindow):
    def __init__(self,app):
        self.sales_path=''
        self.settlement_path=''
        self.revenue_path=''
        self.revenue_info={}
        self.native_xml_path=''
        self.native_xml_info={}
        self.info={}
        self.payment_info={}
        self.support_paths={}
        self.support_info={}
        self.comparison_report=None
        self.mappings={}
        self.files_label=tk.StringVar(value='Select GSTR Output Tax Excel + IDS XML for the same dates.')
        self.mapping_window=None
        self.comparison_window=None
        self.mapping_vars={}
        super().__init__(app,kind='Sales',excel=True)
        self.load_mappings()
        self.note.set('1. Upload GSTR Excel + IDS XML. 2. Identify customers if needed. 3. Check with Tally, review and save.')

    def identify_customers(self):
        from customer_ui import open_customers
        open_customers(self)

    def mappings_path(self):
        from app import DATA
        return DATA/'excel_mappings.json'

    def load_mappings(self):
        try:
            data=json.loads(self.mappings_path().read_text(encoding='utf-8'))
            self.mappings=clean_mappings(data.get(self.profile['company'],{})) if isinstance(data,dict) else {}
        except (OSError,ValueError,TypeError):self.mappings={}

    def save_mappings(self):
        path=self.mappings_path()
        try:
            data=json.loads(path.read_text(encoding='utf-8')) if path.exists() else {}
            if not isinstance(data,dict):data={}
            latest=data.get(self.profile['company'],{})
            if not isinstance(latest,dict):latest={}
            # A separate purchase window may have saved its settings since opening.
            sales={key:value for key,value in self.mappings.items() if not key.startswith('purchase_') and key not in ('supplier_aliases','receipt_final_total_confirmed','inventory_groups','consumption_expenses')}
            latest.update(sales)
            data[self.profile['company']]=latest
            path.parent.mkdir(exist_ok=True)
            temporary=path.with_suffix('.tmp')
            temporary.write_text(json.dumps(data,ensure_ascii=False,indent=2),encoding='utf-8')
            temporary.replace(path)
            return True
        except (OSError,ValueError) as exc:
            messagebox.showwarning('Remember ledger matches',f'Could not remember these matches: {exc}',parent=self.window)
            return False

    def can_replace(self):
        if not self.action_allowed():return False
        return not self.items or messagebox.askyesno('Prepare a new list?', 'This replaces the current preview and its check marks. Entries already saved remain in Tally.',parent=self.window)

    def action_allowed(self):
        if self.busy or self.app.busy or any(window is not None and window is not self and window.busy for window in (getattr(self.app,'bulk_window',None),getattr(self.app,'excel_window',None),getattr(self.app,'purchase_excel_window',None),getattr(self.app,'consumption_window',None))):return False
        if self.app.bulk_review_target is not None:
            messagebox.showinfo('Finish checking this bill','Return the entry to its list before changing Excel files or matches.',parent=self.window)
            return False
        return True

    def choose_files(self):
        if not self.can_replace():return
        if self.mapping_window is not None and self.mapping_window.winfo_exists():
            self.mapping_window.lift();messagebox.showinfo('Save settings first','Save or close Ledger settings before changing the uploaded reports.',parent=self.mapping_window);return
        paths=filedialog.askopenfilenames(parent=self.window,title='Select GSTR Output Tax Excel + IDS XML',filetypes=[('IDS reports','*.xlsx *.xml'),('Excel workbook','*.xlsx'),('IDS XML reference','*.xml')])
        if not paths:return
        def job():
            from ids_sources import classify_report,inspect_support
            reports={}
            for path in paths:
                if Path(path).suffix.casefold()=='.xml':
                    from ids_native_xml import inspect_ids_xml
                    if 'native_xml' in reports:raise ValueError('Choose only one optional IDS XML reference file.')
                    reports['native_xml']={'path':path,'info':inspect_ids_xml(path)}
                    continue
                kind=classify_report(path)
                role='sales' if kind in ('gstr','simple') else kind
                if role in reports:raise ValueError('Choose only one report of each type. Repeated type: '+kind)
                if kind=='ids_billwise_revenue':
                    from ids_revenue import inspect_revenue
                    info=inspect_revenue(path)
                elif kind in ('gstr','simple','settlements'):info=inspect_workbook(path)
                else:info=inspect_support(path,kind)
                reports[role]={'path':path,'info':info}
            return {'report_batch':reports}
        self.start('Reading the selected IDS reports…',job)

    def choose_folder(self):
        if not self.can_replace():return
        path=filedialog.askopenfilename(parent=self.window,title='Attach bill payment Excel, such as NEW BOOK',filetypes=[('Excel workbook','*.xlsx')])
        if not path:return
        self.start('Checking the payment workbook…',lambda:{'inspection':inspect_workbook(path),'path':path,'payment':True})

    def update_files_label(self):
        paths=[path for path in (self.sales_path,self.settlement_path,self.revenue_path,self.native_xml_path,*self.support_paths.values()) if path]
        self.files_label.set('Attached: '+', '.join(Path(path).name for path in paths) if paths else 'Select GSTR Excel, supporting reports and optional IDS XML together.')
        self.check_button.configure(text='2. Prepare sales bills' if self.info.get('format')=='simple' else '2. Check with Tally')

    def clear_comparison(self):
        self.comparison_report=None
        if self.comparison_window is not None:self.comparison_window.dispose();self.comparison_window=None

    def show_comparison(self):
        if not self.comparison_report:
            messagebox.showinfo('Check first','Upload the IDS GSTR report and choose Check with Tally first.',parent=self.window);return
        from comparison_ui import ComparisonWindow
        if self.comparison_window is not None:self.comparison_window.dispose()
        self.comparison_window=ComparisonWindow(self,self.comparison_report)

    def choose_revenue(self):
        if self.busy or self.app.busy or self.app.bulk_review_target is not None:return
        path=filedialog.askopenfilename(parent=self.window,title='Attach IDS Bill Wise Revenue Report',filetypes=[('Excel workbook','*.xlsx')])
        if not path:return
        def job():
            from ids_revenue import inspect_revenue
            return {'revenue_inspection':inspect_revenue(path),'path':path}
        self.start('Checking the bill-wise revenue report…',job)

    def accept_result(self,value):
        if isinstance(value,dict)and'mapping_profile_refresh'in value:
            self._accept_mapping_profile_refresh(value['mapping_profile_refresh']);return
        if isinstance(value,dict) and ('customer_review' in value or 'customer_created' in value):
            from customer_ui import accept_customer_result
            accept_customer_result(self,value);return
        if isinstance(value,dict) and 'report_batch' in value:
            reports=value['report_batch']
            if set(reports)=={'native_xml'}:
                self.native_xml_path=reports['native_xml']['path'];self.native_xml_info=reports['native_xml']['info']
                self.items=[];self.render();self.clear_comparison();self.update_files_label()
                self.note.set('IDS XML attached. '+('Choose Check with Tally again to include its narration and checks.' if self.sales_path else 'Upload GSTR Excel and supporting reports together with this XML.')+' Excel supplies amounts.')
                return
            self.sales_path=reports.get('sales',{}).get('path','');self.info=reports.get('sales',{}).get('info',{})
            self.settlement_path=reports.get('settlements',{}).get('path','');self.payment_info=reports.get('settlements',{}).get('info',{})
            self.revenue_path=reports.get('ids_billwise_revenue',{}).get('path','');self.revenue_info=reports.get('ids_billwise_revenue',{}).get('info',{})
            self.native_xml_path=reports.get('native_xml',{}).get('path','');self.native_xml_info=reports.get('native_xml',{}).get('info',{})
            self.support_paths={role:data['path'] for role,data in reports.items() if role in ('fo_settlements','pos_tax')}
            self.support_info={role:data['info'] for role,data in reports.items() if role in self.support_paths}
            self.items=[];self.render();self.clear_comparison();self.update_files_label();self.add_suggestions()
            self.note.set(f'{len(reports)} reports attached. '+('Choose Check with Tally.' if self.sales_path else 'Upload the GSTR Output Tax Report with these supporting files.')+(' IDS XML keeps matched narrations; Excel supplies amounts.' if self.native_xml_path else ''))
        elif isinstance(value,dict) and 'revenue_inspection' in value:
            self.revenue_path=value['path'];self.revenue_info=value['revenue_inspection'];self.update_files_label()
            count=len(self.revenue_info.get('bills',[]))
            self.note.set(f'Bill-wise report attached: {count} bills. Choose Check IDS vs Tally to include its revenue, advances, taxes and settlements.')
            if not self.revenue_info.get('valid'):
                messagebox.showinfo('Bill-wise source needs checking','Some bill-wise report controls do not reconcile. The comparison will show those issues and will not mark them matched.',parent=self.window)
        elif isinstance(value,dict) and 'comparison' in value:
            if value.get('updated_mappings'):self.mappings=copy.deepcopy(value['updated_mappings'])
            if value.get('updated_profile'):
                from customer_ui import apply_profile
                apply_profile(self,value['updated_profile'])
            self.comparison_report=value['comparison']
            if 'items' in value:
                self.items=sorted(value['items'],key=lambda item:0 if item.status=='Ready' else 1);self.render()
            sales=sum(item.status=='Ready' and item.kind=='Sales' for item in self.items)
            receipts=sum(item.status=='Ready' and item.kind=='Receipt' for item in self.items)
            self.note.set(f'Check completed. Ready to review: {sales} Sales and {receipts} Receipts. Review both rows for each bill. Hotel clearing, room transfers and advances need the source details shown in the comparison.')
            self.show_comparison()
            if value.get('source_alerts'):
                from source_alerts import alert_popup_text
                messagebox.showwarning('Check IDS tax before posting',alert_popup_text(value['source_alerts']),parent=self.window)
        elif isinstance(value,dict) and 'inspection' in value:
            info=value['inspection']
            is_payment=value['payment']
            if is_payment and info.get('format')!='settlements':
                messagebox.showerror('Choose a payment workbook','This file is not a supported bill payment report.',parent=self.window);return
            if not is_payment and info.get('format')=='settlements':
                self.settlement_path=value['path'];self.payment_info=info
                self.items=[];self.render();self.update_files_label()
                self.note.set('Payment report attached. Choose the GSTR sales report too. This payment file has no separate taxable amount or GST columns.')
                return
            if not is_payment and info.get('format') not in ('gstr','simple'):
                messagebox.showerror('Unsupported Excel layout','Choose a GSTR Output Tax Report or use the simple sales column layout in the guide.',parent=self.window);return
            if is_payment:self.settlement_path=value['path'];self.payment_info=info
            else:self.sales_path=value['path'];self.info=info
            self.items=[];self.render();self.update_files_label()
            self.clear_comparison()
            self.add_suggestions()
            summary=info.get('summary',{})
            count=summary.get('invoices',summary.get('rows','')) if isinstance(summary,dict) else ''
            self.note.set(f'Workbook checked: {count} bills. Choose Check with Tally.')
            unsupported=summary.get('unsupported_sections',[]) if isinstance(summary,dict) else []
            if unsupported:
                names=', '.join(section['sheet'] for section in unsupported)
                messagebox.showinfo('Other transactions in this workbook',f'These sections need separate entry in Tally and are not included in this sales list: {names}.',parent=self.window)
        else:
            value=sorted(value,key=lambda item:0 if item.status=='Ready' else 1)
            super().accept_result(value)
            if self.items:
                ready=sum(item.status=='Ready' for item in self.items)
                report=self.items[0].parsed.get('consumption_report',{})
                excluded=f" {report.get('void_bills_excluded',0)} voids and {report.get('cancelled_reprints_excluded',0)} cancelled reprints excluded." if report else ''
                self.note.set(f'{len(self.items)} bill rows prepared; {ready} ready to check.'+excluded+' Select a row to see details. Only checked bills can be saved.')

    def add_suggestions(self):
        try:
            from excel_import import suggest_mappings
            suggested=suggest_mappings(self.info,self.profile)
        except ImportError:suggested={}
        for category,values in suggested.items():
            if isinstance(values,dict):
                target=self.mappings.setdefault(category,{})
                for key,value in values.items():target.setdefault(key,value)
            else:self.mappings.setdefault(category,values)
        self.mappings.setdefault('allow_roundoff',False)
        self.mappings.setdefault('use_net_sales',True)
        self.mappings.setdefault('separate_receipts',True)

    def mapping_keys(self):
        return [
            ('Revenue groups','revenue_defaults',self.info.get('revenue_default_keys',[])),
            ('Revenue details','revenue',self.info.get('revenue_keys',[])),
            ('Customers','parties',self.info.get('recipient_keys',[])),
            ('Payments','settlement',self.payment_info.get('mode_keys',[])),
            ('Taxes','taxes',['CGST','SGST','IGST','CESS','Other Taxes']),
            ('IDS XML accounts','native_ledger_aliases',self.native_xml_info.get('ledger_keys',[])),
            ('Hotel payments','hotel_settlement',sorted({s['raw_description']for b in self.revenue_info.get('bills',[])for s in b.get('settlements',[])if s.get('raw_description')and s.get('amount')not in(None,'0.00')})),
        ]

    def configure_mappings(self):
        if not self.action_allowed():return
        if not self.sales_path and not self.settlement_path:
            messagebox.showinfo('Choose Excel first','Choose your sales workbook first.',parent=self.window);return
        if self.mapping_window is not None and self.mapping_window.winfo_exists():
            self.mapping_window.lift();return
        from ledger_picker import SearchableLedgerCombo
        from mapping_sections import group_revenue,source_display
        self.mapping_window=window=tk.Toplevel(self.window)
        window.title('Match Excel names to Tally ledgers')
        width=min(1200,window.winfo_screenwidth()-40);height=min(810,window.winfo_screenheight()-70)
        window.geometry(f'{width}x{height}+20+25');window.minsize(min(940,width),min(650,height))
        outer=ttk.Frame(window,padding=16);outer.pack(fill='both',expand=True)
        heading=ttk.Frame(outer);heading.pack(fill='x')
        ttk.Label(heading,text='Match your sales accounts',style='Title.TLabel').pack(side='left')
        ttk.Button(heading,text='Refresh Tally accounts',command=self.refresh_mapping_accounts).pack(side='right')
        ttk.Label(outer,text='Choose a section, find the source item, then search for its exact Tally ledger. Your tax rates stay visible.',wraplength=1100).pack(anchor='w',pady=(5,10))
        search=ttk.Frame(outer);search.pack(fill='x',pady=(0,8));search.columnconfigure(1,weight=1)
        ttk.Label(search,text='Search all matches').grid(row=0,column=0,padx=(0,8),sticky='w')
        self.mapping_search=tk.StringVar(master=window)
        self.mapping_search_entry=ttk.Entry(search,textvariable=self.mapping_search)
        self.mapping_search_entry.grid(row=0,column=1,sticky='ew')
        ttk.Button(search,text='Clear',command=lambda:self.mapping_search.set('')).grid(row=0,column=2,padx=6)
        self.mapping_rate=tk.StringVar(master=window,value='All tax rates')
        self.mapping_status=tk.StringVar(master=window,value='All matches')
        ttk.Combobox(search,textvariable=self.mapping_rate,values=('All tax rates','0%','5%','12%','18%','28%','40%'),state='readonly',width=14).grid(row=0,column=3,padx=(8,6))
        ttk.Combobox(search,textvariable=self.mapping_status,values=('All matches','Needs matching','Unknown account'),state='readonly',width=17).grid(row=0,column=4)
        self.mapping_error=tk.StringVar(master=window,value='')
        ttk.Label(outer,textvariable=self.mapping_error,wraplength=1100,foreground='#a02c25').pack(anchor='w',pady=(0,6))
        content=ttk.Frame(outer);content.pack(fill='both',expand=True)
        sidebar=ttk.Frame(content,width=210);sidebar.pack(side='left',fill='y',padx=(0,14));sidebar.pack_propagate(False)
        ttk.Label(sidebar,text='SECTIONS',style='Sub.TLabel').pack(anchor='w',pady=(0,6))
        nav=self.mapping_navigation=ttk.Treeview(sidebar,show='tree',selectmode='browse',height=14)
        nav.column('#0',width=198,minwidth=180,stretch=True);nav.pack(fill='both',expand=True)
        ttk.Label(sidebar,text='F4 or Search opens the ledger finder.\nFiltering keeps all your choices.',wraplength=195,style='Sub.TLabel').pack(anchor='w',pady=(10,0))
        style=ttk.Style(window);style.layout('Mapping.TNotebook.Tab',[])
        style.map('LedgerMatch.TCombobox',fieldbackground=[('invalid','#fff0ec')],foreground=[('invalid','#a02c25')])
        self.mapping_column_width=None
        notebook=self.mapping_notebook=ttk.Notebook(content,style='Mapping.TNotebook');notebook.pack(side='left',fill='both',expand=True)
        match_tab=self.mapping_match_tab=ttk.Frame(notebook);notebook.add(match_tab,text='Matches')
        self.mapping_heading=tk.StringVar(master=window,value='')
        self.mapping_count=tk.StringVar(master=window,value='')
        self.mapping_page=0;self.mapping_page_size=50;self.mapping_active_view=None
        ttk.Label(match_tab,textvariable=self.mapping_heading,font=('Segoe UI',13,'bold')).pack(anchor='w',pady=(0,3))
        pager=ttk.Frame(match_tab);pager.pack(fill='x',pady=(0,8))
        ttk.Label(pager,textvariable=self.mapping_count,style='Sub.TLabel').pack(side='left')
        self.mapping_next=ttk.Button(pager,text='Next',width=7,command=lambda:self._mapping_page_changed(1));self.mapping_next.pack(side='right')
        self.mapping_previous=ttk.Button(pager,text='Previous',width=9,command=lambda:self._mapping_page_changed(-1));self.mapping_previous.pack(side='right',padx=4)
        header=self.mapping_header=ttk.Frame(match_tab,padding=(8,7));header.pack(fill='x',padx=(0,16))
        header.columnconfigure(0,weight=5,minsize=260);header.columnconfigure(1,weight=0,minsize=62)
        header.columnconfigure(2,weight=6,minsize=280);header.columnconfigure(3,weight=0,minsize=74)
        for column,label in enumerate(('Source item / account','Tax','Existing Tally ledger','')):
            ttk.Label(header,text=label,font=('Segoe UI',10,'bold')).grid(row=0,column=column,sticky='w',padx=(0,8))
        table_frame=ttk.Frame(match_tab);table_frame.pack(fill='both',expand=True)
        canvas=self.mapping_canvas=tk.Canvas(table_frame,highlightthickness=0,bg='#f4f7fa')
        scroll=ttk.Scrollbar(table_frame,orient='vertical',command=canvas.yview)
        body=self.mapping_body=ttk.Frame(canvas,padding=8)
        inner=canvas.create_window((0,0),window=body,anchor='nw')
        body.bind('<Configure>',lambda _:canvas.configure(scrollregion=canvas.bbox('all')))
        canvas.bind('<Configure>',lambda event:(canvas.itemconfigure(inner,width=event.width),self._resize_mapping_columns(event.width)))
        canvas.configure(yscrollcommand=scroll.set)
        scroll.pack(side='right',fill='y');canvas.pack(side='left',fill='both',expand=True)
        body.columnconfigure(0,weight=5,minsize=260);body.columnconfigure(1,weight=0,minsize=62)
        body.columnconfigure(2,weight=6,minsize=280);body.columnconfigure(3,weight=0,minsize=74)
        canvas.bind('<MouseWheel>',lambda event:canvas.yview_scroll(-int(event.delta/120),'units'))
        self.mapping_empty=ttk.Label(body,text='No matching items. Clear the search or choose another section.',padding=18)
        self.mapping_vars={};self.mapping_controls={};self.mapping_view_labels={
            'all':'All matches','room':'Room revenue','fb':'Food & beverages','other':'Other revenue',
            'parties':'Customers','settlement':'Payments','taxes':'Tax ledgers',
            'native_ledger_aliases':'IDS account names','hotel_settlement':'Hotel payments'}
        self.mapping_settings_tabs={};counts={key:0 for key in self.mapping_view_labels}
        outlets={}
        if self.sales_path and Path(self.sales_path).is_file():
            try:
                from excel_import import _load,_revenue_keys,_string
                _,records,_=_load(self.sales_path)
                for record in records:
                    detail,group=_revenue_keys(record)
                    for identity in (('revenue',detail),('revenue_defaults',group)):
                        outlets.setdefault(identity,set()).add(_string(record.get('outletcode')).upper())
            except (OSError,ValueError,KeyError,TypeError):pass
        row=0
        for title,category,keys in self.mapping_keys():
            for key in keys:
                source_outlets=outlets.get((category,key),set())-{''}
                outlet=next(iter(source_outlets))if len(source_outlets)==1 else''
                view=group_revenue(category,key,outlet)if category in('revenue','revenue_defaults')else category
                if view not in counts:view='other'
                counts[view]+=1;counts['all']+=1
                shown=source_display(key)if category in('revenue','revenue_defaults')else {'item':str(key),'source':title,'rate':''}
                source=ttk.Frame(body,padding=(0,5,8,5))
                source.grid(row=row,column=0,sticky='ew')
                item_label=ttk.Label(source,text=shown['item'],wraplength=300,font=('Segoe UI',10,'bold'));item_label.pack(anchor='w')
                context=shown['source']+(' · Group default'if category=='revenue_defaults'else' · Item detail'if category=='revenue'else'')
                context_label=ttk.Label(source,text=context,wraplength=300,style='Sub.TLabel');context_label.pack(anchor='w',pady=(2,0))
                rate=ttk.Label(body,text=shown['rate']or'—');rate.grid(row=row,column=1,sticky='w',padx=(0,8))
                var=tk.StringVar(master=window,value=self.mappings.get(category,{}).get(key,''))
                combo=SearchableLedgerCombo(body,textvariable=var,values=['']+self.profile.get('ledgers',[]),width=1,style='LedgerMatch.TCombobox')
                combo.grid(row=row,column=2,sticky='ew',padx=(0,8),pady=6)
                find=ttk.Button(body,text='Search',command=combo.open_search,width=8);find.grid(row=row,column=3,sticky='e')
                self.mapping_vars[(category,key)]=var
                self.mapping_controls[(category,key)]={'var':var,'widget':combo,'tab':match_tab,
                    'section':title,'label':str(key),'canvas':canvas,'body':body,'view':view,
                    'rate':shown['rate'],'row_widgets':(source,rate,combo,find),'source_labels':(item_label,context_label),'visible':True}
                var.trace_add('write',lambda *_:self._filter_mapping_rows())
                row+=1
        for view,label in self.mapping_view_labels.items():nav.insert('','end',iid=view,text=f'{label} ({counts[view]})')
        compare=ttk.Frame(notebook,padding=14);notebook.add(compare,text='Accounting settings')
        self.mapping_settings_tabs['accounting']=compare
        nav.insert('','end',iid='accounting',text='Accounting settings')
        ttk.Label(compare,text='Rounding, discounts and advances',font=('Segoe UI',13,'bold')).grid(row=0,column=0,columnspan=2,sticky='w',pady=(0,14))
        self.round_var=tk.StringVar(master=window,value=self.mappings.get('roundoff',''))
        self.allow_round_var=tk.BooleanVar(master=window,value=bool(self.mappings.get('allow_roundoff',False)))
        self.net_sales_var=tk.BooleanVar(master=window,value=bool(self.mappings.get('use_net_sales',False)))
        self.discount_var=tk.StringVar(master=window,value=next(iter(self.mappings.get('discount_ledgers',[])),''))
        discounts=self.mappings.get('discount_ledgers',[])
        self.extra_discount_var=tk.StringVar(master=window,value=discounts[1]if len(discounts)>1 else'')
        self.room_advance_var=tk.StringVar(master=window,value=next(iter(self.mappings.get('room_advance_ledgers',[])),''))
        for line,(name,label,var)in enumerate((('roundoff','Rounding ledger',self.round_var),('discount','Discount ledger',self.discount_var),('extra_discount','Additional discount ledger',self.extra_discount_var),('room_advance','Room advance / transfer ledger',self.room_advance_var)),1):
            self._mapping_setting_field(compare,line,name,label,var)
        ttk.Checkbutton(compare,text='Allow rounding up to ₹1 per bill',variable=self.allow_round_var).grid(row=6,column=0,columnspan=3,sticky='w',pady=(18,8))
        ttk.Checkbutton(compare,text='Use GSTR net taxable sales; discounts are already deducted',variable=self.net_sales_var).grid(row=7,column=0,columnspan=3,sticky='w')
        receipts=ttk.Frame(notebook,padding=14);notebook.add(receipts,text='Receipt settings')
        self.mapping_settings_tabs['receipts']=receipts;nav.insert('','end',iid='receipts',text='Receipt settings')
        ttk.Label(receipts,text='Separate collection receipts',font=('Segoe UI',13,'bold')).grid(row=0,column=0,columnspan=3,sticky='w',pady=(0,14))
        self.separate_receipts_var=tk.BooleanVar(master=window,value=self.mappings.get('separate_receipts',True))
        ttk.Checkbutton(receipts,text='Prepare separate Receipts for new POS collections',variable=self.separate_receipts_var).grid(row=1,column=0,columnspan=3,sticky='w',pady=(0,16))
        self.clearing_var=tk.StringVar(master=window,value=self.mappings.get('sales_clearing_ledger',''))
        self._mapping_setting_field(receipts,2,'clearing','Sales clearing ledger',self.clearing_var)
        ttk.Label(receipts,text='Select only modes that represent money collected. Match their ledgers under Payments.',wraplength=650).grid(row=3,column=0,columnspan=3,sticky='w',pady=(18,8))
        self.receipt_mode_vars={}
        for line,mode in enumerate(self.payment_info.get('mode_keys',[]),4):
            var=tk.BooleanVar(master=window,value=mode in self.mappings.get('receipt_modes',[]));self.receipt_mode_vars[mode]=var
            ttk.Checkbutton(receipts,text=mode,variable=var).grid(row=line,column=0,columnspan=3,sticky='w',pady=3)
        categories=ttk.Frame(notebook,padding=14);notebook.add(categories,text='Collection accounts')
        self.mapping_settings_tabs['collection_accounts']=categories;nav.insert('','end',iid='collection_accounts',text='Collection accounts')
        ttk.Label(categories,text='Classify payment and gateway accounts',font=('Segoe UI',13,'bold')).pack(anchor='w')
        ttk.Label(categories,text='Choose Cash, UPI, Card or Gateway for confirmed collections. Credit means the amount remains receivable. These choices apply to future checks for this company.',wraplength=650).pack(anchor='w',pady=8)
        self.collection_categories=copy.deepcopy(self.mappings.get('collection_ledger_categories',{}))
        self.collection_category_table=ttk.Treeview(categories,columns=('ledger','category'),show='headings',height=8,selectmode='browse')
        self.collection_category_table.heading('ledger',text='Tally account');self.collection_category_table.heading('category',text='Treatment')
        self.collection_category_table.column('ledger',width=400);self.collection_category_table.column('category',width=130)
        self.collection_category_table.pack(fill='both',expand=True,pady=8)
        self.collection_account_var=tk.StringVar();self.collection_category_var=tk.StringVar(value='Credit')
        category_form=ttk.Frame(categories);category_form.pack(fill='x')
        ttk.Combobox(category_form,textvariable=self.collection_account_var,values=sorted(self.profile.get('parties',[])),width=35).pack(side='left',fill='x',expand=True)
        ttk.Combobox(category_form,textvariable=self.collection_category_var,values=('Cash','UPI','Card','Gateway','Credit','Other'),state='readonly',width=12).pack(side='left',padx=8)
        ttk.Button(category_form,text='Set treatment',command=self.set_collection_category).pack(side='left')
        ttk.Button(categories,text='Remove selected override',command=self.remove_collection_category).pack(anchor='w',pady=8)
        self.collection_category_table.bind('<<TreeviewSelect>>',lambda _:self.select_collection_category())
        self.render_collection_categories()
        buyer=ttk.Frame(notebook,padding=14);notebook.add(buyer,text='Buyer details')
        self.mapping_settings_tabs['buyer']=buyer;nav.insert('','end',iid='buyer',text='Buyer details')
        ttk.Label(buyer,text='Buyer location defaults',font=('Segoe UI',13,'bold')).grid(row=0,column=0,columnspan=2,sticky='w',pady=(0,10))
        ttk.Label(buyer,text='Use confirmed buyer details. A genuine company GSTIN keeps its registered buyer details.',wraplength=650).grid(row=1,column=0,columnspan=2,sticky='w',pady=(0,14))
        self.pos_buyer_state_var=tk.StringVar(master=window,value=self.mappings.get('pos_buyer_state',''))
        self.pos_buyer_country_var=tk.StringVar(master=window,value=self.mappings.get('pos_buyer_country',''))
        self.hotel_buyer_state_var=tk.StringVar(master=window,value=self.mappings.get('hotel_buyer_state',''))
        self.hotel_buyer_country_var=tk.StringVar(master=window,value=self.mappings.get('hotel_buyer_country',''))
        for line,(label,var)in enumerate((('POS buyer State',self.pos_buyer_state_var),('POS buyer Country',self.pos_buyer_country_var),('Hotel buyer State',self.hotel_buyer_state_var),('Hotel buyer Country',self.hotel_buyer_country_var)),2):
            ttk.Label(buyer,text=label).grid(row=line,column=0,sticky='w',padx=(0,16),pady=8)
            ttk.Entry(buyer,textvariable=var,width=38).grid(row=line,column=1,sticky='ew',pady=8)
        buyer.columnconfigure(1,weight=1)
        footer=ttk.Frame(outer);footer.pack(fill='x',pady=(12,0))
        ttk.Label(footer,text='Choose exact accounts and check each tax rate. Save matches does not post bills.',wraplength=760,style='Sub.TLabel').pack(side='left')
        ttk.Button(footer,text='Save matches',style='Accent.TButton',command=self.apply_mappings).pack(side='right')
        nav.bind('<<TreeviewSelect>>',lambda _:self._mapping_view_changed())
        self.mapping_search.trace_add('write',lambda *_:self._mapping_search_changed())
        for var in(self.mapping_rate,self.mapping_status):var.trace_add('write',lambda *_:self._mapping_filters_changed())
        window.bind('<Control-f>',lambda _:(self.mapping_search_entry.focus_set(),'break')[-1])
        first=next((key for key in('room','fb','other')if counts[key]),'all')
        nav.selection_set(first);self._mapping_view_changed()

    def _mapping_setting_field(self,frame,row,name,label,var):
        from ledger_picker import SearchableLedgerCombo
        frame.columnconfigure(1,weight=1)
        ttk.Label(frame,text=label).grid(row=row,column=0,sticky='w',padx=(0,14),pady=8)
        combo=SearchableLedgerCombo(frame,textvariable=var,values=['']+self.profile.get('ledgers',[]),width=40)
        combo.grid(row=row,column=1,sticky='ew',padx=(0,8),pady=8)
        ttk.Button(frame,text='Search',command=combo.open_search).grid(row=row,column=2,pady=8)
        self.mapping_controls[('settings',name)]={'var':var,'widget':combo,'tab':frame,'section':'Accounting settings'if name!='clearing'else'Receipt settings','label':label}

    def render_collection_categories(self):
        self.collection_category_table.delete(*self.collection_category_table.get_children())
        for ledger,category in sorted(self.collection_categories.items()):
            self.collection_category_table.insert('','end',values=(ledger,category))

    def select_collection_category(self):
        selected=self.collection_category_table.selection()
        if selected:
            ledger,category=self.collection_category_table.item(selected[0],'values')
            self.collection_account_var.set(ledger);self.collection_category_var.set(category)

    def set_collection_category(self):
        ledger=self.collection_account_var.get().strip();category=self.collection_category_var.get()
        if ledger not in self.profile.get('parties',[])or category not in('Cash','UPI','Card','Gateway','Credit','Other'):
            messagebox.showerror('Check collection account','Choose an existing payment/customer account and its treatment.',parent=self.mapping_window);return
        self.collection_categories[ledger]=category;self.render_collection_categories()

    def remove_collection_category(self):
        selected=self.collection_category_table.selection()
        if selected:
            ledger=self.collection_category_table.item(selected[0],'values')[0]
            self.collection_categories.pop(ledger,None);self.render_collection_categories()

    def _resize_mapping_columns(self,width):
        if self.mapping_column_width==width:return
        self.mapping_column_width=width
        available=max(450,width-16);source=int((available-142)*.47)
        sizes=(source,62,available-source-142,80)
        for frame in(self.mapping_header,self.mapping_body):
            for index,size in enumerate(sizes):frame.columnconfigure(index,minsize=size,weight=0)
        for identity,field in getattr(self,'mapping_controls',{}).items():
            if identity[0]!='settings':
                for label in field.get('source_labels',()):label.configure(wraplength=max(120,source-16))

    def _mapping_view_changed(self):
        chosen=self.mapping_navigation.selection()
        view=chosen[0]if chosen else'all'
        if view!=self.mapping_active_view:self.mapping_page=0
        self.mapping_active_view=view
        if view in self.mapping_settings_tabs:self.mapping_notebook.select(self.mapping_settings_tabs[view]);return
        self.mapping_notebook.select(self.mapping_match_tab)
        self.mapping_heading.set(self.mapping_view_labels.get(view,'All matches'))
        self._filter_mapping_rows()
        self.mapping_canvas.yview_moveto(0)

    def _mapping_search_changed(self):
        if self.mapping_search.get().strip():
            if self.mapping_navigation.selection()!=('all',):self.mapping_navigation.selection_set('all')
            self.mapping_notebook.select(self.mapping_match_tab)
            self.mapping_heading.set('Search all matches')
        self._reset_mapping_page()

    def _mapping_filters_changed(self):
        self._reset_mapping_page()

    def _reset_mapping_page(self):
        self.mapping_page=0
        self._filter_mapping_rows()
        self.mapping_canvas.yview_moveto(0)

    def _mapping_page_changed(self,step):
        self.mapping_page=max(0,self.mapping_page+step)
        self._filter_mapping_rows()
        self.mapping_canvas.yview_moveto(0)

    def _filter_mapping_rows(self):
        if not hasattr(self,'mapping_count'):return
        from mapping_sections import matches_mapping
        chosen=self.mapping_navigation.selection();view=chosen[0]if chosen else'all'
        query=self.mapping_search.get();rate=self.mapping_rate.get();status=self.mapping_status.get()
        known=set(self.profile.get('ledgers',[]));matches=[];total=0
        for identity,field in self.mapping_controls.items():
            if identity[0]=='settings':continue
            total+=1;value=field['var'].get().strip()
            field['widget'].state(['invalid']if value and value not in known else['!invalid'])
            visible=(view=='all'or field['view']==view)and matches_mapping(*identity,value,query)
            visible=visible and(rate=='All tax rates'or field['rate']==rate)
            if status=='Needs matching':visible=visible and not value
            elif status=='Unknown account':visible=visible and bool(value and value not in known)
            if visible:matches.append(identity)
        self.mapping_filtered_keys=matches
        pages=max(1,(len(matches)+self.mapping_page_size-1)//self.mapping_page_size)
        self.mapping_page=min(self.mapping_page,pages-1)
        start=self.mapping_page*self.mapping_page_size
        visible_keys=set(matches[start:start+self.mapping_page_size])
        for identity,field in self.mapping_controls.items():
            if identity[0]=='settings':continue
            visible=identity in visible_keys
            if field['visible']!=bool(visible):
                for widget in field['row_widgets']:
                    widget.grid()if visible else widget.grid_remove()
                field['visible']=bool(visible)
        shown=len(visible_keys)
        if shown:self.mapping_empty.grid_remove()
        else:self.mapping_empty.grid(row=total+1,column=0,columnspan=4,sticky='ew')
        self.mapping_previous.state(['disabled']if self.mapping_page==0 else['!disabled'])
        self.mapping_next.state(['disabled']if self.mapping_page+1>=pages else['!disabled'])
        self.mapping_count.set(f'{shown} of {len(matches)} matches · Page {self.mapping_page+1}/{pages} · {len(known)} accounts')

    def focus_mapping(self,category,key,focus=True):
        field=self.mapping_controls.get((category,key))
        if not field:return False
        if category=='settings':
            view=next((name for name,tab in self.mapping_settings_tabs.items()if tab==field['tab']),'accounting')
        else:
            self.mapping_search.set('');self.mapping_rate.set('All tax rates');self.mapping_status.set('All matches')
            view=field['view']
        self.mapping_navigation.selection_set(view);self._mapping_view_changed()
        if category!='settings'and(category,key)in self.mapping_filtered_keys:
            self.mapping_page=self.mapping_filtered_keys.index((category,key))//self.mapping_page_size
            self._filter_mapping_rows()
        self.mapping_notebook.select(field['tab']);self.mapping_window.update_idletasks()
        canvas=field.get('canvas')
        if canvas is not None:
            height=max(1,field['body'].winfo_height());canvas.yview_moveto(max(0,field['widget'].winfo_y()-12)/height)
        if focus:field['widget'].focus_set();field['widget'].selection_range(0,'end')
        return True

    def refresh_mapping_accounts(self):
        """Read current accounts without rebuilding the unsaved matching form."""
        if not self.action_allowed()or self.mapping_window is None or not self.mapping_window.winfo_exists():return
        profile=copy.deepcopy(self.profile);company=profile.get('company','')
        if not company or self.app.profile.get('company')!=company:return
        port=self.app.vars['port'].get();form=str(self.mapping_window)
        def job():
            from tally_client import TallyClient
            from customer_ledgers import read_masters,refreshed_profile
            client=TallyClient(port)
            if company not in client.companies():raise ValueError('Open this exact company in Tally before refreshing accounts: '+company)
            current=refreshed_profile(profile,read_masters(client,company))
            return {'mapping_profile_refresh':{'profile':current,'original_profile':profile,
                'company':company,'port':port,'form':form}}
        self.start('Refreshing Tally accounts. Your unsaved ledger choices are kept; no accounts or vouchers are created…',job)

    def _accept_mapping_profile_refresh(self,result):
        window=self.mapping_window
        if(window is None or not window.winfo_exists()or str(window)!=result.get('form')):return
        company=result.get('company');profile=result.get('profile',{});baseline=result.get('original_profile')
        if(self.profile!=baseline or self.app.profile!=baseline or profile.get('company')!=company
                or self.profile.get('company')!=company or self.app.vars['port'].get()!=result.get('port')):
            self.mapping_error.set('The company or Tally connection changed. Your choices are kept. Refresh the accounts again.');return
        from customer_ui import apply_profile
        apply_profile(self,profile)
        known=set(profile.get('ledgers',[]));unknown=0
        for field in self.mapping_controls.values():
            field['widget'].configure(values=['']+profile['ledgers'])
            bad=bool(field['var'].get().strip()and field['var'].get().strip()not in known)
            field['widget'].state(['invalid']if bad else['!invalid'])
            unknown+=bad
        message=f'{len(known)} Tally accounts refreshed. Your selections are kept. Choose Save matches.'
        if unknown:message+=f' {unknown} selected ledger name'+('s still need'if unknown!=1 else' still needs')+' checking.'
        self.mapping_error.set(message);self.note.set(message)
        self._filter_mapping_rows()

    def _show_mapping_errors(self,invalid):
        first=invalid[0];notebook=self.mapping_notebook
        identity=next((key for key,field in self.mapping_controls.items()if field is first),None)
        if identity:self.focus_mapping(*identity,focus=False)
        if first.get('tab')is not None:notebook.select(first['tab'])
        self.mapping_error.set(f'{len(invalid)} ledger match'+('es need'if len(invalid)!=1 else' needs')+' attention. '+first['section']+' → '+first['label'])
        self.mapping_window.update_idletasks()
        canvas=first.get('canvas');widget=first['widget']
        if canvas is not None:
            height=max(1,first['body'].winfo_height())
            canvas.yview_moveto(max(0,widget.winfo_y()-12)/height)
        details='\n'.join(field['section']+' → '+field['label']+'\nSelected: '+field['var'].get().strip()for field in invalid[:6])
        if len(invalid)>6:details+=f'\nPlus {len(invalid)-6} more highlighted matches.'
        messagebox.showerror('Choose an existing Tally ledger',details+'\n\nThese names are not in the loaded Tally accounts. Choose Refresh Tally accounts if you added or renamed them in Tally, then select the exact existing ledger from the list.\n\nYour unsaved choices are kept. Check the account and tax rate; do not substitute a different rate merely to save.',parent=self.mapping_window)
        widget.focus_set();widget.selection_range(0,'end')

    def apply_mappings(self):
        if not self.action_allowed():return
        known=set(self.profile.get('ledgers',[]));invalid=[]
        ttk.Style(self.mapping_window).map('LedgerMatch.TCombobox',fieldbackground=[('invalid','#fff0ec')],foreground=[('invalid','#a02c25')])
        for field in self.mapping_controls.values():
            bad=bool(field['var'].get().strip()and field['var'].get().strip()not in known)
            field['widget'].configure(style='LedgerMatch.TCombobox')
            field['widget'].state(['invalid']if bad else['!invalid'])
            if bad:invalid.append(field)
        if invalid:self._show_mapping_errors(invalid);return
        self.mapping_error.set('')
        revised=copy.deepcopy(self.mappings)
        revised['collection_ledger_categories']=copy.deepcopy(self.collection_categories)
        for (category,key),var in self.mapping_vars.items():
            value=var.get().strip()
            revised.setdefault(category,{})[key]=value
        revised['roundoff']=self.round_var.get().strip()
        revised['allow_roundoff']=self.allow_round_var.get()
        revised['use_net_sales']=self.net_sales_var.get()
        revised['separate_receipts']=self.separate_receipts_var.get()
        revised['sales_clearing_ledger']=self.clearing_var.get().strip()
        revised['receipt_modes']=[mode for mode,var in self.receipt_mode_vars.items() if var.get()]
        revised['pos_buyer_state']=self.pos_buyer_state_var.get().strip()
        revised['pos_buyer_country']=self.pos_buyer_country_var.get().strip()
        revised['hotel_buyer_state']=self.hotel_buyer_state_var.get().strip()
        revised['hotel_buyer_country']=self.hotel_buyer_country_var.get().strip()
        from mapping_settings import customer_alias_conflicts
        conflicts=customer_alias_conflicts(revised)
        if conflicts:
            name,customer,xml=conflicts[0]
            self.mapping_error.set('Two different customer matches: '+name)
            messagebox.showerror('Keep one customer match',name+' is matched to two different Tally accounts.\nCustomers: '+customer+'\nIDS XML accounts: '+xml+'\n\nChoose the same correct customer in both sections. Your choices are kept; nothing was saved.',parent=self.mapping_window)
            self.focus_mapping('native_ledger_aliases',name);return
        if revised['sales_clearing_ledger'] and revised['sales_clearing_ledger'] not in self.profile.get('ledgers',[]):
            messagebox.showerror('Choose an existing ledger','Choose an existing Sales clearing ledger.',parent=self.mapping_window);return
        discount=self.discount_var.get().strip()
        if discount and discount not in self.profile.get('ledgers',[]):
            messagebox.showerror('Choose an existing ledger','Choose an existing discount ledger.',parent=self.mapping_window);return
        extra=self.extra_discount_var.get().strip();advance=self.room_advance_var.get().strip()
        if any(value and value not in self.profile.get('ledgers',[]) for value in (extra,advance)):
            messagebox.showerror('Choose an existing ledger','Choose existing discount and room advance ledgers.',parent=self.mapping_window);return
        revised['discount_ledgers']=list(dict.fromkeys([value for value in (discount,extra) if value]+self.mappings.get('discount_ledgers',[])[2:]))
        revised['room_advance_ledgers']=list(dict.fromkeys(([advance] if advance else [])+self.mappings.get('room_advance_ledgers',[])[1:]))
        if revised['roundoff'] and revised['roundoff'] not in self.profile.get('ledgers',[]):
            messagebox.showerror('Choose an existing ledger','Choose an existing rounding ledger.',parent=self.mapping_window);return
        if revised!=self.mappings and not self.can_replace():return
        self.mappings=revised
        if not self.save_mappings():return
        self.items=[];self.render();self.clear_comparison()
        self.mapping_window.destroy();self.mapping_window=None
        self.note.set('Matches saved on this computer. Choose Check with Tally again.')

    def prepare_workbook(self):
        if not self.sales_path:
            messagebox.showinfo('Choose sales Excel','Choose the GSTR report or a simple sales workbook first.',parent=self.window);return
        if not self.can_replace():return
        if self.mapping_window is not None and self.mapping_window.winfo_exists():
            self.mapping_window.lift()
            messagebox.showinfo('Save matches first','Save your ledger matches before preparing the bills.',parent=self.mapping_window);return
        self.items=[];self.render()
        profile=copy.deepcopy(self.profile);mappings=copy.deepcopy(self.mappings)
        sales_path=self.sales_path;payment_path=self.settlement_path;native_xml_path=self.native_xml_path
        def job():
            from corrections import apply_invoice_holds
            return apply_invoice_holds(prepare_excel(sales_path,profile,mappings,payment_path,on_progress=self.progress,cancel_event=self.cancel,native_xml_path=native_xml_path),mappings)
        self.start('Preparing sales entries. No entries are being saved…',job)

    def selected_details(self):
        super().selected_details()
        selected=self.selected_items()
        if selected:
            source=selected[0].parsed.get('source_summary','')
            if source:self.detail.set(str(source)+'\n'+self.detail.get())
            from ids_native_xml import reference_notes
            notes=reference_notes(selected[0])
            if notes and notes not in self.detail.get():self.detail.set(self.detail.get()+'\n'+notes)

    def compare_tally(self):
        if self.busy or self.app.busy:return
        if self.app.bulk_review_target is not None:
            messagebox.showinfo('Finish checking the entry','Return the current entry to its list before comparing.',parent=self.window);return
        if not self.sales_path or self.info.get('format')!='gstr':
            if self.sales_path and self.info.get('format')=='simple':self.prepare_workbook();return
            messagebox.showinfo('Choose the IDS GSTR report','Upload your IDS GSTR Output Tax Report first. The comparison uses its actual invoice dates.',parent=self.window);return
        if self.mapping_window is not None and self.mapping_window.winfo_exists():
            self.mapping_window.lift();messagebox.showinfo('Save settings first','Save your ledger settings before comparing.',parent=self.mapping_window);return
        profile=copy.deepcopy(self.profile);mappings=copy.deepcopy(self.mappings)
        sales_path=self.sales_path;payment_path=self.settlement_path;revenue_path=self.revenue_path
        native_xml_path=self.native_xml_path
        support_paths=copy.deepcopy(self.support_paths)
        port=self.app.vars['port'].get()
        if not self.can_replace():return
        self.items=[];self.render();self.clear_comparison()
        def job():
            from datetime import datetime,timezone
            from tally_client import TallyClient
            from reconciliation import source_period,reconcile_sales
            period=source_period(sales_path)
            client=TallyClient(port)
            if profile['company'] not in client.companies():raise ValueError('Open the exact target company in Tally first: '+profile['company'])
            from customer_ledgers import read_masters,refreshed_profile
            current=refreshed_profile(profile,read_masters(client,profile['company']))
            profile.clear();profile.update(current)
            from sales_mapping_refresh import refreshed_mappings
            refreshed,match_notes=refreshed_mappings(sales_path,native_xml_path,profile,mappings)
            mappings.clear();mappings.update(refreshed)
            snapshot=client.sales_snapshot(profile['company'],period['from'],period['to'])
            report=reconcile_sales(sales_path,profile,snapshot,payment_path,mappings,native_xml_path=native_xml_path)
            if revenue_path:
                from revenue_reconciliation import attach_revenue_check
                report=attach_revenue_check(report,revenue_path,profile,snapshot,mappings)
            from ids_sources import attach_source_checks
            paths=dict(support_paths,gstr=sales_path,settlements=payment_path,ids_billwise_revenue=revenue_path)
            report=attach_source_checks(report,paths)
            from voucher_audit import read_voucher_audit
            audit,snapshots=read_voucher_audit(client,profile['company'],period['from'],period['to'],snapshot,mappings)
            report['voucher_audit']=audit
            report.setdefault('support_checks',[]).extend(audit['notes'])
            report.update({'company':profile['company'],'source_path':sales_path,'payment_path':payment_path,'revenue_path':revenue_path,'checked_at':datetime.now(timezone.utc).isoformat()})
            items=prepare_excel(sales_path,profile,mappings,payment_path,on_progress=self.progress,cancel_event=self.cancel,native_xml_path=native_xml_path)
            apply_comparison_status(items,report)
            if native_xml_path:
                from xml_pos_credit import prepare_pos_credit
                items=prepare_pos_credit(items,report,profile,mappings,native_xml_path)
            from sales_receipts import separate_sales_receipts
            items=separate_sales_receipts(items,profile,mappings,snapshot,snapshots['Receipt'])
            if native_xml_path:
                from ids_revenue import inspect_revenue
                from hotel_sales import prepare_hotel_sales
                items=prepare_hotel_sales(items,report,profile,mappings,inspect_revenue(revenue_path) if revenue_path else None,native_xml_path,snapshot)
            if native_xml_path:
                from ids_native_xml import reference_notes
                controls=[]
                for item in items:
                    if item.kind!='Sales' or not item.parsed.get('source',{}).get('native_xml'):continue
                    native=item.parsed['source']['native_xml'];notes=reference_notes(item)
                    # Comparison and receipt preparation can replace the status
                    # message; retain the independent XML reference notes.
                    if notes and notes not in item.message:item.message+='\n'+notes
                    controls.append({'invoice':item.draft.get('reference',''),'date':item.draft.get('date',''),**native})
                    report.setdefault('support_checks',[]).append(item.draft.get('reference','')+' / '+item.draft.get('date','')+': '+' '.join(native['notes']))
                report['native_xml']={'path':native_xml_path,'rows':controls}
            from source_alerts import source_alerts
            if native_xml_path:
                from ids_native_xml import read_ids_xml
                from room_postings import build_room_postings,apply_room_posting_policy
                register=build_room_postings(sales_path,read_ids_xml(native_xml_path),profile,mappings,snapshot,period)
                items=apply_room_posting_policy(items,register)
            from corrections import apply_invoice_holds
            items=apply_invoice_holds(items,mappings)
            from advance_adjustments import split_advance_adjustments
            items=split_advance_adjustments(items,profile,mappings)
            report.setdefault('support_checks',[]).extend(match_notes)
            return {'comparison':report,'items':items,'source_alerts':source_alerts(sales_path,native_xml_path if not revenue_path else None,mappings,snapshot),'updated_profile':profile,'updated_mappings':mappings}
        self.start('Reading Tally sales and comparing each IDS invoice. No entries are being changed…',job)

    def dispose(self):
        customer=getattr(self,'customer_window',None)
        if customer is not None and customer.winfo_exists():customer.destroy()
        if self.comparison_window is not None:self.comparison_window.dispose()
        if self.mapping_window is not None and self.mapping_window.winfo_exists():self.mapping_window.destroy()
        super().dispose()
