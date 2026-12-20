"""A focused list for resolving pending bills without creating duplicates."""
from copy import deepcopy
import tkinter as tk
from tkinter import ttk, messagebox

from corrections import correction_rows, change_hold
from pending_guidance import pending_guide,pending_groups


FILTERS=('All needing attention','Kept pending','Already saved','New bills')


class CorrectionsWindow:
    def __init__(self,owner):
        self.owner=owner
        self.company=owner.company
        self.month=owner.active_key
        self.period=deepcopy(owner.period)
        self.last_check=owner.result.get('checked_at','')
        self.pending_recheck=False
        self.rows=[];self.visible_rows={}
        self.window=tk.Toplevel(owner.winfo_toplevel())
        self.window.title('BillBridge - Corrections / pending bills')
        width=min(1100,self.window.winfo_screenwidth()-40)
        height=min(730,self.window.winfo_screenheight()-90)
        x=max(0,(self.window.winfo_screenwidth()-width)//2)
        y=max(0,(self.window.winfo_screenheight()-height)//2-20)
        self.window.geometry(f'{width}x{height}+{x}+{y}');self.window.minsize(min(900,width),min(650,height))
        self.window.transient(owner.winfo_toplevel())
        self.window.protocol('WM_DELETE_WINDOW',self.close)
        self.filter=tk.StringVar(value=FILTERS[0]);self.search=tk.StringVar()
        self.group=tk.StringVar(value='All problems');self.group_values={'All problems':None}
        self.technical=tk.BooleanVar(value=False)
        self.summary=tk.StringVar();self.note=tk.StringVar()
        self._build();self.refresh()

    def _build(self):
        box=ttk.Frame(self.window,padding=16);box.pack(fill='both',expand=True)
        ttk.Label(box,text='Corrections / pending bills',style='Title.TLabel').pack(anchor='w')
        ttk.Label(box,text=self.company+'  |  '+self.period.get('from','')+' to '+self.period.get('to',''),wraplength=1020,style='Sub.TLabel').pack(anchor='w',pady=(3,8))
        actions=ttk.Frame(box);actions.pack(fill='x',pady=(0,8))
        ttk.Button(actions,text='Replace reports (optional)',command=self.upload).pack(side='left')
        ttk.Button(actions,text='2. Check again',command=self.check,style='Accent.TButton').pack(side='left',padx=8)
        ttk.Button(actions,text='Edit selected bill data',command=self.edit_data).pack(side='left')
        ttk.Button(actions,text='Final GSTR Excel',command=lambda:self.owner.export_final_gstr()).pack(side='left',padx=8)
        ttk.Button(actions,text='Close',command=self.close).pack(side='right')
        ttk.Label(box,text='1. Choose a problem group   2. Select a bill   3. Follow its steps, then Check again. Opening settings does not post a bill.',wraplength=1030).pack(anchor='w',pady=(0,7))
        ttk.Label(box,textvariable=self.summary,wraplength=1030).pack(anchor='w',pady=(0,7))
        filters=ttk.Frame(box);filters.pack(fill='x',pady=(0,8))
        ttk.Combobox(filters,textvariable=self.filter,values=FILTERS,state='readonly',width=24).pack(side='left')
        self.group_box=ttk.Combobox(filters,textvariable=self.group,values=('All problems',),state='readonly',width=30)
        self.group_box.pack(side='left',padx=(8,0))
        ttk.Entry(filters,textvariable=self.search).pack(side='left',fill='x',expand=True,padx=8)
        ttk.Label(filters,text='Search bill or customer',style='Sub.TLabel').pack(side='left')
        # Reserve the actions before either expanding pane consumes the height.
        # This keeps hold/release/review reachable on a small laptop screen.
        footer=ttk.Frame(box);footer.pack(side='bottom',fill='x')
        frame=ttk.Frame(box);frame.pack(fill='both',expand=True)
        self.table=ttk.Treeview(frame,columns=('date','invoice','party','total','state'),show='headings',height=7,selectmode='browse')
        for key,label,width in (('date','Date',90),('invoice','Bill number',190),('party','Customer / account',200),('total','Amount',110),('state','What to fix',300)):
            self.table.heading(key,text=label);self.table.column(key,width=width,minwidth=75,anchor='e'if key=='total'else'w')
        scroll=ttk.Scrollbar(frame,command=self.table.yview);self.table.configure(yscrollcommand=scroll.set)
        self.table.pack(side='left',fill='both',expand=True);scroll.pack(side='right',fill='y')
        self.table.bind('<<TreeviewSelect>>',lambda _:self.show_details())
        details=ttk.Panedwindow(box,orient='horizontal');details.pack(fill='both',expand=True,pady=8)
        text_frame=ttk.LabelFrame(details,text=' Why it is pending — what to do ',padding=8)
        amounts_frame=ttk.LabelFrame(details,text=' Bill amounts ',padding=8)
        details.add(text_frame,weight=3);details.add(amounts_frame,weight=2)
        self.action_button=ttk.Button(text_frame,text='Select a bill',command=self.fix_selected,style='Accent.TButton')
        self.action_button.pack(side='top',anchor='w',pady=(0,5));self.action_button.state(['disabled'])
        ttk.Checkbutton(text_frame,text='Show exact check details',variable=self.technical,command=self.show_details).pack(side='bottom',anchor='w')
        self.detail=tk.Text(text_frame,height=9,wrap='word',state='disabled',font=('Segoe UI',10))
        detail_scroll=ttk.Scrollbar(text_frame,command=self.detail.yview);self.detail.configure(yscrollcommand=detail_scroll.set)
        self.detail.pack(side='left',fill='both',expand=True);detail_scroll.pack(side='right',fill='y')
        self.amounts=ttk.Treeview(amounts_frame,columns=('metric','source','tally'),show='headings',height=7)
        for key,label,width in (('metric','Amount',140),('source','GSTR',115),('tally','Tally',115)):
            self.amounts.heading(key,text=label);self.amounts.column(key,width=width,minwidth=65,anchor='w'if key=='metric'else'e')
        self.amounts.pack(fill='both',expand=True)
        decisions=ttk.Frame(footer);decisions.pack(fill='x',pady=(0,8))
        self.keep_button=ttk.Button(decisions,text='Keep selected bill pending',command=lambda:self.set_hold(True));self.keep_button.pack(side='left')
        self.release_button=ttk.Button(decisions,text='Release selected bill for review',command=lambda:self.set_hold(False));self.release_button.pack(side='left',padx=8)
        self.review_button=ttk.Button(decisions,text='3. Review new bills',command=self.review_new,style='Accent.TButton');self.review_button.pack(side='right')
        self.note_label=ttk.Label(footer,textvariable=self.note,wraplength=1030,style='Sub.TLabel');self.note_label.pack(anchor='w')
        footer.bind('<Configure>',lambda event:self.note_label.configure(wraplength=max(100,event.width)))
        for var in (self.filter,self.search,self.group):var.trace_add('write',lambda *_:self.render())

    def _context_current(self):
        owner=self.owner
        if owner.company!=self.company or owner.app.profile.get('company')!=self.company or owner.active_key!=self.month or owner.period!=self.period:
            return False
        try:return owner._selected_period()==self.period
        except (ValueError,TypeError,KeyError):return False

    def _allowed(self,current_files=True):
        if not self._context_current():
            messagebox.showinfo('Open the current month','The company or selected month changed. Open Corrections / pending bills again for the current month.',parent=self.window)
            self.close();return False
        if not self.owner._allowed():return False
        review=getattr(self.owner.app,'excel_window',None)
        if review is not None:
            for name in ('mapping_window','customer_window'):
                child=getattr(review,name,None)
                if child is not None and child.winfo_exists():
                    child.lift()
                    messagebox.showinfo('Finish customer or ledger changes','Save or close the open customer or ledger settings first. Then return to Corrections / pending bills.',parent=child)
                    return False
        if current_files and not self.owner._files_current():return False
        return self._context_current()

    def refresh(self):
        if not self.window.winfo_exists():return
        if not self._context_current():self.close();return
        checked=self.owner.result.get('checked_at','')
        if checked and checked!=self.last_check:
            self.last_check=checked;self.pending_recheck=False
        self.rows=correction_rows(self.owner.result,self.owner.reports,self.owner._mappings())
        self.group_values={'All problems':None}
        for key,label,count in pending_groups(self.rows):self.group_values[f'{label} ({count})']=key
        self.group_box.configure(values=tuple(self.group_values))
        if self.group.get()not in self.group_values:self.group.set('All problems')
        self.render()

    def selected(self):
        selection=self.table.selection()
        return self.visible_rows.get(selection[0])if selection else None

    def render(self):
        selected=self.selected()
        key=(selected['invoice'],selected['date'])if selected else None
        for item in self.table.get_children():self.table.delete(item)
        self.visible_rows={}
        choice=self.filter.get();query=self.search.get().casefold().strip()
        problem=self.group_values.get(self.group.get())
        from monthly_ui import money
        for row in self.rows:
            if choice=='Kept pending'and not row['held']:continue
            if choice=='Already saved'and not row['saved']:continue
            if choice=='New bills'and row['saved']:continue
            guide=pending_guide(row)
            if problem and guide['group']!=problem:continue
            if query and query not in (' '.join(str(row.get(k,''))for k in ('invoice','date','party','state','reason'))+' '+guide['group_label']).casefold():continue
            index=str(len(self.visible_rows));self.visible_rows[index]=row
            account=row.get('party')or guide['account']
            state=('Kept pending · 'if row['held']else'')+guide['group_label']
            self.table.insert('','end',iid=index,values=(row['date'],row['invoice'],account,money(row.get('total')),state))
            if key==(row['invoice'],row['date']):self.table.selection_set(index)
        held=sum(bool(r['held'])for r in self.rows);saved=sum(bool(r['saved'])for r in self.rows)
        ready=sum(pending_guide(row)['group']=='ready'for row in self.rows)
        matches=sum(pending_guide(row)['group']in('customer','revenue')for row in self.rows if not row['saved'])
        self.summary.set(f'{len(self.rows)} bills to review · {ready} ready for approval · {matches} account matches · {len(self.rows)-matches-saved-ready} source / buyer checks · {saved} existing bills to check')
        if not self.owner.result:
            self.note.set('Attach corrected reports, then choose Check again. The old check has been cleared.')
        elif self.pending_recheck:
            self.note.set('Decision saved. Choose Check again before reviewing new bills. No entries were saved.')
        elif not self.rows:
            self.note.set('No Sales corrections are shown in this check. IRN and buyer address/PIN work remains in the monthly pending filters.')
        else:self.note.set('Start with customer / sales-account matches if you know the correct Tally ledger. A recheck may show another issue; it does not save any bill.')
        if not self.table.selection()and self.visible_rows:
            self.table.selection_set(next(iter(self.visible_rows)))
        self.show_details()

    def _detail_text(self,text):
        self.detail.configure(state='normal');self.detail.delete('1.0','end');self.detail.insert('1.0',text);self.detail.configure(state='disabled')

    def show_details(self):
        row=self.selected()
        for item in self.amounts.get_children():self.amounts.delete(item)
        for button in (self.keep_button,self.release_button,self.review_button):button.state(['disabled'])
        self.action_button.state(['disabled'])
        if not row:
            self._detail_text('Select a bill to see its problem, amounts and next step.');return
        from monthly_ui import money
        warning='Already saved in Tally. Correct the existing voucher; do not create this bill again.'if row['saved']else'Not saved in this check. Recheck corrected reports before reviewing a new entry.'
        guide=pending_guide(row)
        parts=[row['invoice']+' · '+guide['title'],warning,'Why: '+guide['why'],
               guide['requirement'],'\n'.join(f'{number}. {step}'for number,step in enumerate(guide['steps'],1))]
        if self.technical.get():parts+=['Exact check: '+str(row.get('reason','')),'Original next step: '+str(row.get('next_step',''))]
        if row['held']:parts.append('Kept pending by your choice. Release this bill for review when its evidence is ready.')
        if row.get('entries')and self.technical.get():
            from decimal import Decimal
            parts.append('Saved ledger entries:')
            for entry in row['entries']:
                amount=Decimal(str(entry.get('amount')or'0'))
                parts.append(str(entry.get('ledger',''))+'  '+('Dr 'if amount<0 else'Cr ')+money(abs(amount)))
        self._detail_text('\n\n'.join(p for p in parts if p))
        self.action_button.configure(text=guide['action_label']);self.action_button.state(['!disabled'])
        labels=(('revenue','Net revenue'),('service_charges','Service charge'),('taxable','Taxable value'),('cgst','CGST'),('sgst','SGST'),('igst','IGST'),('gross','Invoice total'))
        for key,label in labels:
            a=row.get('source',{}).get(key);b=row.get('tally',{}).get(key)
            if a is not None or b is not None:self.amounts.insert('','end',values=(label,money(a),money(b)))
        if not row['saved']:
            (self.release_button if row['held']else self.keep_button).state(['!disabled'])
            if not row['held']and not self.pending_recheck and self.owner.result.get('checked_at'):self.review_button.state(['!disabled'])

    def fix_selected(self):
        """Navigate to the relevant review surface; never choose or save values."""
        row=self.selected()
        if not row or not self._allowed():return
        guide=pending_guide(row)
        if guide['action']=='account_batch':
            from sales_account_batch import open_account_batch
            open_account_batch(self.owner);return
        if guide['action']=='fix_buyer':
            from bill_buyer_ui import open_bill_buyer
            open_bill_buyer(self.owner,row['invoice'],row['date'],row['reason'],self.window);return
        if guide['action']=='einvoice':
            self.owner.open_einvoice_details();return
        if guide['action']=='posting':
            self.owner.open_posting();return
        if guide['action']=='reports':
            self.owner.attach();return
        if guide['action']not in('customers','ledgers'):
            self.owner.open_data_corrections(row['invoice'],row['date']);return
        self.owner.open_sales()
        review=getattr(self.owner.app,'excel_window',None)
        if review is None:return
        note=(guide['why']+' '+guide['steps'][1]+' After saving settings, close this screen and choose Check again in Pending bills.')
        review.note.set(note)
        if guide['action']=='customers':review.identify_customers()
        else:
            review.configure_mappings()
            # Focus the exact required section and field without selecting a ledger.
            child=getattr(review,'mapping_window',None)
            if child is not None and child.winfo_exists():
                self._focus_mapping(child,review,guide['mapping_key'])

    @staticmethod
    def _focus_mapping(window,review,key):
        if not key:return
        focus=getattr(review,'focus_mapping',None)
        if callable(focus):
            for category in('revenue','revenue_defaults'):
                if(category,key)in getattr(review,'mapping_vars',{}):
                    focus(category,key);return
        found=[var for (category,name),var in getattr(review,'mapping_vars',{}).items()
               if category in('revenue','revenue_defaults')and name==key]
        if not found:return
        target=str(found[0])
        def visit(widget):
            if isinstance(widget,ttk.Combobox)and str(widget.cget('textvariable'))==target:
                parent=widget
                while parent is not window:
                    if isinstance(parent.master,ttk.Notebook):
                        parent.master.select(parent);break
                    parent=parent.master
                window.update_idletasks()
                canvas=widget.master.master
                if isinstance(canvas,tk.Canvas):
                    bounds=canvas.bbox('all')
                    if bounds and bounds[3]>canvas.winfo_height():
                        canvas.yview_moveto(max(0,(widget.winfo_y()-15)/bounds[3]))
                widget.focus_set();return True
            return any(visit(child)for child in widget.winfo_children())
        visit(window)

    def upload(self):
        if self._allowed(current_files=False):self.owner.attach()

    def check(self):
        if self._allowed():self.owner.check()

    def edit_data(self):
        row=self.selected()
        if self._allowed():self.owner.open_data_corrections(row['invoice']if row else None,row['date']if row else None)

    def review_new(self):
        row=self.selected()
        if not row:return
        if row['saved']:
            messagebox.showinfo('Correct the existing Tally voucher','This bill is already saved in Tally. Correct that existing voucher, then choose Check again here. A second Sales entry must not be created.',parent=self.window);return
        if row['held']:
            messagebox.showinfo('Bill kept pending','Release this selected bill for review first, then choose Check again.',parent=self.window);return
        if self.pending_recheck or not self.owner.result.get('checked_at'):
            messagebox.showinfo('Check again first','Choose Check again after changing reports or a pending decision. Then review new bills.',parent=self.window);return
        if not self._allowed():return
        self.owner.open_sales()
        review=getattr(self.owner.app,'excel_window',None)
        if review is not None:
            review.note.set('Check with Tally again to prepare a fresh list. Review new supported bills, mark them checked and save. Already saved bills must remain duplicates; IRN generation stays pending.')

    def set_hold(self,hold):
        row=self.selected()
        if not row or row['saved']or not self._allowed():return
        if bool(row['held'])==bool(hold):return
        try:
            change_hold(self.owner._data_dir()/'excel_mappings.json',self.company,row,self.owner.reports,hold,
                        reason='Kept pending from Corrections / pending bills.'if hold else'')
            invalidate=getattr(self.owner,'invalidate_sales_preview',None)
            if callable(invalidate):invalidate()
            self.pending_recheck=True
            self.refresh()
            self.owner.note.set('Pending decision saved for '+row['invoice']+'. No entries saved; review again before posting.')
            self.owner.check()
        except (OSError,ValueError,TypeError,KeyError)as error:
            messagebox.showerror('Pending bill decision',str(error),parent=self.window)

    def close(self):
        if getattr(self.owner,'corrections_window',None)is self:self.owner.corrections_window=None
        if self.window.winfo_exists():self.window.destroy()

    dispose=close
