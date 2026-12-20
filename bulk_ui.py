"""A review queue for local bill files. Saving always requires user approval."""
from __future__ import annotations
import copy
import csv
import queue
import threading
from collections import Counter
import tkinter as tk
from decimal import Decimal
from pathlib import Path
from tkinter import filedialog,messagebox,ttk

from bulk_core import approve_item,prepare_items,save_reviewed,_posting_signature
from tally_client import TallyClient

SUFFIXES={'.pdf','.jpg','.jpeg','.png','.bmp','.tif','.tiff','.txt'}


def receipt_detail_lines(item):
    """Show the source that actually supports this kind of Receipt."""
    draft=item.draft
    lines=[f"Receipt: {draft.get('reference','')}",f"Date: {draft.get('date','')}"]
    if draft.get('receipt_purpose')=='Room advance':
        source=draft.get('advance_source',{})
        lines.extend(['Purpose: New room advance received',
                      'IDS reference: '+str(source.get('reference','')),
                      'Source file: '+str(source.get('xml_path',item.path)),
                      'Advance account: '+str(draft.get('party',''))])
    else:lines.append('Sales: '+str(draft.get('linked_sales_reference','')))
    lines.extend(['',item.message,''])
    for row in draft.get('entries',[]):
        lines.append(f"{row['ledger']}    Dr {row.get('debit') or '0.00'}    Cr {row.get('credit') or '0.00'}")
    lines.append('\nNarration: '+str(draft.get('narration','')))
    if draft.get('receipt_purpose')!='Room advance':lines.append('\nSource: '+str(draft.get('receipt_source',{})))
    return lines


class BulkWindow:
    def __init__(self,app,kind=None,excel=False,*,title=None,steps=None,review_only=False):
        self.app=app
        self.profile=copy.deepcopy(app.profile)
        self.kind=kind or app.vars['kind'].get()
        self.excel=excel
        self.review_only=review_only
        self.items=[]
        self.busy=False
        self.events=queue.Queue()
        self.cancel=threading.Event()
        self.window=tk.Toplevel(app.root)
        heading=title or (self.kind+' Excel' if excel else 'Bulk purchase invoices')
        self.window.title('BillBridge - '+heading)
        self.window.geometry('1190x820' if excel and self.kind=='Sales' else '1190x760')
        self.window.minsize(1000,650)
        self.window.protocol('WM_DELETE_WINDOW',self.close)
        self.note=tk.StringVar(value='Review each prepared entry, mark it checked, then save.' if review_only else 'Choose files or a folder. Each file should contain one complete invoice.')
        self.totals=tk.StringVar(value='No bills selected.')
        outer=ttk.Frame(self.window,padding=18);outer.pack(fill='both',expand=True)
        ttk.Label(outer,text=heading,style='Title.TLabel').pack(anchor='w')
        ttk.Label(outer,text=f"Company: {self.profile['company']}",wraplength=1100).pack(anchor='w',pady=(6,3))
        ttk.Label(outer,text=steps or f'Type: {self.kind}  |  1. Choose files   2. Check the entries   3. Save checked bills',style='Sub.TLabel').pack(anchor='w',pady=(0,12))
        top=ttk.Frame(outer);top.pack(fill='x')
        self.buttons=[]
        if review_only:
            ttk.Label(top,text='Prepared from the IDS XML attached to your selected month.',style='Sub.TLabel').pack(side='left')
        elif excel:
            self.button(top,'1. Upload Excel' if self.kind=='Purchase' else '1. Upload IDS reports',self.choose_files,'Accent.TButton').pack(side='left')
            self.check_button=self.button(top,'2. Prepare purchase bills' if self.kind=='Purchase' else '2. Check with Tally',self.compare_tally,'Accent.TButton')
            self.check_button.pack(side='left',padx=8)
            self.button(top,'Ledger settings',self.configure_mappings).pack(side='left')
            if self.kind=='Sales':
                self.button(top,'Customers',self.identify_customers).pack(side='left',padx=8)
                self.button(top,'View comparison',self.show_comparison).pack(side='left')
        else:
            self.button(top,'Choose files',self.choose_files,'Accent.TButton').pack(side='left')
            self.button(top,'Choose folder',self.choose_folder).pack(side='left',padx=8)
            self.button(top,'Remove selected',self.remove_selected).pack(side='left')
        self.stop_button=ttk.Button(top,text='Stop after this bill',command=self.stop)
        self.stop_button.pack(side='right')
        self.stop_button.state(['disabled'])
        if excel and not review_only:
            sources=ttk.Frame(outer);sources.pack(fill='x',pady=(7,0))
            ttk.Label(sources,textvariable=self.files_label,style='Sub.TLabel',wraplength=900).pack(side='left',fill='x',expand=True)
        self.queue_filter=tk.StringVar(value='All entries')
        if excel and self.kind=='Sales':
            filters=ttk.Frame(outer);filters.pack(fill='x',pady=(7,0))
            ttk.Label(filters,text='Show').pack(side='left')
            picker=ttk.Combobox(filters,textvariable=self.queue_filter,values=['All entries','Ready','Needs attention','Saved / already entered'],state='readonly',width=24)
            picker.pack(side='left',padx=7);picker.bind('<<ComboboxSelected>>',lambda _:self.render())
            self.button(filters,'Select ready entries',self.select_ready).pack(side='left')
            self.button(filters,'What should I do?',self.show_next_step).pack(side='left',padx=7)
            ttk.Label(filters,text='Held bills stay separate; nothing is saved until you review and confirm.').pack(side='left',padx=5)
        table_frame=ttk.Frame(outer);table_frame.pack(fill='both',expand=True,pady=(12,8))
        columns=('file','number','date','party','kind','total','state')
        self.table=ttk.Treeview(table_frame,columns=columns,show='headings',selectmode='extended',height=10)
        for name,title,width in [('file','File',160),('number','Bill / receipt number',190),('date','Date',100),('party','Supplier / customer',200),('kind','Voucher type',90),('total','Total',105),('state','Status',160)]:
            self.table.heading(name,text=title)
            self.table.column(name,width=width,minwidth=70,anchor='e' if name=='total' else 'w')
        scroll=ttk.Scrollbar(table_frame,command=self.table.yview)
        horizontal=ttk.Scrollbar(table_frame,orient='horizontal',command=self.table.xview)
        self.table.configure(yscrollcommand=scroll.set,xscrollcommand=horizontal.set)
        table_frame.columnconfigure(0,weight=1);table_frame.rowconfigure(0,weight=1)
        self.table.grid(row=0,column=0,sticky='nsew');scroll.grid(row=0,column=1,sticky='ns');horizontal.grid(row=1,column=0,sticky='ew')
        self.table.bind('<<TreeviewSelect>>',lambda _:self.selected_details())
        self.table.tag_configure('Saved',foreground='#087e78')
        self.table.tag_configure('Needs correction',foreground='#925000')
        self.table.tag_configure('Needs attention',foreground='#925000')
        self.table.tag_configure('Failed',foreground='#a52828')
        self.table.tag_configure('Checked',foreground='#087e78')
        self.table.tag_configure('Saved; GST review',foreground='#925000')
        self.detail=tk.StringVar(value='Select a row to see its prepared entry and any details needing attention.')
        detail_frame=ttk.Frame(outer);detail_frame.pack(fill='x',pady=(3,8))
        self.detail_text=tk.Text(detail_frame,height=5,wrap='word',font=('Segoe UI',10),state='disabled')
        detail_scroll=ttk.Scrollbar(detail_frame,command=self.detail_text.yview)
        self.detail_text.configure(yscrollcommand=detail_scroll.set)
        detail_scroll.pack(side='right',fill='y');self.detail_text.pack(fill='x',expand=True)
        self.detail.trace_add('write',lambda *_:self.update_detail())
        self.update_detail()
        actions=ttk.Frame(outer);actions.pack(fill='x')
        self.button(actions,'View original',self.view_original).pack(side='left')
        self.button(actions,'View receipt details' if review_only else 'Edit / check one bill',self.edit_selected).pack(side='left',padx=8)
        self.button(actions,'Mark selected checked',self.mark_selected).pack(side='left')
        self.button(actions,'Save checked receipts' if review_only else 'Save checked bills',self.save,'Accent.TButton').pack(side='right')
        self.button(actions,'Export results',self.export_results).pack(side='right',padx=8)
        ttk.Label(outer,textvariable=self.totals,font=('Segoe UI',10,'bold')).pack(anchor='w',pady=(12,5))
        ttk.Label(outer,textvariable=self.note,style='Sub.TLabel',wraplength=1110).pack(anchor='w')
        self.poll_id=self.window.after(100,self.drain)

    def button(self,parent,label,command,style='TButton'):
        widget=ttk.Button(parent,text=label,command=command,style=style)
        self.buttons.append(widget)
        return widget

    def show(self):
        self.window.deiconify();self.window.lift()

    def update_detail(self):
        self.detail_text.configure(state='normal');self.detail_text.delete('1.0','end')
        self.detail_text.insert('1.0',self.detail.get());self.detail_text.configure(state='disabled')

    def action_allowed(self):
        windows=(getattr(self.app,'bulk_window',None),getattr(self.app,'excel_window',None),getattr(self.app,'purchase_excel_window',None),getattr(self.app,'consumption_window',None))
        if self.busy or self.app.busy or any(w is not None and w is not self and w.busy for w in windows):
            messagebox.showinfo('Another action is running','Let the current action finish first.',parent=self.window);return False
        if self.app.bulk_review_target is not None:
            messagebox.showinfo('Finish checking this entry','Return the current entry to its list first.',parent=self.window);return False
        return True

    def selected_items(self):
        selected=set(self.table.selection())
        return [item for item in self.items if item.id in selected]

    def choose_files(self):
        if self.review_only:return
        if not self.action_allowed():return
        paths=filedialog.askopenfilenames(parent=self.window,title='Select bill files - one invoice per file',filetypes=[('Bills','*.pdf *.jpg *.jpeg *.png *.bmp *.tif *.tiff *.txt')])
        if paths:self.prepare(paths)

    def choose_folder(self):
        if self.review_only:return
        if not self.action_allowed():return
        folder=filedialog.askdirectory(parent=self.window,title='Choose the folder containing the bills')
        if not folder:return
        paths=sorted((p for p in Path(folder).iterdir() if p.is_file() and p.suffix.lower() in SUFFIXES),key=lambda x:x.name.casefold())
        if not paths:messagebox.showinfo('No bills','No supported bills were found in this folder.',parent=self.window);return
        self.prepare(paths)

    def prepare(self,paths):
        if self.review_only:return
        if not self.action_allowed():return
        paths=list(dict.fromkeys(str(Path(p).resolve()) for p in paths))
        if len(paths)>250:
            messagebox.showinfo('Select a smaller batch','Select up to 250 bill files at a time.',parent=self.window);return
        if self.items and not messagebox.askyesno('Replace the list?','Replace this bulk list with the newly selected files? Saved bills remain saved in Tally.',parent=self.window):return
        self.items=[]
        for row in self.table.get_children():self.table.delete(row)
        self.detail.set('Reading files on this computer. Nothing will be saved during reading.')
        profile=copy.deepcopy(self.profile)
        self.start('Reading bill files…',lambda:prepare_items(paths,profile,self.kind,on_progress=self.progress,cancel_event=self.cancel))

    def progress(self,index,total,item):self.events.put(('progress',(index,total,item)))

    def start(self,label,job):
        if self.busy or self.app.busy or any(window is not None and window is not self and window.busy for window in (getattr(self.app,'bulk_window',None),getattr(self.app,'excel_window',None),getattr(self.app,'purchase_excel_window',None),getattr(self.app,'consumption_window',None))):
            messagebox.showinfo('Another action is running','Let the current action finish first.',parent=self.window)
            return False
        self.busy=True;self.cancel.clear()
        self.note.set(label)
        for button in self.buttons:button.state(['disabled'])
        self.stop_button.state(['!disabled'])
        def worker():
            try:self.events.put(('done',job()))
            except Exception as exc:self.events.put(('error',str(exc)))
        threading.Thread(target=worker,daemon=True).start()
        return True

    def stop(self):
        if self.busy:
            self.cancel.set()
            self.note.set('Stopping after the current bill finishes. Completed results will stay in the list.')

    def render_item(self,item):
        draft=item.draft or {}
        status='Checked' if item.reviewed and item.status=='Ready' else ('Ready to check' if item.status=='Ready' else item.status)
        if self.excel and self.kind=='Sales' and status=='Needs correction':status='Needs attention'
        if item.status=='Saved' and item.parsed.get('gst_review_required'):status='Saved; GST review'
        total=draft.get('total','')
        try:total=f'{Decimal(total):,.2f}' if total else ''
        except Exception:pass
        source=item.parsed.get('source',{})
        display_ref=draft.get('reference','') or ' '.join(str(source.get(key,'')).strip() for key in ('outlet','short_bill')).strip()
        values=(Path(item.path).name,display_ref,draft.get('date',''),draft.get('party',''),item.kind,total,status)
        if self.table.exists(item.id):self.table.item(item.id,values=values,tags=(status,))
        else:self.table.insert('','end',iid=item.id,values=values,tags=(status,))

    def render(self):
        from review_guidance import visible_in_filter
        visible=[item for item in self.items if visible_in_filter(item,self.queue_filter.get())]
        selected=set(self.table.selection())
        existing=set(self.table.get_children())
        present={item.id for item in visible}
        for row in existing-present:self.table.delete(row)
        for item in visible:self.render_item(item)
        keep=selected&present
        if keep:self.table.selection_set(tuple(keep))
        checked=[x for x in self.items if x.reviewed and x.status=='Ready']
        saved=sum(x.status=='Saved' for x in self.items)
        duplicates=sum(x.status=='Duplicate' for x in self.items)
        needs=sum(x.status in ('Needs correction','Failed') or bool(x.parsed.get('gst_review_required')) for x in self.items)
        ready=sum(x.status=='Ready' for x in self.items)
        self.totals.set(f'{len(self.items)} entries  |  {ready} ready  |  {len(checked)} checked  |  {saved} saved  |  {duplicates} already entered  |  {needs} need attention')

    def select_ready(self):
        if not self.action_allowed():return
        self.queue_filter.set('Ready');self.render()
        self.table.selection_set(tuple(item.id for item in self.items if item.status=='Ready'))
        self.note.set('Ready entries selected. Review them, then choose Mark selected checked. This does not save anything.')

    def show_next_step(self):
        from review_guidance import next_step
        rows=self.selected_items()
        if not rows:messagebox.showinfo('Choose a bill','Select a bill to see its next step.',parent=self.window);return
        item=rows[0]
        messagebox.showinfo('Next step for '+item.draft.get('reference','this bill'),next_step(item)+'\n\nReason: '+item.message,parent=self.window)

    def selected_details(self):
        items=self.selected_items()
        if not items:return
        item=items[0]
        parts=[]
        if self.excel and self.kind=='Sales':
            from review_guidance import next_step
            parts.append('Next step: '+next_step(item))
        if item.draft.get('receipt_purpose')=='Room advance':
            parts.extend(['New room advance received',
                          'IDS reference: '+str(item.draft.get('advance_source',{}).get('reference','')),
                          'Credit advance account: '+str(item.draft.get('party',''))])
        for entry in item.draft.get('entries',[]):
            if not entry.get('is_party',entry.get('ledger')==item.draft.get('party')):
                parts.append(f"{entry.get('ledger','')}: {entry.get('debit') or entry.get('credit') or '0'}"+(' adjustment' if entry.get('debit') and item.kind=='Sales' else ''))
        if len(parts)>6:parts=parts[:6]+['More lines are available in Edit / check one bill.']
        if item.message:parts.append(item.message if len(item.message)<=650 else item.message[:650]+'… Full notes are in Edit / check one bill or Export results.')
        self.detail.set('\n'.join(parts) or 'This file needs its invoice details checked.')

    def view_original(self):
        if self.busy:return
        items=self.selected_items()
        if not items:return
        import os
        try:os.startfile(items[0].path)
        except OSError as exc:messagebox.showerror('View bill',str(exc),parent=self.window)

    def edit_selected(self):
        if not self.action_allowed():return
        if self.app.bulk_review_target is not None:
            messagebox.showinfo('Finish checking this entry','Return the current entry to its list before checking another.',parent=self.window);return
        items=self.selected_items()
        if len(items)!=1:messagebox.showinfo('Select one bill','Select one bill to check or correct.',parent=self.window);return
        item=items[0]
        if item.kind=='Receipt'or item.draft.get('journal_purpose')=='Room advance adjustment':
            window=tk.Toplevel(self.window);window.title('Check '+item.kind+' accounting')
            window.geometry('850x530')
            text=tk.Text(window,wrap='word',font=('Segoe UI',11));text.pack(fill='both',expand=True,padx=12,pady=12)
            details=receipt_detail_lines(item)if item.kind=='Receipt'else[item.draft['reference'],'Room advance applied to Sales '+item.draft['linked_sales_reference'],item.draft.get('narration','')]+[e['ledger']+'  '+('Dr '+e['debit']if e.get('debit')else'Cr '+e.get('credit',''))for e in item.draft['entries']]
            text.insert('1.0','\n'.join(details));text.configure(state='disabled')
            ttk.Button(window,text='Close and return to list',command=window.destroy).pack(pady=8)
            return
        if item.status=='Saved':messagebox.showinfo('Already saved','This bill is already saved.',parent=self.window);return
        if item.status=='Duplicate':
            messagebox.showinfo('Already entered or repeated','This bill is already in Tally or is a repeated source bill. Check the original and the comparison report.',parent=self.window);return
        if item.parsed.get('comparison_status'):
            messagebox.showinfo('Resolve the comparison first',item.message+'\n\nOpen View comparison to check this bill and its existing Tally details.',parent=self.window);return
        if item.parsed.get('requires_tally_manual'):
            if self.excel and self.kind=='Sales':self.show_next_step();return
            messagebox.showinfo('Enter this bill in Tally',item.message+'\n\nView the original workbook to check the buyer details, then enter this bill directly in Tally.',parent=self.window);return
        if not item.text:
            messagebox.showinfo('Cannot read this file','Choose a readable PDF or image. This file could not be read.',parent=self.window);return
        item.reviewed=False
        item._review_signature=''
        self.render()
        self.app.review_bulk_item(item,self.profile,self.item_approved)
        self.window.withdraw()

    def item_approved(self,item,draft):
        if draft.get('kind')!=self.kind:
            raise ValueError(f'Keep this bill as {self.kind}. Use a separate bulk list for another entry type.')
        if item.draft.get('linked_receipt_reference') and _posting_signature(item.draft)!=_posting_signature(draft):
            raise ValueError('This Sales entry has a linked Receipt. Return without checking, correct the source or ledger settings, and prepare both entries again so their amounts and references stay together.')
        approve_item(item,draft,self.profile)
        self.render();self.show()
        self.note.set('Bill checked. Continue checking the list, then choose Save checked bills.')

    def mark_selected(self):
        if not self.action_allowed():return
        items=[item for item in self.selected_items() if item.status in ('Ready','Not processed') and item.draft]
        if not items:messagebox.showinfo('Select ready bills','Select one or more bills marked Ready to check.',parent=self.window);return
        if not messagebox.askyesno('Confirm your review',f'Have you checked the original documents, invoice details, amounts and accounting lines for all {len(items)} selected bills?',parent=self.window):return
        errors=[]
        for item in items:
            try:approve_item(item,item.draft,self.profile)
            except ValueError as exc:errors.append(str(exc))
        self.render()
        if errors:messagebox.showerror('Some bills need correction','\n'.join(errors[:4]),parent=self.window)

    def remove_selected(self):
        if not self.action_allowed():return
        ids={item.id for item in self.selected_items()}
        self.items=[item for item in self.items if item.id not in ids]
        self.render()

    def save(self):
        if self.busy:return
        if self.app.busy or self.app.bulk_review_target is not None or any(window is not None and window is not self and window.busy for window in (getattr(self.app,'bulk_window',None),getattr(self.app,'excel_window',None),getattr(self.app,'purchase_excel_window',None),getattr(self.app,'consumption_window',None))):
            messagebox.showinfo('Finish the current action','Finish the current action or return the entry being checked first.',parent=self.window);return
        selected=[x for x in self.items if x.reviewed and x.status=='Ready']
        if not selected:messagebox.showinfo('Check bills first','Check at least one ready bill before saving.',parent=self.window);return
        try:client=TallyClient(self.app.vars['port'].get())
        except Exception as exc:messagebox.showerror('Tally connection',str(exc),parent=self.window);return
        types=Counter(item.kind for item in selected)
        amounts={kind:sum((Decimal(x.draft.get('total','0')) for x in selected if x.kind==kind),Decimal('0')) for kind in types}
        type_summary='\n'.join(f'{kind}: {count} vouchers, {amounts[kind]:,.2f}' for kind,count in types.items())
        refs='\n'.join(str(x.draft.get('reference','')) for x in selected[:10])
        if len(selected)>10:refs+=f'\n+ {len(selected)-10} more checked bills'
        pair_note=''
        if any(x.kind=='Receipt' and x.draft.get('receipt_purpose')!='Room advance' for x in selected):
            pair_note+='Sales and their Receipts are separate entries for the same money.\n'
        if any(x.draft.get('receipt_purpose')=='Room advance' for x in selected):
            pair_note+='New room advances debit the payment accounts and credit the room-advance account.\n'
        if any(x.draft.get('journal_purpose')=='Room advance adjustment'for x in selected):
            pair_note+='Full Sales and advance applications are separate vouchers. Advance Journals debit Room Advance and credit the Sales customer; they do not collect new money.\n'
        if not messagebox.askyesno('Save checked entries to Tally?',f"Company: {self.profile['company']}\n{type_summary}\n\n{refs}\n\n{pair_note}Create these checked vouchers in Tally now? Existing entries will be skipped. Saving stops if a result needs checking.",parent=self.window):return
        from app import DATA
        DATA.mkdir(exist_ok=True)
        profile=copy.deepcopy(self.profile)
        self.start('Checking duplicates and saving checked entries one by one…',lambda:{'saved_items':save_reviewed(self.items,profile,client,DATA/'posting_history.sqlite3',on_progress=self.progress,cancel_event=self.cancel)})

    def export_results(self):
        if self.busy or not self.items:return
        target=filedialog.asksaveasfilename(parent=self.window,title='Export bulk results',defaultextension='.csv',filetypes=[('CSV report','*.csv')],initialfile='billbridge-bulk-results.csv')
        if not target:return
        def safe(value):
            value=str(value or '')
            return "'"+value if value.startswith(('=','+','-','@','\t','\r')) else value
        with open(target,'w',encoding='utf-8-sig',newline='') as stream:
            writer=csv.writer(stream)
            writer.writerow(['File','Type','Bill number','Date','Party','Total','Status','Checked','Message'])
            for item in self.items:
                draft=item.draft
                writer.writerow([safe(x) for x in (Path(item.path).name,item.kind,draft.get('reference',''),draft.get('date',''),draft.get('party',''),draft.get('total',''),item.status,'Yes' if item.reviewed else 'No',item.message)])
        self.note.set('Results exported. This report does not create any Tally entries.')

    def drain(self):
        if not self.window.winfo_exists():return
        try:
            while True:
                action,value=self.events.get_nowait()
                if action=='progress':
                    index,total,item=value
                    self.render_item(item)
                    self.note.set(f'{index} of {total}: {Path(item.path).name} - {item.status}')
                else:
                    self.busy=False
                    for button in self.buttons:button.state(['!disabled'])
                    self.stop_button.state(['disabled'])
                    if action=='done':
                        if isinstance(value,dict) and 'saved_items' in value:
                            self.items=value['saved_items'];self.render()
                            self.note.set('Save finished. Only entries marked Saved were confirmed by Tally. Check Failed or Not processed entries before continuing.')
                            if self.review_only:self.note.set(self.note.get()+' Return to your month and choose Check with Tally to refresh collections.')
                            gst_needs=sum(bool(x.parsed.get('gst_review_required')) for x in self.items)
                            if gst_needs:self.note.set(f'{gst_needs} saved Sales entries need GST correction in Tally. Further entries were stopped. Do not send those Sales again.')
                        else:self.accept_result(value)
                    else:
                        self.note.set('Stopped. '+value)
                        messagebox.showerror('Bulk processing stopped',value,parent=self.window)
        except queue.Empty:pass
        except Exception as exc:
            self.busy=False
            for button in self.buttons:
                if button.winfo_exists():button.state(['!disabled'])
            self.stop_button.state(['disabled'])
            self.app.report_callback_error(type(exc),exc,exc.__traceback__)
        finally:
            if self.window.winfo_exists():self.poll_id=self.window.after(100,self.drain)

    def accept_result(self,value):
        self.items=value;self.render()
        self.note.set('Stopped after the current bill.' if self.cancel.is_set() else 'Finished. Review the statuses above. Only bills marked Saved were confirmed by Tally.')

    def close(self):
        if self.busy:self.stop()
        else:self.window.withdraw()

    def dispose(self):
        if self.window.winfo_exists():
            self.window.after_cancel(self.poll_id)
            self.window.destroy()
