"""Payment Follow-Up tab. Tally reads and Outlook calls run off the UI thread."""
import datetime as dt
import os
import queue
import threading
import time
import tkinter as tk
from pathlib import Path
from tkinter import ttk, filedialog, messagebox

from tally_client import TallyClient
from payment_followup import FollowStore, Invoice, key, read_invoices, read_receivables, valid_email
from payment_files import file_digest, index_pdfs, matches
import payment_outlook as outlook


def table(page, columns):
    frame = ttk.Frame(page)
    frame.pack(fill='both',expand=True)
    view = ttk.Treeview(frame, columns=[c[0] for c in columns],show='headings',selectmode='browse')
    for name,title,width in columns:
        view.heading(name,text=title)
        view.column(name,width=width,minwidth=65,stretch=True)
    vert = ttk.Scrollbar(frame,orient='vertical',command=view.yview)
    hori = ttk.Scrollbar(frame,orient='horizontal',command=view.xview)
    view.configure(yscrollcommand=vert.set,xscrollcommand=hori.set)
    view.grid(row=0,column=0,sticky='nsew')
    vert.grid(row=0,column=1,sticky='ns')
    hori.grid(row=1,column=0,sticky='ew')
    frame.columnconfigure(0,weight=1)
    frame.rowconfigure(0,weight=1)
    return view


class PaymentWorkspace(ttk.Frame):
    def __init__(self,parent,app,monitor=True):
        super().__init__(parent,padding=14)
        self.app = app
        self.monitor = monitor
        self.jobs = {}
        self.results = queue.Queue()
        self.generation = 0
        self.ctx = None
        self.store = None
        self.next_check = time.monotonic()+12
        self.was_visible = False
        self.bills, self.sales, self.mail, self.alert_rows = [],[],[],[]
        self.files = {}
        self.outlook_read = self.sales_read = self.fresh = False
        self.last_read = ''
        head = ttk.Frame(self)
        head.pack(fill='x')
        ttk.Label(head,text='Customer balances and reminders',font=('Segoe UI',12,'bold')).pack(side='left')
        ttk.Button(head,text='Refresh',command=self.refresh).pack(side='right')
        self.company_label = tk.StringVar()
        head.pack_configure(pady=(0,8))
        self.book = ttk.Notebook(self)
        self.book.pack(fill='both',expand=True)
        self.notes = {}
        pages = {}
        for name in ('Overdue invoices','Invoices to email','Flagged email','Alerts'):
            page = ttk.Frame(self.book,padding=10)
            self.book.add(page,text=name)
            pages[name] = page
            note = self.notes[name] = tk.StringVar()
            ttk.Label(page,textvariable=note,wraplength=875,justify='left').pack(anchor='w',pady=(0,8))
        overdue,email,mail,alerts = pages.values()
        self.show_unknown = tk.BooleanVar(value=False)
        bar = ttk.Frame(overdue); bar.pack(fill='x',pady=(0,8))
        ttk.Button(bar,text='Draft payment reminder',command=self.reminder).pack(side='left')
        ttk.Checkbutton(bar,text='Include bills missing a due date',variable=self.show_unknown,command=self.show_bills).pack(side='left',padx=10)
        self.bill_tree = table(overdue,[('customer','Customer',230),('bill','Invoice / bill reference',160),('due','Due date',100),('days','Days overdue',90),('balance','Balance due (₹)',115)])
        dates = ttk.Frame(email); dates.pack(fill='x',pady=(0,5))
        today = dt.date.today()
        self.start = tk.StringVar(value=(today-dt.timedelta(days=29)).isoformat())
        self.end = tk.StringVar(value=today.isoformat())
        for label,var in [('From',self.start),('To',self.end)]:
            ttk.Label(dates,text=label).pack(side='left',padx=(0,4))
            ttk.Entry(dates,textvariable=var,width=12).pack(side='left',padx=(0,8))
        ttk.Button(dates,text='Load invoices',command=self.load_sales).pack(side='left')
        ttk.Button(dates,text='Choose PDF folder',command=self.choose_folder).pack(side='left',padx=8)
        bar = ttk.Frame(email); bar.pack(fill='x',pady=(0,8))
        ttk.Button(bar,text='Prepare Outlook draft',style='Accent.TButton',command=self.email).pack(side='left')
        self.ready_only = tk.BooleanVar()
        ttk.Checkbutton(bar,text='Ready only',variable=self.ready_only,command=self.show_sales).pack(side='left',padx=10)
        self.sales_tree = table(email,[('party','Invoice buyer',180),('number','Invoice',160),('date','Issued',90),('recipient','Recipient',125),('pdf','Invoice PDF',130)])
        self.sales_tree.bind('<Double-1>',lambda _:self.email())
        bar = ttk.Frame(mail); bar.pack(fill='x',pady=(0,8))
        ttk.Button(bar,text='Reply in Outlook',style='Accent.TButton',command=self.reply).pack(side='left')
        self.mail_tree = table(mail,[('from','From',150),('subject','Subject',290),('date','Received',125),('folder','Outlook folder',200)])
        self.mail_tree.bind('<Double-1>',lambda _:self.reply())
        ttk.Button(alerts,text='Mark displayed alerts as seen',command=self.acknowledge).pack(anchor='w',pady=(0,8))
        self.alert_tree = table(alerts,[('date','Detected',140),('note','Change in Tally',570)])
        self.timer = self.after(250,self.poll)
        self.bind('<Destroy>',self.destroying,add='+')

    def destroying(self,event):
        if event.widget is self and self.timer:
            self.after_cancel(self.timer)
            self.timer = None

    def context(self):
        profile = self.app.profile
        scope = profile.get('posting_history_scope') or {}
        return (profile.get('company',''),scope.get('company_guid',''),scope.get('id',''),self.app.vars['port'].get())

    def reset(self):
        self.generation += 1
        self.ctx = self.context()
        self.next_check = time.monotonic()+10
        self.jobs.clear()
        self.store = None
        self.bills, self.sales, self.mail, self.alert_rows = [],[],[],[]
        self.files = {}
        self.sales_read = self.outlook_read = self.fresh = False
        self.last_read = ''
        self.was_visible = False
        for view in (self.bill_tree,self.sales_tree,self.mail_tree,self.alert_tree):
            view.delete(*view.get_children())
        self.company_label.set(self.ctx[0] or 'Load a Tally company profile to see invoices.')
        for n in self.notes.values():
            n.set('Select this screen to refresh.')
        self.app.main_tabs.tab(self,text='Payment Follow-Up')

    def run(self,name,work,done,fail):
        if name in self.jobs:
            return
        generation = self.generation
        self.jobs[name] = generation
        def background():
            try:
                result = work()
            except Exception as exc:
                self.results.put((generation,name,fail,str(exc)))
            else:
                self.results.put((generation,name,done,result))
        threading.Thread(target=background,daemon=True,name='Payment Follow-Up '+name).start()

    def poll(self):
        try:
            if self.context()!=self.ctx:
                self.reset()
            while not self.results.empty():
                generation,name,callback,result = self.results.get_nowait()
                if generation == self.generation:
                    self.jobs.pop(name,None)
                    callback(result)
            visible = self.app.main_tabs.select() == str(self)
            if visible and not self.was_visible:
                self.refresh()
            elif self.monitor and self.ctx[0] and time.monotonic()>=self.next_check and not self.app.busy:
                self.load_bills()
                if visible:
                    self.load_mail()
            self.was_visible = visible
        finally:
            self.timer = self.after(300,self.poll)

    def refresh(self):
        self.load_bills()
        self.load_sales()
        self.load_mail()

    def settings(self, ctx, client):
        from app import DATA
        company,guid,scope,_ = ctx
        if not guid:
            client.companies()
            ids = client._company_guids.get(company,set())
            if len(ids)!=1 or not next(iter(ids)):
                raise ValueError('Open the selected company in TallyPrime, then refresh.')
            guid = next(iter(ids))
        return guid,FollowStore(DATA,(company,guid,scope))

    def load_bills(self):
        if 'bills' in self.jobs:
            return
        self.next_check = time.monotonic()+300
        ctx = self.context()
        if not ctx[0]:
            self.notes['Overdue invoices'].set('Load the hotel’s Tally profile to read outstanding bills.')
            return
        self.notes['Overdue invoices'].set('Checking live bill-wise balances in TallyPrime…')
        def work():
            client = TallyClient(ctx[3])
            guid,store = self.settings(ctx,client)
            now = time.time()
            today = dt.date.today()
            rows,enabled = read_receivables(client,ctx[0],guid,today)
            if rows or enabled=='yes':
                store.record(rows,today,now)
            return store,rows,enabled,store.alerts()
        def done(result):
            self.store,self.bills,flag,alerts = result
            self.fresh = True
            self.last_read = dt.datetime.now().strftime('%d %b %H:%M')
            self.show_bills()
            today = dt.date.today()
            late = sum(bool(b.due and b.due<today) for b in self.bills)
            missing = sum(b.due is None for b in self.bills)
            note = f'{late} overdue · {missing} missing a due date · Checked {self.last_read}. Updates every 5 minutes while BillBridge is open.'
            if flag=='no':
                note += ' Tally reports bill-wise tracking off for this company. Invoices without bill allocations cannot be monitored.'
            self.notes['Overdue invoices'].set(note)
            self.show_alerts(alerts)
        def fail(reason):
            self.fresh = False
            self.notes['Overdue invoices'].set((f'Last checked {self.last_read}. ' if self.last_read else '')+reason)
        self.run('bills',work,done,fail)

    def show_bills(self):
        view = self.bill_tree
        view.delete(*view.get_children())
        today = dt.date.today()
        for i in sorted(range(len(self.bills)),key=lambda i:self.bills[i].due or dt.date.max):
            row = self.bills[i]
            days = row.days(today)
            if days is None and self.show_unknown.get() or days is not None and days>0:
                view.insert('','end',iid=str(i),values=(row.customer,row.number,row.due or 'Check in Tally',days if days is not None else '—',f'{row.balance:,.2f}'))

    def show_alerts(self, alerts):
        prior_ids = {a[0] for a in self.alert_rows}
        self.alert_rows = alerts
        self.alert_tree.delete(*self.alert_tree.get_children())
        for _,stamp,message in alerts:
            self.alert_tree.insert('','end',values=(stamp.replace('T',' '),message))
        self.notes['Alerts'].set(f'{len(alerts)} unread changes to Tally bill-wise balances or due status.')
        self.app.main_tabs.tab(self,text='Payment Follow-Up'+(f' ({len(alerts)})' if alerts else ''))
        if alerts and alerts[0][0] not in prior_ids:
            self.bell()

    def acknowledge(self):
        if self.store and self.alert_rows:
            self.store.acknowledge(max(row[0] for row in self.alert_rows))
            self.show_alerts(self.store.alerts())

    def load_sales(self):
        ctx = self.context()
        note = self.notes['Invoices to email']
        if not ctx[0] or 'sales' in self.jobs:
            return
        try:
            start,end = dt.date.fromisoformat(self.start.get()),dt.date.fromisoformat(self.end.get())
            if start>end:
                raise ValueError()
        except ValueError:
            note.set('Enter a valid date range using YYYY-MM-DD.')
            return
        self.sales_read = False
        note.set('Reading sales invoices and checking the selected PDF folder…')
        def work():
            client = TallyClient(ctx[3])
            guid,store = self.settings(ctx,client)
            sales = read_invoices(client,ctx[0],guid,start,end)
            folder = store.folder()
            warning = ''
            try:
                index,count = index_pdfs(folder)
            except (ValueError,OSError) as exc:
                index,count,warning = {},0,str(exc)
            return store,sales,{r.guid:matches(index,r,ctx[0]) for r in sales},count,folder,warning
        def done(result):
            self.store,self.sales,self.files,count,folder,warning = result
            self.sales_read = True
            self.show_sales()
            ready = sum(self.ready(i) for i in self.sales)
            folders = f'{count} PDFs checked in {folder}.' if folder else 'Choose the folder containing the issued invoice PDFs.'
            note.set(f'{len(self.sales)} sales invoices · {ready} ready for {start} to {end}. '+(warning or folders))
        self.run('sales',work,done,note.set)

    def ready(self, invoice):
        return len(invoice.contacts)==1 and valid_email(invoice.contacts[0]) and len(self.files.get(invoice.guid,[]))==1

    def show_sales(self):
        self.sales_tree.delete(*self.sales_tree.get_children())
        for i in sorted(range(len(self.sales)),key=lambda i:not self.ready(self.sales[i])):
            row = self.sales[i]
            if self.ready_only.get() and not self.ready(row):
                continue
            n = len(self.files.get(row.guid,[]))
            self.sales_tree.insert('','end',iid=str(i),values=(row.customer,row.number,row.date,
                row.contacts[0] if len(row.contacts)==1 and valid_email(row.contacts[0]) else 'Choose recipient',
                'Matched' if n==1 else f'Choose from {n}' if n else 'Choose PDF'))

    def choose_folder(self):
        if not self.store or 'sales' in self.jobs:
            self.notes['Invoices to email'].set('Wait for the Tally company check, then choose the PDF folder.')
            return
        folder = filedialog.askdirectory(parent=self,title='Choose the issued invoice PDF folder',initialdir=self.store.folder() or None)
        if folder:
            self.store.set_folder(folder)
            self.load_sales()

    def load_mail(self):
        note = self.notes['Flagged email']
        if 'mail' in self.jobs:
            return
        self.outlook_read = False
        note.set('Reading flagged incoming messages from Classic Outlook…')
        def work():
            with outlook.session() as app:
                return outlook.flagged_messages(app)
        def done(result):
            self.mail,warnings = result
            self.outlook_read = True
            self.mail_tree.delete(*self.mail_tree.get_children())
            for i,row in enumerate(self.mail):
                self.mail_tree.insert('','end',iid=str(i),values=(row['sender'],row['subject'],row['received'],row['folder']))
            note.set(f'{len(self.mail)} flagged incoming messages. '+(' '.join(warnings) if warnings else 'Select a message to reply in its original thread.'))
        self.run('mail',work,done,lambda e:note.set('Classic Outlook could not refresh. '+e))

    def selected(self,tree,rows):
        selection = tree.selection()
        if selection:
            return rows[int(selection[0])]
        messagebox.showinfo('Payment Follow-Up','Select a row first.',parent=self)

    def reply(self):
        if not self.outlook_read:
            return
        row = self.selected(self.mail_tree,self.mail)
        if row:
            def work():
                with outlook.session() as app:
                    outlook.reply_draft(app,row['store'],row['entry'])
            self.run('reply',work,lambda _:self.notes['Flagged email'].set('Reply opened in Classic Outlook for your review.'),self.problem)

    def problem(self, reason):
        messagebox.showerror('Payment Follow-Up',reason,parent=self)

    def email(self):
        if self.sales_read:
            row = self.selected(self.sales_tree,self.sales)
            if row:
                self.compose(row,self.files.get(row.guid,[]))

    def reminder(self):
        if not self.fresh:
            self.notes['Overdue invoices'].set('Refresh Tally balances before drafting a reminder.')
            return
        bill = self.selected(self.bill_tree,self.bills)
        if not bill:
            return
        if not bill.due or bill.due>=dt.date.today():
            self.problem('Check the due date in Tally before drafting an overdue reminder.')
            return
        ctx = self.context()
        def work():
            client = TallyClient(ctx[3])
            guid,store = self.settings(ctx,client)
            rows = read_invoices(client,ctx[0],guid,bill.date,bill.date)
            found = [r for r in rows if key(r.customer)==key(bill.customer) and key(bill.number) in (key(r.number),key(r.reference))]
            if len(found)!=1:
                return Invoice('',bill.customer,bill.number,'',bill.date,'',()),[]
            try:
                index,_ = index_pdfs(store.folder())
            except (ValueError,OSError):
                index = {}
            return found[0],matches(index,found[0],ctx[0])
        self.run('match',work,lambda result:self.compose(*result,bill=bill),self.problem)

    def compose(self, invoice, files, bill=None):
        ctx = self.context()
        window = tk.Toplevel(self)
        window.title('Review payment reminder' if bill else 'Review invoice email')
        window.transient(self.winfo_toplevel())
        window.grab_set()
        page = ttk.Frame(window,padding=14);page.pack(fill='both',expand=True)
        ttk.Label(page,text=invoice.customer+'  ·  '+invoice.number,font=('Segoe UI',13,'bold')).pack(anchor='w')
        ttk.Label(page,text=f'Due {bill.due}   ·   Balance ₹{bill.balance:,.2f}' if bill else f'Invoice date {invoice.date}').pack(anchor='w',pady=(2,10))
        ttk.Label(page,text='Recipient email').pack(anchor='w')
        address = tk.StringVar(value=invoice.contacts[0] if len(invoice.contacts)==1 and valid_email(invoice.contacts[0]) else '')
        recipient_bar = ttk.Frame(page)
        recipient_bar.pack(fill='x')
        ttk.Combobox(recipient_bar,textvariable=address,values=invoice.contacts,width=44).pack(side='left',fill='x',expand=True)
        def select_contact():
            def work():
                with outlook.session() as app:
                    return outlook.select_recipient(app)
            def chosen(value):
                if value and window.winfo_exists():
                    address.set(value)
            self.run('contact',work,chosen,lambda reason:feedback.set(reason) if window.winfo_exists() else None)
        ttk.Button(recipient_bar,text='Outlook contacts…',command=select_contact).pack(side='left',padx=(6,0))
        ttk.Label(page,text='Issued invoice PDF').pack(anchor='w',pady=(10,0))
        filename = tk.StringVar(value=files[0][0] if len(files)==1 else '')
        pdf = ttk.Combobox(page,textvariable=filename,values=[p for p,_ in files],width=64,state='readonly')
        pdf.pack(fill='x')
        def choose():
            selected = filedialog.askopenfilename(parent=window,title='Select the issued PDF for '+invoice.number,filetypes=[('Invoice PDF','*.pdf')])
            if selected:
                filename.set(selected)
        actions = ttk.Frame(page);actions.pack(fill='x',pady=8)
        ttk.Button(actions,text='Choose PDF…',command=choose).pack(side='left')
        def preview():
            try:
                path = Path(filename.get())
                if path.suffix.lower()!='.pdf' or not path.is_file():
                    raise ValueError('Choose an invoice PDF first.')
                os.startfile(path)
            except (ValueError,OSError) as exc:
                messagebox.showinfo('Invoice PDF',str(exc),parent=window)
        ttk.Button(actions,text='View PDF',command=preview).pack(side='left',padx=6)
        feedback = tk.StringVar(value='Review the recipient and attachment before opening the draft.')
        ttk.Label(page,textvariable=feedback,wraplength=490).pack(anchor='w',pady=5)
        def open_draft():
            if 'draft' in self.jobs:
                feedback.set('Another draft is opening in Outlook. Try again when it opens.')
                return
            to = address.get().strip()
            path = Path(filename.get())
            if not valid_email(to) or path.suffix.lower()!='.pdf' or not path.is_file():
                feedback.set('Enter or select one email address and choose the issued invoice PDF.')
                return
            if self.context()!=ctx:
                window.destroy()
                return
            expected = dict(files).get(str(path))
            button.configure(state='disabled')
            feedback.set('Checking the attachment and opening Classic Outlook…')
            def work():
                if expected and file_digest(path)!=expected:
                    raise ValueError('The matched PDF changed. Refresh invoices and review the attachment again.')
                subject = f'Invoice {invoice.number}'
                body = f'Dear {invoice.customer or "Customer"},\n\nPlease find invoice {invoice.number}, dated {invoice.date:%d %b %Y}, attached.'
                if bill:
                    client = TallyClient(ctx[3])
                    guid,_ = self.settings(ctx,client)
                    latest,_ = read_receivables(client,ctx[0],guid,dt.date.today())
                    if bill not in latest:
                        raise ValueError('The Tally balance or due date changed. Refresh and review the bill again.')
                    subject = f'Payment follow-up for invoice {invoice.number}'
                    body += f'\n\nOur records show a remaining balance of ₹{bill.balance:,.2f}, due on {bill.due:%d %b %Y}. Please let us know the payment status.'
                with outlook.session() as app:
                    outlook.invoice_draft(app,to,subject,body+'\n\nRegards,\nAccounts\n'+ctx[0],path)
            def failed(reason):
                if window.winfo_exists():
                    feedback.set(reason)
                    button.configure(state='normal')
            self.run('draft',work,lambda _:window.destroy() if window.winfo_exists() else None,failed)
        button = ttk.Button(page,text='Open Outlook draft',style='Accent.TButton',command=open_draft)
        button.pack(anchor='e',pady=(6,0))

