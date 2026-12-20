"""One-screen buyer correction for a selected unposted Sales bill."""
from copy import deepcopy
from pathlib import Path
import tkinter as tk
from tkinter import ttk, messagebox

from bill_buyer import buyer_decision, buyer_issue, company_fields, same_company_name, valid_gstin
from bill_buyer import missing_registered_name, registered_name_suggestion
from einvoice_details import KEY, policy, record_errors
from monthly_workflow import _month_path, check_review_source, save_month
from ota_buyers import ids_guest_name
from report_corrections import inspect_bill, save_bill_correction
from tally_buyer_details import read_buyer_details
from tally_client import TallyClient


def open_bill_buyer(owner, reference, day, reason, parent=None):
    if not buyer_issue(reason) or not owner._ensure_month() or not owner._files_current():
        return
    vouchers = owner.result.get('sales_snapshot', {}).get('vouchers', [])
    if any(sale.get('date') == day and reference in (sale.get('reference'), sale.get('voucher_number'))
           and not sale.get('cancelled') and not sale.get('optional') for sale in vouchers):
        messagebox.showinfo('Bill already in Tally', 'Open the existing Tally voucher to review its buyer.', parent=parent or owner)
        return
    existing = getattr(owner, 'bill_buyer_window', None)
    if existing and existing.window.winfo_exists():
        existing.window.lift()
        return
    owner.bill_buyer_window = BillBuyerWindow(owner, reference, day, reason, parent)
    owner.bill_buyer_window.load()


class BillBuyerWindow:
    def __init__(self, owner, reference, day, reason, parent=None):
        self.owner = owner
        self.reference, self.day, self.reason = reference, day, reason
        self.name_only = missing_registered_name(reason)
        self.profile = deepcopy(owner.app.profile)
        self.company = owner.company
        self.period, self.reports = deepcopy(owner.period), deepcopy(owner.reports)
        self.port = owner.app.vars['port'].get()
        self.folder = Path(owner._data_dir())
        self.profile_path = self.folder / 'profile.json'
        self.profile_before = self.profile_path.read_bytes() if self.profile_path.exists() else None
        self.month_path = _month_path(self.folder, self.company, owner.active_key)
        self.month_stamp = self.stamp()
        self.source = None
        self.loaded_gstin = ''
        self.evidence = ''
        self.saving = False
        self.window = tk.Toplevel(parent or owner.winfo_toplevel())
        self.window.title('BillBridge - Fix buyer')
        self.window.transient(parent or owner.winfo_toplevel())
        self.window.protocol('WM_DELETE_WINDOW', self.close)
        self.window.columnconfigure(0, weight=1)
        box = ttk.Frame(self.window, padding=16)
        box.grid(sticky='nsew')
        box.columnconfigure(0, weight=1)
        title = 'Registered buyer name missing' if self.name_only else 'Who was this bill issued to?'
        ttk.Label(box, text=title, style='Title.TLabel').grid(row=0, sticky='w')
        ttk.Label(box, text=f'{reference}   ·   {day}').grid(row=1, sticky='w', pady=(2, 8))
        self.report_label = ttk.Label(box, wraplength=510)
        self.report_label.grid(row=2, sticky='w')
        self.mode = tk.StringVar(self.window)
        choices = ttk.Frame(box)
        choices.grid(row=3, sticky='w', pady=(8, 6))
        for label, mode in (('Company with GSTIN', 'company'), ('Guest without GSTIN', 'guest')):
            ttk.Radiobutton(choices, text=label, value=mode, variable=self.mode,
                            command=self.choose).pack(side='left', padx=(0, 16))
        self.guest_box = ttk.Frame(box)
        self.guest_box.columnconfigure(0, weight=1)
        ttk.Label(self.guest_box, text='Guest name on the invoice').grid(row=0, sticky='w')
        self.guest = tk.StringVar(self.window)
        self.guest_entry = ttk.Entry(self.guest_box, textvariable=self.guest, width=38)
        self.guest_entry.grid(row=1, sticky='ew', pady=(2, 6))
        self.company_box = ttk.Frame(box)
        self.company_box.columnconfigure(1, weight=1)
        self.fields = {}
        self.entries = {}
        for row, (key, label) in enumerate((('gstin', 'Company GSTIN'), ('name', 'Company on invoice'),
                                             ('place', 'City / locality'), ('pincode', 'PIN code'))):
            ttk.Label(self.company_box, text=label).grid(row=row, column=0, sticky='w', padx=(0, 12), pady=3)
            variable = self.fields[key] = tk.StringVar(self.window)
            entry = self.entries[key] = ttk.Entry(self.company_box, textvariable=variable, width=34)
            entry.grid(row=row, column=1, sticky='ew', pady=3)
        ttk.Label(self.company_box, text='Billing address').grid(row=4, column=0, sticky='nw', pady=3)
        self.address = tk.Text(self.company_box, height=5, width=34, wrap='word', font=('Segoe UI', 10),
                               borderwidth=1, relief='solid', highlightthickness=0)
        self.address.grid(row=4, column=1, sticky='ew', pady=3)
        self.detail = tk.StringVar(self.window)
        ttk.Label(self.company_box, textvariable=self.detail, wraplength=510).grid(row=5, columnspan=2, sticky='w', pady=(3, 0))
        self.note = tk.StringVar(self.window, value='Reading this bill…')
        ttk.Label(box, textvariable=self.note, wraplength=510, justify='left').grid(row=5, sticky='w', pady=(8, 5))
        actions = ttk.Frame(box)
        actions.grid(row=6, sticky='e', pady=(5, 0))
        ttk.Button(actions, text='Cancel', command=self.close).pack(side='left', padx=(0, 8))
        self.next_button = None
        self.batch = getattr(owner, 'posting_window', None)
        self.remaining = ()
        if self.batch and parent is not None and getattr(self.batch,'window',None) is parent:
            self.remaining = self.batch.remaining_buyers(reference, day)
        if self.remaining:
            self.next_button = ttk.Button(actions, text='Save & next buyer', style='Accent.TButton',
                                          command=lambda:self.save(next_buyer=True))
            self.next_button.pack(side='right',padx=(8,0))
            self.next_button.state(['disabled'])
        self.save_button = ttk.Button(actions, text='Save & recheck' if self.batch else 'Save buyer',
                                      style='TButton' if self.remaining else 'Accent.TButton', command=self.save)
        self.save_button.pack(side='left')
        self.save_button.state(['disabled'])
        if self.name_only:
            choices.grid_remove()
            for row in (2, 3, 4):
                for widget in self.company_box.grid_slaves(row=row):
                    widget.grid_remove()
            self.entries['gstin'].state(['readonly'])
            self.save_button.configure(text='Confirm name & recheck')
            if self.next_button is not None:
                self.next_button.configure(text='Confirm & next buyer')
        else:
            self.fields['gstin'].trace_add('write', self.number_changed)
        self.window.bind('<Escape>', lambda _: self.close())
        self.window.grab_set()

    def stamp(self):
        if self.month_path.exists():
            stat = self.month_path.stat()
            return stat.st_mtime_ns, stat.st_size
        return None

    def current(self):
        owner = self.owner
        return (owner.company == self.company and owner.period == self.period
                and owner._selected_period() == self.period and owner.reports == self.reports
                and owner.app.profile == self.profile and owner.app.vars['port'].get() == self.port
                and self.month_stamp == self.stamp()
                and self.profile_before == (self.profile_path.read_bytes() if self.profile_path.exists() else None))

    def load(self):
        def done(bill):
            if not self.window.winfo_exists():
                return
            if bill.get('buyer_conflicts'):
                self.note.set('The sales report lists different buyers on this bill. Check its rows in Correct bill data.')
                return
            self.source = bill['buyer']
            self.report_label.configure(text='Sales report   ' + (self.source.get('name') or 'Buyer name missing')
                                        + '   ' + (self.source.get('gstin') or ''))
            if self.name_only:
                try:
                    name = registered_name_suggestion(self.profile, self.source, self.day)
                except ValueError as exc:
                    self.show_error(str(exc))
                    return
                self.mode.set('company')
                self.fields['gstin'].set(self.source['gstin'].strip().upper())
                self.fields['name'].set(name)
                if name:
                    self.entries['name'].state(['readonly'])
                    self.report_label.configure(text='Confirmed for this GSTIN   •   ' + name)
                    self.note.set('Confirm only if this company is named on the issued invoice.')
                else:
                    self.note.set('No confirmed name for this date. Enter the company name printed on the invoice.')
                    self.entries['name'].focus_set()
                self.detail.set('Only the missing name on this bill will change. The GSTIN and saved company details stay the same.')
                self.company_box.grid(row=4, sticky='ew')
                self.save_button.state(['!disabled'])
                if self.next_button is not None:
                    self.next_button.state(['!disabled'])
                return
            if bill.get('can_edit_xml'):
                self.guest.set(ids_guest_name(self.reference, bill['xml']['narration']))
            gstin = self.source.get('gstin', '').strip().upper()
            self.fields['gstin'].set(gstin)
            saved = policy(self.profile).get('buyers', {}).get(gstin, {})
            if (buyer_issue(self.reason) == 'address' or
                    ('source buyer name differs' in self.reason.casefold() and same_company_name(self.source.get('name'), saved.get('name')))):
                self.mode.set('company')
            self.choose()
        self.owner.app.run_job('Reading the buyer on the selected bill…',
            lambda: inspect_bill(self.reports, self.period, self.reference, self.day, self.profile),
            done, on_error=self.show_error)

    def choose(self):
        self.company_box.grid_remove()
        self.guest_box.grid_remove()
        if self.source is None:
            return
        mode = self.mode.get()
        self.save_button.state(['!disabled'] if mode else ['disabled'])
        if self.next_button is not None:
            self.next_button.state(['!disabled'] if mode else ['disabled'])
        if mode == 'guest':
            self.guest_box.grid(row=4, sticky='ew')
            self.note.set('Check the name on the invoice. This guest bill will be excluded from e-invoicing.')
            if not self.guest.get():
                self.guest_entry.focus_set()
        elif mode == 'company':
            self.company_box.grid(row=4, sticky='ew')
            self.note.set('Check these details against the issued invoice.')
            self.lookup()
        else:
            self.note.set('Choose the buyer named on the issued invoice.')

    def number_changed(self, *_):
        self.loaded_gstin = ''
        self.evidence = ''
        self.fill({}, locked=False)
        gstin = self.fields['gstin'].get().strip().upper()
        if self.mode.get() == 'company' and valid_gstin(gstin):
            self.window.after_idle(lambda: self.lookup() if self.window.winfo_exists() else None)

    def fill(self, proposal, locked=False):
        gstin = self.fields['gstin'].get().strip().upper()
        values = company_fields(self.source or {}, gstin, proposal)
        for key in ('name', 'place', 'pincode'):
            self.fields[key].set(values[key])
            self.entries[key].state(['readonly'] if locked and key != 'name' else ['!readonly'])
        self.address.configure(state='normal')
        self.address.delete('1.0', 'end')
        self.address.insert('1.0', '\n'.join(values['address']))
        if locked:
            self.address.configure(state='disabled')
        self.detail.set('')

    def lookup(self):
        gstin = self.fields['gstin'].get().strip().upper()
        if self.mode.get() != 'company' or not valid_gstin(gstin) or self.loaded_gstin == gstin:
            return
        if self.owner.app.busy:
            return
        self.loaded_gstin = gstin
        if gstin in policy(self.profile).get('ota_payer_gstins', []):
            self.note.set('This is the booking agent’s GSTIN. Enter the company GSTIN printed on the invoice.')
            return
        saved = policy(self.profile).get('buyers', {}).get(gstin, {})
        if saved and not record_errors(gstin, saved):
            self.fill(saved, locked=True)
            self.evidence = saved.get('source', '')
            self.detail.set('Saved for this GSTIN. Confirm the address applies on ' + self.day + '.')
            return
        self.note.set('Looking up the company address in Tally…')
        def done(rows, failure=''):
            if not self.window.winfo_exists() or self.loaded_gstin != gstin:
                return
            proposal = rows[0] if len(rows) == 1 else {}
            self.fill(proposal)
            self.evidence = proposal.get('source', '')
            scope = 'Use this billing address from ' + self.day + ' for this GSTIN.'
            self.detail.set(('Tally mailing name   ' + proposal['name'] + '\n' + scope) if proposal else scope)
            if self.mode.get() == 'company':
                if proposal:
                    missing = [label for key, label in (('place', 'city'), ('pincode', 'PIN'), ('address', 'address')) if not proposal.get(key)]
                    self.note.set('Add the ' + ' and '.join(missing) + ' from the invoice.' if missing else 'Check the address from Tally against the invoice.')
                elif failure:
                    self.note.set('Tally lookup could not finish. Enter the billing details from the invoice. ' + failure)
                elif rows:
                    self.note.set('Tally has several addresses for this GSTIN. Enter the address printed on this invoice.')
                else:
                    self.note.set('Tally has no saved address for this GSTIN. Enter the address printed on the invoice.')
        self.owner.app.run_job('Reading the buyer address from Tally…',
            lambda: read_buyer_details(TallyClient(self.port), self.profile, gstin, self.day),
            done, on_error=lambda text: done([], text))

    def show_error(self, text):
        self.saving = False
        if self.window.winfo_exists():
            self.note.set(str(text))

    def save(self,next_buyer=False):
        if self.saving or self.source is None or not self.owner._allowed():
            return
        try:
            check_review_source(self.folder, self.company, self.period, self.reports)
            if next_buyer and (not self.remaining or self.batch is not self.owner.posting_window
                    or not self.batch.window.winfo_exists()
                    or self.remaining != self.batch.remaining_buyers(self.reference,self.day)):
                raise ValueError('The buyer list changed. Recheck amounts before continuing.')
            if not self.current() or not self.owner._files_current():
                raise ValueError('This bill or its settings changed. Close this screen and reopen the bill.')
            gstin = self.fields['gstin'].get().strip().upper()
            fields = {k: self.fields[k].get().strip() for k in ('name', 'place', 'pincode')}
            fields['address'] = [line.strip() for line in self.address.get('1.0', 'end').splitlines() if line.strip()]
            changes, record = buyer_decision(self.profile, self.source, self.reference, self.day, self.reason,
                self.mode.get(), gstin, fields, self.evidence, self.guest.get())
            self.owner.invalidate_sales_preview()
        except (ValueError, OSError) as exc:
            self.note.set(str(exc))
            return
        self.saving = True
        confirmed = 'Unregistered guest' if self.mode.get() == 'guest' else 'Registered company'
        reason = confirmed + ' confirmed from issued bill ' + self.reference
        def finish(correction):
            if not self.current():
                self.show_error('The reports or buyer settings changed. Reopen this bill before saving.')
                return
            try:
                check_review_source(self.folder, self.company, self.period, self.reports)
            except (ValueError, OSError) as exc:
                self.show_error(str(exc))
                return
            owner = self.owner
            session = deepcopy(owner.session)
            reports = self.reports
            if correction:
                from approved_decisions import carry_forward
                session.setdefault('original_reports', self.reports)
                session.setdefault('report_corrections', []).append(correction['audit'])
                session['approved_adjustments'] = carry_forward(session.get('approved_adjustments', {}), owner.result)
                reports = correction['reports']
            session.update(period=self.period, reports=reports, result={})
            save_month(self.folder, self.company, owner.active_key, session)
            owner.session, owner.reports, owner.result = session, reports, {}
            failure = ''
            if record:
                updated = deepcopy(self.profile)
                updated[KEY]['buyers'][gstin] = record
                try:
                    from einvoice_ui import save_profile_if_current
                    save_profile_if_current(self.profile_path, self.profile_before, updated)
                    owner.app.profile = updated
                except (ValueError, OSError) as exc:
                    failure = str(exc)
            self.saving = False
            self.close()
            owner.render()
            if failure:
                messagebox.showwarning('Company address still needs saving', failure, parent=owner)
            posting = getattr(owner, 'posting_window', None)
            if posting and posting.window.winfo_exists():
                was_queued = self.batch is posting and bool(getattr(posting,'buyer_rows',()))
                posting.source_corrected()
                if next_buyer and not failure and self.batch is posting and posting.continue_buyers(self.remaining):
                    return
                if was_queued:
                    posting.queue_filter.set('All new bills')
                posting.refresh()
            else:
                owner.check()
        if changes:
            self.owner.app.run_job('Saving the buyer on this bill…',
                lambda: save_bill_correction(self.reports, self.period, self.company, self.folder, self.reference,
                                             self.day, {'buyer': changes}, reason, profile=self.profile),
                finish, on_error=self.show_error)
        else:
            try:
                finish(None)
            except (ValueError, OSError) as exc:
                self.show_error(exc)

    def close(self):
        if self.saving:
            return
        if getattr(self.owner, 'bill_buyer_window', None) is self:
            self.owner.bill_buyer_window = None
        if self.window.winfo_exists():
            self.window.destroy()
