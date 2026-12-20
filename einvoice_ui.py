"""Review reusable billing details and optionally read saved Tally buyer records."""
from copy import deepcopy
from datetime import date
import json
from tempfile import NamedTemporaryFile
from pathlib import Path
import tkinter as tk
from tkinter import ttk, messagebox

from einvoice_details import KEY, dispatch_errors, policy, policy_errors, record_errors


def save_profile_if_current(path, before, updated):
    path.parent.mkdir(parents=True, exist_ok=True)
    with NamedTemporaryFile(mode='w', encoding='utf-8', dir=path.parent, delete=False) as stream:
        temporary = Path(stream.name)
    try:
        temporary.write_text(json.dumps(updated, ensure_ascii=False, indent=2), encoding='utf-8')
        if before != (path.read_bytes() if path.is_file() else None):
            raise ValueError('The saved settings changed. Reopen this form to use the latest details.')
        temporary.replace(path)
    finally:
        temporary.unlink(missing_ok=True)


class EInvoiceDetailsWindow:
    def __init__(self, owner):
        self.owner = owner
        self.baseline = deepcopy(owner.app.profile)
        self.company = self.baseline.get('company', '')
        self.path = Path(owner._data_dir()) / 'profile.json'
        self.disk_before = self.path.read_bytes() if self.path.is_file() else None
        self.value = deepcopy(policy(self.baseline)) or dict(version=1, company=self.company, enabled=True, buyers={}, hotel={})
        self.window = tk.Toplevel(owner.winfo_toplevel())
        self.window.title('BillBridge - e-Invoice details')
        width = min(1060, self.window.winfo_screenwidth() - 50)
        height = min(770, self.window.winfo_screenheight() - 90)
        self.window.geometry(f'{width}x{height}')
        self.window.minsize(min(900, width), min(650, height))
        self.window.protocol('WM_DELETE_WINDOW', self.close)
        self.vars = {key: tk.StringVar(master=self.window) for key in ('gstin', 'name', 'place', 'pincode', 'state', 'country', 'source', 'effective_from')}
        self.confirmed = tk.BooleanVar(master=self.window, value=False)
        self.check_enabled = tk.BooleanVar(master=self.window, value=self.value.get('enabled') is True)
        hotel = self.value.get('hotel', {})
        self.hotel_enabled = tk.BooleanVar(master=self.window, value=hotel.get('enabled') is True)
        self.hotel_confirmed = tk.BooleanVar(master=self.window, value=hotel.get('confirmed') is True)
        self.hotel_state = tk.StringVar(master=self.window, value=hotel.get('state', self.baseline.get('state', '')))
        self.hotel_source = tk.StringVar(master=self.window, value=hotel.get('source', ''))
        dispatch = self.value.get('dispatch') or {}
        self.dispatch_vars = {key: tk.StringVar(master=self.window, value=dispatch.get(key, ''))
                              for key in ('name', 'state', 'place', 'pincode', 'source')}
        self.dispatch_confirmed = tk.BooleanVar(master=self.window, value=dispatch.get('confirmed') is True)
        for var in self.dispatch_vars.values():
            var.trace_add('write', lambda *_: self.dispatch_confirmed.set(False))
        self.search = tk.StringVar(master=self.window)
        self.note = tk.StringVar(master=self.window, value='Review an actual invoice. The paying account and hotel State do not supply a buyer address.')
        self._loading = False
        self.dirty = False
        self._build()
        self.render_buyers()
        self.new_buyer()
        for value in self.vars.values():
            value.trace_add('write', self.edited)
        for value in (self.hotel_state,self.hotel_source):
            value.trace_add('write',lambda *_:self.hotel_confirmed.set(False))
        self.address.bind('<<Modified>>', self.address_edited)
        self.window.transient(owner.winfo_toplevel())

    def _build(self):
        box = ttk.Frame(self.window, padding=14); box.pack(fill='both', expand=True)
        ttk.Label(box, text='e-Invoice details for future bills', style='Title.TLabel').pack(anchor='w')
        ttk.Label(box, text=self.company, wraplength=980).pack(anchor='w', pady=(3, 5))
        ttk.Checkbutton(box, text='Check confirmed billing details before posting new registered-buyer Sales', variable=self.check_enabled).pack(anchor='w')
        ttk.Label(box, text='B2C guests keep their existing treatment. OTA / travel-agent payments do not replace the genuine GST buyer.', wraplength=980).pack(anchor='w', pady=(2, 8))
        tabs = ttk.Notebook(box); tabs.pack(fill='both', expand=True)
        buyers = ttk.Frame(tabs, padding=10); hotel = ttk.Frame(tabs, padding=14)
        tabs.add(buyers, text='1. Buyer billing details'); tabs.add(hotel, text='2. Hotel Place of Supply')
        dispatch_tab = ttk.Frame(tabs, padding=14)
        tabs.add(dispatch_tab, text='3. Hotel dispatch address')
        dispatch_tab.columnconfigure(1, weight=1)
        for row, (key, label) in enumerate((('name', 'Dispatch from name'), ('state', 'State'),
                                            ('place', 'Locality or city'), ('pincode', 'PIN'), ('source', 'Address evidence'))):
            ttk.Label(dispatch_tab, text=label).grid(row=row, column=0, sticky='w', padx=(0, 12), pady=4)
            ttk.Entry(dispatch_tab, textvariable=self.dispatch_vars[key]).grid(row=row, column=1, sticky='ew')
        ttk.Label(dispatch_tab, text='Address, one line per row').grid(row=5, column=0, sticky='nw')
        self.dispatch_address = tk.Text(dispatch_tab, height=6, wrap='word')
        self.dispatch_address.grid(row=5, column=1, sticky='ew')
        self.dispatch_address.insert('1.0', '\n'.join((self.value.get('dispatch') or {}).get('address', [])))
        self.dispatch_address.edit_modified(False)
        self.dispatch_address.bind('<<Modified>>', self.dispatch_address_edited)
        ttk.Checkbutton(dispatch_tab, text='I have verified this supplying property and its dispatch address',
                        variable=self.dispatch_confirmed).grid(row=6, column=1, sticky='w', pady=8)
        buyers.columnconfigure(1, weight=1); buyers.rowconfigure(0, weight=1)
        left = ttk.Frame(buyers); left.grid(row=0, column=0, sticky='nsew', padx=(0, 12))
        ttk.Label(left, text='Remembered buyers / GSTIN').pack(anchor='w')
        ttk.Entry(left, textvariable=self.search, width=29).pack(fill='x', pady=5)
        self.table = ttk.Treeview(left, columns=('name', 'gstin'), show='headings', height=12, selectmode='browse')
        self.table.heading('name', text='Buyer'); self.table.column('name', width=160)
        self.table.heading('gstin', text='GSTIN'); self.table.column('gstin', width=140)
        scroll = ttk.Scrollbar(left, command=self.table.yview); self.table.configure(yscrollcommand=scroll.set)
        self.table.pack(side='left', fill='both', expand=True); scroll.pack(side='right', fill='y')
        self.table.bind('<<TreeviewSelect>>', self.choose_buyer)
        self.search.trace_add('write', lambda *_: self.render_buyers())
        right = ttk.Frame(buyers); right.grid(row=0, column=1, sticky='nsew'); right.columnconfigure(1, weight=1)
        fields = (('gstin', 'Actual buyer GSTIN'), ('name', 'Buyer legal / invoice name'), ('place', 'Billing locality / city'),
                  ('pincode', 'Billing PIN (6 digits)'), ('state', 'Buyer registration State'), ('country', 'Country'),
                  ('effective_from', 'Applies from (YYYY-MM-DD)'), ('source', 'Address evidence / document'))
        for row, (key, label) in enumerate(fields):
            ttk.Label(right, text=label).grid(row=row, column=0, sticky='w', padx=(0, 10), pady=3)
            ttk.Entry(right, textvariable=self.vars[key], width=42).grid(row=row, column=1, sticky='ew', pady=3)
        ttk.Label(right, text='Actual billing address\n(one line per row)').grid(row=8, column=0, sticky='nw', pady=5)
        self.address = tk.Text(right, height=4, wrap='word', font=('Segoe UI', 10)); self.address.grid(row=8, column=1, sticky='nsew', pady=5)
        right.rowconfigure(8, weight=1)
        ttk.Checkbutton(right, text='I verified these billing details and the Applies from date', variable=self.confirmed).grid(row=9, column=0, columnspan=2, sticky='w', pady=5)
        actions = ttk.Frame(right); actions.grid(row=10, column=0, columnspan=2, sticky='ew', pady=5)
        ttk.Button(actions, text='Remember this buyer', command=self.remember_buyer, style='Accent.TButton').pack(side='left')
        ttk.Button(actions, text='New buyer', command=self.new_buyer).pack(side='left', padx=8)
        ttk.Button(actions, text='Use selected Tally bill as a proposal', command=self.propose_selected).pack(side='left')
        ttk.Button(right, text='Read saved buyer details by GSTIN', command=self.lookup_buyer).grid(row=11, column=0, columnspan=2, sticky='w', pady=(3,0))
        ttk.Label(hotel, text='Hotel supply location is separate from the buyer registration State.', style='Title.TLabel', wraplength=900).pack(anchor='w')
        ttk.Label(hotel, text='For hotel accommodation, section 12(3)(b) places supply at the property. Restaurant / catering services follow where performed under section 12(4). Enable this rule only for Sales supplied at this property; review other services separately.', wraplength=900).pack(anchor='w', pady=10)
        ttk.Checkbutton(hotel, text='These Sales are hotel / restaurant services supplied at the confirmed property State', variable=self.hotel_enabled).pack(anchor='w', pady=5)
        form = ttk.Frame(hotel); form.pack(fill='x', pady=8); form.columnconfigure(1, weight=1)
        for row, (label, var) in enumerate((('Actual property State', self.hotel_state), ('Evidence / service location note', self.hotel_source))):
            ttk.Label(form, text=label).grid(row=row, column=0, sticky='w', padx=(0, 12), pady=5)
            ttk.Entry(form, textvariable=var, width=65).grid(row=row, column=1, sticky='ew', pady=5)
        ttk.Checkbutton(hotel, text='I confirm the property State and that this local service rule applies to these Sales', variable=self.hotel_confirmed).pack(anchor='w', pady=10)
        ttk.Label(hotel, text='A different buyer billing State remains unchanged. The app checks the source Place of Supply and holds a mismatch; it does not silently replace it, change GST rates, create a Ship To address or submit an IRN.', wraplength=900).pack(anchor='w', pady=10)
        footer = ttk.Frame(box); footer.pack(side='bottom', fill='x', pady=(9, 0))
        ttk.Button(footer, text='Save settings for future invoices', command=self.save, style='Accent.TButton').pack(side='right')
        ttk.Button(footer, text='Cancel', command=self.close).pack(side='right', padx=8)
        ttk.Label(box, textvariable=self.note, wraplength=980).pack(side='bottom', anchor='w', pady=(7, 0))

    def edited(self, *_):
        if not self._loading:
            self.dirty = True
            self.confirmed.set(False)

    def address_edited(self, _=None):
        if self.address.edit_modified():
            self.edited()
            self.address.edit_modified(False)

    def fill(self, gstin, record, proposal=False):
        self._loading = True
        try:
            for key, var in self.vars.items():
                var.set(gstin if key == 'gstin' else record.get(key, ''))
            self.address.delete('1.0', 'end'); self.address.insert('1.0', '\n'.join(record.get('address', [])))
            self.address.edit_modified(False)
            self.confirmed.set(record.get('confirmed') is True and not proposal)
            self.dirty = False
        finally:
            self._loading = False

    def new_buyer(self):
        if self.dirty:
            messagebox.showinfo('Remember the current buyer', 'Remember this buyer first, or close with Cancel to discard your changes.', parent=self.window); return
        self.fill('', dict(effective_from=date.today().isoformat(), country='India'))

    def render_buyers(self):
        for iid in self.table.get_children(): self.table.delete(iid)
        query = self.search.get().casefold().strip()
        for gstin, record in sorted(self.value.get('buyers', {}).items(), key=lambda pair: str(pair[1].get('name', '')).casefold()):
            if query and query not in (gstin + ' ' + str(record.get('name', ''))).casefold(): continue
            self.table.insert('', 'end', iid=gstin, values=(record.get('name', ''), gstin))

    def choose_buyer(self, _=None):
        selected = self.table.selection()
        if not selected: return
        if self.dirty:
            self.note.set('Remember the edited buyer before selecting another. Your current fields have been kept.'); return
        gstin = selected[0]; self.fill(gstin, self.value['buyers'][gstin])

    def dispatch_address_edited(self, _=None):
        if self.dispatch_address.edit_modified():
            self.dispatch_confirmed.set(False)
            self.dispatch_address.edit_modified(False)

    def current_record(self):
        # Drain a pending Text modified event before reading confirmation.
        self.window.update_idletasks()
        record = {key: var.get().strip() for key, var in self.vars.items() if key != 'gstin'}
        record.update(address=[line.strip() for line in self.address.get('1.0', 'end').splitlines() if line.strip()], confirmed=self.confirmed.get())
        return self.vars['gstin'].get().strip().upper(), record

    def remember_buyer(self):
        gstin, record = self.current_record(); errors = record_errors(gstin, record)
        if errors:
            messagebox.showerror('Complete buyer billing details', '\n'.join(errors), parent=self.window); return False
        previous = self.value.setdefault('buyers', {}).get(gstin, {})
        for key in ('room_agent_ledger', 'source_names'):
            if previous.get(key):
                record[key] = deepcopy(previous[key])
        self.value['buyers'][gstin] = deepcopy(record)
        self.dirty = False; self.render_buyers()
        self.note.set('Buyer remembered in this form. Choose Save settings to keep it for this company and GSTIN. Existing Tally bills are unchanged.')
        return True

    def propose_selected(self):
        if self.dirty:
            messagebox.showinfo('Keep the edited buyer', 'Remember the edited buyer first. Your current fields have been kept.', parent=self.window); return
        selected = self.owner.table.selection() if hasattr(self.owner, 'table') else ()
        rows = getattr(self.owner, 'visible_rows', {})
        row = rows.get(selected[0]) if selected else None
        if not row or row.get('kind') != 'Sales':
            messagebox.showinfo('Select a Sales bill', 'Select the actual registered-buyer Sales bill in the monthly list first, then reopen e-Invoice details.', parent=self.window); return
        vouchers = self.owner.result.get('sales_snapshot', {}).get('vouchers', [])
        found = [v for v in vouchers if v.get('date') == row.get('date') and row.get('invoice') in (v.get('reference'), v.get('voucher_number'))]
        if len(found) != 1 or not found[0].get('party_gstin'):
            messagebox.showinfo('Use the original buyer document', 'No unique saved registered-buyer bill was found. Enter the actual buyer details from its document.', parent=self.window); return
        sale = found[0]
        record = {key: sale.get(field, '') for key, field in (('name', 'buyer_name'), ('state', 'buyer_state'), ('country', 'buyer_country'), ('place', 'bill_to_place'), ('pincode', 'buyer_pincode'))}
        record.update(address=deepcopy(sale.get('billing_address', [])), effective_from=sale['date'], source='Tally bill ' + row['invoice'] + ' / ' + sale['date'])
        self.fill(sale['party_gstin'], record, proposal=True)
        self.note.set('Proposal only: check the original document and confirm.'if record['address']else'This older check has no billing-address data. Close, run Check with Tally, and reopen this proposal; or enter the actual document details.')

    def lookup_buyer(self):
        if not self.owner._allowed():
            return
        gstin = self.vars['gstin'].get().strip().upper()
        day = self.vars['effective_from'].get().strip()
        if self.dirty and (self.address.get('1.0','end').strip() or any(self.vars[key].get().strip() for key in ('name','place','pincode','source'))):
            messagebox.showinfo('Keep buyer edits', 'Remember the edited buyer before reading another proposal.', parent=self.window)
            return
        from tally_buyer_details import read_buyer_details
        from tally_client import TallyClient
        port = self.owner.app.vars['port'].get()

        def form_values():
            return ([variable.get() for variable in self.vars.values()], self.address.get('1.0','end'), self.confirmed.get())

        before = form_values()

        def done(rows):
            if not self.window.winfo_exists() or self.owner.app.profile != self.baseline:
                return
            if before != form_values():
                self.note.set('The buyer form changed while Tally was being read. Your edits are still in the form.')
                return
            if len(rows) != 1:
                self.note.set('More than one saved address matches this GSTIN. Verify the actual buyer address.' if rows else
                              'No matching saved buyer details. In TallyPrime, use Alt+L Fetch Details Using GSTIN/UIN, then verify and save the buyer record.')
                return
            self.fill(gstin, rows[0], proposal=True)
            self.note.set('Proposal from saved Tally details. Verify the actual customer address and fill any missing locality or PIN before confirming.')

        self.owner.app.run_job('Reading saved buyer details from Tally…',
                               lambda: read_buyer_details(TallyClient(port), self.baseline, gstin, day), done)

    def save(self):
        self.window.update_idletasks()
        if not self.owner._allowed(): return
        if self.owner.app.profile != self.baseline or self.owner.company != self.company:
            messagebox.showerror('Settings changed', 'The company or profile changed. Close and reopen e-Invoice details; your old form has not overwritten anything.', parent=self.window); return
        if self.dirty:
            messagebox.showinfo('Remember the edited buyer', 'Choose Remember this buyer before saving settings, or Cancel to discard the edit.', parent=self.window); return
        value = deepcopy(self.value)
        value.update(version=1, company=self.company, enabled=self.check_enabled.get(), hotel=dict(enabled=self.hotel_enabled.get(), confirmed=self.hotel_confirmed.get(), state=self.hotel_state.get().strip(), source=self.hotel_source.get().strip()))
        dispatch = {key: var.get().strip() for key, var in self.dispatch_vars.items()}
        dispatch.update(address=self.dispatch_address.get('1.0', 'end').strip().splitlines(),
                        confirmed=self.dispatch_confirmed.get())
        errors = policy_errors(value, self.company)
        if any(dispatch.values()):
            errors.extend(dispatch_errors(dispatch))
            if not dispatch['confirmed'] or not dispatch['source']:
                errors.append('Confirm the dispatch address and enter its evidence.')
            value['dispatch'] = dispatch
        else:
            value.pop('dispatch', None)
        for gstin, record in value.get('buyers', {}).items(): errors.extend(record_errors(gstin, record))
        if errors:
            messagebox.showerror('Review e-Invoice settings', '\n'.join(errors), parent=self.window); return
        updated = deepcopy(self.baseline); updated[KEY] = value
        try:
            save_profile_if_current(self.path, self.disk_before, updated)
        except (OSError, ValueError) as error:
            messagebox.showerror('Could not save e-Invoice settings', str(error), parent=self.window); return
        self.owner.app.load_profile(updated)
        self.owner.result = {}
        if getattr(self.owner, 'active_key', ''): self.owner._persist()
        self.owner.render()
        self.owner.note.set('e-Invoice settings saved locally. Run Check with Tally and prepare the posting list again. Existing vouchers and IRNs are unchanged.')
        self.close()

    def close(self):
        if getattr(self.owner, 'einvoice_window', None) is self: self.owner.einvoice_window = None
        if self.window.winfo_exists(): self.window.destroy()


def open_details(owner, buyer=None):
    if not owner._allowed(): return
    if not owner.app.profile.get('company'):
        messagebox.showinfo('Load the company', 'Load the actual Tally company profile first.', parent=owner); return
    existing = getattr(owner, 'einvoice_window', None)
    if existing and existing.window.winfo_exists(): existing.window.lift(); return
    window = owner.einvoice_window = EInvoiceDetailsWindow(owner)
    if buyer:
        gstin, day = buyer
        saved = window.value.get('buyers', {}).get(gstin)
        if saved:
            window.fill(gstin, saved)
        else:
            window.fill(gstin, dict(effective_from=day,country='India'))
            window.lookup_buyer()
