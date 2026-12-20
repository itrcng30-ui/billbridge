"""Grouped review of the current checked month for Tally batch selection."""
from collections import Counter, defaultdict
from datetime import datetime
import tkinter as tk
from tkinter import messagebox, ttk

from einvoice_review import ADDRESS, B2C, BUYER_MISMATCH, COMPLETE, DISPATCH, GROUPS, IRN, OTA_BUYER, OTA_PAYER, REVIEW, ZERO, pending_tally_vouchers, review_rows


class EInvoiceReviewWindow:
    def __init__(self, owner):
        self.owner = owner
        self.result = owner.result
        profile = owner.app.profile
        local_state = profile.get('state', '') if profile.get('sales_tax_policy', {}).get('mode') == 'Tally flat local tax' else ''
        from ota_registry import load_companies
        companies = load_companies(owner._data_dir(), self.result['company'])['companies']
        self.rows = list(review_rows(self.result, local_state, companies, profile.get("einvoice_details")))
        window = self.window = tk.Toplevel(owner)
        window.title('BillBridge | Review e-Invoices')
        window.geometry(f'{min(1130, window.winfo_screenwidth()-35)}x{min(720, window.winfo_screenheight()-85)}')
        box = ttk.Frame(window, padding=12)
        box.pack(fill='both', expand=True)
        ttk.Label(box, text='Review e-Invoices', style='Title.TLabel').pack(anchor='w')
        period = self.result['period']
        checked = datetime.fromisoformat(self.result['checked_at']).astimezone().strftime('%d %b %H:%M')
        ttk.Label(box, text=f'{period["from"]} to {period["to"]}   •   Tally checked {checked}').pack(anchor='w', pady=(2,5))
        pending = pending_tally_vouchers(self.result)
        total = str(len(pending)) if pending is not None else 'Refresh'
        ttk.Label(box, text=f'{total} active Tally Sales with a buyer GSTIN and no IRN in this period.').pack(anchor='w')
        counts = Counter(row['status'] for row in self.rows)
        gstins = {row['gstin'] for row in self.rows if row['status']==ADDRESS and row['gstin']}
        ttk.Label(box, text=(f'{counts[ADDRESS]} need buyer details across {len(gstins)} GSTINs   •   '
                  f'{counts[OTA_PAYER]} OTA payer bills excluded   •   {counts[OTA_BUYER]} need OTA buyer confirmation   •   {counts[DISPATCH]} need dispatch details only   •   {counts[COMPLETE]} passed address checks   •   '
                  f'{counts[BUYER_MISMATCH]} buyer mismatches   •   {counts[REVIEW]} need review   •   '
                  f'{counts[B2C]} B2C   •   {counts[IRN]} have IRN'),
                  wraplength=950).pack(anchor='w', pady=(0,8))
        buttons = ttk.Frame(box)
        buttons.pack(fill='x', pady=(0,8))
        self.filter = tk.StringVar(master=window, value='Pending review')
        self.search = tk.StringVar(master=window)
        ttk.Combobox(buttons, textvariable=self.filter, values=('Pending review','All invoices',*GROUPS),
                     state='readonly', width=24).pack(side='left')
        ttk.Entry(buttons, textvariable=self.search).pack(side='left', fill='x', expand=True, padx=8)
        ttk.Label(buttons, text='Search GSTIN, buyer or bill').pack(side='left')
        table_box = ttk.Frame(box)
        table_box.pack(fill='both', expand=True)
        self.table = ttk.Treeview(table_box, columns=('date','voucher','amount','status'), selectmode='extended')
        self.table.heading('#0', text='Buyer GSTIN / invoice')
        self.table.column('#0', width=340, minwidth=180)
        for key, label, width in (('date','Date',90),('voucher','Tally voucher no.',145),('amount','Amount',96),('status','Review status',170)):
            self.table.heading(key, text=label)
            self.table.column(key, width=width, minwidth=75, anchor='e' if key=='amount' else 'w')
        scroll = ttk.Scrollbar(table_box, orient='vertical', command=self.table.yview)
        self.table.configure(yscrollcommand=scroll.set)
        scroll.pack(side='right', fill='y')
        self.table.pack(side='left', fill='both', expand=True)
        self.detail = tk.StringVar(master=window, value='Expand a buyer group and select a bill to see its details.')
        ttk.Label(box, textvariable=self.detail, wraplength=880).pack(anchor='w', pady=7)
        footer = ttk.Frame(box)
        footer.pack(fill='x')
        ttk.Button(footer, text='Select bills with complete details', command=self.select_complete).pack(side='left')
        ttk.Button(footer, text='Copy selection', command=self.copy_selected).pack(side='left', padx=(8,0))
        ttk.Button(footer, text='Read selected buyer GST details', command=self.lookup_selected).pack(side='left', padx=8)
        ttk.Button(footer, text='Refresh from Tally', command=self.refresh).pack(side='right')
        ttk.Label(box, text='In Tally, open Alt+Z → Send for e-Invoicing. Select only reviewed vouchers and check the count before Send.',
                  wraplength=880).pack(anchor='w', pady=(7,0))
        self.visible = {}
        self.filter.trace_add('write', self.render)
        self.search.trace_add('write', self.render)
        self.table.bind('<<TreeviewSelect>>', self.show_detail)
        self.render()

    def render(self, *_):
        for item in self.table.get_children():
            self.table.delete(item)
        self.visible.clear()
        grouped = defaultdict(list)
        choice = self.filter.get()
        term = self.search.get().strip().casefold()
        for row in self.rows:
            status = row['status']
            if choice == 'Pending review' and status in (B2C, IRN, ZERO):
                continue
            if choice in GROUPS and status != choice:
                continue
            if term and not any(term in str(row[key]).casefold() for key in ('buyer','gstin','reference','voucher')):
                continue
            grouped[row['gstin'] or status].append(row)
        for group, rows in sorted(grouped.items()):
            name = rows[0]['buyer'] if rows[0]['gstin'] else ''
            label = f'{group}  {name}'.strip()
            parent = self.table.insert('', 'end', text=f'{label} ({len(rows)})', open=bool(term) or len(rows)==1)
            for row in sorted(rows, key=lambda r:(r['date'],r['reference'])):
                item = self.table.insert(parent, 'end', text=row['reference'], values=(
                    row['date'],row['voucher'],row['amount'],row['status']))
                self.visible[item] = row

    def show_detail(self, _=None):
        selected = self.table.selection()
        row = self.visible.get(selected[0]) if selected else None
        if row:
            sale = row['sale']
            address = sale.get('billing_address') or sale.get('buyer_address') or []
            address_text = ', '.join(address + [str(v) for v in (sale.get('bill_to_place'),sale.get('buyer_pincode')) if v])
            place = sale.get('place_of_supply')
            self.detail.set(' · '.join(text for text in (row['buyer'], row['gstin'], address_text,
                f'Place of supply {place}' if place else '', ' '.join(row['issues'])) if text))
        else:
            self.detail.set('Expand a buyer group and select a bill to see its details.')

    def copy_selected(self):
        if self.owner.result is not self.result or not self.owner._files_current():
            messagebox.showinfo('Refresh the review', 'The month or report changed. Refresh from Tally first.', parent=self.window)
            return
        selected = [self.visible.get(item) for item in self.table.selection()]
        if not selected or any(row is None or row['status'] != COMPLETE for row in selected):
            messagebox.showinfo('Select individual bills with complete details',
                'Select individual bills that have passed buyer and hotel dispatch checks.', parent=self.window)
            return
        self.window.clipboard_clear()
        self.window.clipboard_append('\n'.join(f'{row["date"]}\t{row["voucher"]}\t{row["reference"]}' for row in selected))
        self.detail.set(f'Copied {len(selected)} bill references. Select them in Tally and verify the Send count.')

    def select_complete(self):
        self.filter.set(COMPLETE)
        self.search.set('')
        selected = list(self.visible)
        for item in selected:
            self.table.item(self.table.parent(item), open=True)
        self.table.selection_set(selected)
        if not selected:
            self.detail.set('No invoices currently pass the buyer and hotel dispatch checks.')

    def refresh(self):
        self.window.destroy()
        self.owner.open_einvoice_review()

    def lookup_selected(self):
        selected = self.table.selection()
        row = self.visible.get(selected[0]) if len(selected) == 1 else None
        if not row or not row['gstin']:
            self.detail.set('Select one registered-buyer bill first.')
            return
        from einvoice_ui import open_details
        open_details(self.owner, buyer=(row['gstin'], row['date']))
