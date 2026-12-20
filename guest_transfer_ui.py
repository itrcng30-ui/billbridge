"""Guest transfer review in the monthly workspace. SPDX-License-Identifier: MIT"""
import tkinter as tk
from tkinter import messagebox, ttk

from guest_transfers import review_link


def display_rows(rows):
    """Group only non-actionable lines from the very same source voucher."""
    from decimal import Decimal
    grouped={}
    visible=[]
    for i,r in enumerate(rows):
        bill=r['bill']
        if (r['status']=='Review' and bill.get('issue') and bill.get('key')
                and not any(r.get(k) for k in ('checkout','candidates','reviewed'))):
            key=(bill['day'],bill['ref'],bill['key'])
            indices=grouped.setdefault(key,[])
            if not indices:visible.append(indices)
            indices.append(i)
        else:visible.append([i])
    result={}
    for indices in visible:
        idx=indices[0]
        group=[rows[i]['bill'] for i in indices]
        if len(group)<2 or {x['side'] for x in group}!={'in','out'}:
            result.update((i,rows[i]) for i in indices)
            continue
        sides={side:sum(Decimal(x['amount']) for x in group if x['side']==side) for side in ('in','out')}
        balance=sides['out']-sides['in']
        legs='  •  '.join(('Debit' if x['side']=='out' else 'Credit')+' ₹'+x['amount'] for x in group)
        possible=sorted({ref for i in indices for ref in rows[i].get('possible',[])})
        result[idx]=dict(rows[idx],combined=legs,net=f'{balance:.2f}',status='Review both sides',
                         possible=possible,note=' '.join(dict.fromkeys(rows[i].get('note','') for i in indices)))
    return result

def pending_count(rows):
    return sum(r['status']!='Matched + credited' for r in display_rows(rows).values())

def _label(f):
    return '  ·  '.join(filter(None, [f['ref'], f['day'], 'Room ' + f['room'] if f['room'] else '',
                                      ' '.join(f['guest'].split()), '₹' + f['amount']]))


def _pair_text(row):
    bill = row['bill']
    if row.get('combined'):
        return (f"{bill['ref']}  •  {bill['day']}  •  Room {bill['room']}  •  {bill['guest']}\n"
                f"{row['combined']}  •  Net debit ₹{row['net']} in one voucher. Check the folio before linking."
                + ('\nPossible receiving bills   '+', '.join(row['possible']) if row['possible'] else ''))
    if bill['side'] == 'in':
        return 'Checkout credit   ' + _label(bill)
    text = 'Original debit   ' + _label(bill)
    if row['checkout']:
        text += '\nCheckout credit   ' + _label(row['checkout'])
    elif row['possible']:
        text += '\nCheck receiving bills   ' + ', '.join(row['possible'])
    return text


class TransferWindow:
    def __init__(self, owner):
        self.owner = owner
        self.register = owner.result['guest_transfers']
        self.window = win = tk.Toplevel(owner)
        win.title('BillBridge  •  Guest transfers')
        win.transient(owner.winfo_toplevel())
        win.geometry('%dx%d' % (min(1100, win.winfo_screenwidth()-65), min(635, win.winfo_screenheight()-95)))
        frame = ttk.Frame(win, padding=14)
        frame.pack(fill='both', expand=True)
        self.visible=display_rows(self.register['rows'])
        rows=list(self.visible.values())
        waiting = sum(r['status'] == 'Waiting for checkout' for r in rows)
        matched = sum(bool(r['checkout']) for r in rows)
        review = sum(r['status'] in ('Review','Review both sides') for r in rows)
        ttk.Label(frame, text=f"Through {owner.period['to']}    |    {waiting} waiting    •    {matched} linked    •    {review} rows to review",
                  font=('Segoe UI', 13, 'bold')).pack(anchor='w')
        ttk.Label(frame, text='Upload the latest GSTR and IDS XML, then check with Tally. Matching runs on every check. '
                  'A link records the allocation only. It never posts or reverses a voucher.', wraplength=900).pack(anchor='w', pady=(4,8))
        if self.register['warnings']:
            ttk.Label(frame, text=' '.join(self.register['warnings']), foreground='#92400e', wraplength=900).pack(anchor='w')
        searchbar = ttk.Frame(frame)
        searchbar.pack(fill='x', pady=(0,8))
        ttk.Label(searchbar, text='Find bill, guest or room').pack(side='left')
        self.search = tk.StringVar(win)
        ttk.Entry(searchbar, textvariable=self.search).pack(side='left', padx=8, fill='x', expand=True)
        ttk.Button(searchbar, text='Check with Tally', command=self.refresh).pack(side='right')
        specs = [('date','Date',95), ('bill','Original bill',155), ('room','Room',70), ('guest','Guest',170),
                 ('total','Amount (₹)',100), ('checkout','Receiving bill',160), ('destination','To room',70), ('status','Status',165)]
        self.table = owner._table(frame, [c[0] for c in specs], specs, height=7)
        self.detail = tk.StringVar(win)
        ttk.Label(frame, textvariable=self.detail, wraplength=950, justify='left').pack(anchor='w', pady=(8,5))
        panel = ttk.Frame(frame)
        panel.pack(fill='x')
        ttk.Label(panel, text='From the guest folio').pack(side='left')
        self.choice = ttk.Combobox(panel, state='disabled')
        self.choice.pack(side='left', fill='x', expand=True, padx=8)
        self.confirm = ttk.Button(panel, text='Confirm pair', command=self.save)
        self.confirm.pack(side='left')
        self.remove = ttk.Button(panel, text='Remove link', command=lambda:self.save(True))
        self.remove.pack(side='left', padx=6)
        ttk.Button(panel, text='Close', command=win.destroy).pack(side='right')
        self.table.bind('<<TreeviewSelect>>', self.select)
        self.choice.bind('<<ComboboxSelected>>', lambda e:self.confirm.state(['!disabled']))
        self.search.trace_add('write', self.render)
        self.render()

    def render(self, *_):
        self.table.delete(*self.table.get_children())
        query = self.search.get().casefold().strip()
        for idx, row in self.visible.items():
            if query not in (_pair_text(row) + ' ' + row['status']).casefold():
                continue
            a = row['bill'] if row['bill']['side']=='out' or row.get('combined') else {}
            b = (row['checkout'] if a else row['bill']) or {}
            self.table.insert('', 'end', iid=str(idx), values=(row['bill']['day'], a.get('ref','—'), a.get('room',''),
                              ' '.join(row['bill']['guest'].split()), ('Net '+row['net'] if row.get('combined') else row['bill']['amount']), b.get('ref','—'),
                              b.get('room',''), row['status']))
        first = self.table.get_children()
        if first:
            self.table.selection_set(first[0])
        self.select()

    def select(self, *_):
        self.choice.set('')
        self.choice.configure(values=(), state='disabled')
        self.confirm.state(['disabled'])
        self.remove.state(['disabled'])
        selected = self.table.selection()
        if not selected:
            self.detail.set('No matching transfer rows in this check.')
            return
        self.row = r = self.visible[int(selected[0])]
        self.detail.set(_pair_text(r) + '\n' + r['note'])
        if r['candidates']:
            self.choice.configure(values=[_label(b) for b in r['candidates']], state='readonly')
        if r['reviewed']:
            self.remove.state(['!disabled'])

    def refresh(self):
        self.window.destroy()
        self.owner.check(after_check=self.owner.open_guest_transfers)

    def save(self, remove=False):
        if not self.owner._ensure_month() or self.owner.result.get('guest_transfers') is not self.register:
            messagebox.showinfo('Reopen Guest transfers', 'The month or check changed.', parent=self.window)
            return
        if not self.owner._allowed() or not self.owner._files_current():
            return
        idx = self.choice.current()
        if not remove and idx < 0:
            return
        checkout = None if remove else self.row['candidates'][idx]
        question = ('Remove this saved folio confirmation?' if remove else
                    'Does the receiving folio confirm this transfer?\n' + _label(checkout))
        if not messagebox.askyesno('Guest transfers', _label(self.row['bill']) + '\n\n' + question +
                                   '\n\nThis only changes the BillBridge review. Tally stays unchanged.', parent=self.window):
            return
        try:
            review_link(self.owner._data_dir(), self.register, self.row, checkout)
        except (ValueError, OSError) as exc:
            messagebox.showerror('Recheck guest transfers', str(exc), parent=self.window)
            return
        self.refresh()


def open_transfers(owner):
    if not owner._ensure_month() or not owner._files_current():
        return
    if 'guest_transfers' not in owner.result:
        owner.check(after_check=owner.open_guest_transfers)
        return
    prior = getattr(owner, 'guest_transfer_window', None)
    if prior and prior.window.winfo_exists():
        prior.window.destroy()
    owner.guest_transfer_window = TransferWindow(owner)
