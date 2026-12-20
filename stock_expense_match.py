"""Review unmatched issue accounts together, without changing any existing matches."""
from decimal import Decimal
import re
import tkinter as tk
from tkinter import ttk, messagebox

from stock_workflow import capex_issue_links, digest, direct_links, verify_sources


def missing_expenses(ws):
    if not ws.batch or not ws.masters:
        return []
    lines = ws.decisions['lines']
    linked = capex_issue_links(ws.batch, ws.decisions, direct_links(ws.batch))
    return [row for row in ws.batch['issues']
            if row['id'] not in linked and row['id'] in lines
            and lines[row['id']].get('treatment') != 'CAPEX'
            and not (lines[row['id']].get('expense') or '').strip()]


def expense_accounts(masters):
    def eligible(info):
        parent = info.get('parent', '').strip()
        if parent in ('Fixed Assets', 'INVENTORYS', 'Sundry Creditors', 'Sundry Debtors'):
            return False
        group = (info.get('actual_parent') or parent).strip().casefold()
        # Many ledgers, including bank accounts and debtors, have a resolved parent of Primary.
        return bool(re.search(r'\b(?:expenses?|exps|costs?)\b', group) or
                    group in {'repairs and maintenance', 'salary and wages', 'heat, light and power',
                              'sales & marketing', 'repairs & maintenance'})
    return sorted((name for name, info in masters['ledgers'].items() if name and eligible(info)),
                  key=str.casefold)


def _snapshot(ws):
    if not ws.batch or not ws.masters:
        raise ValueError('Load the review and refresh Tally accounts first.')
    context = ws.context()
    if context[:2] != (ws.batch['company'], ws.batch['guid']):
        raise ValueError('The company changed. Reload the reports first.')
    return (context, id(ws.batch), id(ws.masters), digest([ws.batch, ws.decisions,
            ws.masters['ledgers'], ws.masters.get('cost_centres', {})]))


def _apply(ws, snapshot, choices):
    if ws.app.busy or _snapshot(ws) != snapshot:
        raise ValueError('The review changed or is busy. Reopen missing expenses.')
    verify_sources(ws.batch)
    missing = missing_expenses(ws)
    keys = {x['id'] for x in missing}
    if len(keys) != len(missing) or not set(choices) <= keys:
        raise ValueError('The selected items changed. Reopen missing expenses.')
    accounts = set(expense_accounts(ws.masters))
    lines = ws.decisions['lines']
    updates = {key: name.strip() for key, name in choices.items() if name.strip()}
    if not updates:
        raise ValueError('Choose at least one expense account.')
    for key, name in updates.items():
        if name not in accounts or name == lines[key].get('inventory'):
            raise ValueError('Select an existing expense account from the list for each edited row.')
    # Validate the entire selection before changing even one line.
    for key, name in updates.items():
        lines[key] = dict(lines[key], expense=name)
    ws.edited_ids.update(updates)
    ws.invalidate()
    ws.render()
    left = len(keys) - len(updates)
    ws.notice.set(f'{len(updates)} issue lines matched. {left} still need an expense account. '
                  'Review and choose Check with Tally. Nothing has been posted.')


def open_missing(ws):
    if ws.app.busy:
        return
    try:
        snapshot = _snapshot(ws)
        rows = missing_expenses(ws)
        if not rows:
            ws.notice.set('No consumption lines have a blank expense account in this review.')
            return
        accounts = expense_accounts(ws.masters)
        if not accounts:
            raise ValueError('No expense accounts were found. Refresh Tally accounts or match the line individually.')
    except ValueError as exc:
        ws.error(exc)
        return
    dialog = tk.Toplevel(ws)
    dialog.title('BillBridge | Match missing expenses')
    dialog.transient(ws.winfo_toplevel())
    dialog.geometry(f'{min(1100, dialog.winfo_screenwidth()-70)}x'
                    f'{min(660, dialog.winfo_screenheight()-100, 200+len(rows)*70)}')
    dialog.minsize(700, 280)
    total = sum((Decimal(x['value']) for x in rows), Decimal(0))
    ttk.Label(dialog, text=f'{len(rows)} issue lines without expense accounts    |    ₹{total:,.2f}',
              padding=(12, 10)).pack(anchor='w')
    ttk.Label(dialog, text='Choose an account for each item. Leave a row blank to keep it pending. '
              'Cost centres stay unchanged.', padding=(12, 2)).pack(anchor='w')
    footer = ttk.Frame(dialog, padding=10)
    footer.pack(side='bottom', fill='x')
    body = ttk.Frame(dialog, padding=8)
    body.pack(fill='both', expand=True)
    canvas = tk.Canvas(body, highlightthickness=0)
    scroll = ttk.Scrollbar(body, orient='vertical', command=canvas.yview)
    canvas.configure(yscrollcommand=scroll.set)
    scroll.pack(side='right', fill='y')
    canvas.pack(side='left', fill='both', expand=True)
    grid = ttk.Frame(canvas)
    frame = canvas.create_window(0, 0, window=grid, anchor='nw')
    grid.bind('<Configure>', lambda e: canvas.configure(scrollregion=canvas.bbox('all')))
    canvas.bind('<Configure>', lambda e: canvas.itemconfigure(frame, width=e.width))
    grid.columnconfigure(1, weight=3)
    grid.columnconfigure(4, weight=2)
    for j, label in enumerate(('Date', 'Item', 'Department / store', 'Amount ₹', 'Expense account')):
        ttk.Label(grid, text=label, padding=(6, 7)).grid(row=0, column=j, sticky='w')
    fields = {}
    for i, row in enumerate(rows, 1):
        values = (row['date'], f"{row['code']}  {row['description']}",
                  row['department']+'\n'+row['store'], f"{Decimal(row['value']):,.2f}")
        for j, value in enumerate(values):
            ttk.Label(grid, text=value, wraplength=(105, 208, 140, 100)[j],
                      padding=(6, 8)).grid(row=i, column=j, sticky='e' if j == 3 else 'w')
        box = ttk.Combobox(grid, values=accounts, width=28, height=12, state='readonly')
        box.grid(row=i, column=4, padx=6, pady=4, sticky='ew')
        fields[row['id']] = box

    def apply():
        try:
            _apply(ws, snapshot, {key: box.get() for key, box in fields.items()})
        except ValueError as exc:
            messagebox.showerror('Check expense accounts', str(exc), parent=dialog)
            return
        dialog.destroy()

    ttk.Button(footer, text='Apply to review', command=apply).pack(side='right')
    ttk.Button(footer, text='Cancel', command=dialog.destroy).pack(side='right', padx=8)
    dialog.bind('<Escape>', lambda e: dialog.destroy())
    dialog.grab_set()
