"""Company-specific OTA channel settings."""
from copy import deepcopy
import sqlite3
import tkinter as tk
from tkinter import ttk, messagebox
from ota_registry import load_companies, save_companies


class OtaCompaniesFrame(ttk.Frame):
    def __init__(self, parent, owner, changed=None):
        super().__init__(parent, padding=14)
        self.owner = owner
        self.changed = changed
        self.company = owner.company
        saved = load_companies(owner._data_dir(), self.company)
        self.rows, self.revision = saved['companies'], saved['revision']
        self.selected = None
        self.name = tk.StringVar()
        self.active = tk.BooleanVar(value=True)
        self.status = tk.StringVar(value=self.company)
        ttk.Label(self, text='OTA companies', style='Title.TLabel').pack(anchor='w')
        ttk.Label(self, text='Manage booking channel names and the exact labels used by your source reports.', wraplength=820).pack(anchor='w', pady=6)
        ttk.Label(self, textvariable=self.status, style='Sub.TLabel', wraplength=820).pack(anchor='w', pady=6)
        footer = ttk.Frame(self)
        footer.pack(side='bottom', fill='x', pady=8)
        form = ttk.Frame(footer)
        form.pack(fill='x', pady=10)
        form.columnconfigure(1, weight=1)
        ttk.Label(form, text='Company name').grid(row=0, column=0, sticky='w', padx=(0,12))
        ttk.Entry(form, textvariable=self.name).grid(row=0, column=1, sticky='ew')
        ttk.Checkbutton(form, text='Active', variable=self.active).grid(row=0, column=2, padx=12)
        ttk.Label(form, text='Aliases, one per line').grid(row=1, column=0, sticky='nw', pady=8)
        self.aliases = tk.Text(form, height=3, font=('Segoe UI', 10), wrap='word')
        self.aliases.grid(row=1, column=1, columnspan=2, sticky='ew', pady=8)
        ttk.Button(footer, text='New company', command=self.new).pack(side='left')
        ttk.Button(footer, text='Delete selected', command=self.delete).pack(side='left', padx=8)
        ttk.Button(footer, text='Save company', command=self.save, style='Accent.TButton').pack(side='right')
        box = ttk.Frame(self)
        box.pack(fill='both', expand=True)
        box.rowconfigure(0, weight=1)
        box.columnconfigure(0, weight=1)
        self.table = ttk.Treeview(box, columns=('name', 'aliases', 'status'), show='headings', selectmode='browse', height=8)
        for key, label, width in (('name', 'OTA company', 220), ('aliases', 'Source aliases', 450), ('status', 'Status', 100)):
            self.table.heading(key, text=label)
            self.table.column(key, width=width, minwidth=90)
        y = ttk.Scrollbar(box, command=self.table.yview)
        x = ttk.Scrollbar(box, orient='horizontal', command=self.table.xview)
        self.table.configure(yscrollcommand=y.set, xscrollcommand=x.set)
        self.table.grid(row=0,column=0,sticky='nsew')
        y.grid(row=0,column=1,sticky='ns')
        x.grid(row=1,column=0,sticky='ew')
        self.table.bind('<<TreeviewSelect>>', self.select)
        self.render()

    def render(self):
        self.table.delete(*self.table.get_children())
        for index, row in enumerate(self.rows):
            self.table.insert('', 'end', iid=str(index), values=(row['name'], ', '.join(row['aliases']), 'Active' if row['active'] else 'Inactive'))

    def select(self, event=None):
        selected = self.table.selection()
        if not selected:
            return
        self.selected = int(selected[0])
        row = self.rows[self.selected]
        self.name.set(row['name'])
        self.active.set(row['active'])
        self.aliases.delete('1.0', 'end')
        self.aliases.insert('1.0', '\n'.join(row['aliases']))

    def new(self):
        self.selected = None
        self.table.selection_remove(*self.table.selection())
        self.name.set('')
        self.active.set(True)
        self.aliases.delete('1.0', 'end')

    def persist(self, rows):
        if self.owner.company != self.company or self.owner.app.profile.get('company') != self.company:
            raise ValueError('The selected company changed. Reopen OTA Review.')
        if not self.owner._allowed():
            return
        saved = save_companies(self.owner._data_dir(), self.company, rows, self.revision)
        self.rows, self.revision = saved['companies'], saved['revision']
        self.render()
        self.new()
        self.status.set('Saved for ' + self.company)
        self.owner.render()
        if self.changed:
            self.changed()

    def save(self):
        row = {'name': self.name.get().strip(), 'aliases': [s.strip() for s in self.aliases.get('1.0', 'end-1c').splitlines() if s.strip()], 'active': self.active.get()}
        rows = deepcopy(self.rows)
        if self.selected is None:
            rows.append(row)
        else:
            rows[self.selected] = row
        try:
            self.persist(rows)
        except (ValueError, OSError, sqlite3.Error) as error:
            messagebox.showerror('Check OTA company', str(error), parent=self)

    def delete(self):
        if self.selected is None:
            return
        if not messagebox.askyesno('Delete OTA company?', 'Remove ' + self.rows[self.selected]['name'] + ' from this company’s OTA list?', parent=self):
            return
        try:
            self.persist([row for index, row in enumerate(self.rows) if index != self.selected])
        except (ValueError, OSError, sqlite3.Error) as error:
            messagebox.showerror('Check OTA company', str(error), parent=self)
