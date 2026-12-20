"""Search existing ledger names without creating or guessing an account."""
import tkinter as tk
from tkinter import ttk


def matching_ledgers(values,query):
    """Keep exact supplied names; every search word must occur in the name."""
    words=str(query or'').casefold().split()
    return tuple(name for name in dict.fromkeys(str(value)for value in values)
                 if all(word in name.casefold()for word in words))


class SearchableLedgerCombo(ttk.Combobox):
    """A normal Combobox with an explicit F4/double-click search window.

    The native values option stays authoritative, so existing callers may
    refresh it with configure(values=...) without maintaining another list.
    Searching and cancelling never change the original textvariable.
    """
    def __init__(self,master=None,**kwargs):
        super().__init__(master,**kwargs)
        self._search_window=None
        self._search_matches=()
        self.bind('<F4>',self.open_search,add='+')
        self.bind('<Double-Button-1>',self.open_search,add='+')
        self.bind('<Destroy>',self._destroy_search,add='+')

    def open_search(self,event=None):
        # Alt+F4 must keep its normal window-close behaviour.
        if event is not None and getattr(event,'state',0)&(0x8|0x20000):return
        if self.instate(['disabled']):return 'break'
        if self._search_window is not None and self._search_window.winfo_exists():
            self._search_window.lift();self._search_entry.focus_set();return 'break'
        window=tk.Toplevel(self)
        self._search_window=window
        window.title('Find an existing Tally ledger')
        window.transient(self.winfo_toplevel())
        window.geometry('620x440');window.minsize(420,300)
        box=ttk.Frame(window,padding=14);box.pack(fill='both',expand=True)
        ttk.Label(box,text='Search by any words in the ledger name.').pack(anchor='w')
        self._search_query=tk.StringVar(master=window)
        self._search_entry=ttk.Entry(box,textvariable=self._search_query)
        self._search_entry.pack(fill='x',pady=(6,5))
        self._search_count=tk.StringVar(master=window)
        ttk.Label(box,textvariable=self._search_count).pack(anchor='w',pady=(0,6))
        frame=ttk.Frame(box);frame.pack(fill='both',expand=True)
        frame.rowconfigure(0,weight=1);frame.columnconfigure(0,weight=1)
        self._search_list=tk.Listbox(frame,exportselection=False,activestyle='dotbox',
                                     font='TkDefaultFont',selectmode='browse')
        vertical=ttk.Scrollbar(frame,orient='vertical',command=self._search_list.yview)
        horizontal=ttk.Scrollbar(frame,orient='horizontal',command=self._search_list.xview)
        self._search_list.configure(yscrollcommand=vertical.set,xscrollcommand=horizontal.set)
        self._search_list.grid(row=0,column=0,sticky='nsew')
        vertical.grid(row=0,column=1,sticky='ns');horizontal.grid(row=1,column=0,sticky='ew')
        ttk.Label(box,text='Select the exact ledger, then choose Use selected.').pack(anchor='w',pady=(8,6))
        buttons=ttk.Frame(box);buttons.pack(fill='x')
        ttk.Button(buttons,text='Cancel',command=self._cancel_search).pack(side='right')
        self._search_use=ttk.Button(buttons,text='Use selected',command=self._choose_search)
        self._search_use.pack(side='right',padx=(0,8))
        self._search_use.state(['disabled'])
        self._search_query.trace_add('write',lambda *_:self._filter_search())
        self._search_list.bind('<<ListboxSelect>>',self._search_selection_changed)
        self._search_list.bind('<Double-Button-1>',self._choose_search)
        window.bind('<Return>',self._choose_search)
        window.bind('<Escape>',self._cancel_search)
        self._search_entry.bind('<Down>',self._focus_search_list)
        window.protocol('WM_DELETE_WINDOW',self._cancel_search)
        self._filter_search()
        window.grab_set();self._search_entry.focus_set()
        return 'break'

    def _filter_search(self):
        if self._search_window is None:return
        values=self.tk.splitlist(self.cget('values'))
        self._search_matches=matching_ledgers(values,self._search_query.get())
        self._search_list.delete(0,'end')
        for name in self._search_matches:self._search_list.insert('end',name if name else'(No ledger selected)')
        count=len(self._search_matches)
        self._search_count.set(f'{count} matching '+('ledger'if count==1 else'ledgers')if count else'No matching ledgers. Try fewer words.')
        self._search_use.state(['disabled'])

    def _search_selection_changed(self,event=None):
        self._search_use.state(['!disabled']if self._search_list.curselection()else['disabled'])

    def _focus_search_list(self,event=None):
        if self._search_matches:
            self._search_list.focus_set();self._search_list.selection_set(0)
            self._search_list.activate(0);self._search_selection_changed()
        return 'break'

    def _choose_search(self,event=None):
        if self._search_window is None:return 'break'
        selection=self._search_list.curselection()
        if not selection:return 'break'
        index=int(selection[0])
        if index>=len(self._search_matches):return 'break'
        value=self._search_matches[index]
        self.set(value)
        self._cancel_search()
        self.event_generate('<<ComboboxSelected>>')
        return 'break'

    def _cancel_search(self,event=None):
        window=self._search_window;self._search_window=None
        if window is not None and window.winfo_exists():
            if window.grab_current()==window:window.grab_release()
            window.destroy()
        if self.winfo_exists():self.focus_set()
        return 'break'

    def _destroy_search(self,event=None):
        if event is not None and event.widget is not self:return
        window=self._search_window;self._search_window=None
        if window is not None:
            try:window.destroy()
            except tk.TclError:pass
