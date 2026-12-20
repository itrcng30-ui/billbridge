"""Local preferences and access to company-specific billing settings.
SPDX-License-Identifier: MIT
"""
from pathlib import Path
import json
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tally_client import TallyClient, TallyError

SECTIONS = ('Sales & collections', 'Purchases & consumption', 'Reports', 'Settings')
DEFAULTS = dict(port='9000', start=SECTIONS[0], imports='', exports='')


def parse_preferences(values, *, verify_folders=False):
    if not isinstance(values, dict):
        raise ValueError('Invalid preferences.')
    clean = {}
    for name, default in DEFAULTS.items():
        value = values.get(name, default)
        if not isinstance(value, str):
            raise ValueError('Invalid preference for ' + name + '.')
        clean[name] = value.strip()
    if clean['start'] not in SECTIONS:
        raise ValueError('Select an opening tab.')
    if not clean['port'].isascii() or not clean['port'].isdigit() or not 1 <= len(clean['port']) <= 5:
        raise ValueError('Enter a local Tally port from 1024 to 65535.')
    TallyClient(clean['port'])  # Validates the port without making a request.
    clean['port'] = str(int(clean['port']))
    for key in ('imports', 'exports'):
        if clean[key]:
            folder = Path(clean[key])
            if not folder.is_absolute() or (verify_folders and not folder.is_dir()):
                raise ValueError('Choose an existing folder for ' + key + ' or leave it blank.')
    return clean


def dialog_options(widget, key):
    """Use a preference only as the suggested folder. Always show the file dialog."""
    app = getattr(widget, 'app', None)
    if app is None:
        app = getattr(getattr(widget, 'master', None), 'app', None)
    settings = getattr(app, 'preferences', None)
    path = settings.get(key) if isinstance(settings, dict) else ''
    try:
        return {'initialdir': path} if path and Path(path).is_dir() else {}
    except OSError:
        return {}


def check_company_port(port, company, guid):
    client = TallyClient(port)
    companies = client.companies()
    if not company:
        return 'Connected to Tally. Load a company profile to check the company.'
    if company not in companies:
        raise TallyError('Tally is reachable. Open the selected company and check again.')
    if guid and client._company_guids.get(company) != {guid}:
        raise TallyError('The open company has a different identity. Check the Tally data and profile.')
    if not guid:
        return 'Connected. Company name matches. This profile has no company ID to verify.'
    return 'Connected. The company name and ID match your profile.'


class SettingsWorkspace(ttk.Frame):
    def __init__(self, parent, app, data, version, autoload=True):
        super().__init__(parent, padding=(16,12))
        self.app = app
        self.path = Path(data)/'billbridge_settings.json'
        self.raw = None
        self.unreadable = False
        message = 'These preferences apply to BillBridge on this computer.'
        try:
            if autoload and self.path.is_file():
                self.raw = self.path.read_bytes()
            values = parse_preferences(json.loads(self.raw)) if self.raw is not None else DEFAULTS.copy()
        except (OSError, ValueError, UnicodeError):
            values = DEFAULTS.copy()
            self.unreadable = True
            message = 'Saved preferences could not be read. Defaults are in use. Check the settings file before replacing it.'
        self.app.preferences = values
        self.app.vars['port'].set(values['port'])
        self.fields = {name:tk.StringVar(self,value=value) for name,value in values.items()}
        self.feedback = tk.StringVar(self, value=message)
        self.connection = tk.StringVar(self, value='Check the local connection without posting any entries.')
        self.fields['port'].trace_add('write', self.reset_connection)
        self.app.company_label.trace_add('write', self.reset_connection)
        title = ttk.Frame(self)
        title.pack(fill='x',pady=(0,6))
        ttk.Label(title,text='Settings',style='Title.TLabel').pack(side='left')
        ttk.Label(title,text='BillBridge '+version,style='Sub.TLabel').pack(side='right')

        footer = ttk.Frame(self)
        footer.pack(side='bottom',fill='x',pady=(7,0))
        self.save_button = ttk.Button(footer,text='Save settings',style='Accent.TButton',command=self.save)
        self.save_button.pack(side='right')
        ttk.Button(footer,text='Undo changes',command=self.undo).pack(side='right',padx=8)
        ttk.Label(footer,textvariable=self.feedback,wraplength=550,justify='left').pack(side='left')

        link = ttk.LabelFrame(self,text='  Tally connection  ',padding=(12,8))
        link.pack(fill='x',pady=(0,8))
        link.columnconfigure(1,weight=1)
        ttk.Label(link,text='Company profile').grid(row=0,column=0,sticky='w',padx=(0,18))
        ttk.Label(link,textvariable=app.company_label,font=('Segoe UI',10,'bold'),wraplength=510).grid(row=0,column=1,sticky='w')
        ttk.Button(link,text='Load Tally profile',command=self.load_profile).grid(row=0,column=2,sticky='ew')
        ttk.Label(link,text='Local port').grid(row=1,column=0,sticky='w',pady=6)
        self.port_entry=ttk.Entry(link,textvariable=self.fields['port'],width=10)
        self.port_entry.grid(row=1,column=1,sticky='w',pady=6)
        self.connection_button=ttk.Button(link,text='Check connection',command=self.test_connection)
        self.connection_button.grid(row=1,column=2,sticky='ew',pady=6)
        ttk.Label(link,textvariable=self.connection,style='Sub.TLabel',wraplength=820).grid(row=2,column=0,columnspan=3,sticky='w')

        files=ttk.LabelFrame(self,text='  Startup and report folders  ',padding=(12,8))
        files.pack(fill='x',pady=(0,8))
        files.columnconfigure(1,weight=1)
        ttk.Label(files,text='Open on startup').grid(row=0,column=0,sticky='w',padx=(0,18))
        self.start_box=ttk.Combobox(files,textvariable=self.fields['start'],state='readonly',values=SECTIONS,width=30)
        self.start_box.grid(row=0,column=1,sticky='w',pady=(0,4))
        for index,(label,key) in enumerate((('Import reports','imports'),('Save reports','exports')),1):
            ttk.Label(files,text=label).grid(row=index,column=0,sticky='w')
            ttk.Entry(files,textvariable=self.fields[key]).grid(row=index,column=1,sticky='ew',pady=3)
            ttk.Button(files,text='Browse…',command=lambda k=key:self.browse(k)).grid(row=index,column=2,padx=(8,0))
        ttk.Label(files,text='Leave a folder blank to use the normal file picker. You still choose each file before opening or saving.',
                  style='Sub.TLabel',wraplength=800).grid(row=3,column=0,columnspan=3,sticky='w',pady=(4,0))

        billing=ttk.LabelFrame(self,text='  Company billing setup  ',padding=(12,8))
        billing.pack(fill='x')
        ttk.Button(billing,text='Sales ledger matches',command=self.sales_mappings).pack(side='left')
        ttk.Button(billing,text='e-Invoice details',command=app.monthly.open_einvoice_details).pack(side='left',padx=(8,16))
        ttk.Label(billing,text='These screens save separately. Ledger matches use the selected month’s sales report.',
                  style='Sub.TLabel',wraplength=420).pack(side='left')

    def reset_connection(self,*_):
        self.connection.set('Check the local connection without posting any entries.')

    def load_profile(self):
        if self.app.busy or self.app.import_is_busy():
            return
        editor=getattr(self.app.monthly,'data_corrections_window',None)
        if self.app.bulk_review_target is not None or (editor and editor.window.winfo_exists() and
                                                       getattr(editor,'has_unsaved',False)):
            messagebox.showinfo('Finish the review','Finish your current bill or queued corrections before switching profiles.',parent=self)
            return
        if self.app.profile and not messagebox.askyesno('Load Tally profile',
                'Loading a new profile resets open reviews. Save your work first. Continue to choose the profile?',parent=self):
            return
        self.app.choose_profile()

    def sales_mappings(self):
        if self.app.busy:return
        owner=self.app.monthly.open_sales()
        if owner is not None:
            owner.configure_mappings()

    def browse(self,key):
        path=self.fields[key].get().strip()
        initial={'initialdir':path} if path and Path(path).is_dir() else {}
        chosen=filedialog.askdirectory(parent=self,title='Choose a report folder',mustexist=True,**initial)
        if chosen:self.fields[key].set(chosen)

    def undo(self):
        for name,value in self.app.preferences.items():
            self.fields[name].set(value)
        self.feedback.set('Unsaved preference changes discarded.')

    def test_connection(self):
        if self.app.busy or self.app.import_is_busy():return
        try:
            port=parse_preferences({'port':self.fields['port'].get()})['port']
        except ValueError as exc:
            self.connection.set(str(exc))
            return
        company=self.app.profile.get('company','')
        scope=self.app.profile.get('posting_history_scope',{})
        guid=scope.get('company_guid','')
        self.connection.set('Checking local Tally on port '+port+'…')
        def done(message):
            self.connection.set(str(message)+(' Save settings to use this port.' if port!=self.app.preferences['port'] else ''))
        self.app.run_job('Checking the local Tally connection…',lambda:check_company_port(port,company,guid),
                         done,on_error=lambda error:self.connection.set(str(error)))

    def save(self):
        if self.app.busy or self.app.import_is_busy():return
        try:
            values=parse_preferences({k:v.get() for k,v in self.fields.items()},verify_folders=True)
            if values['port']!=self.app.vars['port'].get():
                if self.app.bulk_review_target is not None or self.app.stock_workflow.running:
                    raise ValueError('Finish the active bill or purchase check before changing the Tally port.')
                if not messagebox.askyesno('Change Tally port',
                        'Changing the connection requires a fresh Tally check before posting. Save the new port?',parent=self):
                    return
            if self.unreadable and not messagebox.askyesno('Replace unreadable preferences',
                    'Replace the unreadable preferences file with these settings?',parent=self):
                return
            from einvoice_ui import save_profile_if_current
            save_profile_if_current(self.path,self.raw,values)
            self.raw=self.path.read_bytes()
            self.unreadable=False
            self.app.preferences=values
            if self.app.vars['port'].get()!=values['port']:
                self.app.vars['port'].set(values['port'])
                self.app.stock_workflow.invalidate()
                posting=getattr(self.app.monthly,'posting_window',None)
                if posting and posting.window.winfo_exists():
                    posting.bundle=None
                    posting.render()
                    posting.note.set('Tally port changed. Recheck amounts before posting.')
            self.feedback.set('Settings saved. The opening tab applies next time you start BillBridge.')
        except (OSError,ValueError) as exc:
            self.feedback.set(str(exc))
