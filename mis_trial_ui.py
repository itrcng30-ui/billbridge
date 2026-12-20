"""Reports menu for monthly trial balance and night-report MIS."""
from pathlib import Path
from settings_ui import dialog_options
from tkinter import filedialog, simpledialog, messagebox

from mis_trial import business_date, create_report, layout, source_report
from mis_trial_links import link_copy, linked_month_tabs, optimize_linked_copy

def monthly_trial(workspace):
    if not workspace._allowed():return
    try:
        company,guid,_,port=workspace.context()
        choose=lambda title:filedialog.askopenfilename(**dialog_options(workspace,'imports'),parent=workspace,title=title,filetypes=[('Excel workbook','*.xlsx')])
        template=choose('Select the hotel MIS workbook')
        if not template:return
        columns,_=layout(template)
        has_month_tabs=bool(linked_month_tabs(template,columns))
        night=choose('Select the closing night report for this month')
        if not night:return
        day=simpledialog.askstring('Monthly trial balance','Closing business date of the night report (YYYY-MM-DD)',parent=workspace)
        if not day:return
        d=business_date(day.strip())
        destination=filedialog.asksaveasfilename(**dialog_options(workspace,'exports'),parent=workspace,title='Save monthly trial balance and MIS input',
            initialfile=f'BillBridge Trial Balance {d:%Y-%m}.xlsx',defaultextension='.xlsx',filetypes=[('Excel workbook','*.xlsx')])
        if not destination:return
        inputs={Path(p).resolve() for p in (template,night)}
        if Path(destination).resolve() in inputs:raise ValueError('Choose a separate file for the trial balance.')
        linked=None
        copy_prompt=('Save a faster copy of the selected MIS as well? It will keep the figures already in the workbook.'
                     if has_month_tabs else 'Create a linked MIS copy as well?')
        if messagebox.askyesno('Monthly MIS links',copy_prompt,parent=workspace):
            linked=filedialog.asksaveasfilename(**dialog_options(workspace,'exports'),parent=workspace,title='Save a new linked MIS copy',
                initialfile=(Path(template).stem+' - Faster.xlsx' if has_month_tabs else f'MIS linked from {d:%Y-%m}.xlsx'),
                defaultextension='.xlsx',filetypes=[('Excel workbook','*.xlsx')])
            if not linked:return
            if Path(linked).exists() or Path(linked).resolve()==Path(destination).resolve():raise ValueError('Choose a new, separate file for the linked MIS.')
        progress=workspace.app.report_progress
        def job():
            report=source_report(template,night,d.isoformat(),company,guid,port)
            progress('Saving the Excel trial balance…')
            create_report(report,destination)
            if linked:
                try:
                    if has_month_tabs:optimize_linked_copy(template,linked,progress)
                    else:link_copy(template,destination,linked,report,progress)
                except Exception as error:raise ValueError(f'Trial balance saved to {destination}. Could not create the linked MIS copy: {error}') from error
            return linked or destination
        def done(path):
            workspace.notice.set('Monthly trial balance saved. '+str(path))
            paste=('\nTo load the new figures, copy the export from column A through J down to the last operating ledger or closing balance row, whichever is lower. Paste values at A1 on the matching TB tab. Older BB tabs use A:D.'
                   if has_month_tabs else '')
            messagebox.showinfo('Trial balance saved','Monthly export: '+destination+('\nLinked MIS: '+linked if linked else '')+paste+
                '\nReview beverage, laundry, minibar and uncoded ledgers before finalising the MIS.',parent=workspace)
        workspace.app.run_job('Reading monthly Tally balances and night report…',job,done,on_error=workspace.error)
    except Exception as error:workspace.error(str(error))

