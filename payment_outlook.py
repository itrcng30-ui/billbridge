"""Classic Outlook. All compose actions display an unsent inspector."""
from contextlib import contextmanager
from pathlib import Path

FLAGGED = '@SQL="http://schemas.microsoft.com/mapi/proptag/0x10900003" = 2'
FOLDER_TYPE = 'http://schemas.microsoft.com/mapi/proptag/0x36010003'
HEADERS = 'http://schemas.microsoft.com/mapi/proptag/0x007D001E'


@contextmanager
def session():
    import pythoncom
    from win32com.client import dynamic
    pythoncom.CoInitialize()
    try:
        yield dynamic.Dispatch('Outlook.Application')
    finally:
        pythoncom.CoUninitialize()


def flagged_messages(app):
    messages = {}
    warnings = []
    namespace = app.GetNamespace('MAPI')
    for store in namespace.Stores:
        try:
            folders = list(store.GetRootFolder().Folders)
            inbox = store.GetDefaultFolder(6).EntryID
        except Exception:
            warnings.append(f'{store.DisplayName} could not be read.')
            continue
        excluded = set()
        # Deleted Items, Outbox, Sent Items, Drafts, Junk, Sync Issues.
        for kind in (3,4,5,16,23,25):
            try:
                excluded.add(store.GetDefaultFolder(kind).EntryID)
            except Exception:
                pass  # Optional folders vary by store.
        pending = [(folder,False) for folder in folders]
        while pending:
            folder, in_inbox = pending.pop()
            try:
                if folder.EntryID in excluded or folder.PropertyAccessor.GetProperty(FOLDER_TYPE) == 2:
                    continue
                in_inbox = in_inbox or folder.EntryID == inbox
                pending.extend((child,in_inbox) for child in folder.Folders)
                if folder.DefaultItemType != 0:
                    continue
                table = folder.GetTable(FLAGGED,0)
                while not table.EndOfTable:
                    row = table.GetNextRow()
                    entry = row.Item('EntryID')
                    item = namespace.GetItemFromID(entry,store.StoreID)
                    if item.Class != 43 or item.FlagStatus != 2 or not item.Sent:
                        continue
                    if not in_inbox and not item.ReceivedByName:
                        try:
                            header = item.PropertyAccessor.GetProperty(HEADERS)
                        except Exception:
                            header = ''
                        if not any(line.lower().startswith('received:') for line in header.splitlines()):
                            continue
                    messages[(store.StoreID,entry)] = dict(store=store.StoreID,entry=entry,
                        sender=str(item.SenderName or ''),subject=str(item.Subject or '(No subject)'),
                        received=item.ReceivedTime.strftime('%Y-%m-%d %H:%M'),folder=str(folder.FolderPath))
            except Exception:
                warnings.append(f'Could not finish reading {folder.Name}.')
    return sorted(messages.values(),key=lambda m:m['received'],reverse=True),warnings


def invoice_draft(app, address, subject, body, pdf):
    from payment_followup import valid_email
    path = Path(pdf).resolve(strict=True)
    if path.suffix.lower() != '.pdf' or not valid_email(address):
        raise ValueError('Select one recipient email address and an invoice PDF.')
    message = app.CreateItem(0)
    message.To = address
    message.Subject = subject
    message.Body = body
    message.Attachments.Add(str(path),1)
    message.Display(False)
    return message


def select_recipient(app):
    from payment_followup import valid_email
    dialog = app.GetNamespace('MAPI').GetSelectNamesDialog()
    dialog.Caption = 'Select the invoice recipient'
    dialog.NumberOfRecipientSelectors = 1
    dialog.AllowMultipleSelection = False
    if not dialog.Display():
        return ''
    recipients = dialog.Recipients
    if recipients.Count != 1:
        raise ValueError('Select one recipient for this invoice.')
    entry = recipients.Item(1).AddressEntry
    if entry.Type == 'EX':
        address = entry.PropertyAccessor.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x39FE001E')
    else:
        address = entry.Address
    if not valid_email(address or ''):
        raise ValueError('This contact has no usable email address. Enter the address in BillBridge.')
    return address


def reply_draft(app, store, entry):
    item = app.GetNamespace('MAPI').GetItemFromID(entry,store)
    if item.Class != 43 or item.FlagStatus != 2 or not item.Sent:
        raise ValueError('This message is no longer flagged for follow-up. Refresh the list.')
    reply = item.Reply()
    reply.Display(False)
    return reply

