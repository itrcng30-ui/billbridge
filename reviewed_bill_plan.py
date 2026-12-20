"""Exact user-reviewed invoice exceptions, bound to source files and accounting.

This is a manual review record, never an inferred tax or payment correction.
Regular source preparation cannot manufacture one or silently change its rows.
"""
from pathlib import Path
from copy import deepcopy
import hashlib,json

KEY='reviewed_bill_plan'

def plain(value):
    if isinstance(value,dict):return {k:plain(v)for k,v in value.items()if k!=KEY}
    if isinstance(value,list):return [plain(v)for v in value]
    return value

def read(draft,profile):
    proof=draft.get(KEY)
    if not isinstance(proof,dict):raise ValueError('The reviewed bill record is missing.')
    path=Path(proof['path']);raw=path.read_bytes()
    if hashlib.sha256(raw).hexdigest()!=proof['sha256']:raise ValueError('The reviewed bill record changed. Review again.')
    plan=json.loads(raw)
    if plan.get('version')!=1 or plan.get('company')!=profile.get('company')or plan.get('approved_by_user')is not True or not plan.get('authorizations'):
        raise ValueError('This invoice review was not confirmed for the selected company.')
    if not plan.get('source_files'):raise ValueError('Keep the original report evidence for this review.')
    for source in plan['source_files']:
        if hashlib.sha256(Path(source['path']).read_bytes()).hexdigest()!=source['sha256']:raise ValueError('The reviewed source files changed. Review again.')
    matches=[row for row in plan['drafts']if row.get('kind')==draft.get('kind')and row.get('reference')==draft.get('reference')and row.get('date')==draft.get('date')]
    if len(matches)!=1 or plain(draft)!=matches[0]:raise ValueError('The invoice or settlement differs from the exact user-reviewed accounting.')
    return plan

def errors(draft,profile):
    try:read(draft,profile);return []
    except (OSError,ValueError,KeyError,TypeError)as error:return [str(error)]

def check_masters(draft,profile,client):
    plan=read(draft,profile)
    from sales_tax_policy import read_tax_masters
    masters=plan.get('tax_masters',[])
    if not masters:raise ValueError('Keep the reviewed dated tax masters.')
    names={m['name']for m in masters}
    if read_tax_masters(client,profile['company'],names=names)!=masters:raise ValueError('Tally tax masters changed after the invoice review.')
