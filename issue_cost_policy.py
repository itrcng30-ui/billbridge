"""Company-specific expense and management cost assignments for IDS issues."""
from datetime import date
import re


def department_key(name):
    return ' '.join(name.casefold().split())


def item_group(code):
    match = re.fullmatch(r'([0-9]{3})[0-9]{5}(?:-[0-9]+)?', str(code).strip())
    return match[1] if match else ''


def company_policy(mappings, guid):
    policy = mappings.get('purchase_issue_policy', {})
    if not policy or policy.get('company_guid') != guid or not guid:
        return {}
    date.fromisoformat(policy['posting_from'])
    return policy


def posting_expense(policy, row, previous=''):
    if not policy or row['date'] < policy['posting_from']:
        return ''
    groups = policy['departments'].get(department_key(row['department']), {})
    assigned = groups.get(item_group(row['code']), {}).get('ledger', '')
    return assigned or policy.get('retired_expenses', {}).get(previous, '')
