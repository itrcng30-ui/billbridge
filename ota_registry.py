"""Company-specific booking channel names. These settings never change tax buyers."""
from copy import deepcopy
from contextlib import closing
import json
from pathlib import Path
import sqlite3


DEFAULT_COMPANIES = []  # Configure authorized company-local channel names.


def label_key(value):
    return ' '.join(str(value or '').split()).casefold()


def validate_companies(rows):
    if not isinstance(rows, list):
        raise ValueError('OTA companies must be a list.')
    result = []
    labels = set()
    for row in rows:
        if not isinstance(row, dict) or set(row) != {'name', 'aliases', 'active'}:
            raise ValueError('Each OTA needs a name, source aliases and active status.')
        if not isinstance(row['active'], bool) or not isinstance(row['aliases'], list):
            raise ValueError('Check the OTA aliases and active status.')
        values = []
        for value in [row['name'], *row['aliases']]:
            if not isinstance(value, str) or not value.strip() or len(value) > 200 or any(ord(c) < 32 for c in value):
                raise ValueError('Enter an OTA name or alias of 1 to 200 characters.')
            value = value.strip()
            key = label_key(value)
            if key in labels:
                raise ValueError('An OTA name or alias is repeated: ' + value)
            labels.add(key)
            values.append(value)
        result.append({'name': values[0], 'aliases': values[1:], 'active': row['active']})
    return result


def load_companies(base_dir, company):
    path = Path(base_dir) / 'ota_companies.sqlite3'
    if not path.exists():
        return {'revision': 0, 'companies': deepcopy(DEFAULT_COMPANIES)}
    with closing(sqlite3.connect(path.resolve().as_uri() + '?mode=ro', uri=True)) as connection:
        row = connection.execute('SELECT revision, companies FROM ota_companies WHERE company = ?', (company,)).fetchone()
    if row is None:
        return {'revision': 0, 'companies': deepcopy(DEFAULT_COMPANIES)}
    return {'revision': row[0], 'companies': validate_companies(json.loads(row[1]))}


def save_companies(base_dir, company, rows, expected_revision):
    if not isinstance(company, str) or not company.strip():
        raise ValueError('Load your Tally company before saving OTA companies.')
    rows = validate_companies(rows)
    base = Path(base_dir)
    base.mkdir(parents=True, exist_ok=True)
    with closing(sqlite3.connect(base / 'ota_companies.sqlite3', timeout=10)) as connection, connection:
        connection.execute('BEGIN IMMEDIATE')
        connection.execute('CREATE TABLE IF NOT EXISTS ota_companies (company TEXT PRIMARY KEY, revision INTEGER NOT NULL, companies TEXT NOT NULL)')
        current = connection.execute('SELECT revision FROM ota_companies WHERE company = ?', (company,)).fetchone()
        revision = current[0] if current else 0
        if revision != expected_revision:
            raise ValueError('OTA companies changed in another window. Reopen OTA Review before saving.')
        connection.execute('INSERT OR REPLACE INTO ota_companies VALUES (?, ?, ?)',
                           (company, revision + 1, json.dumps(rows, ensure_ascii=False)))
    return {'revision': revision + 1, 'companies': deepcopy(rows)}


def company_index(rows=None):
    return {label_key(alias): row['name']
            for row in (DEFAULT_COMPANIES if rows is None else rows) if row['active']
            for alias in [row['name'], *row['aliases']]}
