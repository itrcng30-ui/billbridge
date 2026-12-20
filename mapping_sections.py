"""View-only source grouping and search for the ledger matching form.

These labels never select a Tally ledger, change a tax rate or alter a mapping.
Meal-plan source descriptions are displayed with food and beverages; their
actual accounting remains determined by the user's exact saved ledger match.
SPDX-License-Identifier: MIT
"""
import re


REVENUE_GROUPS=(('room','Room revenue'),('fb','Food & beverages'),('other','Other revenue'))
REVENUE_LABELS=dict(REVENUE_GROUPS)
ROOM_ITEMS={'trf','tariff','roomrent','roomrevenue','roomtariff','roomcharge','roomcharges'}
MEAL_PLANS={'ap','cp','map','americanplan','modifiedamericanplan','continentalplan'}
FOOD_ITEMS={'food','beverage','beverages','foodbeverage','foodbeverages','foodandbeverages',
    'restaurant','restaurantfood','roomservice','inroomdining','ird','saf','staffcontribution',
    'servicecharge','servicecharges','breakfast','lunch','dinner','meal','meals','mealplan','inclusions'}


def _parts(key):
    parts=[part.strip()for part in str(key or'').split(' / ')]
    return parts if len(parts)==4 else None


def _canonical(value):return re.sub(r'[^a-z0-9]','',str(value).casefold())


def group_revenue(category,key,source_outlet=''):
    """Give one display section using the explicit GSTR source classification."""
    if category not in('revenue','revenue_defaults'):return 'other'
    outlet=str(source_outlet or'').strip().upper()
    if outlet=='TRF':return 'room'
    if outlet in('IRD','SAF','AP','CP','MAP'):return 'fb'
    if outlet=='HSK':return 'other'
    parts=_parts(key)
    if parts is None:return 'other'
    module,submodule,item,_=parts;description=_canonical(item)
    if description in ROOM_ITEMS:return 'room'
    if description in MEAL_PLANS or description in FOOD_ITEMS:return 'fb'
    if module.upper()=='POS'or submodule.upper()in('IRD','SAF'):return 'fb'
    return 'other'


def source_display(key):
    """Split a source key for aligned columns, retaining its exact identity."""
    text=str(key or'');parts=_parts(text)
    if parts is None:return {'item':text,'source':'','rate':'','full_key':text}
    module,submodule,item,rate=parts
    shown_rate=rate
    if re.fullmatch(r'[0-9]+(?:\.[0-9]+)?',rate):shown_rate=rate+'%'
    return {'item':item,'source':' / '.join((module,submodule)),
            'rate':shown_rate,'full_key':text}


def matches_mapping(category,key,selected_ledger,query):
    """Case-insensitive all-words search; it never edits or picks a ledger."""
    words=str(query or'').casefold().split()
    display=source_display(key)
    section=REVENUE_LABELS[group_revenue(category,key)]if category in('revenue','revenue_defaults')else''
    haystack=' '.join((str(category or''),display['full_key'],display['item'],display['source'],
                      display['rate'],str(selected_ledger or''),section)).casefold()
    return all(word in haystack for word in words)


mapping_matches=matches_mapping
