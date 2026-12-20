"""Resolve a registered POS buyer independently from a proved collection account."""
import re


def registered_buyer(buyer, profile, mappings, day):
    from customer_ledgers import effective_party_gst
    from xml_hotel_sales import registration_state
    name=str(buyer.get('name')or'').strip();gstin=str(buyer.get('gstin')or'').strip().upper()
    registration=buyer.get('registration_type')
    if not re.fullmatch(r'[0-9]{2}[A-Z0-9]{13}',gstin)or registration not in('Regular','Composition')or not name:
        raise ValueError('Confirm the actual registered POS buyer name, GSTIN and type from GSTR.')
    normal=lambda text:' '.join(str(text).split()).casefold()
    configured=mappings.get('parties',{}).get(name)
    candidates=[configured]if configured else[ledger for ledger in profile.get('ledgers',[])if normal(ledger)==normal(name)]
    if len(candidates)!=1 or candidates[0]not in profile.get('parties',[]):
        raise ValueError('Match the registered POS buyer to its exact existing customer ledger: '+name+'. The payment account is separate.')
    party=candidates[0];settings=effective_party_gst(profile,party,day)
    result=dict(party=party,buyer_name=name,party_gstin=gstin,gst_registration_type=registration,
                buyer_state=registration_state(gstin),buyer_country='India')
    def matches(record):
        return record.get('gstin','').strip().upper()==gstin and record.get('registration')==registration
    if settings and matches(settings):
        return result
    if (settings and settings.get('common_party') and settings.get('effective_from')
            and not settings.get('gstin','').strip() and configured==party and normal(party)==normal(name)
            and profile.get('ledger_parents',{}).get(party)=='Sundry Debtors'):
        # Common Party can carry this bill's GSTIN if the same named debtor
        # was explicitly matched and its own earlier record proves identity.
        periods=profile['party_gst_settings'][party]['periods']
        dates=[record['effective_from'] for record in periods]
        prior=[record for record in periods if record['effective_from']<settings['effective_from']
               and dates.count(record['effective_from'])==1 and matches(record)]
        if prior:
            matched=max(prior,key=lambda record:record['effective_from'])
            result['common_party_pos_proof']={'common_party_from':settings['effective_from'],
                                              'matched_registration_from':matched['effective_from']}
            return result
    raise ValueError('The registered POS customer ledger must have the same dated GSTIN and registration as the source buyer: '+name+'.')


def source_buyer(source):
    """Read one consistent buyer from freshly hash-checked GSTR detail rows."""
    from excel_import import _string,_key
    rows=source['_detail']
    gstins={_string(row.get('gstinuinofrecipient')).upper()for row in rows}-{''}
    kinds={_key(row.get('counterpartytype'))for row in rows}-{''}
    if not gstins:
        if kinds&{'registeredperson','registered','regular','b2b','composition'}:
            raise ValueError('A registered POS buyer has no source GSTIN.')
        return None
    names={_string(row.get('nameofrecipient'))for row in rows}-{''}
    if len(names)!=1 or len(gstins)!=1 or len(kinds)>1 or kinds&{'unregisteredperson','unregistered','consumer','b2c'}:
        raise ValueError('The POS source buyer details conflict. Check the original invoice.')
    return dict(name=next(iter(names)),gstin=next(iter(gstins)),registration_type='Composition'if kinds=={'composition'}else'Regular')
