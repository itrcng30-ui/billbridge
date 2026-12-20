"""Match issued PDFs by their printed details, independently of filenames."""
import hashlib
import io
from pathlib import Path
import re

from pypdf import PdfReader
from payment_followup import key, tally_date

NUMBER = re.compile(r'\b(?:GST\s+)?(?:tax\s+)?(?:invoice|bill)\s*(?:number|no\.?|#)\s*[:#\-]?\s*([\w/-]+)',re.I)
DATE = re.compile(r'\b(?:invoice|bill)\s+date\s*[:\-]?\s*(\d{1,4}[-/][\w]+[-/]\d{2,4})',re.I)


def file_digest(path):
    with Path(path).open('rb') as stream:
        return hashlib.file_digest(stream,'sha256').hexdigest()


def inspect_pdf(path):
    if path.stat().st_size > 20*1024*1024:
        return None
    content = path.read_bytes()
    reader = PdfReader(io.BytesIO(content))
    if reader.is_encrypted or not 1 <= len(reader.pages) <= 30:
        return None
    texts = [(page.extract_text(extraction_mode='layout') or '') for page in reader.pages]
    if any(len(t.strip()) < 30 for t in texts):
        return None
    text = '\n'.join(texts)
    numbers = {key(v) for v in NUMBER.findall(text)}
    dates = {tally_date(v) for v in DATE.findall(text)}
    if len(numbers)!=1 or len(dates)!=1:
        return None
    # Each page must identify this invoice. Unlabelled annexes need human review.
    if any(not NUMBER.search(t) for t in texts):
        return None
    return numbers.pop(), dates.pop(), key(text), str(path), hashlib.sha256(content).hexdigest()


def index_pdfs(folder):
    if not folder:
        return {}, 0
    root = Path(folder)
    if not root.is_dir():
        raise ValueError('The invoice PDF folder is unavailable. Choose the folder again.')
    by_number = {}
    count = 0
    for path in root.rglob('*'):
        if not path.is_file() or path.suffix.lower() != '.pdf':
            continue
        count += 1
        try:
            row = inspect_pdf(path)
        except Exception:
            row = None
        if row:
            by_number.setdefault((row[0],row[1]), []).append(row)
    return by_number, count


def matches(index, invoice, company):
    issuer = re.split(r'\s+(?:unit of\b|[-(])',key(company),maxsplit=1)[0].strip()
    identifiers = {key(v) for v in (invoice.number,invoice.reference) if v}
    rows = [r for number in identifiers for r in index.get((number,invoice.date),())]
    buyer = key(invoice.customer)
    generic = {'guest','customer','cash','guest control ledger','unregistered pos customer','unregistered/consumer'}
    def printed(token, text):
        return token and re.search(r'(?<!\w)'+re.escape(token)+r'(?!\w)',text)
    return [(r[3],r[4]) for r in rows if printed(issuer,r[2]) and
            ((len(buyer)>3 and buyer not in generic and printed(buyer,r[2])) or
             (re.fullmatch(r'[0-9A-Z]{15}',invoice.gstin) and printed(key(invoice.gstin),r[2])))]

