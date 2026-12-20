"""Read native PDF text locally; use Windows OCR for scanned/empty PDFs."""
from pathlib import Path
import re


def read_bill(path):
    """Return text, preserving native invoice identifiers when PDF text exists."""
    source=Path(path)
    if source.suffix.lower()=='.txt':return source.read_text(encoding='utf-8-sig')
    if source.suffix.lower()=='.pdf':
        try:
            from pypdf import PdfReader
            reader=PdfReader(source)
            if reader.is_encrypted:raise ValueError('This PDF is password protected. Save an unlocked copy first.')
            if len(reader.pages)>100:raise ValueError('Use a PDF with at most 100 pages and only one bill.')
            pages=[]
            from ocr import extract_text
            for page in reader.pages:
                text=(page.extract_text(extraction_mode='layout') or '') if page.get_contents() is not None else ''
                if len(re.findall(r'[A-Za-z0-9]',text))<30:
                    # Re-read all pages together so no scanned page is skipped.
                    return extract_text(source)
                pages.append(text)
            return '\n\n'.join(pages)
        except ImportError:
            pass
    from ocr import extract_text
    return extract_text(source)
