"""Words that must never reach the buyer CBS: our vendors (from the internal CBS) and our cost notes.

Add a vendor here (upper or lower case, any spacing) and it is removed from every text the app writes
into the buyer CBS (added rows, fabric detail of the MNMK sheets). Brands the buyer nominates
(YKK, Bemis, mills on the BOM) are not listed on purpose.
"""
import re

VENDORS = [
    'SUNJIN', 'HWASHIN', 'BAOSHEN', 'BAO SHEN', 'CHENG MEI', 'KNB KOREA', 'KNBKOREA', 'K&K', 'KNK',
    'SML', 'AVERY', 'NEXGEN', 'YOUNGWON', 'DAEWOO',
]

# lines of a fabric header that are ours only: costs, offers, MCQ/MOQ, test fees
COST_LINE = re.compile(r'\$|mill\s*cost|offer|\bcost\b|\bprice\b|MCQ|MOQ|test\s*fee|surcharge|upcharge|quote',
                       re.I)


def _vendor_rx():
    alt = '|'.join(re.escape(v).replace(r'\ ', r'\s*') for v in sorted(VENDORS, key=len, reverse=True))
    return re.compile(r'(?<![A-Za-z0-9])(?:' + alt + r')(?![A-Za-z0-9])', re.I)


def clean(text, multiline=False):
    """Text safe for the buyer: vendor names, 'Sunjin)' prefixes and cost lines removed."""
    if text is None:
        return None
    s = str(text)
    lines = []
    for l in s.split('\n'):
        m = COST_LINE.search(l)
        if m:
            l = l[:m.start()]                 # cut from the first price / cost / MCQ word to the end of the line
            l = re.sub(r'[\s,;:\-/(]+$', '', l)
            if re.search(r'(from|new|by|-)\s*$', l, re.I):
                l = re.sub(r'\s*(from|new|by)\s*$', '', l, flags=re.I)
        if l.strip():
            lines.append(l)
    s = '\n'.join(lines)
    s = re.sub(r'^\s*[A-Za-z][A-Za-z&.\s]{1,20}\)\s*', lambda m: '' if not re.search(r'\d', m.group(0)) else m.group(0), s)
    s = re.sub(r'\(\s*(?:' + '|'.join(re.escape(v) for v in VENDORS) + r')\s*\)', ' ', s, flags=re.I)
    s = _vendor_rx().sub(' ', s)
    s = re.sub(r'[ \t]*,\s*,', ',', s)
    s = re.sub(r'\(\s*\)', ' ', s)
    s = re.sub(r'[ \t]{2,}', ' ', s)
    s = re.sub(r'^[ \t,/\-:]+|[ \t,/\-:]+$', '', s, flags=re.M)
    if not multiline:
        s = re.sub(r'\s*\n\s*', ' ', s).strip()
    return s.strip()


def clean_vendor(text):
    """Only vendor names / 'Sunjin)' prefixes (for component / material names of the main sheet)."""
    if not isinstance(text, str):
        return text
    s = re.sub(r'^\s*[A-Za-z][A-Za-z&.\s]{1,20}\)\s*',
               lambda m: '' if not re.search(r'\d', m.group(0)) and _vendor_rx().search(m.group(0)) else m.group(0), text)
    s = re.sub(r'\(\s*(?:' + '|'.join(re.escape(v) for v in VENDORS) + r')\s*\)', ' ', s, flags=re.I)
    s = _vendor_rx().sub(' ', s)
    s = re.sub(r'[ \t]{2,}', ' ', s).strip()
    return s
