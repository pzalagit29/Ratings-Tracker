from __future__ import annotations
import email, html, io, os, re, tempfile, time, zipfile
from dataclasses import dataclass, asdict
from datetime import datetime, date
from email import policy
from email.parser import BytesParser
from typing import Any
from urllib.parse import urljoin, urlparse, unquote
import requests
from bs4 import BeautifulSoup
from pypdf import PdfReader
from docx import Document

from xlsx_utils import read_tracker, HEADERS

USER_AGENT = 'Mozilla/5.0 (compatible; RatingsTracker/1.0; +https://streamlit.app)'
MAX_DOWNLOAD = 24 * 1024 * 1024

@dataclass
class SourceItem:
    filename: str
    sender: str = ''
    subject: str = ''
    email_date: str = ''
    body: str = ''
    html_body: str = ''
    links: list | None = None
    attachments: list | None = None
    status: str = 'Read'
    notes: str = ''

@dataclass
class DigestEntry:
    source: str
    subject: str
    email_date: str
    agency: str
    issuer: str
    section: str
    summary: str
    instrument: str = ''
    previous_rating: str = ''
    current_rating: str = ''
    amount: str = ''
    url: str = ''
    raw_context: str = ''


def clean_text(value: Any) -> str:
    if value is None: return ''
    if isinstance(value, bytes):
        for enc in ('utf-8', 'utf-16', 'cp1252', 'latin-1'):
            try: return value.decode(enc, errors='replace')
            except Exception: continue
    s = html.unescape(str(value)).replace('\xa0', ' ')
    s = re.sub(r'\r', '\n', s)
    s = re.sub(r'[\t ]+', ' ', s)
    s = re.sub(r'\n[ \t]+', '\n', s)
    s = re.sub(r'\n{3,}', '\n\n', s)
    return s.strip()


def _bytes_from_upload(uploaded) -> bytes:
    if isinstance(uploaded, tuple): return uploaded[1]
    if hasattr(uploaded, 'getvalue'): return uploaded.getvalue()
    if hasattr(uploaded, 'read'): return uploaded.read()
    return bytes(uploaded)


def parse_msg_bytes(data: bytes, filename: str) -> tuple[SourceItem, list[dict]]:
    """Parse Outlook MSG using extract-msg on the hosted backend."""
    try:
        import extract_msg
    except ImportError as exc:
        raise RuntimeError('MSG reader is not installed on the app host. Deploy with requirements.txt.') from exc
    tmp_path = None
    attachments = []
    try:
        with tempfile.NamedTemporaryFile(suffix='.msg', delete=False) as tf:
            tf.write(data); tmp_path = tf.name
        msg = extract_msg.openMsg(tmp_path)
        body = clean_text(getattr(msg, 'body', '') or '')
        html_body = clean_text(getattr(msg, 'htmlBody', '') or '')
        if not body and html_body:
            body = BeautifulSoup(html_body, 'html.parser').get_text('\n', strip=True)
        sender = clean_text(getattr(msg, 'sender', '') or '')
        subject = clean_text(getattr(msg, 'subject', '') or '')
        sent = clean_text(getattr(msg, 'date', '') or '')
        links = extract_links(body, html_body)
        for att in getattr(msg, 'attachments', []) or []:
            try:
                name = clean_text(getattr(att, 'longFilename', '') or getattr(att, 'shortFilename', '') or 'attachment')
                payload = getattr(att, 'data', None)
                if callable(payload): payload = payload()
                if payload:
                    attachments.append({'name': name, 'data': bytes(payload)})
            except Exception as e:
                attachments.append({'name': 'Unreadable attachment', 'error': str(e)})
        item = SourceItem(filename, sender, subject, sent, body, html_body, links, attachments)
        msg.close()
        return item, attachments
    finally:
        if tmp_path and os.path.exists(tmp_path):
            try: os.remove(tmp_path)
            except OSError: pass


def parse_eml_bytes(data: bytes, filename: str) -> tuple[SourceItem, list[dict]]:
    m = BytesParser(policy=policy.default).parsebytes(data)
    parts_text, parts_html, attachments = [], [], []
    for part in m.walk():
        if part.is_multipart(): continue
        ctype = part.get_content_type().lower()
        disp = part.get_content_disposition()
        fname = part.get_filename()
        try: payload = part.get_payload(decode=True) or b''
        except Exception: payload = b''
        if disp == 'attachment' or fname:
            attachments.append({'name': fname or 'attachment', 'data': payload})
        elif ctype == 'text/plain':
            try: parts_text.append(part.get_content())
            except Exception: parts_text.append(payload.decode('utf-8', 'replace'))
        elif ctype == 'text/html':
            try: parts_html.append(part.get_content())
            except Exception: parts_html.append(payload.decode('utf-8', 'replace'))
    html_body = '\n'.join(parts_html)
    body = '\n'.join(parts_text) or BeautifulSoup(html_body, 'html.parser').get_text('\n', strip=True)
    item = SourceItem(filename, clean_text(m.get('From')), clean_text(m.get('Subject')),
                      clean_text(m.get('Date')), clean_text(body), clean_text(html_body),
                      extract_links(body, html_body), attachments)
    return item, attachments


def parse_file(uploaded) -> tuple[SourceItem, list[dict]]:
    filename = getattr(uploaded, 'name', None) or (uploaded[0] if isinstance(uploaded, tuple) else 'uploaded')
    data = _bytes_from_upload(uploaded)
    ext = os.path.splitext(filename.lower())[1]
    if ext == '.msg': return parse_msg_bytes(data, filename)
    if ext == '.eml': return parse_eml_bytes(data, filename)
    attachments = []
    if ext == '.pdf': body = extract_pdf_text(data)
    elif ext == '.docx':
        doc = Document(io.BytesIO(data)); body = '\n'.join(p.text for p in doc.paragraphs)
        for table in doc.tables:
            for row in table.rows: body += '\n' + ' | '.join(c.text for c in row.cells)
    elif ext in ('.txt', '.html', '.htm'):
        txt = data.decode('utf-8-sig', 'replace')
        body = BeautifulSoup(txt, 'html.parser').get_text('\n', strip=True) if ext in ('.html','.htm') else txt
    elif ext == '.xlsx':
        from xlsx_utils import read_tracker
        # For spreadsheets received as notes, extract visible strings from all worksheet XML parts.
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            ss = []
            if 'xl/sharedStrings.xml' in z.namelist():
                from xml.etree import ElementTree as ET
                ns='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
                root=ET.fromstring(z.read('xl/sharedStrings.xml'))
                ss=[''.join(t.text or '' for t in si.iter(ns+'t')) for si in root.findall(ns+'si')]
            from xml.etree import ElementTree as ET
            ns='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
            out=[]
            for n in z.namelist():
                if re.fullmatch(r'xl/worksheets/sheet\d+\.xml', n):
                    root=ET.fromstring(z.read(n))
                    for row in root.iter(ns+'row'):
                        vals=[]
                        for c in row.findall(ns+'c'):
                            v=c.find(ns+'v')
                            if c.get('t')=='s' and v is not None:
                                try: vals.append(ss[int(v.text)])
                                except Exception: vals.append(v.text or '')
                            elif c.get('t')=='inlineStr': vals.append(''.join(t.text or '' for t in c.iter(ns+'t')))
                            elif v is not None: vals.append(v.text or '')
                        if vals: out.append(' | '.join(vals))
            body='\n'.join(out)
    else:
        raise ValueError(f'Unsupported file type {ext or "(no extension)"}. Supported: MSG, EML, PDF, DOCX, XLSX, TXT, HTML.')
    item = SourceItem(filename, subject=filename, body=clean_text(body), status='Read')
    return item, attachments


def extract_pdf_text(data: bytes) -> str:
    try:
        reader = PdfReader(io.BytesIO(data), strict=False)
        if reader.is_encrypted:
            try: reader.decrypt('')
            except Exception: raise ValueError('PDF is password-protected.')
        text = '\n'.join((p.extract_text() or '') for p in reader.pages)
        if len(text.strip()) < 40:
            raise ValueError('PDF appears scanned/image-only or contains too little extractable text.')
        return clean_text(text)
    except Exception as e:
        if isinstance(e, ValueError): raise
        raise ValueError(f'Could not read PDF: {e}')


def extract_links(body: str, html_body: str = '') -> list[dict]:
    found, seen = [], set()
    for text in (body or '', html_body or ''):
        if not text: continue
        soup = BeautifulSoup(text, 'html.parser') if '<' in text and '>' in text else None
        if soup:
            for a in soup.find_all('a', href=True):
                url = a.get('href','').strip()
                if url.startswith(('http://','https://')) and url not in seen:
                    found.append({'url':url,'text':clean_text(a.get_text(' ',strip=True))}); seen.add(url)
        for m in re.finditer(r'https?://[^\s<>"\']+', text):
            url = m.group(0).rstrip('.,;)]}')
            if url not in seen:
                found.append({'url':url,'text':''}); seen.add(url)
    return found


def _date_from_text(text: str, fallback: str='') -> str:
    patterns = [
        r'(?im)^\s*Sent:\s*(\d{1,2}\s+[A-Za-z]+\s+20\d{2})',
        r'(?im)^\s*(?:Rating action date|Publication date|Date of publication|Date of report)\s*[:\-]\s*(\d{1,2}[ /-][A-Za-z0-9 /-]+20\d{2})',
        r'(?i)(December\s+\d{1,2},\s+20\d{2}|\d{1,2}\s+December\s+20\d{2})'
    ]
    for pat in patterns:
        m=re.search(pat,text or '')
        if m:
            raw=m.group(1)
            for fmt in ('%d %B %Y','%d %b %Y','%B %d, %Y','%d-%m-%Y','%d/%m/%Y'):
                try:return datetime.strptime(raw.strip(),fmt).strftime('%Y-%m-%d')
                except Exception: pass
    if fallback:
        try:return datetime.fromisoformat(fallback.replace('Z','+00:00')).strftime('%Y-%m-%d')
        except Exception: pass
    return ''


def infer_agency(item: SourceItem) -> str:
    s=(item.sender+' '+item.subject+' '+item.body[:800]).lower()
    if 'icra' in s: return 'ICRA'
    if 'crisil' in s: return 'CRISIL'
    if 'careedge' in s or 'care ratings' in s or 'care@' in s: return 'Care Edge'
    if 'india ratings' in s or 'indiaratings' in s: return 'India Ratings'
    if 'acuite' in s: return 'Acuité'
    if 'brickwork' in s: return 'Brickwork'
    if 'infomerics' in s: return 'Infomerics'
    return 'Other'


def _parse_issuer_url_line(line: str):
    m=re.search(r'^(.*?)\s*<\s*(https?://[^>]+)\s*>',line.strip())
    if m: return clean_text(m.group(1)), m.group(2)
    return '', ''


def parse_crisil_digest(item: SourceItem) -> list[DigestEntry]:
    lines=item.body.splitlines(); out=[]; agency='CRISIL'
    # CRISIL's digest is a numbered list: number, issuer, action summary, Click Here link.
    for i,line in enumerate(lines):
        m=re.match(r'^\s*(\d{1,3})\s*$',line)
        if not m: continue
        if i+3 >= len(lines): continue
        issuer=clean_text(lines[i+1]); summary=clean_text(lines[i+2])
        j=i+3
        while j < min(i+7,len(lines)) and 'click here' not in lines[j].lower(): j+=1
        if j>=len(lines) or 'click here' not in lines[j].lower(): continue
        u=re.search(r'<(https?://[^>]+)>',lines[j])
        if not u: continue
        if not summary or len(issuer)>160: continue
        # Accept only records that state an action which may be in scope.
        out.append(DigestEntry(item.filename,item.subject,_date_from_text(item.body,item.email_date),agency,issuer,'CRISIL Digest',summary,url=u.group(1),raw_context='\n'.join(lines[i:i+4])))
    return out


def parse_tabular_digest(item: SourceItem, agency: str) -> list[DigestEntry]:
    """Read ICRA/CareEdge mail tables by associating a linked entity with nearby rows."""
    lines=item.body.splitlines(); out=[]; section='';
    known_sections=['New Ratings','Enhancements In Limits','Reaffirmations','Upgrade','Downgrade','Withdrawn','Finalization Of Provisional Rating','Ratings Reaffirmation','Ratings Revision','Issuer Not Cooperating','Structured Finance']
    for i,line in enumerate(lines):
        stripped=clean_text(line)
        for sec in known_sections:
            if stripped.lower()==sec.lower(): section=sec; break
        issuer,url=_parse_issuer_url_line(stripped)
        if not url: continue
        if issuer.lower().startswith('originator:'):
            issuer=clean_text(re.sub(r'(?i)^originator\s*:\s*','',issuer))
        if re.search(r'(?i)^(?:www\.|care ratings|icra ratings|click here|privacy policy|disclaimer|for more information|copyright)',issuer.strip()): continue
        following=[]
        for nxt in lines[i+1:i+8]:
            if _parse_issuer_url_line(nxt)[1]: break
            if clean_text(nxt): following.append(clean_text(nxt))
        context=' | '.join(following)
        # CareEdge sometimes links a deal name and then provides Originator on the next line.
        if agency=='Care Edge' and issuer and not re.search(r'limited|private|llp|ltd|corporation|company',issuer,re.I):
            origin=next((re.sub(r'(?i)^originator\s*:\s*','',x) for x in following if x.lower().startswith('originator:')), '')
            if origin: issuer=origin
        instr=''
        for x in following:
            if re.search(r'bank facilities|non.?convertible|ptc|commercial paper|ncd|bond|debenture|issuer rating|loan against|subordinated debt|structured obligation|pass.?through',x,re.I):
                instr=x; break
        prev=''; curr=''; amount=''
        if agency=='ICRA':
            # Table columns: instrument, previous rating, new rating, amount.
            if len(following)>=3:
                if section.lower()=='downgrade': prev=following[1]; curr=following[2]; amount=following[3] if len(following)>3 else ''
                elif section.lower() in ('new ratings','enhancements in limits'):
                    curr=following[1] if len(following)>1 else ''; amount=following[2] if len(following)>2 else ''
        else:
            # CareEdge release shows current rating after instrument; previous rating is in rationale PDF.
            curr=next((x for x in following if re.search(r'CARE\s+[A-D]{1,3}',x,re.I)), '')
        summary=f'{section}: {context}'
        candidate = section.lower() in ('downgrade','ratings revision','new ratings','enhancements in limits','issuer not cooperating')
        # Retain every linked issuer entry, including reaffirmations/upgrades/withdrawals,
        # so the audit log can account for each one instead of silently dropping it.
        out.append(DigestEntry(item.filename,item.subject,_date_from_text(item.body,item.email_date),agency,issuer,section or 'Unclassified section',summary,instr,prev,curr,amount,url,context))
    return out


def parse_digest(item: SourceItem) -> list[DigestEntry]:
    agency=infer_agency(item)
    if agency=='CRISIL': return parse_crisil_digest(item)
    if agency in ('ICRA','Care Edge'): return parse_tabular_digest(item,agency)
    return []


def _is_pdf(response) -> bool:
    c=(response.headers.get('content-type') or '').lower()
    return 'pdf' in c or response.url.lower().split('?')[0].endswith('.pdf') or response.content[:4]==b'%PDF'


def fetch_rationale(url: str, session: requests.Session | None=None) -> dict:
    """Follow Mimecast/agency redirects and landing-page download buttons."""
    s=session or requests.Session(); s.headers.update({'User-Agent':USER_AGENT,'Accept':'text/html,application/pdf,*/*'})
    response=s.get(url,timeout=(15,45),allow_redirects=True,stream=False)
    if len(response.content)>MAX_DOWNLOAD: raise ValueError('Rationale file exceeded the 24 MB safety limit.')
    final=response.url; chain=[r.url for r in response.history]+[final]
    if _is_pdf(response):
        return {'url':final,'chain':chain,'text':extract_pdf_text(response.content),'kind':'PDF','status':'Fetched'}
    soup=BeautifulSoup(response.text or '', 'html.parser')
    candidates=[]
    for a in soup.find_all('a',href=True):
        href=urljoin(final,a['href']); label=clean_text(a.get_text(' ',strip=True))
        if href.lower().split('?')[0].endswith('.pdf') or re.search(r'download|view|press release|rationale|rating report|full report',label,re.I):
            candidates.append((href,label))
    for tag in soup.find_all(['iframe','embed','object']):
        src=tag.get('src') or tag.get('data')
        if src: candidates.append((urljoin(final,src),'embedded document'))
    # Prefer a direct PDF; follow up to two landing-page hops.
    for href,label in candidates[:8]:
        try:
            r=s.get(href,timeout=(15,45),allow_redirects=True)
            if len(r.content)>MAX_DOWNLOAD: continue
            if _is_pdf(r):
                chain += [x.url for x in r.history]+[r.url]
                return {'url':r.url,'chain':chain,'text':extract_pdf_text(r.content),'kind':'PDF','status':'Fetched'}
            # A second click may be needed on an eLink/download landing page.
            soup2=BeautifulSoup(r.text or '', 'html.parser')
            for a2 in soup2.find_all('a',href=True):
                href2=urljoin(r.url,a2['href'])
                if href2.lower().split('?')[0].endswith('.pdf') or re.search(r'download|pdf',a2.get_text(' ',strip=True),re.I):
                    r2=s.get(href2,timeout=(15,45),allow_redirects=True)
                    if _is_pdf(r2):
                        chain += [x.url for x in r.history]+[r.url]+[x.url for x in r2.history]+[r2.url]
                        return {'url':r2.url,'chain':chain,'text':extract_pdf_text(r2.content),'kind':'PDF','status':'Fetched'}
        except Exception: continue
    page_text=clean_text(soup.get_text('\n',strip=True))
    if len(page_text)>100:
        return {'url':final,'chain':chain,'text':page_text,'kind':'HTML','status':'Partial', 'note':'Opened landing page but did not locate a downloadable rationale PDF.'}
    raise ValueError(f'Could not locate a readable PDF/rationale after following {len(chain)} URL hop(s). Final URL: {final}')

# Fitch/S&P-style long-term ladder mapped to an ascending risk score.
_LONG_RANK = {'AAA':0,'AA+':1,'AA':2,'AA-':3,'A+':4,'A':5,'A-':6,'BBB+':7,'BBB':8,'BBB-':9,'BB+':10,'BB':11,'BB-':12,'B+':13,'B':14,'B-':15,'CCC':16,'CC':17,'C':18,'D':19}
_SHORT_RANK = {'A1+':0,'A1':1,'A2+':2,'A2':3,'A3+':4,'A3':5,'A4+':6,'A4':7,'D':8}


def _rating_tokens(text: str) -> list[str]:
    if not text: return []
    s=clean_text(text).upper().replace('ICRA',' ').replace('CRISIL',' ').replace('CARE',' ').replace('IND',' ')
    s=s.replace('[',' ').replace(']',' ')
    s=re.sub(r'\(SO\)|\(CE\)|\(STABLE\)|\(NEGATIVE\)|\(POSITIVE\)|\bSTABLE\b|\bNEGATIVE\b|\bPOSITIVE\b|\bWATCH\b|\bOUTLOOK\b',' ',s)
    matches=re.findall(r'(?<![A-Z0-9])(?:AAA|AA[+-]?|A[+-]?|BBB[+-]?|BB[+-]?|B[+-]?|CCC|CC|C|D|A1\+?|A2\+?|A3\+?|A4\+?)(?![A-Z0-9])',s)
    result=[]
    for t in matches:
        if t not in result: result.append(t)
    return result


def rating_grade(rating: str):
    toks=_rating_tokens(rating)
    if not toks: return None
    # Prefer the long-term notation where both long- and short-term scales are listed.
    for t in toks:
        if t in _LONG_RANK: return ('long',_LONG_RANK[t],t)
    for t in toks:
        if t in _SHORT_RANK: return ('short',_SHORT_RANK[t],t)
    return None


def is_eligible_downgrade(previous: str, current: str) -> tuple[bool,str]:
    p=rating_grade(previous); c=rating_grade(current)
    if not p or not c: return False, 'Previous/current rating could not be classified from the agency notation; manual review required.'
    if p[0] != c[0]: return False, 'Previous and current ratings are on different rating scales; manual review required.'
    if c[1] <= p[1]: return False, 'The stated rating transition is not a downgrade on the agency rating scale.'
    if p[0]=='long':
        if p[2] in _LONG_RANK and _LONG_RANK[p[2]] <= _LONG_RANK['BBB-']:
            return True, 'Eligible downgrade: previous long-term rating was investment grade (BBB- or above).'
        if p[2]=='BBB-' and c[2]=='BB+':
            return True, 'Eligible fallen-angel downgrade: BBB- to BB+.'
        return False, 'Excluded: downgrade started below investment grade (below BBB-).'
    if p[0]=='short':
        if p[2] in _SHORT_RANK and _SHORT_RANK[p[2]] <= _SHORT_RANK['A3']:
            return True, 'Eligible short-term downgrade: previous rating was A3 or better.'
        return False, 'Excluded: short-term downgrade started below A3.'
    return False, 'Unclassified rating scale.'


def _rating_from_phrase(text: str, key: str) -> str:
    """Extract a rating string following 'to' or 'from' in digest/PDF text."""
    if not text: return ''
    # Capture the agency label and the first rating token plus its outlook / watch text.
    agency=r'(?:\[ICRA\]\s*|CRISIL\s+|CARE\s+|IND\s+)?'
    grade=r'(?:AAA|AA[+-]?|A[+-]?|BBB[+-]?|BB[+-]?|B[+-]?|CCC|CC|C|D|A1\+?|A2\+?|A3\+?|A4\+?)'
    pat=rf'(?i)\b{key}\s+[\'“"]?({agency}{grade}(?:\s*(?:\[[^\]]+\]|\([^)]*\)|;?\s*(?:stable|negative|positive|watch|issuer not cooperating)[^,;\n]*))?)'
    m=re.search(pat,text)
    if m:
        val=clean_text(m.group(1)).strip(" '’\";,.")
        return re.sub(r'\s+',' ',val)
    return ''


def extract_transition(text: str) -> tuple[str,str]:
    # Try explicit downgrade/transition sentences before scanning labels.
    if not text: return '', ''
    patterns = [
        r'(?is)(?:downgraded|downgrade|lowered)\s+(?:from\s+)?[\'“"]?(.{1,90}?)\s+(?:to|at)\s+[\'“"]?(.{1,90}?)(?:[.;\n]|$)',
        r'(?is)from\s+[\'“"]?((?:\[ICRA\]\s*|CRISIL\s+|CARE\s+)?(?:AAA|AA[+-]?|A[+-]?|BBB[+-]?|BB[+-]?|B[+-]?|A[1-4][+]?)(?:\s*\[[^\]]+\]|\s*\([^)]*\)|\s*/\s*[^,;\n]{1,18})?)\s+to\s+[\'“"]?((?:\[ICRA\]\s*|CRISIL\s+|CARE\s+)?(?:AAA|AA[+-]?|A[+-]?|BBB[+-]?|BB[+-]?|B[+-]?|A[1-4][+]?)(?:\s*\[[^\]]+\]|\s*\([^)]*\)|\s*/\s*[^,;\n]{1,18})?)'
    ]
    for pat in patterns:
        m=re.search(pat,text,re.I)
        if m:
            prev=clean_text(m.group(1)).strip(" '’\";,.")
            curr=clean_text(m.group(2)).strip(" '’\";,.")
            if rating_grade(prev) and rating_grade(curr): return prev,curr
    return _rating_from_phrase(text,'from'), _rating_from_phrase(text,'to')


def extract_amount(text: str, fallback: str='') -> str:
    if fallback:
        m=re.search(r'[\d,]+(?:\.\d+)?',str(fallback))
        if m: return m.group(0).replace(',','')
    if not text: return ''
    # Amounts tied to a label are preferred over unrelated figures in the rationale.
    pats=[
        r'(?is)(?:total\s+)?(?:rated\s+)?(?:amount|limit|facility\s+amount|instrument\s+size)[^\d]{0,70}([\d,]+(?:\.\d+)?)\s*(?:rs\.?\s*)?(?:crore|cr\b)',
        r'(?is)([\d,]+(?:\.\d+)?)\s*(?:rs\.?\s*)?(?:crore|cr\b)(?:\s*(?:rated|facility|instrument))?',
        r'(?is)\bINR\s*([\d,]+(?:\.\d+)?)\s*(?:million|mn|crore|cr\b)'
    ]
    for pat in pats:
        m=re.search(pat,text)
        if m:
            n=float(m.group(1).replace(',',''))
            if 'million' in m.group(0).lower() or 'mn' in m.group(0).lower(): n=n/10
            return str(round(n,4)).rstrip('0').rstrip('.') if n % 1 else str(int(n))
    return ''


def extract_instrument(text: str, fallback: str='') -> str:
    if fallback:
        f=clean_text(fallback)
        if not re.search(r'(?i)bank facilities?',f): return f
        return 'Bank facilities'
    if not text: return ''
    patterns=[
        r'(?im)(?:name of instrument|instrument|facility)\s*[:\-]\s*([^\n]{3,90})',
        r'(?i)(series\s+[A-Z0-9]+\s+PTCs?)', r'(?i)(non[ -]?convertible debentures?)',
        r'(?i)(commercial paper)', r'(?i)(subordinated debt)', r'(?i)(principal protected market linked debentures?)',
        r'(?i)(perpetual bonds?|perpetual debt)', r'(?i)(convertible debentures?|CCDs?)',
        r'(?i)(pass[ -]?through certificates?)', r'(?i)(bank facilities?)'
    ]
    for pat in patterns:
        m=re.search(pat,text)
        if m: return clean_text(m.group(1))
    return ''


def extract_rationale_paragraph(text: str, issuer: str='') -> str:
    if not text: return ''
    lines=[clean_text(x) for x in text.splitlines()]
    lines=[x for x in lines if x]
    headings=re.compile(r'(?i)^(?:rationale for rating action|key rating drivers|rating drivers|analytical approach|strengths|weaknesses|rating sensitivities|factors that could lead to rating action|outlook)$')
    for i,line in enumerate(lines):
        if headings.match(line.rstrip(':')):
            chunk=[]
            for nxt in lines[i+1:i+9]:
                if headings.match(nxt.rstrip(':')): break
                if re.search(r'(?i)disclaimer|methodology|history of rating|rating history|complexity level',nxt): break
                chunk.append(nxt)
            para=' '.join(chunk)
            para=re.sub(r'\s+',' ',para)
            if len(para)>100:
                sentences=re.split(r'(?<=[.!?])\s+',para)
                para=' '.join(sentences[:3])[:900]
                if issuer: para=re.sub(re.escape(issuer), '', para, flags=re.I).strip(' ,;:-')
                return para
    # fallback: first meaningful paragraph after action header
    for line in lines[:40]:
        if len(line)>140 and not re.search(r'(?i)disclaimer|rating history|complexity',line):
            return (line[:800]).strip()
    return ''


def _entry_is_action_candidate(entry: DigestEntry) -> bool:
    s=(entry.section+' '+entry.summary).lower()
    if any(x in s for x in ['downgrad','ratings revision','amount enhanced','enhancement','additional assignment']): return True
    if 'assign' in s and re.search(r'ptc|ncd|debenture|bond|commercial paper|subordinated|ccd|market linked|perpetual',s+' '+entry.instrument,re.I): return True
    return False


def _is_eligible_assignment(instrument: str) -> tuple[bool,str]:
    s=(instrument or '').lower()
    if not s: return False, 'Instrument type is missing; cannot apply the debt-instrument assignment rule.'
    if re.search(r'bank facilities?|working capital|term loan|cash credit|overdraft|letter of credit|bank guarantee',s):
        return False, 'Excluded under Rule A: routine bank-facility assignments are not tracked.'
    if re.search(r'ncd|non.?convertible|subordinated|market.?linked|mld|bond|commercial paper|\bcp\b|ccd|convertible debenture|perpetual|ptc|pass.?through certificate|structured debt|debt instrument',s):
        return True, 'Eligible debt-market instrument assignment under Rule A.'
    return False, 'Excluded under Rule A: instrument is not a supported debt-market instrument assignment.'


def _candidate_kind(entry: DigestEntry, rationale: str) -> str:
    s=(entry.section+' '+entry.summary+' '+rationale[:1500]).lower()
    if re.search(r'downgrad|downgrade',s): return 'Downgrade'
    if re.search(r'amount enhanced|enhanced amount|enhancement in limit',s): return 'Enhanced'
    if re.search(r'additional assignment|additional tranche',s): return 'Additional'
    if re.search(r'assign',s) or entry.section.lower() in ('new ratings','structured finance'): return 'Assignment'
    return 'Other'


def research_issuer(issuer: str) -> dict:
    """Fetch public snippets for reviewer leads; values are never treated as verified facts."""
    if not issuer: return {}
    query=requests.utils.quote(f'"{issuer}" promoter group industry sector official')
    url='https://html.duckduckgo.com/html/?q='+query
    try:
        r=requests.get(url,headers={'User-Agent':USER_AGENT},timeout=15)
        soup=BeautifulSoup(r.text,'html.parser')
        results=[]
        for item in soup.select('.result')[:5]:
            a=item.select_one('.result__a'); sn=item.select_one('.result__snippet')
            if a:
                results.append({'title':clean_text(a.get_text(' ',strip=True)),'url':a.get('href',''),'snippet':clean_text(sn.get_text(' ',strip=True) if sn else '')})
        return {'query_url':url,'results':results}
    except Exception as e:
        return {'query_url':url,'error':str(e),'results':[]}


def _master_enrichment(issuer: str, master_rows: list[list]) -> dict:
    norm=re.sub(r'[^a-z0-9]','',issuer.lower())
    for r in reversed(master_rows):
        existing=re.sub(r'[^a-z0-9]','',str(r[3] or '').lower())
        if norm and (norm==existing or norm in existing or existing in norm):
            return {'promoter':r[4] or '', 'industry':r[5] or '', 'group':r[6] or ''}
    return {'promoter':'','industry':'','group':''}


def process_digest_entry(entry: DigestEntry, master_rows: list[list], auto_research=True) -> tuple[list[dict],dict]:
    log={'source':entry.source,'subject':entry.subject,'email_date':entry.email_date,'url':entry.url,'status':'Review','missing':'','research_url':'','notes':''}
    base={'Date':entry.email_date,'Rating Agency':entry.agency,'Rating Category':'','Issuer Name/Entity':entry.issuer,
          'Promoter/Promoter Group':'','Industry/Sector':'','Group Name':'','Instrument Type':entry.instrument,
          'Amount (Rs in Cr)':entry.amount,'Rating Action':'','Rating':'','Remarks':''}
    rationale=''; fetched_url=entry.url; fetch_note=''
    action_hint=(entry.section+' '+entry.summary).lower()
    candidate_link = bool(entry.url)
    # Routine bank-facility assignments are ruled out from the digest alone; don't waste a fetch.
    if 'bank facilit' in (entry.instrument or '').lower() and not re.search(r'downgrad',action_hint):
        eligible,reason=_is_eligible_assignment(entry.instrument)
        log.update(status='Out of scope',notes=reason)
        return [],log
    try:
        if candidate_link:
            fetched=fetch_rationale(entry.url)
            rationale=fetched['text']; fetched_url=fetched['url']
            if fetched.get('note'): fetch_note=fetched['note']
    except Exception as e:
        fetch_note=str(e)
    fulltext='\n'.join([entry.summary,entry.raw_context,entry.previous_rating,entry.current_rating,rationale])
    if re.search(r'(?i)\b(?:operations? (?:have |has )?ceased|ceased operations|non[- ]operational|not operational|no longer operating|business discontinued|has not commenced operations)\b', fulltext):
        log.update(status='Out of scope',notes='Excluded under operating-status rule: source indicates the issuer is non-operational / has ceased operations. '+fetch_note)
        return [],log
    kind=_candidate_kind(entry,fulltext)
    # Re-read transition from the full rationale if supplied; keep exact email values when already known.
    prev=entry.previous_rating; curr=entry.current_rating
    p2,c2=extract_transition(rationale or fulltext)
    if not prev and p2: prev=p2
    if (not curr or rating_grade(curr) is None) and c2: curr=c2
    # CRISIL action lines often name current rating without transition.
    if not curr:
        curr=_rating_from_phrase(entry.summary,'to') or _rating_from_phrase(rationale,'to')
    if not curr and entry.section=='New Ratings':
        curr=next((x for x in _rating_tokens(entry.summary)), '')
    instrument=entry.instrument or extract_instrument(rationale or fulltext)
    amount=extract_amount(rationale,entry.amount) or extract_amount(fulltext,entry.amount)
    issuer=entry.issuer
    if not issuer and rationale:
        for ln in rationale.splitlines()[:20]:
            if re.search(r'(?i)(private limited|limited|llp|corporation)',ln): issuer=clean_text(ln); break
    enrichment=_master_enrichment(issuer,master_rows)
    if auto_research and not all(enrichment.values()):
        research=research_issuer(issuer)
        results=research.get('results',[])
        if results:
            log['research_url']=results[0].get('url') or research.get('query_url','')
            log['notes']='Online search produced candidate sources only; promoter/sector/group suggestions must be checked before use.'
        elif research.get('query_url'): log['research_url']=research['query_url']
    base.update({'Date':entry.email_date,'Issuer Name/Entity':issuer,'Instrument Type':instrument,'Amount (Rs in Cr)':amount,
                 'Promoter/Promoter Group':enrichment['promoter'],'Industry/Sector':enrichment['industry'],'Group Name':enrichment['group'],'Rating':curr})
    rows=[]
    if kind=='Downgrade':
        if prev and curr:
            eligible,reason=is_eligible_downgrade(prev,curr)
        else:
            eligible=False; reason='Previous/current rating transition is missing; cannot determine whether downgrade began at investment grade.'
        if not (prev and curr):
            base['Rating Category']='Downgrade'; base['Rating Action']=f'Downgraded from {prev}'.strip()
            base['Remarks']=extract_rationale_paragraph(rationale,issuer) or clean_text(entry.summary)
            log.update(status='Could not read source' if fetch_note else 'Needs review',missing='Previous rating; current rating' if not curr else 'Previous rating',notes=reason+' '+fetch_note)
            rows.append(_with_status(base,'Needs review',reason,entry,fetched_url))
        elif eligible:
            base['Rating Category']='Downgrade'; base['Rating Action']=f'Downgraded from {prev}'
            driver=extract_rationale_paragraph(rationale,issuer)
            remarks=driver or clean_text(entry.summary)
            if 'issuer not cooperating' in (entry.summary+' '+rationale[:2500]).lower() and 'not cooperating' not in remarks.lower():
                remarks=(remarks.rstrip('. ') + '; issuer moved to Issuer Not Cooperating.').strip()
            base['Remarks']=remarks[:1000]
            status='Eligible'
            missing=[k for k,v in [('Instrument Type',instrument),('Amount (Rs in Cr)',amount),('Rating',curr),('Remarks',remarks),('Promoter/Promoter Group',enrichment['promoter']),('Industry/Sector',enrichment['industry']),('Group Name',enrichment['group'])] if not v]
            if missing: status='Needs review'
            rows.append(_with_status(base,status,reason,entry,fetched_url))
            log.update(status=status,missing=', '.join(missing),notes=reason+' '+fetch_note)
        else:
            log.update(status='Out of scope',notes=reason)
    elif kind in ('Assignment','Additional','Enhanced'):
        # Multiple instruments may be listed in a CRISIL digest line: split them.
        instruments=_split_instruments(entry.summary, instrument)
        if not instruments: instruments=[instrument]
        for inst in instruments:
            eligible,reason=_is_eligible_assignment(inst)
            if not eligible:
                log.update(status='Out of scope',notes=reason)
                continue
            base2=base.copy(); base2['Rating Category']='Assignment'
            base2['Rating Action']='Additional assignment' if kind=='Additional' else ('Enhanced amount' if kind=='Enhanced' else 'Assignment')
            if not amount:
                base2['Remarks']=extract_rationale_paragraph(rationale,issuer) or clean_text(entry.summary)
            else:
                desc=extract_rationale_paragraph(rationale,issuer)
                base2['Remarks']=desc or clean_text(entry.summary)
            missing=[k for k,v in [('Instrument Type',inst),('Amount (Rs in Cr)',amount),('Rating',curr),('Remarks',base2['Remarks']),('Promoter/Promoter Group',enrichment['promoter']),('Industry/Sector',enrichment['industry']),('Group Name',enrichment['group'])] if not v]
            status='Eligible' if not missing else 'Needs review'
            rows.append(_with_status(base2,status,reason,entry,fetched_url))
            log.update(status=status,missing=', '.join(missing),notes=reason+' '+fetch_note)
    else:
        log.update(status='Out of scope',notes='The source does not describe an eligible assignment or downgrade.')
    if fetch_note and log.get('status') not in ('Out of scope',):
        log['notes']=(log.get('notes','')+' Rationale link could not be fully read: '+fetch_note).strip()
        if not rows: log['status']='Could not read source'
    return rows,log


def _split_instruments(summary: str, fallback: str) -> list[str]:
    # CRISIL lines often enumerate PTC tranches in one sentence.
    vals=re.findall(r'(?i)assigned to\s+([^,;]+?)(?=,\s*[\'“]|;|$)',summary or '')
    clean=[]
    for v in vals:
        v=clean_text(v).strip(" '’\".;")
        if re.search(r'ptc|debenture|bond|commercial paper|subordinated|ccd|ncd',v,re.I) and v not in clean: clean.append(v)
    if clean: return clean
    return [fallback] if fallback else []


def _with_status(base: dict, status: str, reason: str, entry: DigestEntry, url: str) -> dict:
    row=dict(base)
    row['_status']=status; row['_reason']=reason; row['_source']=entry.source; row['_subject']=entry.subject
    row['_url']=url or entry.url; row['_raw']=entry.summary
    return row


def row_to_values(row: dict) -> list:
    vals=[]
    for h in HEADERS:
        vals.append(row.get(h, row.get('Amount (Rs in Cr)', '') if h.startswith('Amount') else ''))
    return vals


def _norm(v) -> str:
    return re.sub(r'\s+',' ',str(v or '')).strip().lower()


def duplicate_check(rows: list[dict], master_rows: list[list]) -> tuple[list[dict],int,int]:
    def key(v):
        return tuple(_norm(x) for x in [v[3],v[1],v[0],v[7],v[8],v[9]])
    exact={key(r) for r in master_rows}
    by_issuer={}
    for mr in master_rows: by_issuer.setdefault((_norm(mr[3]),_norm(mr[1]),_norm(mr[0])),[]).append(mr)
    skip=near=0
    for r in rows:
        vals=row_to_values(r); k=key(vals)
        if k in exact:
            r['_status']='Skipped exact duplicate'; r['_reason']='Exact match on issuer, agency, action date, instrument, amount and rating action.'; skip+=1
        else:
            ix=(_norm(vals[3]),_norm(vals[1]),_norm(vals[0]))
            potential=by_issuer.get(ix,[])
            if potential:
                # Similar issuer/date/agency but at least one action detail differs.
                r['_status']='Possible duplicate'; r['_reason']='Possible duplicate: same issuer, agency and date exists, but instrument/amount/action differs. Compare before including.'; near+=1
    return rows,skip,near


def process_items(items: list[SourceItem], master_rows: list[list], auto_research=True) -> tuple[list[dict],list[dict],list[dict]]:
    all_rows=[]; logs=[]; file_status=[]
    for item in items:
        agency=infer_agency(item)
        file_status.append({'file':item.filename,'agency':agency,'status':item.status,'subject':item.subject,'date':_date_from_text(item.body,item.email_date),'links':len(item.links or [])})
        if agency=='India Ratings' and re.search(r'(?i)monthly macro view|states[’\'] fiscal discipline|credit views',item.subject+' '+item.body[:400]):
            logs.append({'source':item.filename,'subject':item.subject,'email_date':item.email_date,'url':'','status':'Out of scope','missing':'','research_url':'','notes':'India Ratings email is a macro research newsletter, not an issuer rating-action release.'})
            continue
        entries=parse_digest(item)
        # For standalone rationale/note uploads, make a single candidate from the extracted text.
        if not entries and item.body:
            # Find direct instrument action narrative if this is not a digest.
            if re.search(r'(?i)(assigned to|downgraded|amount enhanced)',item.body):
                issuer=''
                m=re.search(r'(?im)(?:company|issuer|entity)\s*[:\-]\s*([^\n]+)',item.body)
                if m: issuer=clean_text(m.group(1))
                entries=[DigestEntry(item.filename,item.subject,_date_from_text(item.body,item.email_date),agency,issuer,'Uploaded rationale',item.body[:1200],url='')]
        for entry in entries:
            # Avoid fetching records whose action/instrument cannot meet the policy.
            if not _entry_is_action_candidate(entry):
                logs.append({'source':entry.source,'subject':entry.subject,'email_date':entry.email_date,'url':entry.url,'status':'Out of scope','missing':'','research_url':'','notes':f'Entry audited, no in-scope action identified ({entry.section}). {entry.summary[:500]}'})
                continue
            # Assignment candidates that are definitely routine bank facilities are out of scope.
            if 'bank facilit' in (entry.instrument or '').lower() and not re.search(r'downgrad',entry.section+' '+entry.summary,re.I):
                _,log=process_digest_entry(entry,master_rows,auto_research=False); logs.append(log); continue
            new_rows,log=process_digest_entry(entry,master_rows,auto_research=auto_research)
            all_rows.extend(new_rows); logs.append(log)
        if not entries:
            logs.append({'source':item.filename,'subject':item.subject,'email_date':item.email_date,'url':'','status':'Could not read source','missing':'','research_url':'','notes':'No rating-action entries could be identified from this source. It may be a non-rating email or an unsupported digest layout.'})
    all_rows, skipped, near=duplicate_check(all_rows,master_rows)
    summary={'eligible':sum(1 for r in all_rows if r['_status']=='Eligible'),'needs_review':sum(1 for r in all_rows if r['_status']=='Needs review'),
             'possible_duplicates':near,'skipped_duplicates':skipped,'out_of_scope':sum(1 for x in logs if x.get('status')=='Out of scope'),
             'could_not_read':sum(1 for x in logs if x.get('status')=='Could not read source')}
    return all_rows,logs,file_status
