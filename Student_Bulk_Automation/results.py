"""Run from the folder containing this script."""
import argparse, hashlib, json, re, sqlite3, ssl, smtplib, time
from getpass import getpass
from pathlib import Path
from email.message import EmailMessage
from email.utils import make_msgid
import openpyxl as xl
import pymupdf as pdf

review = Path('review')
manifest = review/'batch.json'
seat_label = r'\bseat\s*(?:no\.?|number|#)\s*[:=-]?\s*'
seat_pattern = seat_label + r'([A-Z0-9][A-Z0-9_/-]*)(?=\s|$)'
name_pattern = r"(?im)^\s*(?:(?:student|candidate)(?:'s)?\s+)?name\s*[:=-]\s*([^\r\n]+)"
def clean(x):
    return ' '.join(str(x).split()).casefold()
def address(x):
    return re.fullmatch(r'[a-zA-Z0-9_+%-]+(?:\.[a-zA-Z0-9_+%-]+)*@[a-zA-Z0-9-]+(?:\.[a-zA-Z0-9-]+)+',x)
def digest(data):
    return hashlib.sha256(data).hexdigest()

def prepare():
    review.mkdir(exist_ok=True)
    manifest.unlink(missing_ok=True)
    errors, roster, emails, pages = [], {}, set(), {}
    book = xl.load_workbook('students.xlsx',read_only=True)
    rows = book.worksheets[0].iter_rows(values_only=True)
    headers = [clean(x) for x in next(rows)]
    fields = ['seat no','name','email']
    if any(headers.count(x)!=1 for x in fields):
        raise SystemExit('Use Seat No, Name and Email as the first row headings.')
    for i,row in enumerate(rows,2):
        if all(x is None for x in row): continue
        s,n,e = [str(row[headers.index(k)] or '').strip() for k in fields]
        s=s.upper()
        if not re.fullmatch('[A-Z0-9][A-Z0-9_/-]*',s) or not n or n.startswith('=') or not address(e):
            errors.append(f'Row {i} has invalid or missing data')
            continue
        if s in roster or e.lower() in emails:
            errors.append(f'Row {i} repeats a seat or email')
        emails.add(e.lower())
        roster[s]=(n,e)
    book.close()
    if not roster: errors.append('No valid students')
    sources = sorted(p for p in Path('pdfs').glob('*') if p.suffix.lower()=='.pdf')
    if len(sources)!=1: raise SystemExit('Place exactly one combined PDF in pdfs.')
    for src in sources:
        with pdf.open(src) as doc:
            for j,page in enumerate(doc):
                loc=f'{src.name} page {j+1}'
                t=page.get_text()
                seats=re.findall(seat_pattern,t,re.I)
                names=re.findall(name_pattern,t)
                if len(seats)!=1 or len(re.findall(seat_label,t,re.I))!=1 or len(names)!=1:
                    errors.append(loc+' needs one readable seat and name')
                    continue
                s=seats[0].upper()
                if s not in roster or s in pages or clean(names[0])!=clean(roster[s][0]):
                    errors.append(loc+' unknown or repeated seat, or name mismatch '+s)
                    continue
                pages[s]=(src,j)
    errors.extend('Missing result for '+s for s in roster if s not in pages)
    (review/'issues.txt').write_text('\n'.join(errors),encoding='utf8')
    if errors: raise SystemExit(f'Blocked with {len(errors)} issues. See review/issues.txt')
    report=xl.Workbook()
    sheet=report.active
    sheet.append(['Seat No','Name','Email','Source PDF','Page','Attachment'])
    for k,w in zip('ABCDEF',[18,32,42,32,10,24]): sheet.column_dimensions[k].width=w
    sheet.freeze_panes='A2'
    batch=[]
    import itertools
    for src,group in itertools.groupby(sorted(pages,key=pages.get),lambda s:pages[s][0]):
        with pdf.open(src) as doc:
            for s in group:
                j=pages[s][1]
                n,e=roster[s]
                page=doc[j]
                # Flatten visible content to exclude embedded files and hidden records.
                with pdf.open() as out:
                    p=out.new_page(width=page.rect.width,height=page.rect.height)
                    p.insert_image(p.rect,stream=page.get_pixmap(dpi=160).tobytes('png'))
                    data=out.tobytes(deflate=True)
                filename=f'result-{len(batch)+1:05}.pdf'
                (review/filename).write_bytes(data)
                sheet.append([s,n,e,src.name,j+1,filename])
                for cell in sheet[sheet.max_row]: 
                    if isinstance(cell.value,str): cell.data_type='s'
                batch.append([s,n,e,filename,digest(data)])
    sheet.auto_filter.ref=sheet.dimensions
    report.save(review/'matches.xlsx')
    manifest.write_text(json.dumps(batch),encoding='utf8')
    print(len(batch),'ready. Review matches.xlsx and PDFs in review. No mail sent.')

def deliver(args):
    if not manifest.exists(): raise SystemExit('Prepare a valid batch first.')
    batch=json.loads(manifest.read_text(encoding='utf8'))
    def attachment(row):
        data=(review/row[3]).read_bytes()
        if digest(data)!=row[4]: raise SystemExit('Changed PDF. Prepare again.')
        return data
    for row in batch: attachment(row)
    test=args.action=='test'
    if test:
        pending=batch[:1]
    else:
        db=sqlite3.connect('history.sqlite')
        db.execute('CREATE TABLE IF NOT EXISTS log(seat TEXT PRIMARY KEY,email TEXT,status TEXT,id TEXT,updated TEXT)')
        history=dict(db.execute('SELECT seat,status FROM log'))
        if any(v!='accepted' for v in history.values()):
            raise SystemExit('Uncertain attempt. Check history.sqlite and server trace before continuing.')
        recent=db.execute("SELECT count(*) FROM log WHERE updated >= datetime('now','-24 hours')").fetchone()[0]
        available=400-recent
        if available<=0: raise SystemExit('400 attempts in this folder within 24 hours. Resume later.')
        pending=[r for r in batch if r[0] not in history][:min(available,args.limit)]
        if not pending: return print('No pending seats')
    host='smtp.gmail.com'
    sender=input('Sender email: ').strip()
    dest=sender if test else pending[0][2]
    if not address(sender): raise SystemExit('Invalid sender')
    print('Private test to '+dest if test else f'Live batch of {len(pending)} student emails, starting with {dest}')
    if input('Type '+args.action.upper()+' to confirm: ')!=args.action.upper(): return
    with smtplib.SMTP(host,587,timeout=60) as server:
        server.starttls(context=ssl.create_default_context())
        server.login(sender,getpass('Google app password (never your normal password): ').replace(' ',''))
        for i,row in enumerate(pending):
            s,n,e,_,_=row
            m=EmailMessage()
            m['From']=sender
            m['To']=sender if test else e
            m['Subject']=('[TEST] ' if test else '')+'Your examination result'
            m['Message-ID']=make_msgid()
            m.set_content(f'Dear {n},\n\nYour individual result is attached. If you received this in error, please notify the examination office and delete the email.\n\nExamination Office')
            m.add_attachment(attachment(row),maintype='application',subtype='pdf',filename='Result.pdf')
            if not test:
                if i: time.sleep(args.delay)
                with db: db.execute("INSERT INTO log VALUES(?,?,'uncertain',?,CURRENT_TIMESTAMP)",(s,e,m['Message-ID']))
            server.send_message(m)
            if not test:
                with db: db.execute("UPDATE log SET status='accepted',updated=CURRENT_TIMESTAMP WHERE seat=?",(s,))
            print(i+1,'accepted by server')

if __name__=='__main__':
    parser=argparse.ArgumentParser()
    parser.add_argument('action',choices=['prepare','test','send','status'])
    parser.add_argument('--limit',type=int,default=25)
    parser.add_argument('--delay',type=int,default=5)
    args=parser.parse_args()
    if args.limit<1 or args.delay<1: parser.error('Use positive numbers')
    if args.action=='prepare': prepare()
    elif args.action=='status':
        if not Path('history.sqlite').exists(): raise SystemExit('No live attempts recorded')
        for row in sqlite3.connect('history.sqlite').execute('SELECT * FROM log'): print(*row)
    else: deliver(args)
