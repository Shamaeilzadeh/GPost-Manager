from contextlib import contextmanager
from datetime import date
from decimal import Decimal
from pathlib import Path
from urllib.parse import urlsplit, urlunsplit
import csv
import re
import sqlite3

SCHEMA = """
CREATE TABLE IF NOT EXISTS sites (
 id INTEGER PRIMARY KEY, domain TEXT UNIQUE NOT NULL, score INTEGER,
 traffic INTEGER, checked TEXT);
CREATE TABLE IF NOT EXISTS contacts (
 id INTEGER PRIMARY KEY, email TEXT UNIQUE NOT NULL, name TEXT DEFAULT '');
CREATE TABLE IF NOT EXISTS offers (
 site INTEGER REFERENCES sites(id), contact INTEGER REFERENCES contacts(id),
 guest INTEGER, insertion INTEGER, PRIMARY KEY(site,contact));
CREATE TABLE IF NOT EXISTS posts (
 id INTEGER PRIMARY KEY, site INTEGER REFERENCES sites(id),
 url TEXT UNIQUE NOT NULL, published TEXT, paid_price INTEGER);
CREATE TABLE IF NOT EXISTS post_links (
 id INTEGER PRIMARY KEY, post INTEGER NOT NULL REFERENCES posts(id) ON DELETE CASCADE,
 anchor TEXT NOT NULL, target_url TEXT NOT NULL);
CREATE INDEX IF NOT EXISTS post_links_post_idx ON post_links(post);
"""

def address(value):
    value = str(value).strip()
    if '://' not in value:
        value = 'https://' + value
    parts = urlsplit(value)
    if parts.scheme not in ('http', 'https') or not parts.hostname or parts.username:
        raise ValueError('Enter an HTTP(S) website or URL.')
    host = parts.hostname.encode('idna').decode('ascii').lower().rstrip('.')
    host = host.removeprefix('www.')
    if len(host.split('.')) < 2 or not all(
        re.fullmatch(r'[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?', item)
        for item in host.split('.')
    ):
        raise ValueError('Invalid website domain.')
    return host, urlunsplit((parts.scheme, host, parts.path or '/', parts.query, ''))

def email(value):
    value = str(value).strip().lower()
    if not re.fullmatch(r'[^@\s]+@[^@\s]+\.[^@\s]+', value):
        raise ValueError('Enter a valid contact email.')
    return value

def clean(value):
    return '' if value is None else str(value).strip()

EMPTY_VALUES = {'', '-', '–', '—', 'n/a', 'na', '#n/a'}

def number(value, kind, *, traffic_in_thousands=False):
    value = clean(value)
    if value.lower() in EMPTY_VALUES:
        return None
    if kind == 'price':
        value = re.sub(r'^USD\s*|\s*USD$', '', value, flags=re.I).strip().removeprefix('$').strip()
    match = re.fullmatch(r'((?:[0-9]+|[0-9]{1,3}(?:,[0-9]{3})+)(?:\.[0-9]+)?)([kKmM]?)', value)
    expected = {'score':'Enter a whole number from 0 to 100.',
                'traffic':'Enter a nonnegative whole count, such as 1500, 1,500 or 1.5K.',
                'price':'Enter a nonnegative USD amount, such as 75 or $75.50.'}[kind]
    if not match or (match[2] and kind != 'traffic'):
        raise ValueError(expected)
    amount = Decimal(match[1].replace(',',''))
    amount *= {'k':1000, 'm':1000000, '':1}[match[2].lower()]
    if kind == 'traffic' and traffic_in_thousands and not match[2]:
        amount *= 1000
    if kind == 'price':
        amount *= 100
    if amount != amount.to_integral_value() or amount > (100 if kind == 'score' else 10**14):
        raise ValueError(expected)
    return int(amount)

def day(value):
    value = clean(value)
    if value.lower() in EMPTY_VALUES:
        return None
    value = value.removesuffix(' 00:00:00')
    if not re.fullmatch(r'\d{4}-\d{2}-\d{2}', value):
        raise ValueError('Use YYYY-MM-DD for dates.')
    try:
        return date.fromisoformat(value).isoformat()
    except ValueError as exc:
        raise ValueError('Enter an actual calendar date in YYYY-MM-DD format.') from exc

def price(value):
    if value is None:
        return '—'
    return f'${Decimal(value)/100:,.2f}'.rstrip('0').rstrip('.')

def workbook(path):
    if Path(path).suffix.lower() == '.csv':
        raw = Path(path).read_bytes()
        try:
            content = raw.decode('utf-16' if raw.startswith((b'\xff\xfe',b'\xfe\xff')) else 'utf-8-sig')
        except UnicodeDecodeError:
            content = raw.decode('cp1252')
        import io
        try:
            dialect = csv.Sniffer().sniff(content[:8192], delimiters=',;\t')
        except csv.Error:
            try:
                first=next((line for line in content.splitlines() if line.strip()),'')
                dialect=csv.Sniffer().sniff(first,delimiters=',;\t')
            except csv.Error:
                dialect = 'excel'
        reader=csv.reader(io.StringIO(content, newline=''), dialect, strict=True)
        records=[]
        while True:
            line=reader.line_num+1
            try:
                records.append(CsvRow(next(reader),line))
            except StopIteration:
                break
            except csv.Error as exc:
                raise ValueError(f'CSV line {line}: {exc}. Check delimiter and quotes.') from exc
        return {'CSV': records}
    from openpyxl import load_workbook
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        return {s.title: list(s.values) for s in book.worksheets}
    finally:
        book.close()

class CsvRow(list):
    def __init__(self, values, line):
        super().__init__(values)
        self.line=line

def parse_import(records,offset,headers,indices,is_site,sheet,*,traffic_in_thousands=False):
    parsed=[]
    issues=[]
    for index,row in enumerate(records[offset:],offset+1):
        if not any(clean(v) for v in row):
            continue
        location=f'CSV line {row.line}' if isinstance(row,CsvRow) else f'{sheet}, row {index}'
        if isinstance(row,CsvRow) and len(row)>len(headers):
            issues.append(f'{location}: found {len(row)} cells but the header has {len(headers)}. Quote any value containing the delimiter, such as "1,500".')
            continue
        errors=[]
        def read(field,convert,required=False):
            col=indices.get(field)
            raw=clean(row[col]) if col is not None and col<len(row) else ''
            if not required and raw.lower() in EMPTY_VALUES:
                return None
            try:
                return convert(raw)
            except (ValueError,UnicodeError) as exc:
                source=f'column {col+1} ({clean(headers[col]) or "blank header"})' if col is not None else 'unmapped column'
                errors.append(f'{field}, {source}, value {raw!r}: {exc}')
                return None
        if is_site:
            domain=read('Domain',lambda value:address(value)[0],True)
            mail=read('Contact email',email)
            guest=read('Guest post price',lambda value:number(value,'price'))
            insertion=read('Link insertion price',lambda value:number(value,'price'))
            if not mail and (guest is not None or insertion is not None) and not any(e.startswith('Contact email,') for e in errors):
                read('Contact email',lambda value:email(value),True)
            score=read('Authority Score',lambda value:number(value,'score'))
            traffic=read('Organic traffic',lambda value:number(
                value,'traffic',traffic_in_thousands=traffic_in_thousands))
            checked=read('Metrics checked',day)
            record=('site',(domain,mail,score,traffic,checked,guest,insertion))
        else:
            target=read('Published URL',address,True)
            published=read('Published on',day)
            record=('post',(*target,published)) if target else None
        if errors:
            issues.append(f'{location}: ' + ' | '.join(errors))
        else:
            parsed.append(record)
    return parsed,issues

class Store:
    def __init__(self, path):
        self.db = sqlite3.connect(path)
        self.db.row_factory = sqlite3.Row
        self.db.execute('PRAGMA foreign_keys=ON')
        self.db.executescript(SCHEMA)
        with self.db:
            if not any(row[1] == "paid_price" for row in self.db.execute("PRAGMA table_info(posts)")):
                self.db.execute("ALTER TABLE posts ADD COLUMN paid_price INTEGER")

    def query(self, sql, args=()):
        return self.db.execute(sql, args).fetchall()

    @contextmanager
    def write(self):
        with self.db:
            self.db.execute('BEGIN IMMEDIATE')
            yield

    def site(self, domain):
        self.db.execute('INSERT OR IGNORE INTO sites(domain) VALUES (?)', (domain,))
        return self.query('SELECT id FROM sites WHERE domain=?', (domain,))[0][0]

    def contact(self, mail):
        self.db.execute('INSERT OR IGNORE INTO contacts(email) VALUES (?)', (mail,))
        return self.query('SELECT id FROM contacts WHERE email=?', (mail,))[0][0]

    def merge(self, rows, replace=False):
        with self.write():
            for kind, values in rows:
                if kind == 'post':
                    domain, url, published = values
                    sid = self.site(domain)
                    self.db.execute('''INSERT INTO posts(site,url,published) VALUES (?,?,?)
                        ON CONFLICT(url) DO UPDATE SET published=COALESCE(
                        CASE WHEN ? THEN excluded.published ELSE posts.published END,
                        posts.published,excluded.published)''', (sid,url,published,replace))
                    continue
                domain, mail, score, traffic, checked, guest, insertion = values
                sid = self.site(domain)
                existing = self.query('SELECT * FROM sites WHERE id=?',(sid,))[0]
                metrics = [existing['score'],existing['traffic']]
                incoming = [score,traffic]
                resolved = [new if new is not None and (replace or old is None) else old
                            for old,new in zip(metrics,incoming)]
                stamp = existing['checked']
                if resolved != metrics:
                    stamp = checked if all(old is None or new == kept for old,new,kept
                                           in zip(metrics,incoming,resolved)) else None
                elif checked and (replace or not stamp) and any(x is not None for x in incoming) and incoming == resolved:
                    stamp = checked
                self.db.execute('UPDATE sites SET score=?,traffic=?,checked=? WHERE id=?',(*resolved,stamp,sid))
                if mail:
                    cid = self.contact(mail)
                    self.db.execute('''INSERT INTO offers VALUES (?,?,?,?)
                        ON CONFLICT(site,contact) DO UPDATE SET
                        guest=CASE WHEN ? THEN COALESCE(excluded.guest,offers.guest)
                        ELSE COALESCE(offers.guest,excluded.guest) END,
                        insertion=CASE WHEN ? THEN COALESCE(excluded.insertion,offers.insertion)
                        ELSE COALESCE(offers.insertion,excluded.insertion) END''',
                        (sid,cid,guest,insertion,replace,replace))

    def post_links(self, post_id):
        return self.query('SELECT anchor,target_url FROM post_links WHERE post=? ORDER BY id', (post_id,))

    def save_post(self, post_id, value, published, paid_price, links, expected_site=None):
        domain, url = address(value)
        published = day(published)
        paid_price = number(paid_price, 'price')
        validated = []
        for anchor, target in links:
            anchor, target = clean(anchor), clean(target)
            if not anchor and not target:
                continue
            if not anchor or not target:
                raise ValueError('Each backlink needs both anchor text and a target URL.')
            if '://' not in target:
                target = 'https://' + target
            address(target)  # Validate without stripping www, the query or fragment.
            validated.append((anchor, target))
        with self.write():
            if expected_site is not None:
                if self.query('SELECT domain FROM sites WHERE id=?', (expected_site,))[0][0] != domain:
                    raise ValueError('This URL belongs to a different domain. Use the Published posts page to add it.')
            sid = self.site(domain)
            if post_id is None:
                post_id = self.db.execute('INSERT INTO posts(site,url,published,paid_price) VALUES (?,?,?,?)',
                                          (sid,url,published,paid_price)).lastrowid
            else:
                self.db.execute('UPDATE posts SET site=?,url=?,published=?,paid_price=? WHERE id=?',
                                (sid,url,published,paid_price,post_id))
                self.db.execute('DELETE FROM post_links WHERE post=?', (post_id,))
            self.db.executemany('INSERT INTO post_links(post,anchor,target_url) VALUES (?,?,?)',
                                [(post_id,anchor,target) for anchor,target in validated])
        return post_id

    def directory(self):
        return self.query('''SELECT s.*, (SELECT MIN(guest) FROM offers WHERE site=s.id) guest,
            (SELECT MIN(insertion) FROM offers WHERE site=s.id) insertion,
            (SELECT COUNT(*) FROM posts WHERE site=s.id) posts,
            (SELECT GROUP_CONCAT(email,' ') FROM offers JOIN contacts ON contact=contacts.id
                WHERE site=s.id) emails
            FROM sites s ORDER BY s.domain''')
