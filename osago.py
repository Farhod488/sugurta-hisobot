"""Streamlit OSAGO. 2026-yil dekabr shabloni."""
from io import BytesIO
from datetime import datetime, date, timedelta
from decimal import Decimal as D, InvalidOperation, ROUND_HALF_UP
from contextlib import closing
import re, zipfile, hashlib, hmac, logging, posixpath, time
import xml.etree.ElementTree as ET
from openpyxl import load_workbook
from openpyxl.utils.datetime import to_excel

PERIOD = (2026, 12)          # shablon qaysi oy uchun
AGENT_FEE = 4400
NAMES = ['GROSS', 'ALFA', 'INSON']
def check(ok, msg):
    if not ok:
        raise ValueError(msg)


def number(x):
    """1234 | '1 234,50' | '1,234,000.5' -> Decimal"""
    t = re.sub(r'\s', '', str(x))
    if re.fullmatch(r'\d{1,3}(,\d{3})+(\.\d+)?', t):   # minglik vergul
        t = t.replace(',', '')
    elif re.fullmatch(r'\d+,\d{1,2}', t):              # o'nlik vergul
        t = t.replace(',', '.')
    try:
        n = D(t)
    except InvalidOperation:
        raise ValueError(f'Son xato: {x!r}') from None
    check(n.is_finite() and n >= 0, f'Son xato: {x!r}')
    return n


def day(x):
    if isinstance(x, datetime):
        return x.date()
    if isinstance(x, date):
        return x
    t = str(x).strip()[:10]
    for fmt in ('%d.%m.%Y', '%Y-%m-%d'):
        try:
            return datetime.strptime(t, fmt).date()
        except ValueError:
            pass
    raise ValueError(f'Sana xato: {x!r}')


def text(x):
    return '' if x is None else str(x).strip()


def open_sheet(base):
    wb = load_workbook(BytesIO(base), data_only=True)
    check('Kunlik' in wb.sheetnames, 'Shablonda "Kunlik" varag‘i yo‘q')
    return wb['Kunlik']


def calculated(sheet):
    """Rebuild missing caches for the supported OSAGO formulas without eval."""
    cache = {}
    visiting = set()
    def get(k):
        if k in cache:
            return cache[k]
        check(k not in visiting and len(visiting)<50, f'{k} formulasi aylanma')
        visiting.add(k)
        v=sheet[k].value
        if sheet[k].data_type != "f":
            check(v is not None, f'{k} bo‘sh')
            result=number(v)
        else:
            expr=v[1:].replace("$","").replace(" ","").upper().lstrip("+")
            def term(t):
                if re.fullmatch(r'[A-Z]{1,3}[1-9][0-9]*',t):
                    return get(t)
                check(re.fullmatch(r'[0-9]+(?:[.][0-9]+)?',t),f'{k} formulasi qo‘llanmaydi')
                return D(t)
            m=re.fullmatch(r'SUM[(]([A-Z]+)([0-9]+):([A-Z]+)([0-9]+)[)]',expr)
            if m:
                c,i,e,j=m.groups()
                check(c==e and 0<=int(j)-int(i)<500, f'{k} SUM diapazoni xato')
                result=sum(get(c+str(n)) for n in range(int(i),int(j)+1))
            elif '*100/' in expr:
                x,y=expr.split('*100/')
                result=term(x)*100/term(y) if term(y) else D(0)
            else:
                result=sum(term(t) for t in expr.split('+'))
        visiting.remove(k)
        cache[k]=result
        return result
    return get


def read_rows(raw):
    wb = load_workbook(BytesIO(raw), read_only=True, data_only=True)
    with closing(wb):
        ws = wb.active
        ws.reset_dimensions()   # ba'zi eksport fayllarda o'lcham noto'g'ri yoziladi
        rows = list(ws.values)
    check(rows, 'Polislar fayli bo‘sh')
    keys = [text(k).lower().removesuffix('.0') for k in rows[0]]
    check(len(set(keys)-{""}) == len([k for k in keys if k]),'Ustun nomlari takrorlangan')
    if {'100','80','20'} <= set(keys):
        from openpyxl.utils import get_column_letter
        a,b,c=[keys.index(k) for k in ('100','80','20')]
        if any(len(r)<=max(b,c) or r[b] is None or r[c] is None for r in rows[1:]):
            source=load_workbook(BytesIO(raw),read_only=True)
            with closing(source):
                source.active.reset_dimensions()
                for i,form in enumerate(source.active.values,1):
                    if i==1 or not any(form):continue
                    vals=list(rows[i-1])
                    ref=get_column_letter(a+1)+str(i)
                    for col,pattern,rate,fee in [(b,'='+ref+'*80%',D('.8'),0),(c,'='+ref+'*20%-4400',D('.2'),AGENT_FEE)]:
                        if len(vals)>col and vals[col] is None and text(form[col]).replace(' ','').upper()==pattern:
                            vals[col]=number(vals[a])*rate-fee
                    rows[i-1]=tuple(vals)
    return keys, rows[1:]


def aggregate(raw, dt):
    keys, rows = read_rows(raw)
    base_req = {'insurance_company', 'deklaratsiya', 'polis_type',
                'policy_seria', 'policy_number', 'request_vaqti'}
    has_split = {'100', '80', '20'} <= set(keys)
    prem_col = next((c for c in ('premium', 'mukofot_sum') if c in keys), None)
    missing = base_req - set(keys)
    check(not missing, 'Yetishmayotgan ustunlar: ' + ', '.join(sorted(missing)))
    check(has_split or prem_col, 'Mukofot ustuni yo‘q')

    groups = [[0] * 9 for _ in NAMES]
    seen, errors = set(), []
    for i, row in enumerate(rows, 2):
        if all(text(x) == '' for x in row):
            continue
        p = dict(zip(keys, row))
        try:
            found = day(p.get('request_vaqti'))
            check(found == dt, f'sana {found}, kutilgani {dt}')
            key = tuple(text(p.get(k)).upper() for k in ('policy_seria', 'policy_number'))
            check(all(key), 'polis seriya yoki raqami yo‘q')
            check(key not in seen, 'polis takrorlangan')

            name = text(p.get('insurance_company')).upper().strip(' "“”«»\'')
            j = next((k for k, n in enumerate(NAMES) if name.startswith(n)), None)
            check(j is not None, f'noma’lum kompaniya: {name!r}')
            decl = text(p.get('deklaratsiya')).upper()[:2]
            check(decl in ('AT', 'MB'), f'deklaratsiya turi noma’lum: {decl!r}')
            term = text(p.get('polis_type')).split('-')[0].strip().removesuffix('.0')
            check(term in ('1', '2', '13'), f'polis_type noma’lum: {term!r}')

            if 'premium' in p and 'mukofot_sum' in p:
                check(number(p['premium'])==number(p['mukofot_sum']), 'premium va mukofot_sum farq qiladi')
            if has_split:
                a, b, c = [number(p.get(k)) for k in ('100', '80', '20')]
                check(b == a * D('.8') and a - b - c == AGENT_FEE, 'ulush yoki agent haqi mos emas')
            else:
                a = number(p.get(prem_col))
                b = a * D('.8')
                c = a - b - AGENT_FEE
                check(c >= 0, 'mukofot summasi agent haqi uchun yetarli emas')
        except ValueError as e:
            errors.append(f'{i}-qator: {e}')
            continue

        seen.add(key)
        g = groups[j]
        g[('AT', 'MB').index(decl)] += 1
        g[2 + ('1', '2', '13').index(term)] += 1
        g[5] += 1
        for k, n in enumerate((a, b, c)):
            g[6 + k] += n

    if errors:
        more = f'\n… yana {len(errors) - 15} ta xato' if len(errors) > 15 else ''
        raise ValueError(f'{len(errors)} ta qatorda xato:\n' + '\n'.join(errors[:15]) + more)
    check(seen, 'Polis yo‘q')
    for g in groups:
        check(g[6] == g[7]+g[8]+AGENT_FEE*g[5], 'Agentlik haqi bilan jami mos emas')
        g[6:] = [D(n)/D(1000000) for n in g[6:]]
    return groups, len(seen)


def sheet_path(z):
    """"Kunlik" varag'ining fayl ichidagi yo'li."""
    ns = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
    rns = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
    rid = next(s.get(rns + 'id') for s in ET.fromstring(z.read('xl/workbook.xml')).iter(ns + 'sheet')
               if s.get('name') == 'Kunlik')
    rels = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
    target = next(r.get('Target') for r in rels if r.get('Id') == rid)
    return target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/' + target)


def patch_book(base, vals, formulas):
    """Shablon dizayni saqlanadi, faqat kerakli kataklar yangilanadi."""
    left = dict(vals)

    def patch(m):
        tag, k, body = m.groups()
        if k not in left:
            return m[0]
        tag = re.sub(r'\st="[^"]*"', '', tag)   # matn turi belgisi olib tashlanadi
        f = body.split('<v>')[0].split('<v/>')[0]
        if k in formulas:
            f = '<f>' + formulas[k] + '</f>'
        if k=='B3' or not f.strip().startswith('<f'): f=''
        return tag + f + '<v>' + str(left.pop(k)) + '</v></c>'

    out = BytesIO()
    with zipfile.ZipFile(BytesIO(base)) as z, zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as w:
        target = sheet_path(z)
        for info in z.infolist():
            buf = z.read(info.filename)
            if info.filename == target:
                buf = re.sub(
                    r'(<c (?=[^>]*?\br="([A-Z]+[0-9]+)")[^>]*?(?<!/)>)(\s*(?:<f[^>]*(?:/>|>[^<]*</f>))?\s*(?:<v>[^<]*</v>|<v/>)?\s*)</c>',
                    patch, buf.decode()).encode()
            w.writestr(info, buf)
    check(not left, 'Shablon mos emas, kataklar topilmadi: ' + ', '.join(list(left)[:5]))
    return out.getvalue()


def report(base, raw):
    s = open_sheet(base)
    source=load_workbook(BytesIO(base))['Kunlik']
    for i,name in enumerate(NAMES,10):
        label=re.sub('[^A-Z]','',text(s['C'+str(i)].value).upper())
        check(label.startswith(name),f'C{i} qatorida {name} bo‘lishi kerak. Kompaniya tartibi mos emas.')
    check(text(s['B38'].value).lower()=='dekabr' and '2026' in text(s['B39'].value),'Shablon davri mos emas')
    calc=calculated(source)
    dt = day(s['B3'].value) + timedelta(days=1)
    check((dt.year, dt.month) == PERIOD,
          f'{dt} uchun yangi oy shabloni kerak (hozirgisi {PERIOD[1]:02}.{PERIOD[0]})')
    groups, count = aggregate(raw, dt)

    notes = []
    total = list(map(sum, zip(*groups)))

    def old(k):
        value=calc(k)
        # Remove only sub-tiyin numeric noise from Excel.
        nearest=value.quantize(D('0.00000001'))
        return nearest if abs(value-nearest)<D('0.000000001') else value

    vals = {'B3': int(to_excel(dt)), 'J62': count}
    formulas = {}
    put = vals.__setitem__

    for j, g in enumerate(groups):
        for col, n in zip('KLMNOPQRS', g):
            put(col + str(62 + j), n)
        for col, n in zip('MQRS', g[5:]):
            put(col + str(10 + j), n)
        for col, n in zip('GHIJKLNOP', [g[5], *g[:5], *g[6:]]):
            v = old(col + str(10 + j))
            put(col + str(42 + j), v)
            put(col + str(48 + j), v + n)
            put(col + str(10 + j), v + n)
        put('T' + str(10 + j), D(g[6]) * 100 / total[6] if total[6] else 0)

    for col, n in zip('KLMNOPQRS', total):
        put(col + '65', n)

    for col in 'GHIJKLMNOPQRS':
        put(col + '9', sum(vals[col + str(r)] for r in range(10, 13)))
        if col not in 'MQRS':
            for r in (41, 47):
                put(col + str(r), sum(vals[col + str(k)] for k in range(r + 1, r + 4)))

    put('F41', old('F9'))
    put('F9', old('F9') + count)
    put('F47', vals['F9'])

    for col, n in zip('DFGIKLMNPR', [count, count, *total[:5], *total[6:]]):
        prior = old(col + '57')
        if col in 'NPR':
            src = dict(N='Q', P='R', R='S')[col]
            prior = old(col + '53') + sum(old(src + str(i)) for i in range(62, 65))
            check(abs(prior - old(col + '57')) <= D('0.051'), f'Davr jamini tekshiring ({col}57)')
        put(col + '53', prior)
        put(col + '57', prior + n)
        for r in ('38', '39'):
            put(col + r, old(col + r) + n)
        if col != 'F':
            formulas[col + '38'] = f"{old(col + '38'):f}+{n:f}" 

    # Nazorat: muddatlar yig'indisi polis soniga teng bo'lishi kerak
    for j, name in enumerate(NAMES):
        r = str(10 + j)
        diff = sum(vals[c + r] for c in 'JKL') - vals['G' + r]
        if diff:
            notes.append(f'{name}: muddatlar yig‘indisi polis sonidan {diff:+.0f} ta farq qiladi')

    for row in source:
        for cell in row:
            if cell.data_type=='f' and cell.coordinate not in vals and s[cell.coordinate].value is None:
                vals[cell.coordinate]=calc(cell.coordinate)
    result=patch_book(base, vals, formulas)
    saved=open_sheet(result)
    check(day(saved['B3'].value)==dt and number(saved['M9'].value)==count,'Natija tekshiruvdan o‘tmadi')
    verify=calculated(load_workbook(BytesIO(result))['Kunlik'])
    for k in vals:
        if source[k].data_type=='f':
            check(abs(verify(k)-D(vals[k]))<D('0.00001'), f'{k} hisoblash formulasi mos emas')
    return dt,result,groups,notes


def login(st):
    secret = st.secrets.get('osago_password')
    if not secret:
        st.warning('Secrets ichida osago_password sozlang.')
        return False
    if st.session_state.get('osago_ok'):
        return True
    with st.form('osago_login'):
        pw = st.text_input('Kirish paroli', type='password')
        sent = st.form_submit_button('Kirish')
    if not sent:
        return False
    digest = lambda v: hashlib.sha256(str(v).encode()).digest()
    if hmac.compare_digest(digest(pw), digest(secret)):
        st.session_state['osago_ok'] = True
        st.rerun()
    time.sleep(2)   # parol terishni sekinlashtiradi
    st.error('Parol xato')
    return False


def portal_ok(st):
    import hmac, time
    secret = st.secrets.get('portal_password', '')
    if not isinstance(secret, str) or len(secret)<16:
        return False
    expected=hmac.digest(secret.encode(),b'portal-session','sha256')
    return st.session_state.get('_ticket')==expected and 0<=time.time()-st.session_state.get('_active',0)<=900

def main():
    import streamlit as st
    st.title('OSAGO · Kunlik hisobot')
    try:
        if not portal_ok(st) and not login(st):
            return
        st.caption('Avvalgi hisobot va bir kunlik majburiy polislarni tanlang. Summalar mln so‘mda.')
        f=st.file_uploader('Avvalgi tayyor OSAGO hisoboti',type='xlsx',key='osago_prev')
        if not f:return
        base=f.getvalue()
        prev_dt = day(open_sheet(base)['B3'].value)
        st.write('Oxirgi sana:', prev_dt)
        raw = st.file_uploader('Majburiy polislar', type='xlsx', key=f'raw_{prev_dt}')
        if not raw:
            return

        dt, book, g, notes = report(base, raw.getvalue())
        st.write(f'{dt} • Jami polislar: {sum(x[5] for x in g)}')
        cols = ['AT', 'MB', '15 kun', '2 oy', '1 yil', 'Jami', 'Mukofot', 'Tashkilot', 'MBL']
        st.table([
            {'Kompaniya': n, **{c: str(v) for c, v in zip(cols, x)}}
            for n, x in zip(NAMES, g)
        ])
        totals = list(map(sum,zip(*g)))
        st.caption('Aniq kunlik summalar • so‘m')
        st.write(dict(zip(['Mukofot','Tashkilot','MBL','Agentlik haqi'],
            [format(v*1000000,',.2f') for v in totals[6:]]+[str(AGENT_FEE*totals[5])])))
        for note in notes:
            st.warning(note)
        st.download_button('Excelni yuklab olish',book,f'OSAGO_{dt:%d.%m.%Y}.xlsx',key='osago_dl')
    except ValueError as err:
        st.text(f'❌ {err}')
    except Exception as err:
        logging.exception('OSAGO xatosi')
        st.error(f'Kutilmagan xato ({type(err).__name__}). Secrets va Excel shablonini tekshiring.')



def local():
    import sys
    from pathlib import Path
    from tkinter import Tk, filedialog, messagebox
    root=Tk()
    root.withdraw()
    try:
        def choose(title):
            return filedialog.askopenfilename(title=title,filetypes=[("Excel","*.xlsx")])
        base=choose("1. Avvalgi tayyor OSAGO hisoboti")
        if not base:return
        raw=choose("2. Yangi majburiy polislar")
        if not raw:return
        dt,book,groups,notes=report(Path(base).read_bytes(),Path(raw).read_bytes())
        messagebox.showinfo('OSAGO v4.0',f'{dt:%d.%m.%Y} • {sum(g[5] for g in groups)} ta polis'+chr(10)+chr(10).join(notes))
        target=filedialog.asksaveasfilename(initialfile=f'OSAGO_{dt:%d.%m.%Y}.xlsx',defaultextension=".xlsx")
        if target:
            with open(target,'xb') as file:file.write(book)
            messagebox.showinfo('OSAGO','Hisobot saqlandi.')
    except FileExistsError:messagebox.showerror('OSAGO','Boshqa fayl nomini tanlang.')
    except Exception as e:messagebox.showerror('OSAGO',str(e))
    finally:root.destroy()

if __name__=='__main__':
    import sys
    if '--local' in sys.argv:local()
    else:main()
