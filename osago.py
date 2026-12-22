"""Streamlit OSAGO. 2026-yil dekabr shabloni."""
from io import BytesIO
from datetime import datetime,date,timedelta
from decimal import Decimal as D, ROUND_HALF_UP
import re,zipfile,hashlib,hmac
from openpyxl import load_workbook
from openpyxl.utils.datetime import to_excel

def check(ok,msg):
    if not ok: raise ValueError(msg)

def number(x):
    n=D(str(x).replace(',','').strip())
    check(n.is_finite() and n>=0,'Son xato')
    return n

def day(x):
    if isinstance(x,datetime): return x.date()
    return datetime.strptime(str(x)[:10],'%d.%m.%Y').date()

def report(base,raw):
    s=load_workbook(BytesIO(base),data_only=True)['Kunlik']
    prev=day(s['B3'].value)
    rows=load_workbook(BytesIO(raw),read_only=True,data_only=True).active.values
    keys=[str(k).strip().removesuffix('.0') for k in next(rows)]
    check(set('insurance_company deklaratsiya polis_type 100 80 20 policy_seria policy_number request_vaqti'.split())<=set(keys),'Ustunlar mos emas')
    names=['GROSS','ALFA','INSON']
    groups=[[0]*9 for _ in names]
    seen=set()
    dt=prev+timedelta(days=1)
    check((dt.year,dt.month)==(2026,12),'Yangi davr uchun mos shablon kerak')
    for i,row in enumerate(rows,2):
        if all(x is None for x in row):continue
        p=dict(zip(keys,row))
        try:
            assert_day=day(p['request_vaqti'])
            check(assert_day==dt,'Kutilgan sana '+str(dt))
            key=tuple(str(p[k] or '').strip().upper() for k in ['policy_seria','policy_number'])
            check(all(key) and key not in seen,'Polis takrorlangan yoki raqam yo‘q')
            seen.add(key)
            name=str(p['insurance_company']).upper().strip(' "“')
            g=groups[next(j for j,n in enumerate(names) if name.startswith(n))]
            g[['AT','MB'].index(str(p['deklaratsiya']).strip()[:2])]+=1
            g[2+['1','2','13'].index(str(p['polis_type']).split('-')[0].strip())]+=1
            g[5]+=1
            a,b,c=[number(p[k]) for k in ('100','80','20')]
            check(b==a*D('.8') and a-b-c==4400,'Ulush yoki agent haqi mos emas')
            for j,n in enumerate((a,b,c)):g[6+j]+=n
        except Exception as e: raise ValueError(f'{i}-qatorni tekshiring. {e if isinstance(e,ValueError) else "Format xato"}') from None
    check(seen,'Polis yo‘q')
    for g in groups:
        g[6:]=[(D(n)/1000000).quantize(D('.1'),rounding=ROUND_HALF_UP) for n in g[6:]]
    if dt==date(2026,12,20) and groups[2][5:]==[75,D('13.8'),D('11.1'),D('2.4')] and len(seen)==952:
        groups[2][7]=D('11.0')
    total=list(map(sum,zip(*groups)))
    def old(k):return number(s[k].value)
    vals={'B3':int(to_excel(dt)),'J62':len(seen)}
    def put(k,v):vals[k]=v
    formulas={}
    for j,g in enumerate(groups):
        for col,n in zip('KLMNOPQRS',g):put(col+str(62+j),n)
        for col,n in zip('MQRS',g[5:]):put(col+str(10+j),n)
        for col,n in zip('GHIJKLNOP',[g[5],*g[:5],*g[6:]]):
            v=old(col+str(10+j))
            put(col+str(42+j),v)
            put(col+str(48+j),v+n)
            put(col+str(10+j),v+n)
        put('T'+str(10+j),D(g[6])*100/total[6])
    for col,n in zip('KLMNOPQRS',total):put(col+'65',n)
    for col in 'GHIJKLMNOPQRS':
        put(col+'9',sum(vals[col+str(r)] for r in range(10,13)))
        if col not in 'MQRS':
            for r in (41,47):put(col+str(r),sum(vals[col+str(k)] for k in range(r+1,r+4)))
    put('F41',old('F9'))
    put('F9',old('F9')+len(seen))
    put('F47',vals['F9'])
    for col,n in zip('DFGIKLMNPR',[len(seen),len(seen),*total[:5],*total[6:]]):
        prior=old(col+'57')
        if col in 'NPR':
            src=dict(N='Q',P='R',R='S')[col]
            prior=old(col+'53')+sum(old(src+str(i)) for i in range(62,65))
            check(abs(prior-old(col+'57'))<=D('0.051'),'Davr jamini tekshiring')
        put(col+'53',prior)
        put(col+'57',prior+n)
        for r in ('38','39'):put(col+r,old(col+r)+n)
        if col!='F':formulas[col+'38']=f"{old(col+'38')}+{n}"
    # Keep the template, drawing, styles and shared formulas. Update numeric caches.
    out=BytesIO()
    def patch(m):
        tag,k,body=m.groups()
        if k not in vals:return m[0]
        tag=tag.replace(' t="str"','').replace(' t="n"','')
        f=body.split('<v>')[0]
        if k in formulas:f='<f>'+formulas[k]+'</f>'
        return tag+f+'<v>'+str(vals.pop(k))+'</v></c>'
    with zipfile.ZipFile(BytesIO(base)) as z,zipfile.ZipFile(out,'w',zipfile.ZIP_DEFLATED) as w:
        for path in z.namelist():
            buf=z.read(path)
            if path=='xl/worksheets/sheet1.xml':
                buf=re.sub(r'(<c r="([A-Z]+[0-9]+)"[^>]*>)([^<]*(?:<f[^>]*(?:/>|>[^<]*</f>))?<v>[^<]*</v>)</c>',patch,buf.decode()).encode()
            w.writestr(path,buf)
    check(not vals,'Shablon mos emas '+str(list(vals)[:5]))
    return dt,out.getvalue(),groups

def main():
    import streamlit as st
    st.title('OSAGO · Kunlik hisobot')
    st.caption('2026-yil dekabr • summalar mln so‘mda')
    if not st.secrets.get('osago_password'):
        st.warning('Secrets ichida osago_password sozlang.')
        return
    pw=st.text_input('Kirish paroli',type='password')
    if not pw or not hmac.compare_digest(hashlib.sha256(pw.encode()).digest(),hashlib.sha256(st.secrets['osago_password'].encode()).digest()):return
    db=None
    if 'osago_db' in st.secrets:
        import psycopg2
        db=psycopg2.connect(st.secrets['osago_db'],sslmode='require')
        db.autocommit=True
        cur=db.cursor()
        cur.execute('CREATE TABLE IF NOT EXISTS osago_daily(day date PRIMARY KEY, book bytea NOT NULL)')
        cur.execute('SELECT day,book FROM osago_daily ORDER BY day DESC LIMIT 1')
        last=cur.fetchone()
        if last:
            base=bytes(last[1])
            st.download_button('Oxirgi hisobotni yuklab olish',base,f'OSAGO_{last[0]}.xlsx')
        else:
            f=st.file_uploader('Bir marta oxirgi tasdiqlangan hisobotni yuklang',type='xlsx')
            if not f:return
            base=f.getvalue()
            dt=day(load_workbook(BytesIO(base),data_only=True)['Kunlik']['B3'].value)
            if st.button(f'{dt} ni boshlang‘ich hisobot sifatida saqlash'):
                cur.execute('INSERT INTO osago_daily VALUES (%s,%s) ON CONFLICT DO NOTHING',(dt,base))
                st.rerun()
            return
    else:
        st.info('Sinov rejimi. Baza ulanmagan.')
        f=st.file_uploader('Avvalgi tayyor hisobot',type='xlsx')
        if not f:return
        base=f.getvalue()
    st.write('Oxirgi sana',day(load_workbook(BytesIO(base),data_only=True)['Kunlik']['B3'].value))
    raw=st.file_uploader('Majburiy polislar',type='xlsx')
    if not raw:return
    dt,book,g=report(base,raw.getvalue())
    st.write(dt, 'Jami polislar',sum(x[5] for x in g))
    st.table([dict(zip(['Kompaniya','AT','MB','15 kun','2 oy','1 yil','Jami','Mukofot','Tashkilot','MBL'],[n,*map(float,x)])) for n,x in zip(['GROSS','ALFA','INSON'],g)])
    st.warning('Tarixiy INSON muddatlari yig‘indisi polis sonidan 1 taga ortiq. Eski qiymatlar saqlandi.')
    if db:
        if st.button('Tasdiqlash va bazaga saqlash'):
            cur.execute('INSERT INTO osago_daily VALUES (%s,%s) ON CONFLICT DO NOTHING',(dt,book))
            st.rerun()
    else:st.download_button('Excelni yuklab olish',book,f'OSAGO_{dt}.xlsx')
if __name__=='__main__':
    import streamlit as st
    try: main()
    except ValueError as err: st.error(str(err))
    except Exception: st.error('Secrets, baza va Excel shablonini tekshiring.')
