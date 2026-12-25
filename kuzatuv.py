"""KUZATUV — 2026-yil dekabr shabloni. Streamlit uchun main()."""
from datetime import datetime,timedelta
from decimal import Decimal as D
from io import BytesIO
from zipfile import ZipFile,ZIP_DEFLATED
import re,hmac
from openpyxl import load_workbook

NAMES=['GROSS','TEMIRYOL','XALQ','ALFA','APEX','OZBEKINVEST','INFINITY','SQB','INSON']
def require(ok,msg):
    if not ok: raise ValueError(msg)

def clean(s):
    return re.sub('[^A-Z]','',str(s).upper())

def stamp(book):
    return datetime.strptime(str(book['Kunlik']['B4'].value),'%d.%m.%Y-yil').date()

def aggregate(raw):
    rows=load_workbook(BytesIO(raw),read_only=True,data_only=True).active.values
    cols=list(next(rows))
    names='request_vaqti sugurta_firma seria_polis number_polis ins_prem bekor_qilingan bekor_qilingan_sana'.split()
    require(set(names)<=set(cols),'Kafolat faylining ustunlarini tekshiring.')
    idx=[cols.index(k) for k in names]
    seen=set()
    days=set()
    sums=[[0,D(0)] for _ in NAMES]
    for i,row in enumerate(rows,2):
        if not any(row): continue
        err=f'{i}-qator. '
        try:
            dt,company,ser,num,prem,cancel,when=[row[k] for k in idx]
            days.add(dt.date() if isinstance(dt,datetime) else datetime.strptime(str(dt)[:10],'%d.%m.%Y').date())
            price=D(str(prem))
            require(price.is_finite() and price>0,err+'Mukofot noto‘g‘ri.')
        except Exception: raise ValueError(err+'Sana yoki summani tekshiring.') from None
        require(cancel in (None,0,'','0',False) and not when,err+'Bekor qilingan polisni tekshiring.')
        key=(str(ser or '').strip().upper(),str(num or '').strip())
        require(all(key) and key not in seen,err+'Polis raqami yo‘q yoki takrorlangan.')
        seen.add(key)
        matches=[j for j,n in enumerate(NAMES) if clean(company).startswith(n)]
        require(len(matches)==1,err+'Tashkilot shablonda faol emas yoki nomi mos kelmadi.')
        item=sums[matches[0]]
        item[0]+=1
        item[1]+=price/D(100000000)
    require(len(days)==1,'Bir kunlik polislar faylini yuklang.')
    return days.pop(),[(n,p,p*D('.75'),p*D('.25')) for n,p in sums]

def report(base,raw):
    dt,groups=aggregate(raw)
    book=load_workbook(BytesIO(base))
    s,aux=book.worksheets
    expected=stamp(book)+timedelta(days=1)
    require(dt==expected,'Kutilgan sana '+expected.strftime('%d.%m.%Y'))
    require((dt.year,dt.month)==(2026,12),'Yangi davr shabloni kerak.')
    require(str(s['B41'].value).strip()=='Dekabr','B41 da Dekabr topilmadi.')
    deps=[]
    for i in range(10,23):
        val=s[f'D{i}'].value
        require(isinstance(val,(float,int)) and val>=0,f'D{i} depozitini son ko‘rinishida kiriting.')
        deps.append(D(str(val)))
    total=sum(deps)
    require(total>0 and not any(deps[9:]),'Depozitlar yoki faol tashkilotlar ro‘yxatini tekshiring.')
    totals=list(map(sum,zip(*groups)))
    x,y={'D9':total},{'E8':total}
    for j,v in enumerate(deps[:9]):y[f'E{9+j}']=v
    def put(data,row,cols,items):
        for col,value in zip(cols,items):data[col+str(row)]=value
    def old(key):return D(str(s[key].value))
    for j,g in enumerate(groups):
        i=10+j
        require(clean(s[f'C{i}'].value).startswith(NAMES[j]) and clean(aux[f'D{i-1}'].value).startswith(NAMES[j]),'Tashkilotlar tartibini tekshiring.')
        acc=[old(k+str(i))+v for k,v in zip('FGHI',g)]
        put(x,i,'FGHIJKLM',acc+list(g))
        put(y,i-1,'GHIJKLMN',acc+list(g))
        # Original yordamchi formulalarning ko‘rsatiladigan natijalari
        put(y,i-1,'RSTU',[u+v for u,v in zip(acc,g)])
        pct=g[1]*100/totals[1]
        dep=old('D'+str(i))*100/total
        put(x,i,'ENOP',[dep,pct,int(dep>pct),pct-dep])
        put(y,i-1,'FO',[dep,pct])
    sums=[sum(x[k+str(i)] if i<19 else old(k+str(i)) for i in range(10,23)) for k in 'FGHI']
    put(x,9,'FGHIJKLM',sums+totals)
    put(y,8,'GHIJKLMN',sums+totals)
    month=[old(k+'41')+v for k,v in zip('DFIL',totals)]
    year=[sum(old(k+str(i)) for i in range(30,41))+v for k,v in zip('DFIL',month)]
    for i,items in [(41,month),(29,year)]:
        put(x,i,'DFIL',items)
        put(y,i,'EGJM',items)
    put(y,29,'EGJM',[sum(D(str(aux[k+str(i)].value)) for i in range(30,41))+v for k,v in zip('EGJM',month)])
    put(y,41,'RTWZ',[v+n for v,n in zip(month,totals)])
    # Preserve formatting, print settings, shared formulas and conditional formatting.
    def update(buf,data,first):
        def patch(m):
            tag,key,body=m.groups()
            if key=='B4' and first:
                return re.sub(r' t="[^"]+"','',tag)[:-1]+' t="inlineStr"><is><t>'+dt.strftime('%d.%m.%Y-yil')+'</t></is></c>'
            if key not in data:return m[0]
            v=data.pop(key)
            if key==('D9' if first else 'E8'):
                body='<f>'+('SUM(D10:D22)' if first else 'SUM(E9:E21)')+'</f>'
            elif key in ([f'E{i}' for i in range(10,19)] if first else [f'F{i}' for i in range(9,18)]):
                body='<f>'+('D' if first else 'E')+key[1:]+'*100/'+('$D$9' if first else '$E$8')+'</f>'
            elif not first and key.startswith('E') and 9<=int(key[1:])<=17:
                body=''
            return re.sub(r' t="[^"]+"','',tag)+body.split('<v>')[0]+'<v>'+str(v)+'</v></c>'
        xml=re.sub(r'(<c r="([A-Z]+[0-9]+)"[^>]*?(?<!/)>)((?:(?!</c>).)*?)</c>',patch,buf.decode(),flags=re.S)
        require(not data,'Kataklar mos kelmadi '+str(list(data)[:4]))
        return xml.encode()
    out=BytesIO()
    with ZipFile(BytesIO(base)) as z,ZipFile(out,'w',ZIP_DEFLATED) as w:
        for path in z.namelist():
            buf=z.read(path)
            if path=='xl/worksheets/sheet1.xml':buf=update(buf,x,True)
            if path=='xl/worksheets/sheet2.xml':buf=update(buf,y,False)
            w.writestr(path,buf)
    result=out.getvalue()
    require(stamp(load_workbook(BytesIO(result)))==dt,'Sana saqlanmadi.')
    return dt,result,totals

def portal_ok(st):
    import hmac, time
    secret = st.secrets.get('portal_password', '')
    if not isinstance(secret, str) or len(secret)<16:
        return False
    expected=hmac.digest(secret.encode(),b'portal-session','sha256')
    return st.session_state.get('_ticket')==expected and 0<=time.time()-st.session_state.get('_active',0)<=900

def main():
    import streamlit as st
    st.subheader('KUZATUV · Kunlik hisobot')
    try:
        if not portal_ok(st):
            pw=st.secrets.get('kuzatuv_password') or st.secrets.get('osago_password')
            if not pw:
                st.warning('Secrets ichida kuzatuv_password ni sozlang.')
                return
            entry=st.text_input('KUZATUV paroli',type='password',key='kuz_pw')
            if not entry:return
            if not hmac.compare_digest(entry.encode(),pw.encode()):
                st.error('Parol mos kelmadi.')
                return
        url=st.secrets.get('kuzatuv_db') or st.secrets.get('osago_db')
        if url:
            import psycopg2
            from contextlib import closing
            def query(sql,args=()):
                with closing(psycopg2.connect(url,sslmode='require',connect_timeout=8)) as db,db,db.cursor() as cur:
                    cur.execute(sql,args)
                    if cur.description:return cur.fetchone()
            query('CREATE TABLE IF NOT EXISTS kuzatuv_daily(day date PRIMARY KEY,book bytea NOT NULL)')
            last=query('SELECT day,book FROM kuzatuv_daily ORDER BY day DESC LIMIT 1')
        else:
            last=None
            st.caption('Avvalgi hisobot va bir kunlik kafolat polislarini tanlang.')
        if last:
            base=bytes(last[1])
            st.download_button('Oxirgi hisobot',base,f'KUZATUV_{last[0]}.xlsx',key='kuz_last')
        else:
            f=st.file_uploader('Oxirgi tasdiqlangan KUZATUV hisoboti',type='xlsx',key='kuz_base')
            if not f:return
            base=f.getvalue()
        prev=stamp(load_workbook(BytesIO(base)))
        st.write('Avvalgi sana',prev)
        if url and not last:
            if st.button('Boshlang‘ich hisobotni saqlash',key='kuz_init'):
                query('INSERT INTO kuzatuv_daily SELECT %s,%s WHERE NOT EXISTS (SELECT 1 FROM kuzatuv_daily) ON CONFLICT DO NOTHING',(prev,base))
                st.rerun()
            return
        f=st.file_uploader('Bir kunlik kafolat-polislar',type='xlsx',key='kuz_'+str(prev))
        if not f:return
        dt,data,t=report(base,f.getvalue())
        view=load_workbook(BytesIO(data),data_only=True).worksheets[0]
        st.write('XALQ depoziti',view['D12'].value,'• Jami depozit',view['D9'].value)
        st.write(f'{dt:%d.%m.%Y} · {t[0]} ta polis')
        st.write(f'Mukofot {t[1]:.4f} • Tashkilotlar {t[2]:.4f} • MBL {t[3]:.4f} mln so‘m')
        st.download_button('KUZATUV Excelni yuklash',data,f'KUZATUV_{dt:%d.%m.%Y}.xlsx',key='kuz_download')
        if url and st.button('Tekshirdim, bazaga saqlash',key='kuz_save'):
            if query('INSERT INTO kuzatuv_daily VALUES (%s,%s) ON CONFLICT DO NOTHING RETURNING day',(dt,data)):st.rerun()
            else:st.warning('Ushbu sana bazada bor.')
    except ValueError as e:st.error(str(e))
    except Exception:st.error('KUZATUV sozlamalari, baza yoki Excel shablonini tekshiring.')
if __name__=='__main__':main()
