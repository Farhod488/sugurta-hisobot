"""Import after st.set_page_config, before all application logic."""
from datetime import datetime,date
from io import BytesIO
from calendar import monthrange
from zipfile import ZipFile
from time import time
import hmac,math
from openpyxl import Workbook,load_workbook
from openpyxl.styles import Font,PatternFill,Alignment
from openpyxl.utils import get_column_letter

MONTHS="Yanvar Fevral Mart Aprel May Iyun Iyul Avgust Sentyabr Oktyabr Noyabr Dekabr".split()
CSS="""<style>
.stApp{background:#f3f6fa;color:#112e48}
.block-container{max-width:1260px;padding-top:3.5rem}
.mbl-head{background:linear-gradient(115deg,#082742,#104971);padding:24px 28px;border-radius:12px;border-bottom:4px solid #c59d58;color:white;margin-bottom:16px}
.mbl-head small{letter-spacing:2px;color:#b8d9ed;font-size:11px;font-weight:600}
.mbl-head strong{display:block;font:600 clamp(21px,3vw,31px)/1.35 Georgia,serif;margin:9px 0}
.mbl-head span{color:#e0edf6;font-size:14px}
[data-testid="stMetric"]{background:#fff;border:1px solid #d4e1ed;border-left:4px solid #167973;border-radius:9px;padding:14px;color:#102f4d}
[data-testid="stFileUploaderDropzone"]{border:1px dashed #7a99b3;background:#fff;color:#11344e}
div[data-baseweb="tab-list"]{gap:10px;overflow-x:auto}
button[data-baseweb="tab"]{color:#163653;font-weight:600}
button[data-baseweb="tab"][aria-selected=true]{color:#00685f}
@media(max-width:600px){.mbl-head{padding:16px}.block-container{padding-left:1rem;padding-right:1rem}}
</style>"""

def extract(buf,kind):
    with ZipFile(BytesIO(buf)) as z:
        if sum(i.file_size for i in z.infolist())>50000000:raise ValueError
    s=load_workbook(BytesIO(buf),read_only=True,data_only=True,keep_links=False)['Kunlik']
    k=kind=='KUZATUV'
    dt=datetime.strptime(s['B4'].value,'%d.%m.%Y-yil').date() if k else s['B3'].value.date()
    if dt.year!=2026:raise ValueError
    def num(v):
        x=float(str(v).replace(',',''))
        if not math.isfinite(x) or x<0:raise ValueError
        return x
    rows=[]
    for m in range(1,dt.month+1):
        r=str((29 if k else 26)+m)
        if str(s['B'+r].value).strip().lower()[:3]!=MONTHS[m-1].lower()[:3]:raise ValueError
        if k: vals=[num(s[c+r].value) for c in 'DFIL']
        else:
            n=num(s['G'+r].value)+num(s['I'+r].value)
            vals=[n]+[num(s[c+r].value) for c in 'NPR']
        if not vals[0].is_integer():raise ValueError
        rows.append([int(vals[0]),*vals[1:]])
    return dt,rows

def export(data,m):
    w=Workbook()
    s=w.active
    s.title='Oylik'
    s.sheet_view.showGridLines=False
    s.sheet_properties.pageSetUpPr.fitToPage=True
    s.page_setup.orientation='landscape'
    s.page_setup.paperSize=s.PAPERSIZE_A4
    s.page_setup.fitToHeight=s.page_setup.fitToWidth=1
    for i,width in enumerate([24,17,18,21,24,19],1):s.column_dimensions[get_column_letter(i)].width=width
    def line(r,items,bg,fg='133450',bold=False):
        s.row_dimensions[r].height=28
        for i,v in enumerate(items,1):
            c=s.cell(r,i,v)
            c.fill=PatternFill('solid',fgColor=bg)
            c.font=Font(name='Calibri',size=12,bold=bold,color=fg)
            c.alignment=Alignment(horizontal='left' if i==1 else 'center',vertical='center')
            if i>=3 and isinstance(v,(float,int)):c.number_format='#,##0' if i==3 else '#,##0.0000'
    def title(r,v,bg,fg):
        s.merge_cells(start_row=r,start_column=1,end_row=r,end_column=6)
        line(r,[v],bg,fg,True)
    title(1,'  MARKAZIY BOJXONA LABORATORIYASI     /     SUG‘URTA HISOBOTI','0B2D49','FFFFFF')
    title(2,f'  {MONTHS[m-1]} 2026    •    Oylik jamlanma    /    summalar mln so‘mda','DCEAF3','113B5C')
    head=['Yo‘nalish','Holat sanasi','Polislar','Mukofot','Tashkilot ulushi','MBL ulushi']
    for j,label in enumerate(['Oy davomida','Yil boshidan hisobot sanasigacha']):
        r=4+j*6
        title(r,'  '+label,'126763','FFFFFF')
        line(r+1,head,'DCEAF3',bold=True)
        for i,(name,(dt,rows)) in enumerate(data.items()):
            end=min(dt,date(2026,m,monthrange(2026,m)[1]))
            nums=rows[m-1] if not j else list(map(sum,zip(*rows[:m])))
            line(r+i+2,[name,end.strftime('%d.%m.%Y'),*nums],'F1F6FA' if i%2==0 else 'E7EFF6')
    title(16,'  Manba — Kunlik varag‘i. Ulushlar tasdiqlangan jadvallardan olindi.','E6EFF6','154362')
    if any(dt.month==m and dt.day<monthrange(dt.year,m)[1] for dt,_ in data.values()):
        title(17,'  ORALIQ HISOBOT    •    Tanlangan oy to‘liq yakunlanmagan.','FFF1D7','7D4A00')
    out=BytesIO()
    w.save(out)
    return out.getvalue()

def monthly(st):
    st.subheader('Oylik jamlanma')
    st.caption('Bir yoki ikkala yo‘nalishning tayyor Kunlik Excel faylini tanlang. Boshlang‘ich polislar kerak emas.')
    data={}
    for name in ['OSAGO','KUZATUV']:
        f=st.file_uploader(name+' · tayyor hisobot',type=['xlsx'],key='month_'+name)
        if f:
            data[name]=extract(f.getvalue(),name)
        elif st.checkbox(name+' uchun bazadagi oxirgi hisobot',key='db_'+name):
            import psycopg2
            from contextlib import closing
            url=st.secrets.get(name.lower()+'_db') or st.secrets['osago_db']
            with closing(psycopg2.connect(url,sslmode='require',connect_timeout=6)) as db,db.cursor() as cur:
                cur.execute('SELECT book FROM '+name.lower()+'_daily ORDER BY day DESC LIMIT 1')
                data[name]=extract(bytes(cur.fetchone()[0]),name)
    if not data:return
    limit=min(dt.month for dt,rows in data.values())
    m=st.selectbox('Hisobot oyi',list(range(1,limit+1)),index=limit-1,format_func=lambda i:MONTHS[i-1])
    for name,(dt,rows) in data.items():
        end=min(dt,date(2026,m,monthrange(2026,m)[1]))
        st.write(f'**{name}** · {end:%d.%m.%Y} holatiga')
        if end.day<monthrange(2026,m)[1]:st.warning('Oraliq hisobot. Oy hali to‘liq emas.')
        for col,label,v in zip(st.columns(4),['Polislar','Mukofot, mln','Tashkilot, mln','MBL, mln'],rows[m-1]):
            col.metric(label,f'{v:,}' if isinstance(v,int) else f'{v:,.4f}')
    st.download_button('Oylik Excelni olish',export(data,m),f'Oylik_2026_{m:02}.xlsx',key='monthly_download')

def start():
    import streamlit as st
    st.markdown(CSS,unsafe_allow_html=True)
    st.markdown("""<div class="mbl-head"><small>MARKAZIY BOJXONA LABORATORIYASI</small><strong>Sug‘urta hisobotlari</strong><span>Kunlik hisob · Oylik jamlanma · Tushum</span></div>""",unsafe_allow_html=True)
    try: secret=st.secrets.get('portal_password','')
    except Exception:secret=''
    if not isinstance(secret,str) or len(secret)<16:
        st.warning('Secrets ichida portal_password sozlang. Kamida 16 belgi.')
        st.stop()
    state=st.session_state
    token=hmac.digest(secret.encode(),b'portal-session','sha256')
    now=time()
    if state.get('_ticket')!=token or now-state.get('_active',0)>900:
        if '_ticket' in state:state.clear()
        with st.form('portal_login',clear_on_submit=True):
            val=st.text_input('Portal paroli',type='password')
            submit=st.form_submit_button('Kirish')
        if submit:
            if now<state.get('_wait',0):st.warning('Biroz kutib qayta urining.')
            elif hmac.compare_digest(val.encode(),secret.encode()):
                state.clear()
                state.update(_ticket=token,_active=now)
                st.rerun()
            else:
                state['_wait']=now+5
                st.error('Parol mos kelmadi.')
        st.stop()
    state['_active']=now
    if st.sidebar.button('Chiqish',key='portal_out'):
        state.clear()
        st.rerun()
    mode=st.radio('Ish bo‘limi',['Hisobotlar','Oylik jamlanma'],horizontal=True,key='portal_mode')
    if mode=='Oylik jamlanma':
        try:monthly(st)
        except Exception:st.error('Tayyor 2026-yil shabloni, hisoblangan kataklar yoki baza ulanishini tekshiring.')
        st.stop()
