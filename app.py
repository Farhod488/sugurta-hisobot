"""Streamlit entry point for the sugurta-v2 branch."""
import base64
from pathlib import Path
import streamlit as st
import portal

st.set_page_config(page_title="Sug‘urta hisobotlari | MBL", layout="wide")

def header_style():
    root = Path(__file__).resolve().parent
    logo = next((p for p in root.iterdir() if p.name.lower() == "logo mbl.png"), None)
    if logo is None:
        return ""
    data = base64.b64encode(logo.read_bytes()).decode("ascii")
    return """
    <style>
    .stApp .mbl-head {
        --seal:76px;
        position:relative;
        padding:20px calc(var(--seal) + 52px) 20px 26px;
        border-bottom-width:3px;
    }
    .mbl-head::after {
        content:"";
        display:block;
        position:absolute;
        right:24px; top:50%; transform:translateY(-50%);
        width:var(--seal); height:var(--seal);
        border-radius:50%;
        background:white url("data:image/png;base64,LOGO_DATA") center/contain no-repeat;
        box-shadow:0 0 0 3px rgba(255,255,255,.2);
        pointer-events:none;
    }
    .mbl-head strong {margin:6px 0}
    @media(max-width:620px){
        .stApp .mbl-head {--seal:48px;padding:16px 78px 16px 15px}
        .mbl-head::after {right:15px}
        .mbl-head small {letter-spacing:1px;font-size:10px}
        .mbl-head span {font-size:12px}
    }
    </style>
    """.replace("LOGO_DATA",data)

style = header_style()
if style:
    st.markdown(style, unsafe_allow_html=True)
portal.start()
# portal.start() handles authentication and the monthly report before these tabs.
tushum, osago_tab, kuzatuv_tab = st.tabs([
    "Tushum hisoboti", "OSAGO Avtomatik", "KUZATUV Avtomatik"
])

def show(render):
    try:
        render()
    except ValueError as err:
        st.error(str(err))
    except Exception as e:
        st.error("Bo‘lim yuklanmadi. Modul va Streamlit sozlamalarini tekshiring.")
        st.exception(e)

with osago_tab:
    import osago
    show(osago.main)
with kuzatuv_tab:
    import kuzatuv
    show(kuzatuv.main)
with tushum:
    import web_ui
    show(web_ui.run)
