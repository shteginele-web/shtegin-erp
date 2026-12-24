import re
import streamlit as st
from sqlalchemy import create_engine, text, URL
import pandas as pd
from datetime import datetime, timedelta
import urllib.parse
import base64
import io
import os
import shutil
import threading
import time
import subprocess
import streamlit.components.v1 as components

from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, Image as RLImage
from reportlab.lib.styles import ParagraphStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
import arabic_reshaper
from bidi.algorithm import get_display

st.set_page_config(page_title="شتيجن للمصاعد - منظومة إدارة التركيبات", page_icon="🏗️", layout="wide")

LOGO_B64 = "/9j/4AAQSkZJRgABAQAAAQABAAD/2wCEAAUDBA0QDg0OEA4NDhAODhANDw8QDhANDQ0NDRANDRAQEBAPEBANDg4PDRAODRUNEBEWFRMTDQ0WGBYSGBASExIBBQUFCAcIDwkJDhYSEBMTHhIWHhIVFR4VFxYaFRcXEhYdFRUYGhYXEh4aFRUVFRcVFRUVFxUZGBUSFRUTFRUVEv/AABEIADoAuAMBIgACEQEDEQH/xAAdAAACAgMBAQEAAAAAAAAAAAAGBwAIAwQFAQIJ/8QAWBAAAQMBBAUGBQsNDwUAAAAAAgEDBAAFERITBgchIjIIFDFBUmIjQmFy0jNDUVRxdIKSk7LTFyQ0U1Zjc4GRlKGz8AkVFhg1NlWDorG0wcLE8SUmRHWE/8QAGgEBAAMBAQEAAAAAAAAAAAAAAAMEBQYCAf/EAC4RAAICAQIDBQcFAAAAAAAAAAACAQMSBBEFISITMkFicQYxQlJygpEjkrHB0v/aAAwDAQACEQMRAD8AuNdsoD0z0/bac5uyCyJBbMsNqD53o1y9eWm5xwbix7ylS1wNonSAmuHH53ih5fMr6sDRobNgPv7rklGTdcdcLYTl2LDi7GL41QtZz2U2NLoUStbruefSi/N5p8v8mvbFlSzbV2dOCG11gJCAp3SLFg+dXMtjVVZItI+9KdwFdc6bwIi4uHew0rNKtLJMuOyU93LaLeaYZbFH5CjiHNLH6iHEGP4gUJFOgmiATcwB6iSSLt39WTQNl8caqTu8bwmX1G9nXpW7OzVdm0N1RUvSv3fN+SwrGqV5pEcg2nJbvTEIukLzJexwogIPwCresjWBKjGLFptC3iXCEtvbGNfvn2ov0ebQDohrFtBlyAxmR5EZ1xGgkKOUpBw5ZJ628G74PB1hxDViLSgNvATbgC4BpcQkl6ElS0wrR0cpgzuIWPVMRqsbUfmrL3v3f0xsoaKiKm1OpazUA6IsHDdSGRETBoqxDJb1DDvFGJe4G+33EP7XR9VyG3Ofuq7NuU7x4H1UqVKERKlSpQEqVKlASpUqUBKlSpQEqVifVURbkvVE2JfdetBmh1vWi640kmzkigUdXHDSU29lyMzALOEOLGz4TM6sWCgDipUoY1kS5IRXVjsuPukiNiDTjbTo5hYCcEndzE2JZm3s0AT1KDdVfORYVmQ2+Kx3Cjg8+6Dzsxpu7DJJQ4czsL0V7QC21Xs89tmfOPaEUubsX9CLvBiH4KF8rTK1sukMGSosjIJG91shEwVe0QnuYQ4/g0EclFr6zfJeI5bil52Fqmbpkn1tI/AufMKqtC/p+pv8Wsx4hh8NeyL9pTvlE6USGn4iI0zHI4TRG0sZhzAYE8HjtObqYRQO6gUDQdM5K+11/wDkjfRUdctj+UY/vJv9Y9SjszqrK1ljq2ysdz7MaPT3ys2VLOXlLa6g8D9ngrrcc15+g/Y7Qp0BtwgODHvFv0/2ypAcmL+TQ/8AY/5N1YFK2NLzqiTgfaJYTiFqLyVXnkcjSiz8xtUS7GCo42vsOt7w9XXwL3SKuhBfQhEk6CFCT4VbKpWGKzhFBTqS5PcqYx8unYz1KlSvp5JSzsvT1+YdrMQmhEoS82alPLfHdm3FmBhDfwM7qY+v+9mVXTR/SpLDkT4s1p8YsqY9OizW2XHml5xgI2nMtFMTA/JtoA20j0vmMWhYMM8leehJ52oiVyux2QPwOLaIYyJdu3BTVqtU1iTb1oRpUU5NnxLPbdRiaTNzsl+RgEsppz1nLHjOjX6ldq/dHP8AzeN6FAZ5eoKy3HHXn0lSHnDI852Y/mt4i4W1AwwAHiVg1fT5MG0P3pkPOyWX2TkWfIeW9/C0vhozheum2hIYH2EqfUrtX7o5/wCbxvQoP0d1bSJ5NzEt20lOG8+yybsNpk23F8E9hEg3gMEu/bYBZClPya7YeejzjedN1QtWa0CmSmoNA4OFsevAFcPSjQa0Y7D0g9IbSUGQVwkCIwbiiPZERvJaGNV2r55VksxLbtRlBMJLuOCDQk5ODOxDmhvH2+xsoCzdKfUjbLzsu3gcdNwWLSVpoSJSRpvLFcI9ka1/qV2r90c/83jehXIsXUTNYJ9xq3prZyHM54kjseEdw4cRft1UA96Quqq3ZB2XbzhPvGbUy1AaMnSU2Rab3BE8V4CHiIGwOqux9Sq1PuitC5em5iMK/MrmReTs22DjDNpWi1GkbZbCOAfOTw4XCVwgxgbyceHpoAZ080ilDodHkjIkC+rEIlfF40fUjeZAlzMWZvpfUougcn9kclkp012Cw6j7VnmYkwJAWMRJzDmGyB+tnUoDo6lmsiTakFdihJ5yHlafFFG7zUFEpiaVgqx3xTaqtOIieyqiWyg7WZZxtPs2kyKkTAq3JbFN56KS7cPaNlfCInXto6sqa282DgEhg4OISTaJCVQ1xj0Gnrn7R11MfFtl9Ue/894qDysrIdkzWHGEF4UittkQONkKHmPbvF3qXkbV7aAiilFdRPZXCI1ta8dFOZ2hIYRLm1LNa/BO7w/J+p/Apq6xvsAf6mq1ugixt8jX4Z7T3aDHBFY62qCxpiQ47Lbwx3OfqTjaq0Rqzc1viJY+DCVH+tfXnCs53IIXH3UQVIG8NzeLhxES3YvJS+5JWjON92YSbrI5QKv20+L4gbPh1q6WiVl26/aEiM5IjvoStuCGPLIxDhxbmNvCQeYdW668FxMLiGrnV6h7p7zczfc5XsRP/BkfKN13NWPKWjT5rEIIj7ZPqaIZGBCmBs3fF8g1C5Ttm+1Z3yTf0tEWrfXrZk19I7eay8V+AXmxDH3RITPeqQpG+1rYaW2CsbJczBDMzsQ5fqISLsN+PoK6mXVMNY+mjVn6XSJboOuADQCotIJGuOGyHjGFML+N5ZvtS0PiNfTUAwpOtpobYGx8lzMIMzNxDguyje4ePoG6lZL5YMMSIVgyFwkQr4RvbhoN1facNWhpbHltA62BNGKC6gie5FeDxDOriWm0mW5sTgLq7tAVq/jkw/aMn5RujOy+UJHcsqRavNn0BiQkXKUhxmZZO9i8UPCf2KDf3PttOaT9iL9dD0p97oy5ao/9DkdCeGY6Pwg0ADpyyI39HyPlQ9GvtvliRlVE/e+RtW71UPRrb0Y16QrNgWXFejyTJbOjPXstgQYTHvGG/u0S6E8pOz5clmK3Gmgb54BI22xBC73haAbVvW01HaJ540BsEvUl2f8AK0mrQ5R7akqNQnnQHpNTwfoED+dWpyj3jkT7Os/EotmomV3jE65lYvdABLD5Tpg6SaVWdZQMMkCtgYlgRtvFwYcV93jb19UbLXZm2nGFOs0eg01NFTW1NdbbuyqrbYrHp4mxqw1pRJ6KLaqDoperJ7Dw9oe0PlrU1g62Goc+DZ5MuGc1QQDRRQG8bmVvX7emlhZ86yZVqxX4zr0d1T2iDKCjrneXFuYxxAe7v/irS5R6/wDcmj/nM/4k6m0tkuvMzeN6KrTWx2asuS5Yv3l/1Ay9NtfEOFaQWc+JhiACKReOU2TvCJDx4e/TYacRURUVFRUvRUW9FSqfa49DGp+lXM3CIBdh7CHiAxYMxLvb41v6qtYMuxJSWRaqqse/61lLiUG2/F3l4o/6nrqwYo7Nb+tRuzXoDJMk8s50mkITQMtRJkMRbq4vVOjuV5Sq5ZryLL0cJFRUWUaoqLeKjmQalAWeKgr+D7sYyci3K2ZYnIqrhC9eI2S9aP73wH3OmjUq+D6K+NG57rslZmPCQdbmxXiRHGxFy67A+2KOp3RxcaeYpDXbOz2lS5WwVPYUBurx4EVFRURfdS+vYLAim6KD7iIn91fZg9OsbbwZI0YQS4REEvvuFEFP0UsNL9eMCK+5HdCSptrcSg2Cgu7j3VJ1O1TXrky9HYpkRHHjmS9JEyBEvuqoqq0IhRnyl7JT1qZ8i19NS0trSZu2LbspyHHcBIzgG66YCJkAuA6qlhx7oAJYN/pOrP8A8E4XtSL8g36Nb9mWa00hI2222nsAAgn5BRKArcy1fps4qoipkdfvIKs1zYeyP5K5SWQxmE/ktZ112dljnXZd12Zdjuu2dPRXboCq9oCiacM3IiJkdXvM6s9afqbnmF82tRyw4+aMjIZz7rs7KDOuwqN2Zdjuu2dPRXReTYtAVm/c+vsOf76T9XRzyx4LjliSkAVJQJpwkFLyQAcFSL4CbfxU0LGslllCRppplFO9UbbFtFXyoKJfW+4mwqAq1qt5S9kxoEKM6EtXGI7bJqLIEOIBwbpZtFDfKwsW9EwTUVV2eAb+lprO6A2apKqwIK3ql98Vlb/7FZU1e2Z/R8D80Z9CgF3yi9DH3kYmxkVX4q4sIpvkF+MVHtEBeJ3zoda10Wa+2HP4eJ1pFTCrQPIheNhxcPDwVYgqFNJNHIrjiE5HjuF2jZAy/KQqtUrqmzmVn3nR8N4tVZUtGprlsN8GVtmiJ8PQT2qWeUu0EejwIzERtOMmAQ0L2RMPXT7HCAeWuTyj/wCcmj/nM/4k6szZbIiAoiIKInQiIiforWm2QwZtumy0bjfA4TYk4G94pKikP4lqxp1xUocT1a6q7JVxWIxiN9529Z8SvVo/z3Z96f7Z6nJrc1cxbSjFHfG5UvJp0U8Iy52h/wBQeOlEZ2QxmI9lNZqBdm5Y5qJ7GO7Hd+OurUpln54aT2ZacSdZdmTFUwiSwWKd14m068z6mXY8GPg/E8JXlX+mWSy4QE4004TJ4miNsTJotm8CkiqBeUblr2gP/9k="

st.markdown("""
<script>
    document.documentElement.lang = 'ar';
    document.documentElement.setAttribute('translate', 'no');
</script>
<meta name="google" content="notranslate">
<style>
    .main .block-container { direction: rtl; text-align: right; }
    section[data-testid="stSidebar"] { direction: rtl; text-align: right; }
    h1, h2, h3, p, label, .stMarkdown, .stRadio, .stSelectbox, .stTextInput, .stNumberInput, .stDateInput, .stTextArea {
        direction: rtl;
        text-align: right;
    }
</style>
""", unsafe_allow_html=True)

@st.cache_resource
def get_engine():
    u = URL.create("postgresql+psycopg2", username=st.secrets["DB_USER"], password=st.secrets["DB_PASS"], host=st.secrets["DB_HOST"], port=5432, database="postgres")
    return create_engine(u, pool_pre_ping=True)

def _prep_sql(q, params):
    if not params:
        return text(q), {}
    p_dict = {}
    for i, val in enumerate(params):
        q = q.replace("?", f":p{i}", 1)
        p_dict[f"p{i}"] = val
    return text(q), p_dict

def get_df(query, params=()):
    query = re.sub(r"AS\s+'([^']+)'", lambda m: 'AS ' + chr(34) + m.group(1) + chr(34), query, flags=re.IGNORECASE)
    query = re.sub(r"AS\s+'([']+)'", lambda m: "AS " + chr(34) + m.group(1) + chr(34), query, flags=re.IGNORECASE)
    query = re.sub(r"AS\s+'([']+)'", r'AS "\1"', query)
    query = re.sub(r"AS\s+([\u0600-\u06FF]+)", r'AS "\1"', query)
    q, p = _prep_sql(query, params)
    with get_engine().connect() as conn:
        return pd.read_sql_query(q, conn, params=p)

def run_query(query, params=()):
    q_fixed = query.replace("INSERT OR IGNORE", "INSERT")
    if "INSERT OR IGNORE" in query and "ON CONFLICT" not in q_fixed:
        q_fixed += " ON CONFLICT DO NOTHING"
    q, p = _prep_sql(q_fixed, params)
    with get_engine().begin() as conn:
        conn.execute(q, p)

MEDIA_DIR = "cabin_attachments"
os.makedirs(MEDIA_DIR, exist_ok=True)

def auto_daily_backup():
    try:
        os.makedirs("Backups", exist_ok=True)
        today_str = datetime.today().strftime("%Y-%m-%d")
        bak_path = os.path.join("Backups", f"erp_backup_{today_str}.db")
        if os.path.exists(DB_FILE) and not os.path.exists(bak_path):
            shutil.copyfile(DB_FILE, bak_path)
    except Exception:
        pass

# cloud backup
def upgrade_database_schema():
    new_cols = [
        ("address", "TEXT DEFAULT ''"),
        ("phone", "TEXT DEFAULT ''"),
        ("floors", "INTEGER DEFAULT 4"),
        ("capacity", "TEXT DEFAULT ''"),
        ("amount", "REAL DEFAULT 0.0"),
        ("elevator_type", "TEXT DEFAULT ''")
    ]
    for col_name, col_type in new_cols:
        try:
            run_query(f"ALTER TABLE contracts ADD COLUMN IF NOT EXISTS {col_name} {col_type}")
        except Exception:
            pass
    

upgrade_database_schema()


# ==============================================================================
# منظومة الحماية الأمنية وحقوق الملكية الأدبية
# تصميم وتطوير: عماد الدين عبدالرحمن | EMAD ELDEEN ABDELRHMAN
# ==============================================================================
import hashlib
import hmac

APP_SALT = "SHTEGIN_ELEVATORS_SEC_2026_EMAD"

def _hash_pw(pw: str) -> str:
    return hashlib.sha256((APP_SALT + str(pw)).encode("utf-8")).hexdigest()

def _init_security_db():
    run_query("""
        CREATE TABLE IF NOT EXISTS app_users (
            username TEXT PRIMARY KEY,
            password_hash TEXT NOT NULL,
            role TEXT NOT NULL,
            allowed_pages TEXT NOT NULL
        )
    """)
    default_pw = _hash_pw("1234")
    users = [
        ("مدير التركيبات", default_pw, "admin", "ALL"),
        ("مدير المشاريع", default_pw, "manager", "جدول المواعيد والعقود,تجهيز المراحل الثلاث,التوزيع اليومي للفنيين,الداشبورد وتقارير الإدارة"),
        ("ادارة المستودع", default_pw, "warehouse", "تسجيل طلب نواقص,تعديل ومتابعة النواقص,طباعة وأرشفة النواقص")
    ]
    for u, h, r, p in users:
        run_query("INSERT OR IGNORE INTO app_users (username, password_hash, role, allowed_pages) VALUES (?, ?, ?, ?)", (u, h, r, p))
    

_init_security_db()

def _render_copyright_footer():
    st.markdown("""
    <style>
        .emad-footer {
            position: fixed;
            left: 0;
            bottom: 0;
            width: 100%;
            background-color: #0e1117;
            color: #9aa5b1;
            text-align: center;
            padding: 6px 10px;
            font-size: 12px;
            border-top: 1px solid #262730;
            z-index: 9999;
            direction: rtl;
        }
        .emad-footer b { color: #e63946; }
    </style>
    <div class="emad-footer">
        جميع الحقوق الأدبية والفكرية محفوظة © 2026 — تصميم وتطوير: <b>عماد الدين عبدالرحمن | EMAD ELDEEN ABDELRHMAN</b> — منظومة شتيجن للمصاعد
    </div>
    """, unsafe_allow_html=True)

def _security_gate():
    if "auth_user" not in st.session_state:
        st.session_state.auth_user = None
    if "auth_role" not in st.session_state:
        st.session_state.auth_role = None
    if "auth_pages" not in st.session_state:
        st.session_state.auth_pages = "ALL"
    if "login_attempts" not in st.session_state:
        st.session_state.login_attempts = 0
    if "lockout_until" not in st.session_state:
        st.session_state.lockout_until = 0.0

    if st.session_state.auth_user is None:
        st.markdown("<br><br>", unsafe_allow_html=True)
        col1, col2, col3 = st.columns([1, 1.3, 1])
        with col2:
            st.markdown(f'<div style="text-align:center;"><img src="data:image/jpeg;base64,{LOGO_B64}" width="180"></div>', unsafe_allow_html=True)
            st.markdown("<h3 style='text-align:center;'>بوابة الدخول الآمنة - شركة شتيجن للمصاعد</h3>", unsafe_allow_html=True)

            now_ts = time.time()
            if now_ts < st.session_state.lockout_until:
                rem = int(st.session_state.lockout_until - now_ts)
                st.error(f"🔒 تم قفل الدخول مؤقتاً للحماية من الهجمات. يرجى الانتظار {rem} ثانية.")
                _render_copyright_footer()
                st.stop()

            with st.form("secure_login_form"):
                u_choice = st.selectbox("اسم المستخدم:", ["مدير التركيبات", "مدير المشاريع", "ادارة المستودع"])
                pw_input = st.text_input("كلمة المرور:", type="password")
                submitted = st.form_submit_button("🔐 تسجيل الدخول الآمن", use_container_width=True)

                if submitted:
                    df_u = get_df("SELECT password_hash, role, allowed_pages FROM app_users WHERE username = ?", (u_choice,))
                    row = tuple(df_u.iloc[0]) if not df_u.empty else None
                    if row and hmac.compare_digest(row[0], _hash_pw(pw_input)):
                        st.session_state.auth_user = u_choice
                        st.session_state.auth_role = row[1]
                        st.session_state.auth_pages = row[2]
                        st.session_state.login_attempts = 0
                        st.rerun()
                    else:
                        st.session_state.login_attempts += 1
                        if st.session_state.login_attempts >= 5:
                            st.session_state.lockout_until = time.time() + 180
                            st.error("🔒 تم تجاوز الحد المسموح للمحاولات (5 محاولات). تم قفل النظام 3 دقائق.")
                        else:
                            st.error(f"❌ كلمة المرور غير صحيحة (محاولة {st.session_state.login_attempts} من 5)")

        _render_copyright_footer()
        st.stop()

    with st.sidebar:
        st.markdown(f"""
        <div style="background:#1e2530; padding:10px; border-radius:8px; border-right:4px solid #2a9d8f; margin-bottom:10px; font-size:12px;">
            👤 المستخدم: <b>{st.session_state.auth_user}</b><br>
            💻 تطوير: <b>عماد الدين عبدالرحمن</b><br>
            <span style="color:#a8b2d1; font-size:10px;">EMAD ELDEEN ABDELRHMAN</span>
        </div>
        """, unsafe_allow_html=True)

        c_out, c_pw = st.columns(2)
        if c_out.button("🚪 خروج", use_container_width=True):
            st.session_state.auth_user = None
            st.rerun()
        with st.popover("🔑 كلمة المرور"):
            new_p1 = st.text_input("كلمة المرور الجديدة", type="password", key="np1")
            new_p2 = st.text_input("تأكيد كلمة المرور", type="password", key="np2")
            if st.button("حفظ الكلمة الجديدة"):
                if len(new_p1) >= 4 and new_p1 == new_p2:
                    run_query("UPDATE app_users SET password_hash = ? WHERE username = ?", (_hash_pw(new_p1), st.session_state.auth_user))
                    st.success("تم التحديث!")
                else:
                    st.error("يجب أن تكون 4 خانات على الأقل ومتطابقة.")

    _render_copyright_footer()

_security_gate()


# ==============================================================================
# SHTEGIN_LUXURY_UI_V1 - تحسينات الواجهة البصرية والقوائم
# ==============================================================================
st.markdown("""
<style>
    @import url('https://googleapis.com');

    html, body, [class*="css"], .stMarkdown, p, h1, h2, h3, h4, label, input, textarea, select, button {
        font-family: 'Cairo', sans-serif !important;
    }

    /* تحسين العناوين الرئيسية */
    h1 {
        background: linear-gradient(90deg, #ffffff 0%, #e0e6ed 100%);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        font-weight: 800 !important;
        padding-bottom: 8px;
        border-bottom: 2px solid rgba(230, 57, 70, 0.45);
        margin-bottom: 20px !important;
    }

    /* تجميل القائمة الجانبية */
    section[data-testid="stSidebar"] {
        background: linear-gradient(180deg, #131720 0%, #0d1017 100%) !important;
        border-left: 1px solid rgba(255, 255, 255, 0.08);
    }

    section[data-testid="stSidebar"] img {
        border-radius: 12px;
        box-shadow: 0 4px 15px rgba(230, 57, 70, 0.25);
        padding: 4px;
        background: #ffffff;
    }

    /* تحويل عناصر القائمة الجانبية إلى أزرار بطاقات أنيقة */
    section[data-testid="stSidebar"] div[role="radiogroup"] > label {
        background-color: rgba(255, 255, 255, 0.03);
        border: 1px solid rgba(255, 255, 255, 0.06);
        border-radius: 10px;
        padding: 10px 14px !important;
        margin-bottom: 6px !important;
        transition: all 0.25s ease;
        cursor: pointer;
    }

    section[data-testid="stSidebar"] div[role="radiogroup"] > label:hover {
        background-color: rgba(230, 57, 70, 0.14);
        border-color: rgba(230, 57, 70, 0.5);
        transform: translateX(-4px);
    }

    section[data-testid="stSidebar"] div[role="radiogroup"] > label[data-checked="true"],
    section[data-testid="stSidebar"] div[role="radiogroup"] > label:has(input:checked) {
        background: linear-gradient(90deg, rgba(230, 57, 70, 0.25) 0%, rgba(230, 57, 70, 0.08) 100%) !important;
        border-right: 4px solid #e63946 !important;
        border-color: rgba(230, 57, 70, 0.6);
        font-weight: 700 !important;
    }

    /* تجميل الأزرار */
    .stButton > button, .stFormSubmitButton > button {
        background: linear-gradient(135deg, #e63946 0%, #b82532 100%) !important;
        color: #ffffff !important;
        border: none !important;
        border-radius: 8px !important;
        font-weight: 700 !important;
        padding: 0.5rem 1.2rem !important;
        box-shadow: 0 4px 12px rgba(230, 57, 70, 0.3);
        transition: all 0.2s ease !important;
    }

    .stButton > button:hover, .stFormSubmitButton > button:hover {
        transform: translateY(-2px);
        box-shadow: 0 6px 18px rgba(230, 57, 70, 0.5);
    }

    /* تجميل التبويبات (Tabs) */
    .stTabs [data-baseweb="tab-list"] {
        gap: 8px;
        background-color: rgba(255, 255, 255, 0.02);
        padding: 6px;
        border-radius: 10px;
    }

    .stTabs [data-baseweb="tab"] {
        border-radius: 8px !important;
        padding: 8px 16px !important;
        font-weight: 600 !important;
    }

    .stTabs [aria-selected="true"] {
        background-color: rgba(230, 57, 70, 0.2) !important;
        border-bottom: 2px solid #e63946 !important;
        color: #ffffff !important;
    }

    /* تجميل صناديق الإدخال والنماذج والـ Expanders */
    [data-testid="stForm"], [data-testid="stExpander"] {
        background-color: rgba(30, 37, 48, 0.55) !important;
        border: 1px solid rgba(255, 255, 255, 0.08) !important;
        border-radius: 12px !important;
        padding: 15px !important;
        box-shadow: 0 4px 20px rgba(0, 0, 0, 0.2);
    }

    /* تجميل بطاقات الأرقام (Metrics) */
    [data-testid="stMetric"] {
        background: linear-gradient(145deg, #1b222c, #141921);
        border: 1px solid rgba(255, 255, 255, 0.07);
        border-right: 4px solid #e63946;
        padding: 14px 18px;
        border-radius: 10px;
        box-shadow: 0 4px 12px rgba(0, 0, 0, 0.2);
    }

    /* تجميل الجداول */
    [data-testid="stDataFrame"] {
        border: 1px solid rgba(255, 255, 255, 0.1);
        border-radius: 10px;
        overflow: hidden;
    }

    /* مسافة سفلية حتى لا يغطي شريط الحقوق آخر عنصر */
    .main .block-container {
        padding-bottom: 65px !important;
    }
</style>
""", unsafe_allow_html=True)

def ar_txt(text):
    if not text:
        return ""
    reshaped = arabic_reshaper.reshape(str(text))
    return get_display(reshaped)

def get_arabic_day(date_str):
    days = {"Monday": "الإثنين", "Tuesday": "الثلاثاء", "Wednesday": "الأربعاء", "Thursday": "الخميس", "Friday": "الجمعة", "Saturday": "السبت", "Sunday": "الأحد"}
    try:
        dt = datetime.strptime(date_str, "%Y-%m-%d")
        return days.get(dt.strftime("%A"), "")
    except Exception:
        return ""

# --- القائمة الجانبية ---
st.sidebar.markdown(f"<div style=\"text-align:center; padding-bottom:8px;\"><img src=\"data:image/png;base64,{LOGO_B64}\" style=\"width:155px;\"></div>", unsafe_allow_html=True)
st.sidebar.title("شتيجن للمصاعد - الإدارة")

def build_report_html(df, active_site):
    first_row = df.iloc[0]
    day_name = get_arabic_day(first_row["req_date"])
    
    wh_items = df[df["target_dept"] == "المستودع"].reset_index(drop=True)
    ws_items = df[df["target_dept"] == "قسم الحدادة"].reset_index(drop=True)
    max_rows = max(len(wh_items), len(ws_items), 3)
    
    rows_html = ""
    for i in range(max_rows):
        wh_name = f"{wh_items.loc[i, 'item_name']} {('(' + wh_items.loc[i, 'specs'] + ')') if wh_items.loc[i, 'specs'] else ''}" if i < len(wh_items) else ""
        wh_qty = str(wh_items.loc[i, "quantity"]) if i < len(wh_items) else ""
        ws_name = f"{ws_items.loc[i, 'item_name']} {('(' + ws_items.loc[i, 'specs'] + ')') if ws_items.loc[i, 'specs'] else ''}" if i < len(ws_items) else ""
        ws_qty = str(ws_items.loc[i, "quantity"]) if i < len(ws_items) else ""
        
        rows_html += (
            f"<tr>"
            f"<td style=\"border:1px solid #000; padding:7px; text-align:center;\">{i+1}</td>"
            f"<td style=\"border:1px solid #000; padding:7px; text-align:center; font-weight:bold;\">{wh_name}</td>"
            f"<td style=\"border:1px solid #000; padding:7px; text-align:center; font-weight:bold;\">{wh_qty}</td>"
            f"<td style=\"border:1px solid #000; padding:7px; background-color:#f2f2f2; width:12px;\"></td>"
            f"<td style=\"border:1px solid #000; padding:7px; text-align:center; font-weight:bold;\">{ws_qty}</td>"
            f"<td style=\"border:1px solid #000; padding:7px; text-align:center; font-weight:bold;\">{ws_name}</td>"
            f"</tr>"
        )
        
    html_out = (
        f"<div style=\"border:2px solid #000; padding:20px; background-color:#fff; color:#000; direction:rtl; font-family:Tahoma, Arial, sans-serif;\">"
        f"<div style=\"display:flex; justify-content:space-between; align-items:center; border-bottom:2px solid #9e1b22; padding-bottom:10px; margin-bottom:12px;\">"
        f"<div><h2 style=\"margin:0; color:#000; font-size:22px;\">شركة شتيجن للمصاعد</h2>"
        f"<p style=\"margin:4px 0 0 0; color:#9e1b22; font-weight:bold; font-size:15px;\">قسم التركيبات — أمر إخراج بضاعة وتصنيع حدادة</p></div>"
        f"<div><img src=\"data:image/png;base64,{LOGO_B64}\" style=\"height:65px; object-fit:contain;\"></div>"
        f"</div>"
        f"<table style=\"width:100%; border-collapse:collapse; margin-bottom:10px; font-size:14px;\">"
        f"<tr><td colspan=\"3\" style=\"border:1px solid #000; padding:7px; text-align:center; background-color:#e9ecef; font-weight:bold;\">أمر إخراج بضاعة من المستودع — مرحلة: {first_row['stage']} — الفرع: {first_row['branch']}</td></tr>"
        f"<tr>"
        f"<td style=\"border:1px solid #000; padding:6px; text-align:center;\"><b>الفني:</b> {first_row['tech_name']} ({first_row['specialty']})</td>"
        f"<td style=\"border:1px solid #000; padding:6px; text-align:center;\"><b>القسم:</b> {first_row['section']}</td>"
        f"<td style=\"border:1px solid #000; padding:6px; text-align:center;\"><b>التاريخ:</b> {first_row['req_date']}</td>"
        f"</tr>"
        f"<tr>"
        f"<td style=\"border:1px solid #000; padding:6px; text-align:center;\"><b>الموقع:</b> {first_row['site_number']}</td>"
        f"<td style=\"border:1px solid #000; padding:6px; text-align:center;\"><b>عدد الوقفات:</b> {first_row['floors']} وقفة</td>"
        f"<td style=\"border:1px solid #000; padding:6px; text-align:center;\"><b>اليوم:</b> {day_name}</td>"
        f"</tr>"
        f"</table>"
        f"<table style=\"width:100%; border-collapse:collapse; font-size:14px;\">"
        f"<thead>"
        f"<tr style=\"background-color:#f8cba6;\">"
        f"<th style=\"border:1px solid #000; padding:8px; width:5%;\">م</th>"
        f"<th style=\"border:1px solid #000; padding:8px; width:36%;\">بيان البضاعة (المستودع)</th>"
        f"<th style=\"border:1px solid #000; padding:8px; width:8%;\">العدد</th>"
        f"<th style=\"border:1px solid #000; padding:8px; background-color:#e0e0e0; width:2%;\"></th>"
        f"<th style=\"border:1px solid #000; padding:8px; width:8%;\">العدد</th>"
        f"<th style=\"border:1px solid #000; padding:8px; width:41%;\">بيان التصنيع (قسم الحدادة)</th>"
        f"</tr>"
        f"</thead>"
        f"<tbody>{rows_html}</tbody>"
        f"</table>"
        f"<div style=\"margin-top:25px; display:flex; justify-content:space-between; font-weight:bold; font-size:14px;\">"
        f"<div>طلب القطع والكميات من قِبل الفني: .........................</div>"
        f"<div>اعتماد مدير التركيبات: عماد الدين عبدالرحمن</div>"
        f"<div>التوقيع / .........................</div>"
        f"</div>"
        f"</div>"
    )
    return html_out

def generate_word_file(df, active_site):
    first_row = df.iloc[0]
    day_name = get_arabic_day(first_row["req_date"])
    doc = Document()
    
    section = doc.sections[0]
    section.top_margin = Inches(0.5)
    section.bottom_margin = Inches(0.5)
    section.left_margin = Inches(0.5)
    section.right_margin = Inches(0.5)
    
    # ترويسة الشركة مع الشعار
    header_tbl = doc.add_table(rows=1, cols=2)
    header_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_logo = header_tbl.cell(0, 0)
    c_title = header_tbl.cell(0, 1)
    
    p_logo = c_logo.paragraphs[0]
    p_logo.alignment = WD_ALIGN_PARAGRAPH.LEFT
    logo_stream = io.BytesIO(base64.b64decode(LOGO_B64))
    p_logo.add_run().add_picture(logo_stream, width=Inches(1.8))
    
    p_title = c_title.paragraphs[0]
    p_title.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r1 = p_title.add_run("شركة شتيجن للمصاعد\n")
    r1.bold = True
    r1.font.size = Pt(16)
    r2 = p_title.add_run("قسم التركيبات — أمر إخراج بضاعة وتصنيع حدادة")
    r2.bold = True
    r2.font.size = Pt(12)
    r2.font.color.rgb = RGBColor(158, 27, 34)
    
    doc.add_paragraph("")
    
    # جدول البيانات الأساسية
    info_tbl = doc.add_table(rows=3, cols=3)
    info_tbl.style = "Table Grid"
    info_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    
    c0 = info_tbl.cell(0, 0).merge(info_tbl.cell(0, 2))
    c0.text = f"أمر إخراج بضاعة من المستودع — مرحلة: {first_row['stage']} — الفرع: {first_row['branch']}"
    c0.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    c0.paragraphs[0].runs[0].bold = True
    
    info_tbl.cell(1, 2).text = f"الفني: {first_row['tech_name']} ({first_row['specialty']})"
    info_tbl.cell(1, 1).text = f"القسم: {first_row['section']}"
    info_tbl.cell(1, 0).text = f"التاريخ: {first_row['req_date']}"
    
    info_tbl.cell(2, 2).text = f"الموقع: {first_row['site_number']}"
    info_tbl.cell(2, 1).text = f"عدد الوقفات: {first_row['floors']} وقفة"
    info_tbl.cell(2, 0).text = f"اليوم: {day_name}"
    
    for r in info_tbl.rows:
        for cell in r.cells:
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            
    doc.add_paragraph("")
    
    # جدول المستودع والحدادة المزدوج
    wh_items = df[df["target_dept"] == "المستودع"].reset_index(drop=True)
    ws_items = df[df["target_dept"] == "قسم الحدادة"].reset_index(drop=True)
    max_rows = max(len(wh_items), len(ws_items), 3)
    
    tbl = doc.add_table(rows=max_rows + 1, cols=6)
    tbl.style = "Table Grid"
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    
    headers = ["بيان التصنيع (قسم الحدادة)", "العدد", "", "العدد", "بيان البضاعة (المستودع)", "م"]
    for idx, h in enumerate(headers):
        cell = tbl.cell(0, idx)
        cell.text = h
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        if cell.paragraphs[0].runs:
            cell.paragraphs[0].runs[0].bold = True
        shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="F8CBA6"/>')
        cell._tc.get_or_add_tcPr().append(shading)
        
    for i in range(max_rows):
        wh_name = f"{wh_items.loc[i, 'item_name']} {('(' + wh_items.loc[i, 'specs'] + ')') if wh_items.loc[i, 'specs'] else ''}" if i < len(wh_items) else ""
        wh_qty = str(wh_items.loc[i, "quantity"]) if i < len(wh_items) else ""
        ws_name = f"{ws_items.loc[i, 'item_name']} {('(' + ws_items.loc[i, 'specs'] + ')') if ws_items.loc[i, 'specs'] else ''}" if i < len(ws_items) else ""
        ws_qty = str(ws_items.loc[i, "quantity"]) if i < len(ws_items) else ""
        
        vals = [ws_name, ws_qty, "", wh_qty, wh_name, str(i + 1)]
        for c_idx, val in enumerate(vals):
            cell = tbl.cell(i + 1, c_idx)
            cell.text = val
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            
    p_footer = doc.add_paragraph("\nطلب القطع والكميات من قِبل الفني: .....................     اعتماد مدير التركيبات: عماد الدين عبدالرحمن     التوقيع: .....................")
    p_footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_footer.runs[0].bold = True
    
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()

def ar_txt(text):
    if not text:
        return ""
    reshaped = arabic_reshaper.reshape(str(text))
    return get_display(reshaped)

def generate_pdf_file(df, active_site):
    first_row = df.iloc[0]
    day_name = get_arabic_day(first_row["req_date"])
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, rightMargin=25, leftMargin=25, topMargin=25, bottomMargin=25)
    
    font_path = "arial.ttf"
    if not os.path.exists(font_path):
        font_path = "arial.ttf"
    pdfmetrics.registerFont(TTFont("ArFont", font_path))
    
    elements = []
    logo_stream = io.BytesIO(base64.b64decode(LOGO_B64))
    rl_logo = RLImage(logo_stream, width=110, height=40)
    
    style_title = ParagraphStyle("TitleAr", fontName="ArFont", fontSize=14, alignment=2, leading=18)
    title_p = Paragraph(ar_txt("شركة شتيجن للمصاعد - قسم التركيبات\nأمر إخراج بضاعة وتصنيع حدادة"), style_title)
    
    hdr_tbl = Table([[rl_logo, title_p]], colWidths=[140, 390])
    hdr_tbl.setStyle(TableStyle([("VALIGN", (0,0), (-1,-1), "MIDDLE"), ("LINEBELOW", (0,0), (-1,-1), 1.5, colors.HexColor("#9e1b22"))]))
    elements.append(hdr_tbl)
    elements.append(Spacer(1, 10))
    
    info_data = [
        ["", ar_txt(f"أمر إخراج بضاعة من المستودع - مرحلة: {first_row['stage']} - الفرع: {first_row['branch']}"), ""],
        [ar_txt(f"التاريخ: {first_row['req_date']}"), ar_txt(f"القسم: {first_row['section']}"), ar_txt(f"الفني: {first_row['tech_name']} ({first_row['specialty']})")],
        [ar_txt(f"اليوم: {day_name}"), ar_txt(f"عدد الوقفات: {first_row['floors']} وقفة"), ar_txt(f"الموقع: {first_row['site_number']}")]
    ]
    info_tbl = Table(info_data, colWidths=[175, 180, 175])
    info_tbl.setStyle(TableStyle([
        ("FONTNAME", (0,0), (-1,-1), "ArFont"),
        ("FONTSIZE", (0,0), (-1,-1), 9),
        ("ALIGN", (0,0), (-1,-1), "CENTER"),
        ("GRID", (0,0), (-1,-1), 0.8, colors.black),
        ("SPAN", (0,0), (2,0)),
        ("BACKGROUND", (0,0), (2,0), colors.HexColor("#e9ecef")),
        ("PADDING", (0,0), (-1,-1), 5)
    ]))
    elements.append(info_tbl)
    elements.append(Spacer(1, 10))
    
    wh_items = df[df["target_dept"] == "المستودع"].reset_index(drop=True)
    ws_items = df[df["target_dept"] == "قسم الحدادة"].reset_index(drop=True)
    max_rows = max(len(wh_items), len(ws_items), 3)
    
    tbl_data = [[ar_txt("بيان التصنيع (قسم الحدادة)"), ar_txt("العدد"), "", ar_txt("العدد"), ar_txt("بيان البضاعة (المستودع)"), ar_txt("م")]]
    for i in range(max_rows):
        wh_name = f"{wh_items.loc[i, 'item_name']} {('(' + wh_items.loc[i, 'specs'] + ')') if wh_items.loc[i, 'specs'] else ''}" if i < len(wh_items) else ""
        wh_qty = str(wh_items.loc[i, "quantity"]) if i < len(wh_items) else ""
        ws_name = f"{ws_items.loc[i, 'item_name']} {('(' + ws_items.loc[i, 'specs'] + ')') if ws_items.loc[i, 'specs'] else ''}" if i < len(ws_items) else ""
        ws_qty = str(ws_items.loc[i, "quantity"]) if i < len(ws_items) else ""
        tbl_data.append([ar_txt(ws_name), ws_qty, "", wh_qty, ar_txt(wh_name), str(i+1)])
        
    main_tbl = Table(tbl_data, colWidths=[195, 40, 10, 40, 215, 30])
    main_tbl.setStyle(TableStyle([
        ("FONTNAME", (0,0), (-1,-1), "ArFont"),
        ("FONTSIZE", (0,0), (-1,-1), 9),
        ("ALIGN", (0,0), (-1,-1), "CENTER"),
        ("GRID", (0,0), (-1,-1), 0.8, colors.black),
        ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#f8cba6")),
        ("BACKGROUND", (2,0), (2,-1), colors.HexColor("#e0e0e0")),
        ("PADDING", (0,0), (-1,-1), 6)
    ]))
    elements.append(main_tbl)
    elements.append(Spacer(1, 20))
    
    footer_tbl = Table([[ar_txt("التوقيع / ................"), ar_txt("اعتماد مدير التركيبات: عماد الدين عبدالرحمن"), ar_txt("طلب القطع من قِبل الفني: ................")]], colWidths=[150, 200, 180])
    footer_tbl.setStyle(TableStyle([("FONTNAME", (0,0), (-1,-1), "ArFont"), ("FONTSIZE", (0,0), (-1,-1), 9), ("ALIGN", (0,0), (-1,-1), "CENTER")]))
    elements.append(footer_tbl)
    
    doc.build(elements)
    buf.seek(0)
    return buf.getvalue()

# --- القائمة الجانبية ---

def open_site_for_edit(s_num):
    sdf = get_df("SELECT * FROM requests WHERE site_number = ? AND status != 'مؤرشف' ORDER BY id ASC", (s_num,))
    if sdf.empty:
        sdf = get_df("SELECT * FROM requests WHERE site_number = ? ORDER BY id ASC", (s_num,))
    if sdf.empty:
        return False
    first = sdf.iloc[0]
    items_all = get_df("SELECT name_ar FROM items")["name_ar"].tolist()
    st.session_state["edit_target_site"] = s_num
    st.session_state["ed_tech"] = first["tech_name"]
    st.session_state["ed_branch"] = first["branch"]
    st.session_state["ed_section"] = first["section"]
    st.session_state["ed_spec"] = first["specialty"]
    st.session_state["ed_site"] = str(first["site_number"])
    try:
        st.session_state["ed_date"] = datetime.strptime(first["req_date"], "%Y-%m-%d").date()
    except Exception:
        st.session_state["ed_date"] = datetime.today().date()
    st.session_state["ed_stage"] = first["stage"]
    st.session_state["ed_floors"] = int(first["floors"] or 4)
    st.session_state["num_rows"] = len(sdf)
    for ri, rr in sdf.iterrows():
        if rr["item_name"] in items_all:
            st.session_state[f"sel_{ri}"] = rr["item_name"]
            st.session_state[f"man_{ri}"] = ""
        else:
            st.session_state[f"sel_{ri}"] = "— اختر من القائمة —"
            st.session_state[f"man_{ri}"] = rr["item_name"]
        st.session_state[f"qty_{ri}"] = int(rr["quantity"])
        st.session_state[f"spec_{ri}"] = str(rr["specs"] or "")
        st.session_state[f"dept_{ri}"] = rr["target_dept"] if rr["target_dept"] in ["المستودع", "قسم الحدادة"] else "تلقائي"
    st.session_state["redirect_req_form"] = True
    return True

def clear_edit_state():
    if "edit_target_site" in st.session_state:
        del st.session_state["edit_target_site"]
    st.session_state["num_rows"] = 1
    for k in list(st.session_state.keys()):
        if k.startswith(("sel_", "man_", "qty_", "spec_", "dept_", "ed_")):
            del st.session_state[k]

def make_custom_pdf(title_str, subtitle_str, headers_list, rows_list):
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, rightMargin=22, leftMargin=22, topMargin=22, bottomMargin=22)
    f_path = "arial.ttf" if os.path.exists("arial.ttf") else "arial.ttf"
    pdfmetrics.registerFont(TTFont("ArCustomFont", f_path))
    elems = []
    logo_st = io.BytesIO(base64.b64decode(LOGO_B64))
    rl_lg = RLImage(logo_st, width=105, height=38)
    st_ttl = ParagraphStyle("CustTtl", fontName="ArCustomFont", fontSize=12.5, alignment=2, leading=17)
    p_ttl = Paragraph(ar_txt(f"شركة شتيجن للمصاعد - {title_str}\n{subtitle_str}"), st_ttl)
    h_tbl = Table([[rl_lg, p_ttl]], colWidths=[125, 415])
    h_tbl.setStyle(TableStyle([("VALIGN", (0,0), (-1,-1), "MIDDLE"), ("LINEBELOW", (0,0), (-1,-1), 1.5, colors.HexColor("#9e1b22"))]))
    elems.append(h_tbl)
    elems.append(Spacer(1, 12))
    t_data = [[ar_txt(h) for h in headers_list]]
    for r in rows_list:
        t_data.append([ar_txt(str(cell)) for cell in r])
    col_w = int(540 / max(len(headers_list), 1))
    tbl = Table(t_data, colWidths=[col_w]*len(headers_list))
    tbl.setStyle(TableStyle([("FONTNAME", (0,0), (-1,-1), "ArCustomFont"), ("FONTSIZE", (0,0), (-1,-1), 8.5), ("ALIGN", (0,0), (-1,-1), "CENTER"), ("GRID", (0,0), (-1,-1), 0.7, colors.black), ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#f8cba6")), ("PADDING", (0,0), (-1,-1), 5)]))
    elems.append(tbl)
    elems.append(Spacer(1, 20))
    ft = Table([[ar_txt("اعتماد الإدارة العليا / ..................."), ar_txt("مدير التركيبات: عماد الدين عبدالرحمن")]], colWidths=[270, 270])
    ft.setStyle(TableStyle([("FONTNAME", (0,0), (-1,-1), "ArCustomFont"), ("FONTSIZE", (0,0), (-1,-1), 9), ("ALIGN", (0,0), (-1,-1), "CENTER")]))
    elems.append(ft)
    doc.build(elems)
    buf.seek(0)
    return buf.getvalue()

nav_options = [
    "📅 جدول المواعيد والعقود",
    "🛠️ تجهيز المراحل الثلاث",
    "👷 التوزيع اليومي للفنيين",
    "💰 مسيّر الرواتب والإضافي",
    "📝 تسجيل طلب نواقص",
    "✏️ تعديل ومتابعة النواقص",
    "🖨️ طباعة وأرشفة النواقص",
    "📊 الداشبورد وتقارير الإدارة",
    "⚙️ الإعدادات والكادر البشري"
]

if st.session_state.pop("redirect_req_form", False):
    st.session_state["erp_nav"] = "📝 تسجيل طلب نواقص"
if "erp_nav" not in st.session_state:
    st.session_state["erp_nav"] = nav_options[0]

menu = st.sidebar.radio("القائمة الرئيسية:", nav_options, key="erp_nav")

# ==========================================
# الشاشة 1: جدول المواعيد وإدارة العقود والتنبيهات
# ==========================================
if menu == "📅 جدول المواعيد والعقود":
    st.title("📅 جدول المواعيد وإدارة العقود والتنبيهات")
    branches_list = get_df("SELECT name FROM branches")["name"].tolist()
    if not branches_list:
        branches_list = ["الرياض", "أبها وخميس مشيط", "المدينة المنورة", "الدمام", "جدة"]
    sales_list = get_df("SELECT name FROM staff WHERE role LIKE '%مبيعات%' OR role LIKE '%فرع%' ORDER BY name")["name"].tolist()
    if not sales_list:
        sales_list = ["كريم", "محمد الأسيوطي"]

    with st.expander("➕ استقبال وتسجيل عقد جديد من المبيعات", expanded=True):
        c1, c2, c3, c4 = st.columns(4)
        with c1:
            c_no = st.text_input("رقم العقد:", placeholder="مثال: 42150", key="new_c_no").strip()
            c_client = st.text_input("اسم العميل / المشروع:", key="new_c_client").strip()
        with c2:
            c_branch = st.selectbox("الفرع:", branches_list, key="new_c_br")
            c_rep = st.selectbox("مندوب المبيعات:", sales_list, key="new_c_rep")
        with c3:
            c_rec_date = st.date_input("تاريخ استلام العقد:", datetime.today(), key="new_c_date").strftime("%Y-%m-%d")
            c_dur = st.number_input("مدة العقد (بالأيام):", min_value=1, max_value=365, value=30, key="new_c_dur")
        with c4:
            c_stage = st.selectbox("الوضع الحالي:", ["بانتظار الجاهزية", "سكة", "تعليق", "كهرباء", "منتهي غير مسلّم", "مسلّم للصيانة"], key="new_c_stg")
            c_penalty = st.text_input("الشروط الجزائية (إن وجدت):", placeholder="مثال: 100 ريال/يوم", key="new_c_pen")
        c_notes = st.text_input("ملاحظات إضافية على العقد:", key="new_c_notes")

        if st.button("💾 حفظ وإضافة العقد إلى جدول المواعيد", type="primary", use_container_width=True):
            if not c_no:
                st.error("⚠️ الرجاء إدخال رقم العقد أولاً.")
            else:
                try:
                    run_query("""INSERT INTO contracts (contract_no, client_name, branch, sales_rep, received_date, duration_days, penalty_clause, current_stage, notes)
                                 VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                              (c_no, c_client, c_branch, c_rep, c_rec_date, c_dur, c_penalty, c_stage, c_notes))
                    st.success(f"✅ تم حفظ العقد رقم ({c_no}) في جدول المواعيد بنجاح!")
                    st.rerun()
                except Exception:
                    st.error("⛔ رقم العقد مسجل مسبقاً في الجدول.")

    st.divider()
    contracts_df = get_df("SELECT * FROM contracts ORDER BY id DESC")
    if contracts_df.empty:
        st.info("لا توجد عقود مسجلة في جدول المواعيد حتى الآن.")
    else:
        today_dt = datetime.today().date()
        calc_rows = []
        for _, r in contracts_df.iterrows():
            try:
                rec_dt = datetime.strptime(r["received_date"], "%Y-%m-%d").date()
            except Exception:
                rec_dt = today_dt
            due_dt = rec_dt + timedelta(days=int(r["duration_days"] or 30))
            rem_days = (due_dt - today_dt).days
            if r["current_stage"] == "مسلّم للصيانة":
                alert = "🔵 مكتمل ومسلّم"
                delay_days = 0
            elif rem_days < 0:
                delay_days = abs(rem_days)
                alert = f"🔴 متأخر ({delay_days} يوم)"
            elif rem_days <= 7:
                delay_days = 0
                alert = f"🟠 تنبيه ({rem_days} أيام متبقية)"
            else:
                delay_days = 0
                alert = f"🟢 منتظم ({rem_days} يوم متبقي)"

            calc_rows.append({
                "رقم العقد": r["contract_no"],
                "العميل": r["client_name"] or "",
                "الفرع": r["branch"],
                "المندوب": r["sales_rep"],
                "تاريخ الاستلام": r["received_date"],
                "المدة (يوم)": r["duration_days"],
                "تاريخ التسليم المحدد": due_dt.strftime("%Y-%m-%d"),
                "المرحلة الحالية": r["current_stage"],
                "حالة الموعد والتنبيه": alert,
                "أيام التأخير": delay_days,
                "الشرط الجزائي": r["penalty_clause"] or "لا يوجد",
                "ملاحظات": r["notes"] or ""
            })
        view_df = pd.DataFrame(calc_rows)

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("إجمالي العقود", len(view_df))
        m2.metric("🔴 عقود متأخرة", len(view_df[view_df["أيام التأخير"] > 0]))
        m3.metric("🟠 قرب الانتهاء (أقل من 7 أيام)", len(view_df[view_df["حالة الموعد والتنبيه"].str.contains("🟠")]))
        m4.metric("🔵 مسلّم للصيانة", len(view_df[view_df["المرحلة الحالية"] == "مسلّم للصيانة"]))

        st.subheader("🔍 البحث والتصفية في جدول المواعيد")
        f1, f2, f3 = st.columns(3)
        with f1:
            search_c_txt = st.text_input("بحث برقم العقد أو اسم العميل:", placeholder="اكتب للبحث...").strip()
        with f2:
            f_br = st.selectbox("تصفية بالفرع:", ["الكل"] + branches_list)
        with f3:
            f_st = st.selectbox("تصفية بالمرحلة:", ["الكل", "بانتظار الجاهزية", "سكة", "تعليق", "كهرباء", "منتهي غير مسلّم", "مسلّم للصيانة"])

        filtered_v = view_df.copy()
        if search_c_txt:
            filtered_v = filtered_v[filtered_v["رقم العقد"].str.contains(search_c_txt, na=False) | filtered_v["العميل"].str.contains(search_c_txt, na=False)]
        if f_br != "الكل":
            filtered_v = filtered_v[filtered_v["الفرع"] == f_br]
        if f_st != "الكل":
            filtered_v = filtered_v[filtered_v["المرحلة الحالية"] == f_st]

        st.dataframe(filtered_v, use_container_width=True, hide_index=True)

        st.divider()
        st.subheader("✏️ تعديل بيانات عقد أو تحديث مرحلته أو حذفه")
        sel_edit_c = st.selectbox("اختر رقم العقد للتعديل:", contracts_df["contract_no"].tolist())
        erow = contracts_df[contracts_df["contract_no"] == sel_edit_c].iloc[0]

        ec1, ec2, ec3, ec4 = st.columns(4)
        with ec1:
            ed_client = st.text_input("اسم العميل:", value=str(erow["client_name"] or ""), key="ed_c_cli")
            ed_br = st.selectbox("الفرع:", branches_list, index=branches_list.index(erow["branch"]) if erow["branch"] in branches_list else 0, key="ed_c_br")
        with ec2:
            ed_rep = st.selectbox("المندوب:", sales_list, index=sales_list.index(erow["sales_rep"]) if erow["sales_rep"] in sales_list else 0, key="ed_c_rep")
            ed_dur = st.number_input("مدة العقد (يوم):", min_value=1, max_value=365, value=int(erow["duration_days"] or 30), key="ed_c_dur")
        with ec3:
            stages_c = ["بانتظار الجاهزية", "سكة", "تعليق", "كهرباء", "منتهي غير مسلّم", "مسلّم للصيانة"]
            ed_stg = st.selectbox("المرحلة الحالية:", stages_c, index=stages_c.index(erow["current_stage"]) if erow["current_stage"] in stages_c else 0, key="ed_c_stg")
            ed_pen = st.text_input("الشرط الجزائي:", value=str(erow["penalty_clause"] or ""), key="ed_c_pen")
        with ec4:
            ed_notes = st.text_input("ملاحظات:", value=str(erow["notes"] or ""), key="ed_c_not")
            del_c_chk = st.checkbox("🗑️ حذف هذا العقد نهائياً", key="del_c_chk")

        if st.button("💾 حفظ تعديلات العقد", type="primary"):
            if del_c_chk:
                run_query("DELETE FROM contracts WHERE contract_no = ?", (sel_edit_c,))
                st.warning(f"تم حذف العقد ({sel_edit_c}).")
            else:
                run_query("""UPDATE contracts SET client_name=?, branch=?, sales_rep=?, duration_days=?, current_stage=?, penalty_clause=?, notes=?
                             WHERE contract_no=?""",
                          (ed_client, ed_br, ed_rep, ed_dur, ed_stg, ed_pen, ed_notes, sel_edit_c))
                st.success(f"✅ تم تحديث بيانات العقد ({sel_edit_c}) بنجاح!")
            st.rerun()

        st.divider()
        delayed_only = view_df[view_df["أيام التأخير"] > 0]
        wa_wk = [
            "*شركة شتيجن للمصاعد — التقرير الأسبوعي لموقف العقود*",
            f"📅 *التاريخ:* {datetime.today().strftime('%Y-%m-%d')}",
            f"📊 *إجمالي العقود:* {len(view_df)} | 🔴 *المتأخرة:* {len(delayed_only)} | 🔵 *المسلّمة:* {len(view_df[view_df['المرحلة الحالية'] == 'مسلّم للصيانة'])}",
            ""
        ]
        if not delayed_only.empty:
            wa_wk.append("*⚠️ العقود المتأخرة (أولوية التنفيذ):*")
            for _, dr in delayed_only.iterrows():
                wa_wk.append(f"▪️ عقد {dr['رقم العقد']} ({dr['الفرع']}) - مرحلة: {dr['المرحلة الحالية']} - تأخير: {dr['أيام التأخير']} يوم")
        wa_wk.append("\\n*مدير التركيبات:* عماد الدين عبدالرحمن")
        wa_wk_link = f"whatsapp://send?phone=966560750675&text={urllib.parse.quote(chr(10).join(wa_wk))}"
        st.markdown(f'<a href="{wa_wk_link}" style="display:inline-block; background-color:#25D366; color:white; padding:10px 20px; border-radius:8px; text-decoration:none; font-weight:bold; text-align:center; width:100%;">📲 إرسال التقرير الأسبوعي للمدير التنفيذي عبر تطبيق واتساب</a>', unsafe_allow_html=True)


elif menu == "🛠️ تجهيز المراحل الثلاث":
    st.title("🛠️ تجهيز متطلبات المراحل الثلاث وملف الكابينة")
    c_list = get_df("SELECT contract_no, client_name, branch, current_stage FROM contracts ORDER BY id DESC")
    if c_list.empty:
        st.warning("⚠️ الرجاء تسجيل العقود أولاً في شاشة (جدول المواعيد والعقود).")
    else:
        c_opts = {f"{r['contract_no']} — {r['client_name']} ({r['branch']})": r["contract_no"] for _, r in c_list.iterrows()}
        chosen_c = c_opts[st.selectbox("اختر رقم العقد لإدارة متطلبات مراحله:", list(c_opts.keys()))]
        c_row = get_df("SELECT * FROM contracts WHERE contract_no = ?", (chosen_c,)).iloc[0]

        t1, t2, t3 = st.tabs(["1️⃣ مرحلة السكة والأبواب", "2️⃣ مرحلة التعليق والكابينة (صور/فيديو)", "3️⃣ مرحلة الكهرباء والكنترول"])

        with t1:
            st.subheader("مطابقة جاهزية السكة وطلب الأبواب والحلوق للتصنيع")
            r_date = st.text_input("تاريخ تقديم الجاهزية من المندوب:", value=str(c_row["rail_ready_date"] or datetime.today().strftime("%Y-%m-%d")))
            r_specs = st.text_area("مقاسات الأبواب والحلوق واختيارات العميل (لإرسالها لقسم التصنيع):", value=str(c_row["rail_specs"] or ""), height=130)
            if st.button("💾 حفظ بيانات السكة وتحديث حالة العقد إلى (سكة)", type="primary"):
                run_query("UPDATE contracts SET rail_ready_date = ?, rail_specs = ?, current_stage = 'سكة' WHERE contract_no = ?", (r_date, r_specs, chosen_c))
                st.success("✅ تم حفظ مواصفات السكة والأبواب وتحديث جدول المواعيد.")

        with t2:
            st.subheader("مراجعة اختيارات الكابينة وإرفاق الصور والفيديو ورسم السكة")
            cb_specs = st.text_area("وصف الكابينة المختارة وملاحظات استلام السكة (للمصنع):", value=str(c_row["cabin_specs"] or ""), height=120)
            uploaded_files = st.file_uploader("📎 إرفاق صور أو فيديوهات الكابينة أو رسم استلام السكة:", accept_multiple_files=True, type=["png", "jpg", "jpeg", "mp4", "mov", "pdf"])
            if st.button("💾 حفظ مواصفات الكابينة والمرفقات وتحديث الحالة إلى (تعليق)", type="primary"):
                saved_paths = str(c_row["cabin_media_path"] or "").split(";") if c_row["cabin_media_path"] else []
                c_folder = os.path.join(MEDIA_DIR, str(chosen_c))
                os.makedirs(c_folder, exist_ok=True)
                for uf in uploaded_files:
                    fpath = os.path.join(c_folder, uf.name)
                    with open(fpath, "wb") as out_f:
                        out_f.write(uf.getbuffer())
                    if fpath not in saved_paths:
                        saved_paths.append(fpath)
                run_query("UPDATE contracts SET cabin_specs = ?, cabin_media_path = ?, current_stage = 'تعليق' WHERE contract_no = ?", (cb_specs, ";".join(saved_paths), chosen_c))
                st.success("✅ تم حفظ مواصفات الكابينة والمرفقات كمرجع دائم للعقد.")
                st.rerun()

            if c_row["cabin_media_path"]:
                st.divider()
                st.markdown("**📂 المرفقات المحفوظة سابقاً لهذا العقد:**")
                for p in str(c_row["cabin_media_path"]).split(";"):
                    if p and os.path.exists(p):
                        ext = os.path.splitext(p)[1].lower()
                        if ext in [".png", ".jpg", ".jpeg"]:
                            st.image(p, caption=os.path.basename(p), width=350)
                        elif ext in [".mp4", ".mov"]:
                            st.video(p)
                        else:
                            with open(p, "rb") as bf:
                                st.download_button(f"📄 تحميل {os.path.basename(p)}", bf.read(), file_name=os.path.basename(p))

        with t3:
            st.subheader("جاهزية الكهرباء وطلب الكنترول والأزرار")
            e_date = st.text_input("تاريخ جاهزية الكهرباء من المندوب:", value=str(c_row["elec_ready_date"] or datetime.today().strftime("%Y-%m-%d")))
            e_specs = st.text_area("تفاصيل طلب الكنترول بالكابلات (قسم الكنترولات) واختيارات الأزرار (المستودع):", value=str(c_row["elec_specs"] or ""), height=130)
            if st.button("💾 حفظ متطلبات الكهرباء وتحديث الحالة إلى (كهرباء)", type="primary"):
                run_query("UPDATE contracts SET elec_ready_date = ?, elec_specs = ?, current_stage = 'كهرباء' WHERE contract_no = ?", (e_date, e_specs, chosen_c))
                st.success("✅ تم حفظ متطلبات الكهرباء وتحديث جدول المواعيد.")



elif menu == "👷 التوزيع اليومي للفنيين":
    with st.expander("⚡ لوحة الإغلاق والنقل السريع للفنيين النشطين (بضغطة زر + اختيار التاريخ)", expanded=True):
        _active_t = get_df("SELECT * FROM tech_assignments WHERE CAST(is_completed AS INTEGER) = 0 AND CAST(contract_no AS TEXT) != '' ORDER BY id DESC")
        if _active_t.empty:
            st.info("✅ جميع الفنيين متاحون حالياً (لا توجد مواقع مفتوحة قيد التنفيذ).")
        else:
            _fc1, _fc2 = st.columns([2, 1])
            with _fc1:
                _act_opts = {f"👷 {r['tech_name']} ({r['specialty']}) — عقد: {r['contract_no']} | مرحلة: {r['work_stage']} (منذ {r['start_date']})": r["id"] for _, r in _active_t.iterrows()}
                _sel_aid = _act_opts[st.selectbox("اختر الفني النشط بالموقع:", list(_act_opts.keys()), key="_fast_sel_t")]
                _arow = _active_t[_active_t["id"] == _sel_aid].iloc[0]
            with _fc2:
                _act_dt = st.date_input("📅 تاريخ الاستلام / النقل:", datetime.today(), key="_fast_dt").strftime("%Y-%m-%d")

            _b_done, _b_move = st.columns(2)
            with _b_done:
                if st.button(f"✅ اعتماد استلام ({_arow['contract_no']} - {_arow['work_stage']}) بالتاريخ المحدد", type="primary", use_container_width=True, key="_btn_fast_done"):
                    run_query("UPDATE tech_assignments SET end_date = ?, CAST(is_completed AS INTEGER) = 1 WHERE id = ?", (_act_dt, _sel_aid))
                    _nmap = {"سكة": "تعليق وكابينة", "برج": "تعليق وكابينة", "أبواب": "تعليق وكابينة", "ماكينة": "تعليق وكابينة", "تعليق": "كهرباء", "كهرباء": "منتهي ولم يسلم"}
                    if _arow["work_stage"] in _nmap:
                        _nxt_s = _nmap[_arow["work_stage"]]
                        run_query("UPDATE contracts SET current_stage = ? WHERE contract_no = ?", (_nxt_s, str(_arow["contract_no"]).strip()))
                        run_query("INSERT INTO stage_history (contract_no, client_name, completed_stage, next_stage, completed_date, notes) VALUES (?,?,?,?,?,?)",
                                  (str(_arow["contract_no"]).strip(), "", _arow["work_stage"], _nxt_s, _act_dt, f"إنجاز الفني: {_arow['tech_name']}"))
                    st.success(f"✅ تم اعتماد استلام موقع {_arow['contract_no']} للفني {_arow['tech_name']} بتاريخ {_act_dt}!"); st.rerun()

            with _b_move:
                with st.popover("🔄 إنهاء الحالي + نقله لموقع جديد فوراً", use_container_width=True):
                    _new_c = st.text_input("رقم العقد الجديد:*", key="_mv_new_c").strip()
                    _new_s = st.selectbox("المرحلة الجديدة:", ["سكة", "برج", "أبواب", "ماكينة", "تعليق", "كهرباء", "تشطيب وتسليم"], key="_mv_new_s")
                    _new_n = st.text_input("ملاحظات الموقع الجديد:", key="_mv_new_n").strip()
                    if st.button("🚀 تنفيذ النقل والفتح الآن", type="primary", key="_btn_exec_mv"):
                        if not _new_c:
                            st.error("⚠️ أدخل رقم العقد الجديد.")
                        else:
                            run_query("UPDATE tech_assignments SET end_date = ?, CAST(is_completed AS INTEGER) = 1 WHERE id = ?", (_act_dt, _sel_aid))
                            _nmap = {"سكة": "تعليق وكابينة", "برج": "تعليق وكابينة", "أبواب": "تعليق وكابينة", "ماكينة": "تعليق وكابينة", "تعليق": "كهرباء", "كهرباء": "منتهي ولم يسلم"}
                            if _arow["work_stage"] in _nmap:
                                run_query("UPDATE contracts SET current_stage = ? WHERE contract_no = ?", (_nmap[_arow["work_stage"]], str(_arow["contract_no"]).strip()))
                            run_query("INSERT INTO tech_assignments (month_year, contract_no, tech_name, assistant_name, specialty, work_stage, start_date, end_date, supervisor_name, site_notes, is_completed) VALUES (?,?,?,?,?,?,?,'',?,?,0)",
                                      (_act_dt[:7], _new_c, _arow["tech_name"], _arow["assistant_name"], _arow["specialty"], _new_s, _act_dt, _arow["supervisor_name"], _new_n))
                            st.success(f"✅ تم إغلاق {_arow['contract_no']} ونقل {_arow['tech_name']} إلى {_new_c} ({_new_s}) بتاريخ {_act_dt}!"); st.rerun()

    st.title("👷 التوزيع اليومي السريع للفنيين والمساعدين والمشرفين")
    techs_df = get_df("SELECT * FROM staff WHERE role = 'فني' ORDER BY specialty, name")
    sups_list = get_df("SELECT name FROM staff WHERE role LIKE '%مشرف%' ORDER BY name")["name"].tolist()
    if not sups_list:
        sups_list = ["أحمد عيد", "يوسف", "أرون", "روحان", "البشير"]
    stages_opts = ["سكة", "برج", "أبواب", "ماكينة", "تعليق", "كهرباء", "تشطيب وتسليم"]

    # --- القسم الأول: الإدخال الجماعي السريع لجميع الفنيين دفعة واحدة ---
    st.subheader("⚡ التوزيع الجماعي السريع (تعبئة جميع الفنيين في شاشة واحدة)")
    top_c1, top_c2, top_c3 = st.columns([1.5, 1.5, 2])
    with top_c1:
        bulk_date = st.date_input("تاريخ اليوم / النزول:", datetime.today(), key="blk_dt").strftime("%Y-%m-%d")
    with top_c2:
        bulk_month = st.text_input("شهر الاحتساب (YYYY-MM):", value=datetime.today().strftime("%Y-%m"), key="blk_my")
    with top_c3:
        st.markdown("<br>", unsafe_allow_html=True)
        load_ongoing = st.checkbox("📋 تعبئة تلقائية بالمواقع الجارية (التي لم تُستلم بعد)", value=True)

    # تجهيز صفوف الجدول الجماعي
    ongoing_df = get_df("SELECT * FROM tech_assignments WHERE CAST(is_completed AS INTEGER) = 0 ORDER BY id DESC")
    grid_rows = []
    for _, tr in techs_df.iterrows():
        t_name = tr["name"]
        def_asst = str(tr["assistant_name"] or "")
        def_cno = ""
        def_stg = "سكة"
        def_sup = sups_list[0]
        def_not = ""
        if load_ongoing and not ongoing_df.empty:
            match = ongoing_df[ongoing_df["tech_name"] == t_name]
            if not match.empty:
                last_r = match.iloc[0]
                def_cno = str(last_r["contract_no"] or "")
                def_asst = str(last_r["assistant_name"] or def_asst)
                def_stg = last_r["work_stage"] if last_r["work_stage"] in stages_opts else "سكة"
                def_sup = last_r["supervisor_name"] if last_r["supervisor_name"] in sups_list else sups_list[0]
                def_not = str(last_r["site_notes"] or "")
        grid_rows.append({
            "حفظ": False,
            "الفني": t_name,
            "التخصص": tr["specialty"],
            "المساعد": def_asst,
            "رقم العقد": def_cno,
            "المرحلة": def_stg,
            "المشرف": def_sup,
            "ملاحظات": def_not
        })

    st.caption("💡 اكتب رقم العقد أمام الفنيين المراد تسجيلهم اليوم (أو عدّل الجارية)، وضع علامة (✓) في عمود [حفظ] ثم اضغط الزر بالأسفل:")
    edited_grid = st.data_editor(
        pd.DataFrame(grid_rows),
        column_config={
            "حفظ": st.column_config.CheckboxColumn("حفظ؟", default=False),
            "الفني": st.column_config.TextColumn("الفني", disabled=True),
            "التخصص": st.column_config.TextColumn("التخصص", disabled=True),
            "المساعد": st.column_config.TextColumn("المساعد"),
            "رقم العقد": st.column_config.TextColumn("رقم العقد / الموقع"),
            "المرحلة": st.column_config.SelectboxColumn("المرحلة", options=stages_opts),
            "المشرف": st.column_config.SelectboxColumn("المشرف", options=sups_list),
            "ملاحظات": st.column_config.TextColumn("ملاحظات")
        },
        use_container_width=True,
        hide_index=True,
        num_rows="fixed",
        key="daily_bulk_editor"
    )

    if st.button("💾 حفظ التوزيع الجماعي المحدد دفعة واحدة", type="primary", use_container_width=True):
        to_save = edited_grid[(edited_grid["حفظ"] == True) & (edited_grid["رقم العقد"].str.strip() != "")]
        if to_save.empty:
            st.warning("⚠️ الرجاء كتابة رقم العقد ووضع علامة (✓) في عمود [حفظ؟] أمام الفنيين المطلوبين.")
        else:
            for _, row in to_save.iterrows():
                run_query("""INSERT INTO tech_assignments (month_year, contract_no, tech_name, assistant_name, specialty, work_stage, start_date, end_date, supervisor_name, site_notes, is_completed)
                             VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0)""",
                          (bulk_month, str(row["رقم العقد"]).strip(), row["الفني"], str(row["المساعد"]).strip(), row["التخصص"], row["المرحلة"], bulk_date, "", row["المشرف"], str(row["ملاحظات"]).strip()))
            st.success(f"✅ تم تسجيل حركة عدد ({len(to_save)}) فني دفعة واحدة بنجاح!")
            st.rerun()

    st.divider()
    # --- القسم الثاني: المتابعة، التعديل، الحذف، واعتماد الاستلام ---
    st.subheader("📋 سجل متابعة الفنيين في المواقع (تعديل / حذف / اعتماد استلام)")
    f_col1, f_col2 = st.columns(2)
    with f_col1:
        search_c_assign = st.text_input("🔍 بحث برقم العقد أو اسم الفني:", placeholder="اكتب للبحث...").strip()
    with f_col2:
        filter_active_only = st.checkbox("عرض المواقع الجارية فقط (التي لم تُستلم بعد)", value=False)

    q_a = "SELECT * FROM tech_assignments WHERE 1=1"
    p_a = []
    if search_c_assign:
        q_a += " AND (contract_no LIKE ? OR tech_name LIKE ?)"
        p_a.extend([f"%{search_c_assign}%", f"%{search_c_assign}%"])
    if filter_active_only:
        q_a += " AND CAST(is_completed AS INTEGER) = 0"
    q_a += " ORDER BY id DESC LIMIT 150"
    assign_df = get_df(q_a, tuple(p_a))

    if assign_df.empty:
        st.info("لا توجد حركات مسجلة مطابقة.")
    else:
        st.dataframe(
            assign_df[["id", "month_year", "contract_no", "tech_name", "assistant_name", "specialty", "work_stage", "start_date", "end_date", "supervisor_name", "site_notes"]].rename(
                columns={"id": "م", "month_year": "الشهر", "contract_no": "رقم العقد", "tech_name": "الفني", "assistant_name": "المساعد", "specialty": "التخصص", "work_stage": "المرحلة", "start_date": "تاريخ النزول", "end_date": "تاريخ الاستلام", "supervisor_name": "المشرف", "site_notes": "ملاحظات"}
            ),
            use_container_width=True, hide_index=True
        )

        # نموذج تعديل أو حذف أو اعتماد استلام لأي سطر أُدخل بالخطأ
        st.subheader("✏️ تعديل سجل خاطئ أو اعتماد استلام مرحلة")
        opts_a = {f"#{r['id']} | عقد {r['contract_no']} | {r['tech_name']} ({r['work_stage']}) - {r['start_date']}": r["id"] for _, r in assign_df.iterrows()}
        sel_aid = opts_a[st.selectbox("اختر السجل للتعديل أو الاستلام:", list(opts_a.keys()))]
        arow = assign_df[assign_df["id"] == sel_aid].iloc[0]

        ec1, ec2, ec3, ec4 = st.columns(4)
        with ec1:
            ed_cno = st.text_input("رقم العقد:", value=str(arow["contract_no"]), key="ed_a_cno")
            ed_asst = st.text_input("اسم المساعد:", value=str(arow["assistant_name"] or ""), key="ed_a_asst")
        with ec2:
            ed_stg = st.selectbox("المرحلة:", stages_opts, index=stages_opts.index(arow["work_stage"]) if arow["work_stage"] in stages_opts else 0, key="ed_a_stg")
            ed_sup = st.selectbox("المشرف:", sups_list, index=sups_list.index(arow["supervisor_name"]) if arow["supervisor_name"] in sups_list else 0, key="ed_a_sup")
        with ec3:
            ed_sdate = st.text_input("تاريخ النزول:", value=str(arow["start_date"] or ""), key="ed_a_sd")
            ed_edate = st.text_input("تاريخ الاستلام (اتركه فارغاً إذا لم ينتهِ):", value=str(arow["end_date"] or ""), key="ed_a_ed")
        with ec4:
            ed_not = st.text_input("ملاحظات:", value=str(arow["site_notes"] or ""), key="ed_a_not")
            del_a_chk = st.checkbox("🗑️ حذف هذا السجل نهائياً", key="del_a_chk")

        b1, b2 = st.columns(2)
        with b1:
            if st.button("💾 حفظ التعديلات على السجل", type="primary", use_container_width=True):
                if del_a_chk:
                    run_query("DELETE FROM tech_assignments WHERE id = ?", (sel_aid,))
                    st.warning("🗑️ تم حذف السجل نهائياً.")
                else:
                    is_done = 1 if ed_edate.strip() != "" else 0
                    run_query("""UPDATE tech_assignments SET contract_no=?, assistant_name=?, work_stage=?, supervisor_name=?, start_date=?, end_date=?, site_notes=?, is_completed=?
                                 WHERE id=?""",
                              (ed_cno.strip(), ed_asst.strip(), ed_stg, ed_sup, ed_sdate.strip(), ed_edate.strip(), ed_not.strip(), is_done, sel_aid))
                    st.success("✅ تم تعديل السجل بنجاح!")
                st.rerun()
        with b2:
            if st.button("🏁 اعتماد الاستلام بتاريخ اليوم", use_container_width=True):
                today_s = datetime.today().strftime("%Y-%m-%d")
                run_query("UPDATE tech_assignments SET end_date = ?, CAST(is_completed AS INTEGER) = 1 WHERE id = ?", (today_s, sel_aid))
                st.success("✅ تم اعتماد استلام الموقع بتاريخ اليوم.")
                st.rerun()

elif menu == "💰 مسيّر الرواتب والإضافي":
    st.title("💰 ورقة احتساب حركة المواقع والإضافي (مسيّر الرواتب)")
    techs_df = get_df("SELECT * FROM staff WHERE role = 'فني' ORDER BY specialty, name")

    p1, p2, p3 = st.columns([2, 1.5, 1.5])
    with p1:
        sal_tech = st.selectbox("اختر الفني:", techs_df["name"].tolist(), key="sal_t")
        t_rec = techs_df[techs_df["name"] == sal_tech].iloc[0]
    with p2:
        sal_month = st.text_input("الشهر (YYYY-MM):", value=datetime.today().strftime("%Y-%m"), key="sal_m")
    with p3:
        st.info(f"**التخصص:** {t_rec['specialty']} | **المساعد:** {t_rec['assistant_name']}")

    m_sites = get_df("SELECT * FROM tech_assignments WHERE tech_name = ? AND month_year = ? ORDER BY start_date ASC", (sal_tech, sal_month))
    m_extras = get_df("SELECT * FROM extra_work WHERE tech_name = ? AND month_year = ? ORDER BY id ASC", (sal_tech, sal_month))

    st.subheader("1️⃣ المواقع المنجزة خلال الشهر (التارقت الأساسي: 4 مواقع)")
    if m_sites.empty:
        st.warning("لا توجد مواقع مسجلة لهذا الفني في هذا الشهر.")
    else:
        st.dataframe(
            m_sites[["id", "contract_no", "work_stage", "start_date", "end_date", "site_notes", "tech_site_bonus", "asst_site_bonus"]].rename(
                columns={"id": "م", "contract_no": "رقم العقد", "work_stage": "مرحلة العمل", "start_date": "تاريخ النزول", "end_date": "تاريخ الاستلام", "site_notes": "ملاحظات الموقع", "tech_site_bonus": "إضافي فني", "asst_site_bonus": "إضافي مساعد"}
            ),
            use_container_width=True, hide_index=True
        )

    with st.expander("➕ إضافة عمل إضافي عام أو موقع إضافي (فوق الـ 4 مواقع)"):
        ec1, ec2, ec3, ec4 = st.columns([1.5, 2.5, 1, 1])
        with ec1:
            ex_title = st.text_input("نوع العمل:", placeholder="مثال: موقع خامس / معرض", key="ex_ttl")
        with ec2:
            ex_desc = st.text_input("بيان الأعمال الإضافية:", placeholder="مثال: فك وتركيب الديكورات...", key="ex_dsc")
        with ec3:
            ex_t_amt = st.number_input("مبلغ إضافي فني:", min_value=0.0, step=50.0, value=0.0, key="ex_ta")
        with ec4:
            ex_a_amt = st.number_input("مبلغ إضافي مساعد:", min_value=0.0, step=50.0, value=0.0, key="ex_aa")
        if st.button("💾 إضافة لجدول الإضافي", type="primary"):
            run_query("INSERT INTO extra_work (month_year, tech_name, assistant_name, work_title, description, tech_bonus, asst_bonus) VALUES (?, ?, ?, ?, ?, ?, ?)",
                      (sal_month, sal_tech, t_rec["assistant_name"], ex_title, ex_desc, ex_t_amt, ex_a_amt))
            st.success("✅ تمت إضافة البند الإضافي.")
            st.rerun()

    if not m_extras.empty:
        st.subheader("2️⃣ بيان الأعمال الإضافية العامة")
        st.dataframe(
            m_extras[["id", "work_title", "description", "tech_bonus", "asst_bonus"]].rename(
                columns={"id": "م", "work_title": "البند", "description": "بيان الأعمال الإضافية العامة", "tech_bonus": "مبلغ إضافي فني", "asst_bonus": "مبلغ إضافي مساعد"}
            ),
            use_container_width=True, hide_index=True
        )

    sites_count = len(m_sites)
    counted_base_sites = min(sites_count, 4)
    default_tech_target = float(t_rec["base_salary"])
    default_asst_target = 1800.0

    calc_tech_base = round((default_tech_target / 4.0) * counted_base_sites, 2)
    calc_asst_base = round((default_asst_target / 4.0) * counted_base_sites, 2)

    st.divider()
    st.subheader("3️⃣ ملخص الاحتساب النهائي (قابل للتعديل اليدوي)")
    sc1, sc2, sc3, sc4 = st.columns(4)
    with sc1:
        st.metric("عدد المواقع المسجلة", sites_count)
    with sc2:
        final_tech_base = st.number_input("راتب المواقع المستحق للفني:", value=calc_tech_base, step=50.0)
    with sc3:
        final_asst_base = st.number_input("راتب المواقع المستحق للمساعد:", value=calc_asst_base, step=50.0)
    with sc4:
        total_tech_extra = (m_sites["tech_site_bonus"].sum() if not m_sites.empty else 0) + (m_extras["tech_bonus"].sum() if not m_extras.empty else 0)
        total_asst_extra = (m_sites["asst_site_bonus"].sum() if not m_sites.empty else 0) + (m_extras["asst_bonus"].sum() if not m_extras.empty else 0)
        net_tech = final_tech_base + total_tech_extra
        net_asst = final_asst_base + total_asst_extra
        st.metric("إجمالي الصافي النهائي للفني", f"{net_tech:,.0f} ريال")
        st.metric("إجمالي الصافي النهائي للمساعد", f"{net_asst:,.0f} ريال")

    buf_sal = io.BytesIO()
    doc_sal = SimpleDocTemplate(buf_sal, pagesize=A4, rightMargin=22, leftMargin=22, topMargin=22, bottomMargin=22)
    fp_s = "arial.ttf" if os.path.exists("arial.ttf") else "arial.ttf"

elif menu == "📝 تسجيل طلب نواقص":
    is_edit = "edit_target_site" in st.session_state
    if is_edit:
        st.warning(f"🔄 **وضع تعديل الموقع ({st.session_state['edit_target_site']})** — يمكنك حذف أي سطر، تعديل البنود، أو إضافة بنود جديدة ثم الحفظ.")
        if st.button("❌ إلغاء التعديل والبدء بطلب جديد"):
            clear_edit_state()
            st.rerun()
        st.title(f"✏️ تعديل طلب نواقص الموقع ({st.session_state['edit_target_site']})")
    else:
        st.title("📝 تسجيل طلب نواقص المستودع والحدادة")

    if "num_rows" not in st.session_state:
        st.session_state.num_rows = 1

    techs_df = get_df("SELECT name, specialty, branch FROM staff WHERE role = 'فني' ORDER BY name")
    items_df = get_df("SELECT * FROM items ORDER BY name_ar")
    tech_names = techs_df["name"].tolist()
    if is_edit and st.session_state.get("ed_tech") not in tech_names:
        tech_names.insert(0, st.session_state["ed_tech"])

    branches = ["الرياض", "جدة", "الدمام", "خميس مشيط", "المدينة المنورة"]
    sections_l = ["التركيبات", "الصيانة"]
    specs_l = ["ميكانيكا", "كهرباء"]
    stages_l = ["تأسيس سكك", "أبواب", "ماكينة", "كهرباء وكنترول", "تعليق", "تشطيب وتسليم", "صيانة طارئة"]

    col1, col2 = st.columns(2)
    with col1:
        t_idx = tech_names.index(st.session_state["ed_tech"]) if is_edit and st.session_state.get("ed_tech") in tech_names else 0
        selected_tech = st.selectbox("اسم الفني:", tech_names, index=t_idx)
        tech_info = techs_df[techs_df["name"] == selected_tech].iloc[0] if not techs_df[techs_df["name"] == selected_tech].empty else {"branch": "الرياض", "specialty": "ميكانيكا"}

        if is_edit and st.session_state.get("ed_branch") in branches:
            b_idx = branches.index(st.session_state["ed_branch"])
        else:
            b_idx = branches.index(tech_info["branch"]) if tech_info["branch"] in branches else 0
        branch = st.selectbox("الفرع:", branches, index=b_idx)

        sec_idx = sections_l.index(st.session_state["ed_section"]) if is_edit and st.session_state.get("ed_section") in sections_l else 0
        section = st.selectbox("القسم:", sections_l, index=sec_idx)

        if is_edit and st.session_state.get("ed_spec") in specs_l:
            sp_idx = specs_l.index(st.session_state["ed_spec"])
        else:
            sp_idx = 0 if tech_info["specialty"] == "ميكانيكا" else 1
        specialty = st.selectbox("التخصص:", specs_l, index=sp_idx)

    with col2:
        site_val = st.session_state.get("ed_site", "") if is_edit else ""
        site_number = st.text_input("رقم الموقع:", value=site_val, placeholder="مثال: 42088").strip()

        date_val = st.session_state.get("ed_date", datetime.today().date()) if is_edit else datetime.today().date()
        req_date = st.date_input("التاريخ:", value=date_val).strftime("%Y-%m-%d")

        stg_idx = stages_l.index(st.session_state["ed_stage"]) if is_edit and st.session_state.get("ed_stage") in stages_l else 0
        stage = st.selectbox("نوع المرحلة:", stages_l, index=stg_idx)

        flr_val = st.session_state.get("ed_floors", 4) if is_edit else 4
        floors = st.number_input("عدد الأدوار / الوقفات:", min_value=1, max_value=100, value=flr_val)

    st.divider()
    with st.expander("⚡ تعبئة سريعة من القوالب الجاهزة للمراحل (اختياري)"):
        stage_templates = {
            "قالب تأسيس سكك": [
                ("كمر حديد 12 (مدعم بزوايا)", 2, "حسب المقاس", "قسم الحدادة"),
                ("كمر حديد 12 (قطع صغيرة)", 4, "", "قسم الحدادة"),
                ("ريشة تخريم", 2, "", "المستودع")
            ],
            "قالب تركيب أبواب": [
                ("مدخل مع الدعسات والمسامير وزاوية L و U", 1, "", "المستودع"),
                ("عتبة حديد باب داخلي", 1, "", "قسم الحدادة"),
                ("أسطوانة قطع رخام", 2, "", "المستودع")
            ],
            "قالب كهرباء وكنترول": [
                ("كابل مرن", 1, "حسب الأدوار", "المستودع")
            ]
        }
        tc1, tc2 = st.columns([3, 1])
        with tc1:
            chosen_tpl = st.selectbox("اختر قالب المرحلة:", list(stage_templates.keys()))
        with tc2:
            st.markdown("<br>", unsafe_allow_html=True)
            if st.button("📥 تطبيق القالب", use_container_width=True):
                tpl_items = stage_templates[chosen_tpl]
                st.session_state["num_rows"] = len(tpl_items)
                items_all = get_df("SELECT name_ar FROM items")["name_ar"].tolist()
                for idx, (t_name, t_qty, t_spec, t_dept) in enumerate(tpl_items):
                    if t_name in items_all:
                        st.session_state[f"sel_{idx}"] = t_name
                        st.session_state[f"man_{idx}"] = ""
                    else:
                        st.session_state[f"sel_{idx}"] = "— اختر من القائمة —"
                        st.session_state[f"man_{idx}"] = t_name
                    st.session_state[f"qty_{idx}"] = t_qty
                    st.session_state[f"spec_{idx}"] = t_spec
                    st.session_state[f"dept_{idx}"] = t_dept
                st.rerun()

    c_head1, c_head2 = st.columns([3, 1])
    with c_head1:
        st.subheader("📦 الأصناف المطلوبة")
    with c_head2:
        if st.button("➕ إضافة سطر", use_container_width=True):
            st.session_state.num_rows += 1
            st.rerun()

    items_list = ["— اختر من القائمة —"] + items_df["name_ar"].tolist()
    entries = []
    del_row_idx = None

    for i in range(st.session_state.num_rows):
        st.markdown(f"**البند رقم ({i+1}):**")
        r1, r2, r3, r4, r5, r6 = st.columns([2, 2, 1, 2, 1.4, 0.6])
        with r1:
            sel_item = st.selectbox("اختر الصنف:", items_list, key=f"sel_{i}")
        with r2:
            manual_item = st.text_input("أو اكتب الصنف يدوياً:", key=f"man_{i}", placeholder="صنف غير مدرج...")
        with r3:
            qty = st.number_input("العدد:", min_value=1, max_value=500, value=st.session_state.get(f"qty_{i}", 1), key=f"qty_{i}")
        with r4:
            specs = st.text_input("المقاس / الملاحظات:", key=f"spec_{i}", placeholder="مثال: 185 سم")
        with r5:
            dept = st.selectbox("الجهة:", ["تلقائي", "المستودع", "قسم الحدادة"], key=f"dept_{i}")
        with r6:
            st.markdown("<br>", unsafe_allow_html=True)
            if st.session_state.num_rows > 1:
                if st.button("🗑️", key=f"del_row_{i}", help="حذف هذا البند"):
                    del_row_idx = i
        entries.append((sel_item, manual_item.strip(), qty, specs.strip(), dept))

    if del_row_idx is not None:
        for j in range(del_row_idx, st.session_state.num_rows - 1):
            st.session_state[f"sel_{j}"] = st.session_state.get(f"sel_{j+1}", "— اختر من القائمة —")
            st.session_state[f"man_{j}"] = st.session_state.get(f"man_{j+1}", "")
            st.session_state[f"qty_{j}"] = st.session_state.get(f"qty_{j+1}", 1)
            st.session_state[f"spec_{j}"] = st.session_state.get(f"spec_{j+1}", "")
            st.session_state[f"dept_{j}"] = st.session_state.get(f"dept_{j+1}", "تلقائي")
        last = st.session_state.num_rows - 1
        for pfx in ("sel_", "man_", "qty_", "spec_", "dept_"):
            if f"{pfx}{last}" in st.session_state:
                del st.session_state[f"{pfx}{last}"]
        st.session_state.num_rows -= 1
        st.rerun()

    override_approval = st.checkbox("✅ اعتماد استثنائي من مدير التركيبات (لتجاوز التكرار أو الحد الأقصى)", value=is_edit)

    btn_label = "💾 حفظ التعديلات وتحديث الموقع" if is_edit else "💾 حفظ واعتماد الطلبات"    btn_label = "💾 حفظ التعديلات وتحديث الموقع" if is_edit else "💾 حفظ واعتماد الطلبات"
    if st.button(btn_label, type="primary", use_container_width=True, disabled=st.session_state.get("is_saving_req", False)):
        import time as _t
        now_ts = _t.time()
        last_ts = st.session_state.get("last_req_submit_ts", 0)
        last_site = st.session_state.get("last_req_submit_site", "")

        if not site_number:
            st.error("⚠️ الرجاء إدخال رقم الموقع أولاً.")
        elif not is_edit and (now_ts - last_ts < 10) and (last_site == site_number):
            st.warning("⏳ تم استلام وحفظ هذا الطلب للتو! يرجى الانتظار قليلاً وعدم الضغط مرتين.")
        else:
            st.session_state["is_saving_req"] = True
            try:
                valid_list = []
                for sel_item, manual_item, qty, specs, dept in entries:
                    final_item = manual_item if manual_item else (sel_item if sel_item != "— اختر من القائمة —" else "")
                    if final_item:
                        valid_list.append((final_item, qty, specs, dept))
                if not valid_list:
                    st.error("⚠️ الرجاء اختيار أو كتابة صنف واحد على الأقل.")
                else:
                    if is_edit:
                        run_query("DELETE FROM requests WHERE site_number = ? AND status != 'مؤرشف'", (st.session_state["edit_target_site"],))
                    saved_count = 0
                    for final_item, qty, specs, dept in valid_list:
                        item_row = items_df[items_df["name_ar"] == final_item]
                        if not item_row.empty:
                            target_dept = item_row.iloc[0]["department"] if dept == "تلقائي" else dept
                            max_limit = int(item_row.iloc[0]["max_limit"])
                        else:
                            target_dept = "المستودع" if dept == "تلقائي" else dept
                            max_limit = 999
                        prev_df = get_df("SELECT SUM(quantity) as total_qty, COUNT(*) as cnt FROM requests WHERE site_number = ? AND item_name = ? AND status != 'مرفوض'", (site_number, final_item))
                        prev_qty = prev_df.iloc[0]["total_qty"] or 0
                        prev_cnt = prev_df.iloc[0]["cnt"] or 0
                        if (prev_cnt > 0 or (prev_qty + qty) > max_limit) and not override_approval:
                            st.error(f"⛔ تم إيقاف البند ({final_item}) بسبب التكرار أو تجاوز الحد الأقصى ({max_limit}).")
                        else:
                            app_lbl = "موافقة مدير التركيبات (استثنائي)" if (prev_cnt > 0 or (prev_qty + qty) > max_limit) else "اعتيادي"
                            run_query("INSERT INTO requests (req_date, branch, section, specialty, tech_name, site_number, stage, floors, item_name, specs, quantity, target_dept, status, notes, approval_type) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)", (req_date, branch, section, specialty, selected_tech, site_number, stage, floors, final_item, specs, qty, target_dept, "معتمد", "", app_lbl))
                            saved_count += 1
                    if saved_count > 0:
                        st.session_state["last_req_submit_ts"] = _t.time()
                        st.session_state["last_req_submit_site"] = site_number
                        if is_edit:
                            clear_edit_state()
                        else:
                            for idx_clean in range(st.session_state.num_rows):
                                for pfx in ("sel_", "man_", "qty_", "spec_", "dept_"):
                                    st.session_state.pop(f"{pfx}{idx_clean}", None)
                            st.session_state.num_rows = 1
                        st.session_state["last_saved_msg"] = f"✅ تم حفظ واعتماد عدد ({saved_count}) بند بنجاح للموقع رقم {site_number}."
                        st.rerun()
            finally:
                st.session_state["is_saving_req"] = False

    if "last_saved_msg" in st.session_state:
        st.success(st.session_state.pop("last_saved_msg"))

elif menu == "✏️ تعديل ومتابعة النواقص":
    st.title("✏️ تعديل الطلبات ومتابعة حالة التجهيز والاستلام")
    edf = get_df("SELECT * FROM requests WHERE status != 'مؤرشف' ORDER BY id DESC LIMIT 150")
    if edf.empty:
        st.info("لا توجد طلبات نشطة حالياً.")
    else:
        sites_u = edf["site_number"].unique().tolist()
        st.subheader("🚀 1. اضغط على رقم الموقع لتعديل بنوده (حذف / إضافة) في شاشة التسجيل:")
        cols = st.columns(4)
        for idx, s_num in enumerate(sites_u):
            t_name = edf[edf["site_number"] == s_num].iloc[0]["tech_name"]
            with cols[idx % 4]:
                if st.button(f"🏗️ موقع {s_num} ({t_name})", key=f"edit_btn_{idx}", use_container_width=True):
                    if open_site_for_edit(s_num):
                        st.rerun()

        st.divider()
        st.subheader("🚚 2. تحديث حالة التجهيز والاستلام للمستودع والحدادة:")
        st_c1, st_c2, st_c3 = st.columns([2, 2, 1.5])
        with st_c1:
            sel_status_site = st.selectbox("اختر رقم الموقع:", sites_u)
        with st_c2:
            new_st = st.selectbox("الحالة الجديدة:", ["معتمد", "قيد التجهيز", "جاهز للاستلام", "تم التسليم للفني", "مؤرشف"])
        with st_c3:
            st.markdown("<br>", unsafe_allow_html=True)
            if st.button("🔄 تحديث الحالة", type="primary", use_container_width=True):
                run_query("UPDATE requests SET status = ? WHERE site_number = ? AND status != 'مؤرشف'", (new_st, sel_status_site))
                st.success(f"✅ تم تحديث حالة الموقع ({sel_status_site}) إلى: **{new_st}**")
                st.rerun()

        site_rows = edf[edf["site_number"] == sel_status_site]
        if not site_rows.empty:
            f_tech = site_rows.iloc[0]["tech_name"]
            f_br = site_rows.iloc[0]["branch"]
            items_txt = "\n".join([f"▪️ {r['item_name']} (العدد: {r['quantity']}) [{r['target_dept']}]" for _, r in site_rows.iterrows()])
            wa_ready_msg = f"*شركة شتيجن للمصاعد — إشعار جاهزية نواقص*\n👷 *الفني:* {f_tech}\n🏗️ *الموقع:* {sel_status_site} ({f_br})\n📌 *الحالة:* {new_st}\n\n*البنود:*\n{items_txt}\n\nيرجى التنسيق للاستلام."
            wa_url = f"whatsapp://send?phone=966560750675&text={urllib.parse.quote(wa_ready_msg)}"
            st.markdown(f'<a href="{wa_url}" target="_blank" style="display:inline-block; background-color:#25D366; color:white; padding:10px 20px; border-radius:8px; text-decoration:none; font-weight:bold; text-align:center; width:100%;">{f"📲 إرسال إشعار جاهزية الموقع ({sel_status_site}) عبر واتساب"}</a>', unsafe_allow_html=True)

        st.divider()
        st.subheader("📋 جدول متابعة جميع الطلبات النشطة:")
        st.dataframe(edf[["id", "req_date", "site_number", "tech_name", "item_name", "specs", "quantity", "target_dept", "status"]].rename(
            columns={"id": "رقم", "req_date": "التاريخ", "site_number": "الموقع", "tech_name": "الفني", "item_name": "الصنف", "specs": "المقاس", "quantity": "الكمية", "target_dept": "الجهة", "status": "الحالة"}
        ), use_container_width=True, hide_index=True)

elif menu == "📊 الداشبورد وتقارير الإدارة":
    st.title("📊 الداشبورد التنفيذي وتقارير المقارنة والتدقيق")
    all_raw = get_df("SELECT * FROM requests ORDER BY req_date DESC, id DESC")
    if all_raw.empty:
        st.info("لا توجد بيانات كافية لعرض الداشبورد.")
    else:
        if "approval_type" not in all_raw.columns:
            all_raw["approval_type"] = "اعتيادي"
        all_raw["approval_type"] = all_raw["approval_type"].fillna("اعتيادي")

        from datetime import timedelta
        if "rep_start" not in st.session_state:
            st.session_state["rep_start"] = datetime.today().replace(day=1).date()
        if "rep_end" not in st.session_state:
            st.session_state["rep_end"] = datetime.today().date()

        qb1, qb2, qb3, qb4 = st.columns(4)
        with qb1:
            if st.button("📅 اليوم", use_container_width=True):
                st.session_state["rep_start"] = datetime.today().date()
                st.session_state["rep_end"] = datetime.today().date()
        with qb2:
            if st.button("📆 آخر 7 أيام", use_container_width=True):
                st.session_state["rep_start"] = (datetime.today() - timedelta(days=7)).date()
                st.session_state["rep_end"] = datetime.today().date()
        with qb3:
            if st.button("🗓️ هذا الشهر", use_container_width=True):
                st.session_state["rep_start"] = datetime.today().replace(day=1).date()
                st.session_state["rep_end"] = datetime.today().date()
        with qb4:
            if st.button("🗂️ كامل السجل", use_container_width=True):
                st.session_state["rep_start"] = datetime(2024, 1, 1).date()
                st.session_state["rep_end"] = datetime.today().date()

        fc1, fc2, fc3, fc4 = st.columns(4)
        with fc1:
            start_d = st.date_input("من تاريخ:", key="rep_start").strftime("%Y-%m-%d")
        with fc2:
            end_d = st.date_input("إلى تاريخ:", key="rep_end").strftime("%Y-%m-%d")
        with fc3:
            rep_branch = st.selectbox("الفرع:", ["جميع الفروع"] + sorted(all_raw["branch"].dropna().unique().tolist()))
        with fc4:
            rep_tech = st.selectbox("تصفية بالفني:", ["جميع الفنيين"] + sorted(all_raw["tech_name"].dropna().unique().tolist()))

        df = all_raw[(all_raw["req_date"] >= start_d) & (all_raw["req_date"] <= end_d)].copy()
        if rep_branch != "جميع الفروع":
            df = df[df["branch"] == rep_branch]
        if rep_tech != "جميع الفنيين":
            df = df[df["tech_name"] == rep_tech]

        if df.empty:
            st.warning("⚠️ لا توجد بيانات مطابقة للفترة أو الفلتر المحدد.")
        else:
            # --- مؤشرات الأداء الرئيسية (KPIs) ---
            st.divider()
            total_sites = df["site_number"].nunique()
            total_items = len(df)
            total_qty = int(df["quantity"].sum())
            avg_per_site = round(total_items / total_sites, 1) if total_sites > 0 else 0
            mgr_approvals = len(df[df["approval_type"].str.contains("مدير", na=False)])

            k1, k2, k3, k4, k5 = st.columns(5)
            k1.metric("🏗️ العقود / المواقع", total_sites)
            k2.metric("📦 إجمالي الطلبات", total_items)
            k3.metric("🔢 إجمالي القطع", total_qty)
            k4.metric("⚖️ متوسط الطلبات/موقع", avg_per_site)
            k5.metric("🛡️ موافقات مدير التركيبات", mgr_approvals)

            st.divider()
            # --- تبويبات الداشبورد الاحترافية ---
            tab_dash, tab_contract, tab_approvals, tab_compare, tab_master = st.tabs([
                "📈 الرسوم البيانية والمقارنة",
                "📑 تقرير تفصيلي برقم العقد",
                "🛡️ سجل موافقات مدير التركيبات والتكرار",
                "⚖️ مقارنة الفنيين والفروع",
                "📜 التقرير الشامل بكل الحركات (PDF / Excel)"
            ])

            # 1. تبويب الرسوم البيانية
            with tab_dash:
                ch1, ch2 = st.columns(2)
                with ch1:
                    st.subheader("🔝 أكثر 10 أصناف استهلاكاً (بالكمية)")
                    chart_items = df.groupby("item_name")["quantity"].sum().sort_values(ascending=False).head(10)
                    st.bar_chart(chart_items)
                with ch2:
                    st.subheader("🏗️ أكثر 10 عقود/مواقع سحباً للنواقص")
                    chart_sites = df.groupby("site_number")["quantity"].sum().sort_values(ascending=False).head(10)
                    st.bar_chart(chart_sites)

                ch3, ch4 = st.columns(2)
                with ch3:
                    st.subheader("🏭 توزيع الطلبات (المستودع vs الحدادة)")
                    dept_chart = df.groupby("target_dept")["quantity"].sum()
                    st.bar_chart(dept_chart)
                with ch4:
                    st.subheader("📅 منحنى الطلبات اليومي خلال الفترة")
                    date_chart = df.groupby("req_date")["id"].count()
                    st.line_chart(date_chart)

            # 2. تبويب التقرير التفصيلي برقم العقد
            with tab_contract:
                st.subheader("📑 كشف تفصيلي حسب رقم العقد / الموقع")
                contracts_list = sorted(df["site_number"].unique().tolist(), reverse=True)
                sel_contract = st.selectbox("اختر رقم العقد / الموقع لعرض تفاصيله الكاملة:", contracts_list)
                c_df = df[df["site_number"] == sel_contract].sort_values(by=["req_date", "id"])

                c_info1, c_info2, c_info3, c_info4 = st.columns(4)
                c_info1.info(f"**رقم العقد:** {sel_contract}")
                c_info2.info(f"**الفني المسؤول:** {c_df.iloc[0]['tech_name']}")
                c_info3.info(f"**الفرع / الوقفات:** {c_df.iloc[0]['branch']} ({c_df.iloc[0]['floors']} وقفات)")
                c_info4.info(f"**إجمالي البنود:** {len(c_df)} بند ({int(c_df['quantity'].sum())} قطعة)")

                st.markdown("**📋 جميع الأصناف المصروفة لهذا العقد مرتبة بالتاريخ:**")
                st.dataframe(
                    c_df[["req_date", "stage", "tech_name", "item_name", "specs", "quantity", "target_dept", "approval_type", "status"]].rename(
                        columns={
                            "req_date": "تاريخ الطلب", "stage": "المرحلة", "tech_name": "اسم الفني",
                            "item_name": "الصنف", "specs": "المقاس", "quantity": "الكمية",
                            "target_dept": "الجهة", "approval_type": "نوع الموافقة", "status": "الحالة"
                        }
                    ),
                    use_container_width=True, hide_index=True
                )

                st.markdown("**🔝 الأصناف الأكثر طلباً وتكراراً في هذا العقد:**")
                c_top = c_df.groupby(["item_name", "target_dept"]).agg(
                    مرات_الطلب=("id", "count"),
                    إجمالي_الكمية=("quantity", "sum")
                ).reset_index().sort_values(by="إجمالي_الكمية", ascending=False)
                c_top.columns = ["الصنف", "الجهة", "عدد مرات الطلب", "إجمالي الكمية"]
                st.dataframe(c_top, use_container_width=True, hide_index=True)
                c_headers = ["الموافقة", "الكمية", "الصنف", "الفني", "المرحلة", "التاريخ"]
                c_rows = [[("استثنائي" if "مدير" in str(r["approval_type"]) else "اعتيادي"), r["quantity"], str(r["item_name"])[:30], r["tech_name"], r["stage"], r["req_date"]] for _, r in c_df.iterrows()]
                c_pdf = make_custom_pdf(f"تقرير تفصيلي للعقد رقم ({sel_contract})", f"الفني: {c_df.iloc[0]['tech_name']} | الفرع: {c_df.iloc[0]['branch']} | الفترة: {start_d} إلى {end_d}", c_headers, c_rows)
                st.download_button(f"📕 تحميل تقرير العقد ({sel_contract}) بصيغة PDF", c_pdf, f"تقرير_عقد_{sel_contract}.pdf", "application/pdf", type="primary", use_container_width=True)

            # 3. تبويب موافقات مدير التركيبات والطلبات المكررة
            with tab_approvals:
                st.subheader("🛡️ تدقيق الطلبات المكررة وموافقات مدير التركيبات")
                dup_grp = df.groupby(["site_number", "tech_name", "item_name"]).agg(
                    مرات_التكرار=("id", "count"),
                    إجمالي_الكمية=("quantity", "sum"),
                    أول_تاريخ=("req_date", "min"),
                    آخر_تاريخ=("req_date", "max")
                ).reset_index()
                repeated_df = dup_grp[dup_grp["مرات_التكرار"] > 1].sort_values(by="مرات_التكرار", ascending=False)

                if False:
                    st.success("✅ لا توجد أصناف مكررة لنفس العقد خلال هذه الفترة.")
                else:
                    st.warning(f"⚠️ تم رصد عدد ({len(repeated_df)}) حالة تكرار لصنف واحد على نفس العقد:")
                    repeated_df.columns = ["رقم العقد", "اسم الفني", "الصنف المكرر", "مرات الطلب", "إجمالي الكمية", "أول طلب", "آخر طلب"]
                    st.dataframe(repeated_df, use_container_width=True, hide_index=True)

                st.divider()
                st.markdown("**📜 سجل البنود المعتمدة بموافقة استثنائية من مدير التركيبات:**")
                wa_dash_msg = f'Shtegin Report ({start_d} to {end_d}) | Sites: {total_sites} | Items: {total_items} | Qty: {total_qty} | Manager Approvals: {mgr_approvals}'
                wa_dash_link = f"whatsapp://send?phone=966560750675&text={urllib.parse.quote(wa_dash_msg)}"
                st.markdown(f'<a href="{wa_dash_link}" style="display:inline-block; background-color:#25D366; color:white; padding:10px 15px; border-radius:8px; text-decoration:none; font-weight:bold; text-align:center; width:100%;">📲 إرسال الملخص لتطبيق واتساب</a>', unsafe_allow_html=True)

            # 5. تبويب التقرير التنفيذي الشامل بكل الحركات (نشط + مؤرشف)
            with tab_master:
                st.subheader("📜 السجل التنفيذي الشامل لجميع الحركات (النشطة والمؤرشفة)")
                st.info(f"يشمل هذا التقرير كافة الحركات المسجلة في النظام خلال الفترة من **{start_d}** إلى **{end_d}** ({len(df)} حركة).")
                
                full_disp = df[["id", "req_date", "branch", "site_number", "stage", "tech_name", "item_name", "specs", "quantity", "target_dept", "approval_type", "status"]].rename(
                    columns={
                        "id": "م", "req_date": "التاريخ", "branch": "الفرع", "site_number": "رقم العقد",
                        "stage": "المرحلة", "tech_name": "اسم الفني", "item_name": "الصنف", "specs": "المقاس",
                        "quantity": "الكمية", "target_dept": "الجهة", "approval_type": "الموافقة", "status": "الحالة"
                    }
                )
                st.dataframe(full_disp, use_container_width=True, hide_index=True)

                mc1, mc2 = st.columns(2)
                with mc1:
                    # بناء ملف PDF تنفيذي شامل متعدد الأقسام لجميع الحركات
                    buf_m = io.BytesIO()
                    doc_m = SimpleDocTemplate(buf_m, pagesize=A4, rightMargin=18, leftMargin=18, topMargin=20, bottomMargin=20)
                    fp = "arial.ttf" if os.path.exists("arial.ttf") else "arial.ttf"
                    pdfmetrics.registerFont(TTFont("ArMasterFont", fp))
                    elems_m = []

                    logo_m = io.BytesIO(base64.b64decode(LOGO_B64))
                    rl_m = RLImage(logo_m, width=100, height=36)
                    st_m = ParagraphStyle("MTtl", fontName="ArMasterFont", fontSize=12, alignment=2, leading=16)
                    p_m = Paragraph(ar_txt(f"شركة شتيجن للمصاعد - التقرير التنفيذي الشامل لكافة الحركات\nالفترة من: {start_d}  إلى: {end_d} | الفرع: {rep_branch}"), st_m)
                    ht_m = Table([[rl_m, p_m]], colWidths=[120, 435])
                    ht_m.setStyle(TableStyle([("VALIGN", (0,0), (-1,-1), "MIDDLE"), ("LINEBELOW", (0,0), (-1,-1), 1.5, colors.HexColor("#9e1b22"))]))
                    elems_m.append(ht_m)
                    elems_m.append(Spacer(1, 10))

                    # ملخص الأرقام والمؤشرات
                    archived_cnt = len(df[df["status"] == "مؤرشف"])
                    active_cnt = len(df[df["status"] != "مؤرشف"])
                    sum_m = [
                        [ar_txt("موافقات المدير"), ar_txt("المؤرشفة"), ar_txt("النشطة"), ar_txt("إجمالي القطع"), ar_txt("إجمالي الحركات"), ar_txt("العقود")],
                        [str(mgr_approvals), str(archived_cnt), str(active_cnt), str(total_qty), str(total_items), str(total_sites)]
                    ]
                    stbl_m = Table(sum_m, colWidths=[92, 92, 92, 93, 93, 93])
                    stbl_m.setStyle(TableStyle([("FONTNAME", (0,0), (-1,-1), "ArMasterFont"), ("FONTSIZE", (0,0), (-1,-1), 8), ("ALIGN", (0,0), (-1,-1), "CENTER"), ("GRID", (0,0), (-1,-1), 0.7, colors.black), ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#e9ecef")), ("PADDING", (0,0), (-1,-1), 4)]))
                    elems_m.append(stbl_m)
                    elems_m.append(Spacer(1, 12))

                    # جدول جميع الحركات بالكامل (بدون حد أقصى للأسطر)
                    elems_m.append(Paragraph(ar_txt("السجل التفصيلي الكامل لجميع الطلبات والحركات (النشطة والمؤرشفة):"), ParagraphStyle("SubM", fontName="ArMasterFont", fontSize=10, alignment=2)))
                    elems_m.append(Spacer(1, 6))
                    m_rows = [[ar_txt("الحالة"), ar_txt("الموافقة"), ar_txt("الجهة"), ar_txt("الكمية"), ar_txt("الصنف"), ar_txt("الفني"), ar_txt("العقد"), ar_txt("التاريخ")]]
                    for _, r in df.iterrows():
                        app_short = "استثنائي" if "مدير" in str(r["approval_type"]) else "اعتيادي"
                        m_rows.append([
                            ar_txt(str(r["status"])),
                            ar_txt(app_short),
                            ar_txt(str(r["target_dept"])),
                            str(r["quantity"]),
                            ar_txt(str(r["item_name"])[:26]),
                            ar_txt(str(r["tech_name"])[:14]),
                            str(r["site_number"]),
                            str(r["req_date"])
                        ])
                    mtbl = Table(m_rows, colWidths=[58, 52, 55, 35, 155, 75, 60, 65], repeatRows=1)
                    mtbl.setStyle(TableStyle([
                        ("FONTNAME", (0,0), (-1,-1), "ArMasterFont"),
                        ("FONTSIZE", (0,0), (-1,-1), 7.5),
                        ("ALIGN", (0,0), (-1,-1), "CENTER"),
                        ("GRID", (0,0), (-1,-1), 0.5, colors.black),
                        ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#f8cba6")),
                        ("PADDING", (0,0), (-1,-1), 3.5)
                    ]))
                    elems_m.append(mtbl)
                    elems_m.append(Spacer(1, 18))

                    ft_m = Table([[ar_txt("اعتماد الإدارة العليا / ........................."), ar_txt("اعتماد مدير التركيبات: عماد الدين عبدالرحمن")]], colWidths=[275, 280])
                    ft_m.setStyle(TableStyle([("FONTNAME", (0,0), (-1,-1), "ArMasterFont"), ("FONTSIZE", (0,0), (-1,-1), 9), ("ALIGN", (0,0), (-1,-1), "CENTER")]))
                    elems_m.append(ft_m)
                    doc_m.build(elems_m)
                    buf_m.seek(0)

                    st.download_button(
                        label="📕 تحميل التقرير التنفيذي الشامل بكل الحركات (PDF)",
                        data=buf_m.getvalue(),
                        file_name=f"التقرير_التنفيذي_الشامل_شتيجن_{start_d}_الى_{end_d}.pdf",
                        mime="application/pdf",
                        type="primary",
                        use_container_width=True
                    )

                with mc2:
                    excel_bytes, ext_m, mime_m = full_disp.to_csv(index=False).encode("utf-8-sig"), "csv", "text/csv"
                    st.download_button(
                        label=f"📊 تحميل السجل الشامل بكل الحركات ({ext_m.upper()})",
                        data=excel_bytes,
                        file_name=f"السجل_الشامل_شتيجن_{start_d}_الى_{end_d}.{ext_m}",
                        mime=mime_m,
                        use_container_width=True
                    )

elif menu == "🖨️ طباعة وأرشفة النواقص": # وبحث وأرشفة الطلبات":
    st.title("🖨️ طباعة وبحث وأرشفة الطلبات")
    
    sites_list = get_df("SELECT site_number FROM requests GROUP BY site_number ORDER BY MAX(id) DESC")["site_number"].tolist()
    
    f1, f2, f3, f4 = st.columns(4)
    with f1:
        selected_site_dropdown = st.selectbox("اختر الموقع:", ["الكل"] + sites_list)
    with f2:
        search_site_text = st.text_input("بحث برقم الموقع:", placeholder="42088").strip()
    with f3:
        search_tech = st.text_input("بحث باسم الفني:").strip()
    with f4:
        filter_dept = st.selectbox("الجهة:", ["الكل", "المستودع", "قسم الحدادة"])

    filter_status = st.radio("الحالة:", ["معتمد", "مؤرشف", "الكل"], horizontal=True)
    active_site = search_site_text if search_site_text else (selected_site_dropdown if selected_site_dropdown != "الكل" else "")

    query = "SELECT * FROM requests WHERE 1=1"
    params = []
    if active_site:
        query += " AND site_number LIKE ?"
        params.append(f"%{active_site}%")
    if search_tech:
        query += " AND tech_name LIKE ?"
        params.append(f"%{search_tech}%")
    if filter_dept != "الكل":
        query += " AND target_dept = ?"
        params.append(filter_dept)
    if filter_status != "الكل":
        query += " AND status = ?"
        params.append(filter_status)
    query += " ORDER BY id DESC"

    df = get_df(query, tuple(params))
    
    if df.empty:
        st.info("لا توجد طلبات مطابقة للبحث.")
    else:
        st.dataframe(df[["id", "req_date", "branch", "site_number", "tech_name", "item_name", "specs", "quantity", "target_dept", "status"]].rename(
            columns={"id": "رقم", "req_date": "التاريخ", "branch": "الفرع", "site_number": "الموقع", "tech_name": "الفني", "item_name": "الصنف", "specs": "المقاس", "quantity": "الكمية", "target_dept": "الجهة", "status": "الحالة"}
        ), use_container_width=True, hide_index=True)

        with st.expander("🗑️ حذف طلب بالخطأ"):
            del_id = st.number_input("رقم الطلب للحذف:", min_value=1, step=1)
            if st.button("حذف نهائي"):
                run_query("DELETE FROM requests WHERE id = ?", (del_id,))
                st.success("تم الحذف.")
                st.rerun()

        if active_site:
            st.divider()
            st.subheader(f"📄 تصفية الطلبات بالتاريخ (فصل طلبات اليوم عن الأمس)"); _ds = sorted(df["req_date"].dropna().unique().tolist(), reverse=True); _sd = st.selectbox("📅 اختر تاريخ الطلب:", ["الكل (جميع الأيام)"] + _ds, key="_pd_sel"); df = df[df["req_date"] == _sd].reset_index(drop=True) if _sd != "الكل (جميع الأيام)" else df; st.subheader("📄 معاينة أمر الإخراج والتصنيع — موقع رقم " + str(active_site))
            
            report_html = build_report_html(df, active_site)
            components.html(report_html, height=450, scrolling=True)
            
            col_b1, col_b2, col_b3 = st.columns(3)
            with col_b1:
                pdf_bytes = generate_pdf_file(df, active_site)
                st.download_button(
                    label="📕 تحميل التقرير بصيغة PDF",
                    data=pdf_bytes,
                    file_name=f"شتيجن_نواقص_موقع_{active_site}.pdf",
                    mime="application/pdf",
                    type="primary",
                    use_container_width=True
                )
            with col_b2:
                word_bytes = generate_word_file(df, active_site)
                st.download_button(
                    label="📘 تحميل التقرير بصيغة Word",
                    data=word_bytes,
                    file_name=f"شتيجن_نواقص_موقع_{active_site}.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True
                )
            with col_b3:
                if st.button("🗄️ أرشفة طلبات الموقع", use_container_width=True):
                    run_query("UPDATE requests SET status = 'مؤرشف' WHERE site_number = ?", (active_site,))
                    st.success("تمت الأرشفة بنجاح.")
                    st.rerun()

# ==========================================
# الشاشة 3: إرسال واتساب (0560750675)
# ==========================================
elif menu == "📲 إرسال واتساب (0560750675)":
    st.title("📲 إرسال طلبات اليوم عبر واتساب")
    
    c1, c2, c3 = st.columns(3)
    with c1:
        target_date = st.date_input("التاريخ:", datetime.today()).strftime("%Y-%m-%d")
    with c2:
        target_branch = st.selectbox("الفرع:", ["جميع الفروع", "الرياض", "جدة", "الدمام", "خميس مشيط", "المدينة المنورة"])
    with c3:
        wa_phone = st.text_input("رقم الواتساب المستلم:", value="0560750675").strip()

    q = "SELECT * FROM requests WHERE req_date = ? AND status = 'معتمد'"
    p = [target_date]
    if target_branch != "جميع الفروع":
        q += " AND branch = ?"
        p.append(target_branch)
    q += " ORDER BY tech_name, site_number"

    today_df = get_df(q, tuple(p))
    
    if today_df.empty:
        st.warning("لا توجد طلبات معتمدة مسجلة لهذا التاريخ.")
    else:
        msg_lines = ["*شركة شتيجن للمصاعد — قسم التركيبات*", f"*بيان نواقص الفنيين من المستودع والحدادة*", f"*التاريخ:* {target_date}", ""]
        for (tech, site, br), group in today_df.groupby(["tech_name", "site_number", "branch"]):
            msg_lines.append(f"👷 *الفني:* {tech} | *الموقع:* {site} ({br})")
            for _, r in group.iterrows():
                spec_txt = f" ({r['specs']})" if r["specs"] else ""
                msg_lines.append(f"   ▪️ {r['item_name']}{spec_txt} — *العدد: {r['quantity']}* [{r['target_dept']}]")
            msg_lines.append("--------------------")
        msg_lines.append("*اعتماد مدير التركيبات:* عماد الدين عبدالرحمن")
        
        final_msg = chr(10).join(msg_lines)
        st.text_area("نص الرسالة:", final_msg, height=230)
        
        clean_phone = wa_phone.replace(" ", "").replace("+", "")
        if clean_phone.startswith("05"):
            clean_phone = "966" + clean_phone[1:]
            
        encoded_msg = urllib.parse.quote(final_msg)
        wa_direct_link = f"whatsapp://send?phone=966560750675&text=/{clean_phone}?text={encoded_msg}"
        
        st.markdown(f'<a href="{wa_direct_link}" target="_blank" style="display:inline-block; background-color:#25D366; color:white; padding:10px 20px; border-radius:8px; text-decoration:none; font-weight:bold; text-align:center; width:100%;">{f"🚀 إرسال مباشر عبر واتساب إلى ({wa_phone})"}</a>', unsafe_allow_html=True)

# ==========================================
# الشاشة 4: إدارة الفنيين والأصناف
# ==========================================
elif menu == "⚙️ إدارة الفنيين والأصناف":
    st.title("⚙️ إعدادات الفنيين والأصناف")
    
    tab1, tab2 = st.tabs(["👷 الفنيون", "📦 الأصناف والحد الأقصى"])
    
    with tab1:
        with st.form("add_tech"):
            t_name = st.text_input("اسم الفني:")
            t_spec = st.selectbox("التخصص:", ["ميكانيكا", "كهرباء"])
            t_branch = st.selectbox("الفرع:", ["الرياض", "جدة", "الدمام", "خميس مشيط", "المدينة المنورة"])
            if st.form_submit_button("➕ إضافة فني"):
                if t_name.strip():
                    try:
                        run_query("INSERT INTO technicians (name, specialty, branch) VALUES (?, ?, ?)", (t_name.strip(), t_spec, t_branch))
                        st.success("تمت الإضافة.")
                        st.rerun()
                    except Exception:
                        st.error("الاسم مسجل مسبقاً.")
        st.dataframe(get_df("SELECT id AS 'م', name AS 'الاسم', specialty AS 'التخصص', branch AS 'الفرع' FROM technicians"), use_container_width=True, hide_index=True)

    with tab2:
        with st.form("add_item"):
            i_ar = st.text_input("اسم الصنف:")
            i_dept = st.selectbox("الجهة المنفذة:", ["المستودع", "قسم الحدادة"])
            i_max = st.number_input("الحد الأقصى للموقع:", min_value=1, max_value=1000, value=2)
            if st.form_submit_button("➕ إضافة صنف"):
                if i_ar.strip():
                    try:
                        run_query("INSERT INTO items (name_ar, department, max_limit) VALUES (?, ?, ?)", (i_ar.strip(), i_dept, i_max))
                        st.success("تمت الإضافة.")
                        st.rerun()
                    except Exception:
                        st.error("الصنف مسجل مسبقاً.")
                st.dataframe(get_df("SELECT id AS 'م', name_ar AS 'الصنف', department AS 'الجهة', max_limit AS 'الحد الأقصى' FROM items"), use_container_width=True, hide_index=True)

elif menu == "⚙️ الإعدادات والكادر البشري":
    st.title("⚙️ إدارة الفروع والكادر البشري والأصناف")
    tb1, tb2, tb3 = st.tabs(["👷 الكادر البشري (فنيين/مشرفين/مناديب)", "🏢 الفروع", "📦 أصناف المستودع والحدادة"])

    with tb1:
        st.subheader("➕ إضافة عضو جديد للكادر")
        sc1, sc2, sc3, sc4, sc5, sc6 = st.columns(6)
        with sc1:
            st_n = st.text_input("الاسم:", key="st_add_n")
        with sc2:
            st_r = st.selectbox("الوظيفة:", ["فني", "مشرف استلامات", "مندوب مبيعات", "مدير مبيعات", "مدير فرع", "مساعد مدير التركيبات"], key="st_add_r")
        with sc3:
            st_sp = st.selectbox("التخصص:", ["كهرباء", "ميكانيكا", "مبيعات", "إدارة"], key="st_add_sp")
        with sc4:
            st_asst = st.text_input("المساعد (للفني):", key="st_add_asst")
        with sc5:
            st_br = st.text_input("الفرع:", value="الرياض", key="st_add_br")
        with sc6:
            st_sal = st.number_input("الراتب الأساسي:", min_value=0.0, step=100.0, value=0.0, key="st_add_sal")

        if st.button("➕ حفظ عضو الكادر", type="primary"):
            if st_n.strip():
                try:
                    run_query("INSERT INTO staff (name, role, specialty, assistant_name, branch, base_salary) VALUES (?, ?, ?, ?, ?, ?)",
                              (st_n.strip(), st_r, st_sp, st_asst.strip(), st_br.strip(), st_sal))
                    st.success("✅ تمت الإضافة بنجاح.")
                    st.rerun()
                except Exception:
                    st.error("⛔ الاسم مسجل مسبقاً.")

        st.dataframe(get_df("SELECT id AS 'م', name AS 'الاسم', role AS 'الوظيفة', specialty AS 'التخصص', assistant_name AS 'المساعد', branch AS 'الفرع', base_salary AS 'الراتب' FROM staff"), use_container_width=True, hide_index=True)

    with tb2:
        st.subheader("🏢 إدارة الفروع")
        b_name = st.text_input("اسم الفرع الجديد:", key="br_add_n")
        if st.button("➕ إضافة فرع", type="primary"):
            if b_name.strip():
                try:
                    run_query("INSERT INTO branches (name) VALUES (?)", (b_name.strip(),))
                    st.success("✅ تمت إضافة الفرع.")
                    st.rerun()
                except Exception:
                    st.error("⛔ الفرع مسجل مسبقاً.")
        st.dataframe(get_df("SELECT id AS 'م', name AS 'اسم الفرع' FROM branches"), use_container_width=True, hide_index=True)

    with tb3:
        st.subheader("📦 أصناف المستودع والحدادة")
        with st.form("add_item_new"):
            it_ar = st.text_input("اسم الصنف:")
            it_dept = st.selectbox("الجهة المنفذة:", ["المستودع", "قسم الحدادة"])
            it_max = st.number_input("الحد الأقصى للموقع:", min_value=1, max_value=1000, value=2)
            if st.form_submit_button("➕ إضافة صنف"):
                if it_ar.strip():
                    try:
                        run_query("INSERT INTO items (name_ar, department, max_limit) VALUES (?, ?, ?)", (it_ar.strip(), it_dept, it_max))
                        st.success("✅ تمت الإضافة.")
                        st.rerun()
                    except Exception:
                        st.error("⛔ الصنف مسجل مسبقاً.")
        st.dataframe(get_df("SELECT id AS 'م', name_ar AS 'الصنف', department AS 'الجهة', max_limit AS 'الحد الأقصى' FROM items"), use_container_width=True, hide_index=True)



st.sidebar.divider()
if st.sidebar.checkbox("🏢 فتح مركز العقود الشامل والربط الكامل (360°)", value=False, key="_open_contracts_hub"):
    st.divider()
    st.title("🏢 مركز إدارة العقود الشامل وربط المراحل")
    _branches = get_df("SELECT name FROM branches")["name"].tolist() or ["الرياض", "جدة", "الدمام", "خميس مشيط", "المدينة المنورة"]
    _reps = get_df("SELECT name FROM staff WHERE role LIKE '%مبيعات%' OR role LIKE '%فرع%'")["name"].tolist() or ["كريم", "قنديل", "اسيوظي", "الجهيني", "الأردني"]
    _stages = ["سكة", "تعليق وكابينة", "كهرباء", "منتهي ولم يسلم", "منتهي ومسلم للصيانة"]
    _smap = {"بانتظار الجاهزية": "سكة", "التوقيع": "سكة", "تعليق": "تعليق وكابينة", "منتهي غير مسلّم": "منتهي ولم يسلم", "مسلّم للصيانة": "منتهي ومسلم للصيانة"}

    _all_c = get_df("SELECT * FROM contracts ORDER BY id DESC")
    if not _all_c.empty:
        _all_c["current_stage"] = _all_c["current_stage"].replace(_smap)

    _t1, _t2, _t3, _t4 = st.tabs(["➕ إدخال عقد جديد (كامل المواصفات)", "🔍 بطاقة العقد الشاملة (360°) والتعديل", "🔄 تحريك المراحل والأرشفة", "📥 استيراد من Excel"])

    with _t1:
        st.subheader("📝 تسجيل بيانات العقد الفنية والمالية وربطه تلقائياً بمرحلة (سكة)")
        _c1, _c2, _c3, _c4 = st.columns(4)
        with _c1:
            _cno = st.text_input("رقم العقد (Primary Key):*", key="_hc_no").strip()
            _cli = st.text_input("اسم العميل:*", key="_hc_cli").strip()
            _phn = st.text_input("رقم الجوال:", key="_hc_phn").strip()
            _adr = st.text_input("العنوان / الحي:", key="_hc_adr").strip()
        with _c2:
            _br = st.selectbox("الفرع / المنطقة:", _branches, key="_hc_br")
            _rep = st.selectbox("مندوب الموقع:", _reps, key="_hc_rep")
            _dt = st.date_input("تاريخ التوقيع / الاستلام:", datetime.today(), key="_hc_dt").strftime("%Y-%m-%d")
            _dur = st.number_input("مدة التنفيذ (أيام):", 1, 730, 90, key="_hc_dur")
        with _c3:
            _flr = st.number_input("عدد الوقفات:", 1, 100, 4, key="_hc_flr")
            _cap = st.text_input("الحمولة (كجم):", "480", key="_hc_cap").strip()
            _mch = st.text_input("نوع الماكينة:", key="_hc_mch").strip()
            _dfin = st.text_input("تشطيب الأبواب:", key="_hc_dfin").strip()
        with _c4:
            _shf = st.text_input("مقاس البئر:", key="_hc_shf").strip()
            _dsz = st.text_input("مقاس الباب:", key="_hc_dsz").strip()
            _avb = st.text_input("مانع اهتزاز:", key="_hc_avb").strip()
            _amt = st.number_input("قيمة العقد (ريال):", 0.0, step=1000.0, key="_hc_amt")
        _not = st.text_input("ملاحظات ومواصفات إضافية:", key="_hc_not").strip()

        if st.button("💾 حفظ العقد وربطه بجميع شاشات المنظومة", type="primary", use_container_width=True, key="_btn_save_hc"):
            if not _cno or not _cli:
                st.error("⚠️ رقم العقد واسم العميل حقول إلزامية.")
            elif not get_df("SELECT id FROM contracts WHERE contract_no = ?", (_cno,)).empty:
                st.error(f"⛔ رقم العقد ({_cno}) مسجل مسبقاً في النظام!")
            else:
                run_query("""INSERT INTO contracts (
                    contract_no, client_name, phone, address, branch, sales_rep, received_date, duration_days,
                    floors, capacity, machine_type, door_finish, shaft_size, door_size, anti_vibration, amount, current_stage, notes
                ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,'سكة',?)""",
                (_cno, _cli, _phn, _adr, _br, _rep, _dt, _dur, _flr, _cap, _mch, _dfin, _shf, _dsz, _avb, _amt, _not))
                st.success(f"✅ تم تسجيل العقد ({_cno}) للعميل ({_cli}) وربطه تلقائياً بمرحلة (سكة) وبجميع الشاشات!")
                st.rerun()

    with _t2:
        if not _all_c.empty:
            _q = st.text_input("🔍 ابحث برقم العقد أو اسم العميل:", key="_hq_s").strip()
            _filt = _all_c[_all_c["contract_no"].astype(str).str.contains(_q, na=False) | _all_c["client_name"].astype(str).str.contains(_q, na=False)] if _q else _all_c
            if not _filt.empty:
                _sel = st.selectbox("اختر العقد لعرض بطاقته الشاملة وتعديله:", _filt["contract_no"].tolist(), key="_hsel_c")
                _r = _all_c[_all_c["contract_no"] == _sel].iloc[0]

                st.info(f"📋 **بطاقة العقد ({_sel})** | العميل: **{_r['client_name']}** | الفرع: **{_r['branch']}** | المندوب: **{_r['sales_rep']}** | المرحلة الحالية: **{_r['current_stage']}**")
                _ec1, _ec2, _ec3, _ec4 = st.columns(4)
                with _ec1:
                    _u_cli = st.text_input("اسم العميل:", str(_r["client_name"] or ""), key="_hu1")
                    _u_phn = st.text_input("الجوال:", str(_r.get("phone","") or ""), key="_hu2")
                with _ec2:
                    _u_adr = st.text_input("العنوان:", str(_r.get("address","") or ""), key="_hu3")
                    _u_flr = st.number_input("الوقفات:", 1, 100, int(_r.get("floors") or 4), key="_hu4")
                with _ec3:
                    _u_mch = st.text_input("الماكينة:", str(_r.get("machine_type","") or ""), key="_hu5")
                    _u_df = st.text_input("تشطيب الأبواب:", str(_r.get("door_finish","") or ""), key="_hu6")
                with _ec4:
                    _cs = _r["current_stage"] if _r["current_stage"] in _stages else "سكة"
                    _u_stg = st.selectbox("المرحلة الحالية:", _stages, index=_stages.index(_cs), key="_hu7")
                    _u_amt = st.number_input("المبلغ:", 0.0, step=1000.0, value=float(_r.get("amount") or 0.0), key="_hu8")

                if st.button("💾 حفظ تعديلات العقد", type="primary", key="_btn_upd_hc"):
                    run_query("UPDATE contracts SET client_name=?, phone=?, address=?, floors=?, machine_type=?, door_finish=?, current_stage=?, amount=? WHERE contract_no=?",
                              (_u_cli, _u_phn, _u_adr, _u_flr, _u_mch, _u_df, _u_stg, _u_amt, _sel))
                    st.success("✅ تم تحديث بيانات العقد!"); st.rerun()

                st.divider()
                _sub1, _sub2, _sub3 = st.columns(3)
                with _sub1:
                    st.write("🗄️ **سجل المراحل المنجزة:**")
                    st.dataframe(get_df("SELECT completed_stage AS المرحلة, completed_date AS التاريخ, notes AS ملاحظات FROM stage_history WHERE contract_no = ?", (_sel,)), use_container_width=True, hide_index=True)
                with _sub2:
                    st.write("👷 **الفنيون الذين عملوا بالموقع:**")
                    st.dataframe(get_df("SELECT tech_name AS الفني, work_stage AS المرحلة, start_date AS النزول, end_date AS الاستلام FROM tech_assignments WHERE contract_no = ?", (_sel,)), use_container_width=True, hide_index=True)
                with _sub3:
                    st.write("📦 **النواقص المصروفة للموقع:**")
                    st.dataframe(get_df("SELECT req_date AS التاريخ, item_name AS الصنف, quantity AS العدد, target_dept AS الجهة FROM requests WHERE site_number = ?", (_sel,)), use_container_width=True, hide_index=True)

    with _t3:
        if not _all_c.empty:
            _act_c = _all_c[_all_c["current_stage"] != "منتهي ومسلم للصيانة"]
            if not _act_c.empty:
                st.subheader("✅ اعتماد انتهاء المرحلة الحالية وأرشفتها ونقل العقد للتالية")
                _m_opts = {f"{r['contract_no']} — {r['client_name']} (الحالية: {r['current_stage']})": r["contract_no"] for _, r in _act_c.iterrows()}
                _m_sel = _m_opts[st.selectbox("اختر العقد:", list(_m_opts.keys()), key="_t3_sel_c")]
                _m_row = _act_c[_act_c["contract_no"] == _m_sel].iloc[0]
                _cur_s = _m_row["current_stage"] if _m_row["current_stage"] in _stages else "سكة"
                _nxt_s = _stages[_stages.index(_cur_s) + 1] if _stages.index(_cur_s) + 1 < len(_stages) else "منتهي ومسلم للصيانة"

                _mc1, _mc2, _mc3 = st.columns([1.5, 2.5, 1.5])
                with _mc1: _m_dt = st.date_input("تاريخ انتهاء المرحلة:", datetime.today(), key="_t3_dt").strftime("%Y-%m-%d")
                with _mc2: _m_nt = st.text_input("ملاحظات الإنجاز / الفني المنفذ:", key="_t3_nt")
                with _mc3:
                    st.markdown("<br>", unsafe_allow_html=True)
                    if st.button(f"🏁 إنهاء [{_cur_s}] ⬅️ [{_nxt_s}]", type="primary", use_container_width=True, key="_t3_btn_mv"):
                        run_query("INSERT INTO stage_history (contract_no, client_name, completed_stage, next_stage, completed_date, notes) VALUES (?,?,?,?,?,?)",
                                  (_m_sel, _m_row["client_name"], _cur_s, _nxt_s, _m_dt, _m_nt))
                        run_query("UPDATE contracts SET current_stage = ? WHERE contract_no = ?", (_nxt_s, _m_sel))
                        st.success(f"✅ تم أرشفة انتهاء [{_cur_s}] ونقل العقد ({_m_sel}) إلى [{_nxt_s}]!"); st.rerun()

            st.divider()
            with st.expander("⚡ نقل جماعي سريع لعدة عقود دفعة واحدة (تحديد متعدد)", expanded=False):
                _b_rep = st.selectbox("تصفية بالمندوب لتسهيل الفرز:", ["الكل"] + sorted(_all_c["sales_rep"].dropna().unique().tolist()), key="_blk_rep")
                _b_df = _all_c if _b_rep == "الكل" else _all_c[_all_c["sales_rep"] == _b_rep]
                _b_sel = st.multiselect("اختر أرقام العقود المراد نقلها معاً:", _b_df["contract_no"].tolist(), format_func=lambda x: f"{x} — {_b_df[_b_df['contract_no']==x].iloc[0]['client_name']} ({_b_df[_b_df['contract_no']==x].iloc[0]['current_stage']})", key="_blk_cns")
                _b_nstg = st.selectbox("انقل العقود المختارة إلى مرحلة:", _stages, key="_blk_nstg")
                if st.button("🚀 تنفيذ النقل الجماعي للعقود المحددة", type="primary", key="_blk_btn") and _b_sel:
                    for _cn_item in _b_sel:
                        run_query("UPDATE contracts SET current_stage = ? WHERE contract_no = ?", (_b_nstg, _cn_item))
                    st.success(f"✅ تم نقل ({len(_b_sel)}) عقد إلى مرحلة [{_b_nstg}] بنجاح!"); st.rerun()
            _f_stg3 = st.selectbox("🔍 تصفية الجدول والطباعة حسب المرحلة:", ["الكل"] + _stages, key="_t3_fstg")
            _disp3 = _all_c if _f_stg3 == "الكل" else _all_c[_all_c["current_stage"] == _f_stg3]
            st.dataframe(_disp3[["contract_no", "client_name", "phone", "branch", "sales_rep", "floors", "capacity", "machine_type", "current_stage", "received_date"]], use_container_width=True, hide_index=True)

            if not _disp3.empty:
                _pbuf3 = io.BytesIO()
                _pdoc3 = SimpleDocTemplate(_pbuf3, pagesize=A4, rightMargin=20, leftMargin=20, topMargin=20, bottomMargin=20)
                _fp3 = "arial.ttf" if os.path.exists("arial.ttf") else "arial.ttf"
                pdfmetrics.registerFont(TTFont("ArT3F", _fp3))
                _td3 = [[ar_txt(h) for h in ["الاستلام", "المرحلة", "الماكينة", "الوقفات", "المندوب", "الفرع", "العميل", "رقم العقد"]]]
                for _, _r3 in _disp3.iterrows():
                    _td3.append([str(_r3["received_date"])[:10], ar_txt(_r3["current_stage"]), ar_txt(str(_r3.get("machine_type",""))), str(_r3.get("floors","")), ar_txt(str(_r3["sales_rep"])), ar_txt(str(_r3["branch"])), ar_txt(str(_r3["client_name"])[:18]), str(_r3["contract_no"])])
                _tb3 = Table(_td3, colWidths=[65, 80, 65, 45, 70, 60, 120, 55], repeatRows=1)
                _tb3.setStyle(TableStyle([("FONTNAME",(0,0),(-1,-1),"ArT3F"),("FONTSIZE",(0,0),(-1,-1),8),("ALIGN",(0,0),(-1,-1),"CENTER"),("GRID",(0,0),(-1,-1),0.7,colors.black),("BACKGROUND",(0,0),(-1,0),colors.HexColor("#f8cba6"))]))
                _pdoc3.build([Paragraph(ar_txt(f"شركة شتيجن للمصاعد — كشف العقود والمراحل ({_f_stg3})"), ParagraphStyle("T3", fontName="ArT3F", fontSize=12, alignment=1)), Spacer(1, 10), _tb3])
                _pbuf3.seek(0)
                st.download_button(f"📕 تحميل كشف العقود والمراحل ({_f_stg3}) PDF", _pbuf3.getvalue(), f"كشف_العقود_{_f_stg3}.pdf", "application/pdf", type="primary")

            st.divider()
            st.subheader("🗄️ أرشيف المراحل المنجزة (للرجوع إليها)")
            st.dataframe(get_df("SELECT id AS م, contract_no AS 'رقم العقد', client_name AS العميل, completed_stage AS 'المرحلة المنتهية', next_stage AS 'المرحلة التالية', completed_date AS 'تاريخ الانتهاء', notes AS ملاحظات FROM stage_history ORDER BY id DESC"), use_container_width=True, hide_index=True)

    with _t4:
        _up = st.file_uploader("اختر ملف الإكسل (.xlsx / .xlsm):", type=["xlsx", "xlsm", "xls"], key="_h_up_xl")
        if _up:
            _xl_pwd = st.text_input("🔑 كلمة مرور ملف الإكسل (اتركه فارغاً إذا لم يكن محمياً):", type="password", key="_xl_pwd")
            import msoffcrypto, io
            _f_stream = _up
            if _xl_pwd:
                _dec = io.BytesIO(); _up.seek(0); _ms = msoffcrypto.OfficeFile(_up); _ms.load_key(password=_xl_pwd); _ms.decrypt(_dec); _dec.seek(0); _f_stream = _dec
            _xl = pd.ExcelFile(_f_stream, engine="openpyxl")
            _sh = st.selectbox("اختر الورقة:", _xl.sheet_names, key="_h_sh_xl")
            _dfx = pd.read_excel(_f_stream, engine="openpyxl", sheet_name=_sh).fillna("")
            _dfx.columns = [str(c).strip() for c in _dfx.columns]
            st.info(f"📊 إجمالي الصفوف المقروءة في هذه الورقة: {len(_dfx)} صف"); st.dataframe(_dfx, use_container_width=True)
            if st.button("🚀 استيراد جميع العقود وربطها", type="primary", key="_btn_h_imp"):
                _cnt = 0
                for _, _xr in _dfx.iterrows():
                    _xcn = str(_xr.get("رقم العقد", "")).strip().replace(".0", "")
                    if _xcn and _xcn not in ["nan", "رقم العقد"] and get_df("SELECT id FROM contracts WHERE contract_no = ?", (_xcn,)).empty:
                        _xsr = str(_xr.get("الحاله", _xr.get("الحالة", "سكة"))).strip()
                        _xsf = _smap.get(_xsr, _xsr if _xsr in _stages else "سكة")
                        run_query("INSERT INTO contracts (contract_no, client_name, sales_rep, branch, address, phone, door_finish, floors, machine_type, shaft_size, door_size, extra_specs, duration_days, warranty, capacity, amount, anti_vibration, current_stage, received_date) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)", (_xcn, str(_xr.get("الاسم","")), str(_xr.get("مندوب","")), str(_xr.get("المنطقة","الرياض")), str(_xr.get("العنوان","")), str(_xr.get("الهاتف", _xr.get("التليفون",""))).replace(".0",""), str(_xr.get("تشطيب الابواب","")), int(re.search(r"\d+", str(_xr.get("عدد الوقفات","4"))).group()) if re.search(r"\d+", str(_xr.get("عدد الوقفات","4"))) else 4, str(_xr.get("نوع المصعد", _xr.get("نوع الماكينة",""))), str(_xr.get("مقاسات البئر","")), str(_xr.get("مقاس الباب","")), str(_xr.get("اضافي","")), int(float(_xr.get("المده",90) or 90)), str(_xr.get("الضمان","")), str(_xr.get("حموله","")), float(_xr.get("السعر",0) or 0), str(_xr.get("مانع اهتزاز","")), _xsf, datetime.today().strftime("%Y-%m-%d")))
                st.success(f"✅ تم استيراد وربط {_cnt} عقد بنجاح!"); st.rerun()
