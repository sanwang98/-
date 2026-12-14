# -*- coding: utf-8 -*-
# ============================================================
# OZON 智选 ERP V6.0
# 新店无 Seller API 全链路智能运营系统
#
# 商业级 SaaS 驾驶舱
# 影刀无表头 Excel 智能读取
# 自动利润测算 / SQLite 本地数据库
# GoogleTranslator 中俄双向翻译
# Ozon 批量上架草稿 / 官方模板填充
#
# 启动：python -m streamlit run app.py
# ============================================================

import io
import re
import csv
import json
import math
import html
import sqlite3
import hashlib
import unicodedata
import urllib.request
import xml.etree.ElementTree as ET

from pathlib import Path
from datetime import datetime, date, timedelta
from contextlib import contextmanager
from urllib.parse import urlsplit

import pandas as pd
import streamlit as st
import plotly.express as px
import plotly.graph_objects as go

from streamlit_option_menu import option_menu
from deep_translator import GoogleTranslator
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


# ============================================================
# 01. 系统配置
# ============================================================

st.set_page_config(
    page_title="Ozon 智选 ERP V6.0",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

BASE_DIR = Path(__file__).resolve().parent
DB_FILE = BASE_DIR / "ozon_erp.db"
AUTO_FILE = BASE_DIR / "ozon_auto_data.csv"

BLUE = "#3478F6"
DARK_BLUE = "#005BFF"
GREEN = "#18B982"
RED = "#F25555"
ORANGE = "#F5A623"
PURPLE = "#8B72F6"
TEXT = "#24344D"
MUTED = "#8492A6"
BG = "#F2F5F9"

EXCEL_MIME = (
    "application/vnd.openxmlformats-officedocument."
    "spreadsheetml.sheet"
)


# ============================================================
# 02. 商业级 SaaS ERP 全局视觉
# ============================================================

st.markdown("""
<style>

.stApp {
    background: #F2F5F9;
    color: #24344D;
}

[data-testid="stHeader"] {
    background: transparent;
}

[data-testid="stDecoration"] {
    display: none;
}

[data-testid="stToolbar"] {
    visibility: hidden;
}

#MainMenu, footer {
    visibility: hidden;
}

.block-container {
    max-width: 100%;
    padding: 1.6rem 1.7rem 2rem 1.7rem;
}

[data-testid="stSidebar"] {
    background: linear-gradient(
        180deg,
        #E8EEF9 0%,
        #FFFFFF 100%
    );
    border-right: 1px solid #E3E9F2;
}

[data-testid="stSidebar"] > div {
    background: transparent;
}

[data-testid="stSidebar"] [data-testid="stVerticalBlock"] {
    gap: 0.65rem;
}

[data-testid="stVerticalBlockBorderWrapper"],
div[data-testid="stVerticalBlock"][style*="border"] {
    background-color: #FFFFFF;
    border-radius: 12px;
    border-color: #E9EEF5;
    box-shadow: 0 2px 8px rgba(0,0,0,0.04);
}

[data-testid="stMetric"] {
    background: #FFFFFF;
    border-radius: 12px;
    padding: 10px;
}

[data-testid="stMetricValue"] {
    color: #24344D;
    font-size: 27px;
    font-weight: 750;
}

[data-testid="stMetricLabel"] {
    color: #8492A6;
    font-size: 13px;
}

[data-testid="stDataFrame"] {
    border-radius: 10px;
    background: #FFFFFF;
}

.stButton > button,
.stDownloadButton > button {
    border-radius: 8px;
    min-height: 40px;
    font-weight: 600;
}

.stButton > button[kind="primary"] {
    background: #3478F6;
    border: 1px solid #3478F6;
    color: #FFFFFF;
}

h1, h2, h3, h4 {
    color: #24344D;
}

.erp-brand {
    display: flex;
    align-items: center;
    gap: 12px;
    margin: 8px 0 20px 0;
}

.brand-icon {
    width: 42px;
    height: 42px;
    border-radius: 11px;
    background: linear-gradient(135deg,#005BFF,#659BFF);
    color: white;
    font-size: 19px;
    font-weight: 800;
    display: flex;
    align-items: center;
    justify-content: center;
}

.brand-name {
    font-size: 19px;
    color: #24344D;
    font-weight: 750;
}

.brand-desc {
    font-size: 11px;
    color: #8492A6;
}

.page-title {
    font-size: 27px;
    font-weight: 750;
    color: #24344D;
    margin-bottom: 3px;
}

.page-subtitle {
    font-size: 13px;
    color: #8492A6;
    margin-bottom: 18px;
}

.card-title {
    font-size: 15px;
    font-weight: 700;
    margin-bottom: 12px;
    color: #24344D;
}

.kpi-label {
    font-size: 12px;
    color: #8492A6;
    white-space: nowrap;
}

.kpi-value {
    font-size: 27px;
    font-weight: 800;
    color: #24344D;
    margin: 7px 0;
    line-height: 1.3;
}

.delta-up {
    display: inline-block;
    background: #E9F9F2;
    color: #18A873;
    border-radius: 5px;
    padding: 2px 6px;
    font-size: 11px;
}

.delta-down {
    display: inline-block;
    background: #FFF0F0;
    color: #F25555;
    border-radius: 5px;
    padding: 2px 6px;
    font-size: 11px;
}

.delta-neutral {
    display: inline-block;
    background: #F2F5F9;
    color: #8492A6;
    border-radius: 5px;
    padding: 2px 6px;
    font-size: 11px;
}

.progress-track {
    height: 7px;
    border-radius: 10px;
    background: #EDF2FA;
    overflow: hidden;
    margin: 5px 0 14px 0;
}

.progress-fill {
    height: 7px;
    border-radius: 10px;
    background: linear-gradient(90deg,#3478F6,#72A5FF);
}

.progress-label {
    display: flex;
    justify-content: space-between;
    font-size: 12px;
    gap: 8px;
    color: #42526A;
}

.alert-item {
    display: flex;
    align-items: center;
    gap: 9px;
    padding: 11px 0;
    border-bottom: 1px solid #F0F3F8;
    font-size: 13px;
}

.status-dot {
    width: 8px;
    height: 8px;
    border-radius: 50%;
    flex-shrink: 0;
}

.kanban-head {
    font-size: 12px;
    font-weight: 700;
    background: #EAF0FB;
    padding: 10px 7px;
    border-radius: 8px;
    margin-bottom: 8px;
    text-align: center;
}

.kanban-item {
    background: #F7F9FD;
    border: 1px solid #E8EDF5;
    border-radius: 8px;
    padding: 9px;
    margin-bottom: 7px;
    font-size: 12px;
    overflow-wrap: anywhere;
}

.erp-status {
    background: #EAF8F0;
    color: #169B68;
    border-radius: 9px;
    padding: 13px;
    font-size: 12px;
    margin-top: 18px;
}

.event-table {
    width: 100%;
    border-collapse: collapse;
    font-size: 12px;
}

.event-table td,
.event-table th {
    border-bottom: 1px solid #EDF1F6;
    padding: 11px 7px;
    text-align: left;
}

.event-table th {
    background: #F6F8FB;
    color: #8492A6;
}

.tag-green,
.tag-blue,
.tag-orange {
    padding: 3px 7px;
    border-radius: 5px;
    white-space: nowrap;
    font-size: 11px;
}

.tag-green {
    background: #E8F8F0;
    color: #18A873;
}

.tag-blue {
    background: #EAF1FF;
    color: #3478F6;
}

.tag-orange {
    background: #FFF5E5;
    color: #D99522;
}

</style>
""", unsafe_allow_html=True)


# ============================================================
# 03. SQLite 数据库
# 兼容之前V3.5、V3.6、V3.7数据库
# ============================================================

@contextmanager
def db():
    conn = sqlite3.connect(str(DB_FILE), timeout=15)

    try:
        yield conn
        conn.commit()

    except Exception:
        conn.rollback()
        raise

    finally:
        conn.close()


def init_db():

    with db() as conn:

        conn.executescript("""
        CREATE TABLE IF NOT EXISTS listing_pool (
            product_id TEXT PRIMARY KEY,
            payload TEXT NOT NULL,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at TEXT DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS imported_reports (
            report_name TEXT PRIMARY KEY,
            payload TEXT NOT NULL,
            updated_at TEXT DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS dashboard_history (
            day TEXT PRIMARY KEY,
            payload TEXT NOT NULL
        );

        CREATE TABLE IF NOT EXISTS operation_events (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            event_time TEXT NOT NULL,
            event_name TEXT NOT NULL,
            event_status TEXT NOT NULL
        );

        CREATE TABLE IF NOT EXISTS customer_tasks (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            message TEXT NOT NULL,
            translation TEXT DEFAULT '',
            reply TEXT DEFAULT '',
            status TEXT DEFAULT '待处理',
            created_at TEXT NOT NULL
        );
        """)


def records(df):
    return json.loads(
        df.to_json(
            orient="records",
            force_ascii=False,
            date_format="iso"
        )
    )


def save_report(name, df):

    payload = df.to_json(
        orient="records",
        force_ascii=False,
        date_format="iso"
    )

    with db() as conn:

        conn.execute("""
            INSERT INTO imported_reports
            (report_name, payload)
            VALUES (?, ?)

            ON CONFLICT(report_name)
            DO UPDATE SET
                payload = excluded.payload,
                updated_at = CURRENT_TIMESTAMP
        """, (name, payload))


def load_report(name):

    with db() as conn:

        row = conn.execute("""
            SELECT payload
            FROM imported_reports
            WHERE report_name = ?
        """, (name,)).fetchone()

    if row is None:
        return pd.DataFrame()

    return pd.DataFrame(json.loads(row[0]))


def add_event(name, status="完成"):

    with db() as conn:

        conn.execute("""
            INSERT INTO operation_events
            (event_time, event_name, event_status)
            VALUES (?, ?, ?)
        """, (
            datetime.now().strftime("%Y-%m-%d %H:%M"),
            name,
            status
        ))


def load_events():

    with db() as conn:

        return pd.read_sql_query("""
            SELECT
                event_time AS 时间,
                event_name AS 运营动态,
                event_status AS 状态
            FROM operation_events
            ORDER BY id DESC
            LIMIT 8
        """, conn)


def pending_messages():

    with db() as conn:

        return int(conn.execute("""
            SELECT COUNT(*)
            FROM customer_tasks
            WHERE status = '待处理'
        """).fetchone()[0])


def save_customer_task(message, translation, reply):

    with db() as conn:

        conn.execute("""
            INSERT INTO customer_tasks
            (message, translation, reply, created_at)
            VALUES (?, ?, ?, ?)
        """, (
            message,
            translation,
            reply,
            datetime.now().isoformat(timespec="minutes")
        ))


def load_customer_tasks():

    with db() as conn:

        return pd.read_sql_query("""
            SELECT
                id,
                message AS 买家消息,
                translation AS 中文翻译,
                reply AS 俄语回复,
                status AS 状态,
                created_at AS 创建时间
            FROM customer_tasks
            ORDER BY id DESC
        """, conn)


try:
    init_db()

except Exception as error:
    st.warning(f"数据库初始化失败：{error}")
    st.stop()


# ============================================================
# 04. 会话初始化
# ============================================================

DEFAULT_STATE = {
    "revision": 0,
    "pool_revision": 0,
    "flash": "",
    "raw_data": None,
    "source_name": "",
    "initialized": False,
    "buyer_translation": "",
    "reply_translation": "",
    "fx_rate": 13.5,
    "fx_source": "手动测算汇率",
    "fx_date": "",
    "generated_export": None,
    "import_mapping": {},
    "import_header": None
}

for key, value in DEFAULT_STATE.items():

    if key not in st.session_state:
        st.session_state[key] = value


def refresh(message):

    st.session_state.flash = message
    st.rerun()


def page_header(title, subtitle):

    st.markdown(
        f"""
        <div class="page-title">{html.escape(title)}</div>
        <div class="page-subtitle">
            {html.escape(subtitle)}
        </div>
        """,
        unsafe_allow_html=True
    )

    if st.session_state.flash:

        st.success(st.session_state.flash)
        st.session_state.flash = ""


def card_title(title):

    st.markdown(
        f'<div class="card-title">{html.escape(title)}</div>',
        unsafe_allow_html=True
    )


# ============================================================
# 05. 卢布汇率更新
# 俄罗斯央行公开日度汇率，不需要API Key
# ============================================================

@st.cache_data(ttl=3600, show_spinner=False)
def fetch_cbr_rate():

    url = "https://www.cbr.ru/scripts/XML_daily.asp"

    request = urllib.request.Request(
        url,
        headers={"User-Agent": "OzonERP/6.0"}
    )

    with urllib.request.urlopen(
        request,
        timeout=8
    ) as response:

        root = ET.fromstring(response.read())

    for item in root.findall("Valute"):

        if item.findtext("CharCode") == "CNY":

            nominal = float(
                item.findtext("Nominal")
            )

            value = float(
                item.findtext("Value").replace(",", ".")
            )

            rate = value / nominal

            if not math.isfinite(rate) or rate <= 0:
                raise ValueError("汇率数据无效")

            return rate, root.attrib.get("Date", "")

    raise ValueError("未找到人民币汇率")


def mark_manual_fx():

    st.session_state.fx_source = "手动测算汇率"
    st.session_state.fx_date = ""


# ============================================================
# 06. 左侧导航栏与财务参数
# ============================================================

PAGES = [
    "数据驾驶舱",
    "影刀抓数与智能选品",
    "自动译俄语上架",
    "店铺诊断与促单",
    "双语客服与评价"
]

with st.sidebar:

    st.markdown("""
    <div class="erp-brand">
        <div class="brand-icon">OZ</div>
        <div>
            <div class="brand-name">Ozon 智选 ERP</div>
            <div class="brand-desc">
                SMART BUSINESS SYSTEM V6.0
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    page = option_menu(
        menu_title=None,
        options=PAGES,
        icons=[
            "speedometer2",
            "database",
            "translate",
            "graph-up-arrow",
            "chat-dots"
        ],
        default_index=0,
        key="erp_navigation",
        styles={
            "container": {
                "padding": "0px",
                "background-color": "transparent"
            },
            "icon": {
                "font-size": "17px"
            },
            "nav-link": {
                "font-size": "14px",
                "text-align": "left",
                "padding": "13px 12px",
                "margin": "4px 0px",
                "border-radius": "24px",
                "--hover-color": "#DCE8FD"
            },
            "nav-link-selected": {
                "background-color": "#3478F6",
                "color": "#FFFFFF",
                "font-weight": "600",
                "border-radius": "24px"
            }
        }
    )

    st.divider()

    with st.expander("财务核算参数", expanded=True):

        if st.button(
            "更新央行公布汇率",
            use_container_width=True
        ):

            try:

                rate, rate_date = fetch_cbr_rate()

                st.session_state.fx_rate = float(
                    round(rate, 4)
                )

                st.session_state.fx_source = "俄罗斯央行"
                st.session_state.fx_date = rate_date

            except Exception:

                st.warning(
                    "联网汇率更新失败，继续使用原有汇率。"
                )

        exchange_rate = st.number_input(
            "人民币兑卢布汇率",
            min_value=0.01,
            step=0.1,
            format="%.4f",
            key="fx_rate",
            on_change=mark_manual_fx
        )

        st.caption(
            st.session_state.fx_source
            + " "
            + st.session_state.fx_date
        )

        commission = st.slider(
            "Ozon平台佣金率（%）",
            0.0, 60.0, 15.0, 0.5
        )

        withdrawal = st.slider(
            "提现及汇损率（%）",
            0.0, 20.0, 2.0, 0.5
        )

        first_fee = st.slider(
            "物流基础费（元）",
            0.0, 200.0, 15.0, 1.0
        )

        extra_fee = st.slider(
            "每100g续重费（元）",
            0.0, 50.0, 3.0, 0.5
        )

        other_fee = st.number_input(
            "其他单件成本（元）",
            min_value=0.0,
            value=0.0
        )

    with st.expander("智能估算参数"):

        cost_ratio = st.slider(
            "预估采购成本比例（%）",
            0, 100, 35
        )

        default_weight = st.number_input(
            "默认重量（g）",
            min_value=1,
            value=400,
            step=50
        )

        default_sales = st.number_input(
            "默认月销量",
            min_value=0,
            value=300
        )

        default_reviews = st.number_input(
            "默认评论数",
            min_value=0,
            value=50
        )

    with st.expander("选品与自动定价"):

        min_profit = st.number_input(
            "最低单件净利润（元）",
            value=15.0
        )

        min_margin = st.slider(
            "最低净利率（%）",
            0, 80, 20
        )

        min_sales = st.number_input(
            "最低月销量",
            min_value=0,
            value=100
        )

        max_reviews = st.number_input(
            "最高评论数",
            min_value=0,
            value=500
        )

        target_margin = st.slider(
            "目标净利率（%）",
            0, 80, 25
        )

        discount_rate = st.slider(
            "计划活动折扣（%）",
            0, 70, 15
        )

        allow_estimates = st.checkbox(
            "允许估算商品参与筛选",
            value=True
        )

    with st.expander("店铺诊断标准"):

        exposure_target = st.number_input(
            "报表周期最低曝光量",
            min_value=1,
            value=1000
        )

        ctr_target = st.number_input(
            "目标点击率（%）",
            min_value=0.1,
            max_value=100.0,
            value=1.5
        )

        cvr_target = st.number_input(
            "目标订单转化率（%）",
            min_value=0.1,
            max_value=100.0,
            value=2.0
        )

        click_sample = st.number_input(
            "最低转化诊断点击样本",
            min_value=1,
            value=30
        )

    st.markdown("""
        <div class="erp-status">
            ● 新店免API模式 · 运行中
            <br>SQLite 本地数据库
            <br>Ozon 智选 ERP V6.0
        </div>
    """, unsafe_allow_html=True)

    st.caption(
        "平台费率及默认销量为可调整测算参数。"
        "翻译和汇率更新需要联网。"
    )


# ============================================================
# 07. 公共数据清洗工具
# ============================================================

def txt(value):

    if value is None or pd.isna(value):
        return ""

    return str(value).strip()


def norm(value):

    return unicodedata.normalize(
        "NFKC",
        txt(value)
    ).strip()


def header_key(value):

    return re.sub(
        r"[\s_\-(),.，。:/]+",
        "",
        norm(value).casefold()
    )


URL_RE = re.compile(
    r'https?://[^\s<>"\'，。；]+',
    re.IGNORECASE
)


def get_url(value):

    urls = URL_RE.findall(txt(value))

    if not urls:
        return ""

    products = [
        u for u in urls
        if "/product/" in u.lower()
    ]

    return (
        products[0] if products else urls[0]
    ).rstrip(".,;)]}")


def valid_url(value):

    try:

        u = urlsplit(txt(value))

        return (
            u.scheme in ("http", "https")
            and bool(u.hostname)
        )

    except ValueError:

        return False


def has_ruble(value):

    return bool(re.search(
        r"₽|RUB|руб\.?",
        norm(value),
        re.IGNORECASE
    ))


def number(value):

    if isinstance(value, bool):
        return math.nan

    s = norm(value)

    if not s or get_url(s):
        return math.nan

    s = re.sub(
        r"(?i)^(₽|RUB|CNY|¥|￥)\s*",
        "",
        s
    )

    s = re.sub(
        r"(?i)\s*(₽|RUB|CNY|руб\.?|¥|￥|元|克|件|条|g|г)$",
        "",
        s
    )

    s = re.sub(r"\s+", "", s)

    if re.fullmatch(
        r"[+-]?\d{1,3}(\.\d{3})+,\d+",
        s
    ):

        s = s.replace(".", "").replace(",", ".")

    elif re.fullmatch(
        r"[+-]?\d{1,3}(,\d{3})+(\.\d+)?",
        s
    ):

        s = s.replace(",", "")

    elif re.fullmatch(
        r"[+-]?\d+,\d{1,2}",
        s
    ):

        s = s.replace(",", ".")

    if not re.fullmatch(
        r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)",
        s
    ):

        return math.nan

    try:

        n = float(s)

        return n if math.isfinite(n) else math.nan

    except (ValueError, TypeError):

        return math.nan


def price_number(value):

    s = norm(value)

    if has_ruble(s):

        grouped = re.sub(
            r"(?i)(₽|RUB|руб\.?)",
            "",
            s
        ).strip()

        if re.fullmatch(
            r"\d{1,3}(\.\d{3})+",
            grouped
        ):

            return float(grouped.replace(".", ""))

    direct = number(value)

    if math.isfinite(direct) and direct > 0:
        return direct

    if not has_ruble(s):
        return math.nan

    token = (
        r"\d{1,3}(?:[ \u00a0\u202f.,]\d{3})+"
        r"(?:[.,]\d{1,2})?"
        r"|\d+(?:[.,]\d{1,2})?"
    )

    pattern = (
        rf"({token})\s*(?:₽|RUB|руб\.?)"
        rf"|(?:₽|RUB|руб\.?)\s*({token})"
    )

    for match in re.finditer(
        pattern,
        s,
        re.IGNORECASE
    ):

        candidate = match.group(1) or match.group(2)

        if re.fullmatch(
            r"\d{1,3}(\.\d{3})+",
            candidate
        ):

            candidate = candidate.replace(".", "")

        n = number(candidate)

        if math.isfinite(n) and n > 0:
            return n

    return math.nan


def weight_number(value):

    s = norm(value)

    if re.search(r"(?i)(kg|кг|千克|公斤)$", s):

        n = number(re.sub(
            r"(?i)(kg|кг|千克|公斤)$",
            "",
            s
        ))

        return n * 1000

    return number(value)


def count_number(value):

    s = norm(value).casefold()

    match = re.fullmatch(
        r"(\d+(?:[.,]\d+)?)\s*(k|тыс\.?|万)",
        s
    )

    if match:

        multiplier = (
            10000 if match.group(2) == "万" else 1000
        )

        return round(
            float(match.group(1).replace(",", "."))
            * multiplier
        )

    s = re.sub(
        r"\s*(отзывов|отзыва|отзыв|шт\.?)$",
        "",
        s
    )

    return number(s)


def ratio(a, b):

    return a / b * 100 if b > 0 else 0.0


def digest(value):

    return hashlib.sha256(
        str(value).encode("utf-8")
    ).hexdigest()[:20]


# ============================================================
# 08. 影刀原始Excel / CSV 读取引擎
# 核心：header=None
# ============================================================

def clean_matrix(df):

    if df.empty:
        return pd.DataFrame()

    result = df.copy()

    result = result.loc[
        result.apply(
            lambda row: any(txt(v) for v in row),
            axis=1
        )
    ]

    columns = [
        col for col in result.columns
        if result[col].map(lambda x: bool(txt(x))).any()
    ]

    result = result[columns].reset_index(drop=True)

    result.columns = range(len(result.columns))

    return result


def excel_sheet_names(content, filename):

    engine = (
        "xlrd"
        if filename.lower().endswith(".xls")
        else "openpyxl"
    )

    with pd.ExcelFile(
        io.BytesIO(content),
        engine=engine
    ) as workbook:

        return workbook.sheet_names


def read_raw(
    content,
    filename,
    sheet_name=0,
    encoding="自动"
):

    suffix = Path(filename).suffix.lower()

    if suffix in (".xlsx", ".xlsm", ".xls"):

        engine = (
            "xlrd" if suffix == ".xls" else "openpyxl"
        )

        raw = pd.read_excel(
            io.BytesIO(content),
            sheet_name=sheet_name,
            engine=engine,
            header=None,
            dtype=object,
            keep_default_na=False
        )

        return clean_matrix(raw)

    codecs = (
        ["utf-8-sig", "gb18030", "cp1251"]
        if encoding == "自动"
        else [encoding]
    )

    if content.startswith((b"\xff\xfe", b"\xfe\xff")):

        codecs.insert(0, "utf-16")

    text = None

    for codec in codecs:

        try:

            candidate = content.decode(codec)

            if "\x00" not in candidate:

                text = candidate
                break

        except UnicodeError:

            continue

    if text is None:

        raise ValueError(
            "文件编码无法识别，请选择其他CSV编码。"
        )

    try:

        delimiter = csv.Sniffer().sniff(
            text[:10000],
            delimiters=",;\t|"
        ).delimiter

    except csv.Error:

        delimiter = max(
            ["\t", ";", "|", ","],
            key=lambda x: text.count(x)
        )

    rows = list(csv.reader(
        io.StringIO(text),
        delimiter=delimiter
    ))

    if not rows:
        return pd.DataFrame()

    width = max(len(row) for row in rows)

    rows = [
        row + [""] * (width - len(row))
        for row in rows
    ]

    return clean_matrix(pd.DataFrame(rows))


# ============================================================
# 09. 智能字段识别
# ============================================================

PRODUCT_FIELDS = [
    "商品名称",
    "商品编号",
    "类目",
    "卢布售价(RUB)",
    "采购成本(CNY)",
    "商品重量(g)",
    "月销量",
    "评论数",
    "商品链接",
    "中文卖点"
]

EST_FIELDS = {
    "采购成本(CNY)": "成本来源",
    "商品重量(g)": "重量来源",
    "月销量": "销量来源",
    "评论数": "评论来源"
}

SOURCES = {
    "商品名称": "名称来源",
    "卢布售价(RUB)": "售价来源",
    **EST_FIELDS
}

ALIASES = {
    "商品名称": [
        "商品标题", "名称", "标题", "产品名称",
        "name", "title", "product_name",
        "Название", "Название товара"
    ],
    "商品编号": [
        "SKU", "商品ID", "product_id",
        "Артикул", "Ozon ID"
    ],
    "类目": [
        "分类", "category", "Категория"
    ],
    "卢布售价(RUB)": [
        "价格", "售价", "现价", "折后价",
        "卢布售价", "price", "price_rub",
        "Цена", "Цена, руб.", "Цена со скидкой"
    ],
    "采购成本(CNY)": [
        "采购成本", "成本", "采购价",
        "cost", "cost_cny"
    ],
    "商品重量(g)": [
        "重量", "重量(g)", "商品重量",
        "weight", "weight_g", "Вес, г"
    ],
    "月销量": [
        "30天销量", "monthly_sales", "sales_30d"
    ],
    "评论数": [
        "评价数", "评论数量", "reviews",
        "review_count", "Отзывы"
    ],
    "商品链接": [
        "链接", "网址", "url", "href",
        "product_url", "Ссылка"
    ],
    "中文卖点": [
        "卖点", "描述", "商品描述",
        "description", "features", "Описание"
    ]
}

LOOKUP = {
    header_key(alias): field
    for field, aliases in ALIASES.items()
    for alias in [field] + aliases
}


def detect_header(raw):

    if raw.empty:
        return None

    first = raw.iloc[0].tolist()

    hits = [
        LOOKUP[header_key(x)]
        for x in first
        if header_key(x) in LOOKUP
    ]

    data_like = any(
        get_url(x) or math.isfinite(price_number(x))
        for x in first
    )

    if len(set(hits)) >= 2 and not data_like:
        return 0

    if hits and not data_like and len(raw) > 1:

        second = raw.iloc[1].tolist()

        if any(
            get_url(x) or math.isfinite(price_number(x))
            for x in second
        ):
            return 0

    values = [txt(x) for x in first if txt(x)]

    if values and all(
        re.fullmatch(
            r"(column|col|field|列|字段|unnamed)"
            r"[\s_:\-]*\d+",
            x,
            re.IGNORECASE
        )
        for x in values
    ):
        return 0

    return None


def column_stats(series):

    values = [
        txt(x) for x in series.head(200)
        if txt(x)
    ]

    if not values:

        return dict(
            numeric=0,
            ruble=0,
            url=0,
            product_url=0,
            language=0,
            length=0,
            median=0
        )

    total = len(values)

    prices = [price_number(x) for x in values]

    nums = [
        x for x in prices
        if math.isfinite(x)
    ]

    urls = [get_url(x) for x in values]

    texts = [
        x for x in values
        if re.search(r"[А-Яа-яЁё\u4e00-\u9fff]", x)
        and not get_url(x)
        and not has_ruble(x)
        and not math.isfinite(number(x))
    ]

    return {
        "numeric": len(nums) / total,
        "ruble": sum(
            has_ruble(x) and math.isfinite(n)
            for x, n in zip(values, prices)
        ) / total,
        "url": sum(bool(x) for x in urls) / total,
        "product_url": sum(
            "/product/" in x.lower()
            for x in urls
        ) / total,
        "language": len(texts) / total,
        "length": (
            sum(map(len, texts)) / len(texts)
            if texts else 0
        ),
        "median": (
            float(pd.Series(nums).median())
            if nums else 0
        )
    }


def same_price_column(data, a, b):

    x = data[a].map(price_number)
    y = data[b].map(price_number)

    valid = x.notna() & y.notna()

    if valid.sum() < max(1, len(data) * 0.6):
        return False

    return bool(
        (x[valid] - y[valid]).abs().le(0.01).all()
    )


def infer_columns(raw, mode="自动识别"):

    if raw.empty:
        return raw, {}, {}, None

    if mode == "没有表头":

        head = None

    elif mode == "第一行是表头":

        head = 0

    else:

        head = detect_header(raw)

    if head is None:

        data = raw.copy()
        headers = [""] * len(raw.columns)

    else:

        headers = raw.iloc[head].tolist()
        data = raw.iloc[head + 1:].copy()

    data = data.reset_index(drop=True)

    mapping = {}
    methods = {}

    # 已知字段优先，重复字段取第一列
    for col, name in zip(data.columns, headers):

        field = LOOKUP.get(header_key(name))

        if field and field not in mapping:

            mapping[field] = col
            methods[field] = "原表字段"

    stats = {
        col: column_stats(data[col])
        for col in data.columns
    }

    def available():

        return [
            col for col in data.columns
            if col not in mapping.values()
        ]

    # 自动识别商品URL
    if "商品链接" not in mapping:

        links = [
            col for col in available()
            if stats[col]["url"] > 0
        ]

        if links:

            best = max(
                links,
                key=lambda c:
                stats[c]["product_url"] * 5
                + stats[c]["url"]
            )

            mapping["商品链接"] = best
            methods["商品链接"] = "网址识别"

    # 自动识别卢布价格列
    if "卢布售价(RUB)" not in mapping:

        candidates = available()

        ruble_cols = [
            col for col in candidates
            if stats[col]["ruble"] > 0
        ]

        if ruble_cols:

            best = ruble_cols[0]

            # 相同价格列只保留第一列
            for col in candidates:

                if col >= best:
                    break

                if (
                    stats[col]["numeric"] >= 0.6
                    and same_price_column(data, col, best)
                ):

                    best = col
                    break

            mapping["卢布售价(RUB)"] = best
            methods["卢布售价(RUB)"] = "第一价格列识别"

        else:

            numeric_cols = [
                col for col in candidates
                if stats[col]["numeric"] >= 0.6
                and 10 <= stats[col]["median"] <= 1000000
            ]

            if numeric_cols:

                mapping["卢布售价(RUB)"] = numeric_cols[0]
                methods["卢布售价(RUB)"] = "纯数字价格推断"

    # 自动识别中文/俄语长文本名称
    if "商品名称" not in mapping:

        names = [
            col for col in available()
            if stats[col]["language"] > 0
        ]

        if names:

            best = max(
                names,
                key=lambda c:
                stats[c]["language"] * 5
                + min(stats[c]["length"], 150) / 20
            )

            mapping["商品名称"] = best
            methods["商品名称"] = "长文本推断"

    return data, mapping, methods, head


# ============================================================
# 10. 缺失字段自动补全
# ============================================================

def prepare_products(raw):

    df = raw.copy().reset_index(drop=True)

    for field in PRODUCT_FIELDS:

        if field not in df.columns:
            df[field] = ""

    for source in SOURCES.values():

        if source not in df.columns:
            df[source] = "历史数据-待核实"

    if "导入日期" not in df.columns:
        df["导入日期"] = ""

    if "导入序号" not in df.columns:
        df["导入序号"] = range(1, len(df) + 1)

    text_columns = [
        "商品名称", "商品编号",
        "类目", "中文卖点", "导入日期"
    ]

    for field in text_columns:
        df[field] = df[field].map(txt)

    df["商品链接"] = df["商品链接"].map(get_url)

    parsers = {
        "卢布售价(RUB)": price_number,
        "采购成本(CNY)": number,
        "商品重量(g)": weight_number,
        "月销量": count_number,
        "评论数": count_number
    }

    for field, parser in parsers.items():

        df[field] = pd.to_numeric(
            df[field].map(parser),
            errors="coerce"
        ).astype(float)

    for idx in df.index:

        name = df.at[idx, "商品名称"]

        if (
            not name
            or name.startswith("待补商品名称-")
            or get_url(name)
            or math.isfinite(number(name))
        ):

            df.at[idx, "商品名称"] = (
                f"待补商品名称-{idx + 1}"
            )

            df.at[idx, "名称来源"] = "待补全"

        price = df.at[idx, "卢布售价(RUB)"]

        valid_price = (
            math.isfinite(price)
            and price > 0
        )

        if not valid_price:

            df.at[idx, "卢布售价(RUB)"] = math.nan
            df.at[idx, "售价来源"] = "待补全"

        defaults = {
            "采购成本(CNY)": (
                round(
                    price / exchange_rate * cost_ratio / 100,
                    2
                )
                if valid_price
                else math.nan
            ),
            "商品重量(g)": default_weight,
            "月销量": default_sales,
            "评论数": default_reviews
        }

        for field, source in EST_FIELDS.items():

            value = df.at[idx, field]

            invalid = (
                not math.isfinite(value)
                or value < 0
                or (
                    field == "商品重量(g)"
                    and value <= 0
                )
                or (
                    field in ("月销量", "评论数")
                    and value % 1 != 0
                )
            )

            if (
                invalid
                or df.at[idx, source] == "自动估算"
            ):

                df.at[idx, field] = defaults[field]
                df.at[idx, source] = "自动估算"

    return df[
        PRODUCT_FIELDS
        + list(SOURCES.values())
        + ["导入日期", "导入序号"]
    ]


def convert_products(data, mapping, methods):

    df = pd.DataFrame(index=range(len(data)))

    for field in PRODUCT_FIELDS:

        col = mapping.get(field)

        df[field] = (
            data[col].tolist()
            if col is not None and col in data.columns
            else ""
        )

    for field, source in SOURCES.items():

        df[source] = methods.get(
            field,
            "自动估算"
            if field in EST_FIELDS
            else "待补全"
        )

    df["导入日期"] = date.today().isoformat()
    df["导入序号"] = range(1, len(df) + 1)

    return prepare_products(df)


def product_id(row):

    sku = txt(row.get("商品编号"))

    link = txt(row.get("商品链接"))

    if sku:

        identity = "id:" + sku

    elif valid_url(link):

        u = urlsplit(link)

        identity = (
            "url:"
            + u.hostname.lower()
            + u.path.rstrip("/")
            + ("?" + u.query if u.query else "")
        )

    else:

        identity = (
            txt(row.get("商品名称"))
            + "|"
            + txt(row.get("类目"))
        )

    return digest(identity)


# ============================================================
# 11. 利润核算与选品评分
# ============================================================

def shipping(weight):

    return first_fee + weight / 100 * extra_fee


def unit_profit(price, cost, weight):

    values = [price, cost, weight]

    if not all(math.isfinite(float(x)) for x in values):
        return math.nan, math.nan

    if price <= 0 or cost < 0 or weight <= 0:
        return math.nan, math.nan

    revenue = price / exchange_rate

    fee = revenue * (commission + withdrawal) / 100

    profit = (
        revenue
        - cost
        - fee
        - shipping(weight)
        - other_fee
    )

    return profit, profit / revenue * 100


def floor_price(cost, weight, margin=0):

    denominator = (
        1
        - commission / 100
        - withdrawal / 100
        - margin / 100
    )

    if denominator <= 0:
        return None

    fixed = cost + shipping(weight) + other_fee

    return max(
        1,
        math.ceil(fixed / denominator * exchange_rate)
    )


def price_plan(cost, weight):

    floor = floor_price(cost, weight, target_margin)

    if floor is None:

        raise ValueError(
            "目标利润率、佣金及汇损合计过高。"
        )

    regular = math.ceil(
        floor / (1 - discount_rate / 100)
    )

    promo = max(
        floor,
        math.ceil(regular * (1 - discount_rate / 100))
    )

    return {
        "目标定价(RUB)": float(regular),
        "活动价(RUB)": float(promo),
        "划线原价(RUB)": float(
            regular if regular > promo else 0
        ),
        "确认划线价真实": False,
        "上架表已生成": False
    }


def analyze_products(raw):

    if raw is None or raw.empty:
        return pd.DataFrame(), pd.DataFrame()

    df = prepare_products(raw)

    df["估算项数量"] = sum(
        df[source].eq("自动估算").astype(int)
        for source in EST_FIELDS.values()
    )

    df["数据可靠性"] = df.apply(
        lambda row:
        f"含{row['估算项数量']}项估算"
        if row["估算项数量"] > 0
        else "原表或人工数据-待核实",
        axis=1
    )

    valid = (
        df["卢布售价(RUB)"].notna()
        & df["采购成本(CNY)"].notna()
        & df["名称来源"].ne("待补全")
    )

    pending = df.loc[~valid].copy()
    result = df.loc[valid].copy()

    if result.empty:
        return result, pending

    result["商品ID"] = result.apply(
        product_id,
        axis=1
    )

    result = result.drop_duplicates(
        "商品ID"
    ).reset_index(drop=True)

    result["人民币售价(CNY)"] = (
        result["卢布售价(RUB)"] / exchange_rate
    )

    result["平台佣金(CNY)"] = (
        result["人民币售价(CNY)"] * commission / 100
    )

    result["提现汇损(CNY)"] = (
        result["人民币售价(CNY)"] * withdrawal / 100
    )

    result["跨境运费(CNY)"] = (
        first_fee
        + result["商品重量(g)"] / 100 * extra_fee
    )

    result["单件净利润(CNY)"] = (
        result["人民币售价(CNY)"]
        - result["采购成本(CNY)"]
        - result["平台佣金(CNY)"]
        - result["提现汇损(CNY)"]
        - result["跨境运费(CNY)"]
        - other_fee
    )

    result["净利率(%)"] = (
        result["单件净利润(CNY)"]
        / result["人民币售价(CNY)"]
        * 100
    )

    result["保本价(RUB)"] = result.apply(
        lambda row: floor_price(
            row["采购成本(CNY)"],
            row["商品重量(g)"]
        ),
        axis=1
    )

    result["目标利润最低价(RUB)"] = result.apply(
        lambda row: floor_price(
            row["采购成本(CNY)"],
            row["商品重量(g)"],
            target_margin
        ),
        axis=1
    )

    # 销量40分、低评论25分、净利率35分
    max_sales_value = result["月销量"].max()

    sales_score = (
        result["月销量"].map(math.log1p)
        / math.log1p(max_sales_value) * 40
        if max_sales_value > 0
        else result["月销量"] * 0
    )

    review_score = (
        100 / (100 + result["评论数"]) * 25
    )

    margin_score = (
        result["净利率(%)"]
        .clip(0, 100) / 100 * 35
    )

    result["推荐指数"] = (
        sales_score + review_score + margin_score
    ).clip(0, 100)

    result["推荐等级"] = result["推荐指数"].map(
        lambda x:
        "S级" if x >= 80
        else "A级" if x >= 65
        else "B级" if x >= 50
        else "C级"
    )

    result.loc[
        result["单件净利润(CNY)"] <= 0,
        "推荐等级"
    ] = "D级"

    return (
        result.sort_values(
            "推荐指数",
            ascending=False
        ).reset_index(drop=True),
        pending
    )


def select_products(df):

    if df.empty:
        return df

    mask = (
        (df["单件净利润(CNY)"] >= min_profit)
        & (df["净利率(%)"] >= min_margin)
        & (df["月销量"] >= min_sales)
        & (df["评论数"] <= max_reviews)
    )

    if not allow_estimates:

        mask &= df["估算项数量"].eq(0)

    return df.loc[mask].reset_index(drop=True)


# ============================================================
# 12. 待上架商品库
# ============================================================

POOL_DEFAULTS = {
    "货号": "",
    "中文商品名称": "",
    "中文卖点": "",
    "类目": "",
    "俄语标题": "",
    "俄语描述": "",
    "采购成本(CNY)": 0.0,
    "商品重量(g)": 400.0,
    "市场参考售价(RUB)": 0.0,
    "目标定价(RUB)": 0.0,
    "活动价(RUB)": 0.0,
    "划线原价(RUB)": 0.0,
    "库存数量": 0,
    "主图链接": "",
    "发货仓库": "",
    "确认划线价真实": False,
    "已核对成本重量": False,
    "来源商品链接": "",
    "推荐指数": 0.0,
    "数据可靠性": "待核实",
    "翻译状态": "待翻译",
    "上架表已生成": False
}


def load_pool():

    with db() as conn:

        rows = conn.execute("""
            SELECT product_id, payload
            FROM listing_pool
            ORDER BY created_at, product_id
        """).fetchall()

    data = []

    for pid, payload in rows:

        row = json.loads(payload)
        row["商品ID"] = pid
        data.append(row)

    df = pd.DataFrame(data)

    if df.empty:
        return df

    for field, default in POOL_DEFAULTS.items():

        if field not in df.columns:

            df[field] = default

        else:

            df[field] = df[field].fillna(default)

    return df


def new_pool_record(row):

    pid = row["商品ID"]

    result = POOL_DEFAULTS.copy()

    result.update({
        "商品ID": pid,
        "货号": "OZ-" + pid[:14].upper(),
        "中文商品名称": row["商品名称"],
        "中文卖点": row["中文卖点"],
        "类目": row["类目"],
        "采购成本(CNY)": float(
            row["采购成本(CNY)"]
        ),
        "商品重量(g)": float(
            row["商品重量(g)"]
        ),
        "市场参考售价(RUB)": float(
            row["卢布售价(RUB)"]
        ),
        "目标定价(RUB)": float(
            row["卢布售价(RUB)"]
        ),
        "活动价(RUB)": float(
            row["卢布售价(RUB)"]
        ),
        "来源商品链接": row["商品链接"],
        "推荐指数": float(row["推荐指数"]),
        "数据可靠性": row["数据可靠性"]
    })

    try:

        result.update(price_plan(
            result["采购成本(CNY)"],
            result["商品重量(g)"]
        ))

    except ValueError:
        pass

    return result


def add_pool(df):

    count = 0

    with db() as conn:

        for _, row in df.iterrows():

            item = new_pool_record(row)

            cursor = conn.execute("""
                INSERT OR IGNORE INTO listing_pool
                (product_id, payload)
                VALUES (?, ?)
            """, (
                item["商品ID"],
                json.dumps(
                    item,
                    ensure_ascii=False,
                    allow_nan=False
                )
            ))

            count += cursor.rowcount

    return count


def update_pool(df):

    with db() as conn:

        for row in records(df):

            conn.execute("""
                UPDATE listing_pool
                SET payload = ?,
                    updated_at = CURRENT_TIMESTAMP
                WHERE product_id = ?
            """, (
                json.dumps(row, ensure_ascii=False),
                row["商品ID"]
            ))


def delete_pool(ids):

    with db() as conn:

        conn.executemany("""
            DELETE FROM listing_pool
            WHERE product_id = ?
        """, [(x,) for x in ids])


def validate_pool(df):

    result = df.copy()

    numeric = [
        "采购成本(CNY)",
        "商品重量(g)",
        "目标定价(RUB)",
        "活动价(RUB)",
        "划线原价(RUB)",
        "库存数量"
    ]

    for field in numeric:

        result[field] = result[field].map(number)

    if result[numeric].isna().any().any():

        raise ValueError("存在无效数字，请核对商品资料。")

    if (
        (result["采购成本(CNY)"] < 0).any()
        or (result["商品重量(g)"] <= 0).any()
        or (result["目标定价(RUB)"] <= 0).any()
        or (result["活动价(RUB)"] <= 0).any()
        or (result["划线原价(RUB)"] < 0).any()
        or (result["库存数量"] < 0).any()
        or (result["库存数量"] % 1 != 0).any()
    ):

        raise ValueError("请检查价格、成本、重量及库存。")

    if (
        result["活动价(RUB)"]
        > result["目标定价(RUB)"]
    ).any():

        raise ValueError("活动价不能高于日常售价。")

    result["货号"] = result["货号"].map(txt)

    if (
        result["货号"].eq("").any()
        or result["货号"].duplicated().any()
    ):

        raise ValueError("货号不能为空或重复。")

    result["库存数量"] = result["库存数量"].astype(int)

    return result


# ============================================================
# 13. 免费 GoogleTranslator 翻译模块
# 无需API Key，联网失败自动容错
# ============================================================

@st.cache_data(ttl=86400, show_spinner=False)
def translate_cached(text, source, target):

    result = GoogleTranslator(
        source=source,
        target=target
    ).translate(text)

    if not result or not result.strip():
        raise ValueError("翻译结果为空")

    return result


def translate_text(text, source, target):

    text = txt(text)

    if not text:
        return "", False

    # 原文本已是纯俄语时直接保留
    if (
        target == "ru"
        and re.search(r"[А-Яа-яЁё]", text)
        and not re.search(r"[\u4e00-\u9fff]", text)
    ):

        return text, True

    if len(text) > 4500:

        return "文本过长，请分段翻译。", False

    try:

        result = translate_cached(
            text,
            source,
            target
        )

        return result, True

    except Exception:

        return "翻译服务暂不可用，请稍后重试。", False


def russian_polite(text):

    text = txt(text)

    if not text:
        return ""

    if not re.match(
        r"^(Здравствуйте|Добрый день|Добрый вечер|Доброе утро)",
        text,
        re.IGNORECASE
    ):

        text = "Здравствуйте! " + text

    return text


# ============================================================
# 14. Excel导出引擎
# ============================================================

def excel_bytes(sheets):

    output = io.BytesIO()

    with pd.ExcelWriter(
        output,
        engine="openpyxl"
    ) as writer:

        for name, df in sheets.items():

            df.to_excel(
                writer,
                sheet_name=name[:31],
                index=False
            )

        for ws in writer.book.worksheets:

            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions

            for cell in ws[1]:

                cell.font = Font(
                    bold=True,
                    color="FFFFFF"
                )

                cell.fill = PatternFill(
                    fill_type="solid",
                    fgColor="3478F6"
                )

                cell.alignment = Alignment(
                    horizontal="center"
                )

            for i, cells in enumerate(ws.columns, 1):

                width = 12

                for cell in cells:

                    # 防止抓取文本被当成Excel公式
                    if cell.data_type == "f":
                        cell.data_type = "s"

                    if cell.value is not None:

                        width = max(
                            width,
                            len(str(cell.value))
                        )

                    if isinstance(cell.value, float):

                        cell.number_format = "#,##0.00"

                ws.column_dimensions[
                    get_column_letter(i)
                ].width = min(width + 4, 55)

    return output.getvalue()


def download_excel(label, filename, sheets, key):

    try:

        st.download_button(
            label,
            data=excel_bytes(sheets),
            file_name=filename,
            mime=EXCEL_MIME,
            key=key,
            use_container_width=True
        )

    except Exception as error:

        st.warning(f"Excel生成提示：{error}")


OZON_HEADERS = [
    "Артикул",
    "Название",
    "Цена, руб.",
    "Цена до скидки",
    "Вес, г",
    "Ссылка на главное фото",
    "Описание"
]


def make_ozon_export(pool, use_promo=True):

    rows = []
    checks = []

    for _, row in pool.iterrows():

        price = row[
            "活动价(RUB)"
            if use_promo
            else "目标定价(RUB)"
        ]

        old_price = row["划线原价(RUB)"]

        if (
            not row["确认划线价真实"]
            or old_price <= price
        ):

            old_price = None

        title = txt(row["俄语标题"])
        desc = txt(row["俄语描述"])
        image = txt(row["主图链接"])

        profit, margin = unit_profit(
            price,
            row["采购成本(CNY)"],
            row["商品重量(g)"]
        )

        issues = []

        if not re.search(r"[А-Яа-яЁё]", title):
            issues.append("俄语标题待补全")

        if not re.search(r"[А-Яа-яЁё]", desc):
            issues.append("俄语描述待补全")

        if not valid_url(image):
            issues.append("主图链接待补全")

        if not txt(row["类目"]):
            issues.append("类目待补全")

        if not row["已核对成本重量"]:
            issues.append("成本重量未核实")

        if (
            not math.isfinite(profit)
            or profit <= 0
            or margin < target_margin - 0.000001
        ):
            issues.append("未达到目标利润")

        rows.append({
            "Артикул": row["货号"],
            "Название": title,
            "Цена, руб.": price,
            "Цена до скидки": old_price,
            "Вес, г": math.ceil(row["商品重量(g)"]),
            "Ссылка на главное фото": image,
            "Описание": desc
        })

        checks.append({
            "商品ID": row["商品ID"],
            "货号": row["货号"],
            "商品名称": row["中文商品名称"],
            "类目": row["类目"],
            "库存数量": row["库存数量"],
            "发货仓库": row["发货仓库"],
            "导出售价(RUB)": price,
            "预计净利润(CNY)": round(profit, 2),
            "净利率(%)": round(margin, 2),
            "基础校验通过": not bool(issues),
            "校验结果": (
                "通过" if not issues else "；".join(issues)
            )
        })

    return (
        pd.DataFrame(rows, columns=OZON_HEADERS),
        pd.DataFrame(checks)
    )


def fill_template(content, sheet, start, mapping, data):

    workbook = load_workbook(io.BytesIO(content))

    try:

        ws = workbook[sheet]

        active = [
            col for col in mapping.values()
            if col > 0
        ]

        if not active or len(active) != len(set(active)):

            raise ValueError("请检查重复或空白字段映射。")

        for offset, (_, row) in enumerate(data.iterrows()):

            for field, col in mapping.items():

                if col <= 0:
                    continue

                value = row[field]

                if pd.isna(value):
                    continue

                cell = ws.cell(
                    row=start + offset,
                    column=col
                )

                if cell.value not in (None, ""):

                    raise ValueError(
                        f"{cell.coordinate}已有内容，"
                        "请选择正确的空白行。"
                    )

                if hasattr(value, "item"):
                    value = value.item()

                cell.value = value

                if isinstance(value, str):
                    cell.data_type = "s"

        output = io.BytesIO()

        workbook.save(output)

        return output.getvalue()

    finally:

        workbook.close()


# ============================================================
# 15. 店铺流量报表
# ============================================================

TRAFFIC_FIELDS = {
    "商品名称": [
        "商品标题", "名称",
        "Название", "Название товара"
    ],
    "货号": [
        "SKU", "商品货号", "Артикул"
    ],
    "曝光量": [
        "展示次数", "曝光次数",
        "Показы", "impressions"
    ],
    "点击量": [
        "点击次数", "商品点击量",
        "Клики", "clicks"
    ],
    "订单量": [
        "订单数", "Заказы", "orders"
    ],
    "当前售价(RUB)": [
        "售价", "price", "Цена, руб.",
        "卢布售价(RUB)"
    ],
    "日期": [
        "统计日期", "Дата", "date"
    ]
}


def traffic_mapping(raw):

    lookup = {
        header_key(alias): field
        for field, aliases in TRAFFIC_FIELDS.items()
        for alias in [field] + aliases
    }

    mapping = {}
    skip = 0

    for idx in range(min(10, len(raw))):

        found = {}

        for col in raw.columns:

            field = lookup.get(
                header_key(raw.iloc[idx][col])
            )

            if field and field not in found:
                found[field] = col

        if len(found) > len(mapping):

            mapping = found
            skip = idx + 1

    return mapping, skip


def prepare_traffic(raw, mapping, skip):

    raw = raw.iloc[skip:].reset_index(drop=True)

    result = pd.DataFrame(index=range(len(raw)))

    for field in TRAFFIC_FIELDS:

        col = mapping.get(field)

        result[field] = (
            raw[col].tolist()
            if col is not None and col in raw.columns
            else None
        )

    metrics = ["曝光量", "点击量", "订单量"]

    for field in metrics:

        result[field] = pd.to_numeric(
            result[field].map(count_number),
            errors="coerce"
        )

    result["商品名称"] = result["商品名称"].map(txt)
    result["货号"] = result["货号"].map(txt)

    result["当前售价(RUB)"] = (
        result["当前售价(RUB)"].map(price_number)
    )

    result["日期"] = pd.to_datetime(
        result["日期"],
        errors="coerce"
    )

    valid = (
        result[metrics].notna().all(axis=1)
        & (result[metrics] >= 0).all(axis=1)
        & (result[metrics] % 1 == 0).all(axis=1)
        & result["商品名称"].ne("")
    )

    return result.loc[valid].reset_index(drop=True)


def unique_price(series):

    prices = series.dropna()
    prices = prices[prices > 0].unique()

    return (
        float(prices[0])
        if len(prices) == 1
        else math.nan
    )


def diagnose(traffic, pool):

    if traffic.empty:
        return pd.DataFrame()

    traffic = traffic.copy()

    for field, default in [
        ("货号", ""),
        ("当前售价(RUB)", math.nan)
    ]:

        if field not in traffic.columns:
            traffic[field] = default

    traffic["当前售价(RUB)"] = (
        traffic["当前售价(RUB)"].map(price_number)
    )

    grouped = traffic.groupby(
        ["货号", "商品名称"],
        dropna=False,
        as_index=False
    ).agg({
        "曝光量": "sum",
        "点击量": "sum",
        "订单量": "sum",
        "当前售价(RUB)": unique_price
    })

    costs = {}

    if not pool.empty:

        costs = {
            row["货号"]: row
            for _, row in pool.iterrows()
            if row["已核对成本重量"]
        }

    rows = []

    for _, row in grouped.iterrows():

        e = row["曝光量"]
        c = row["点击量"]
        o = row["订单量"]

        ctr = ratio(c, e)
        cvr = ratio(o, c)

        discount = 0

        if c > e or o > c:

            state = "报表口径异常"
            priority = "P0"
            advice = "核对曝光、点击和订单统计口径。"

        elif e == 0:

            state = "零曝光"
            priority = "P0"

            advice = (
                "检查审核、库存、配送区域、"
                "物流渠道和买家端可售状态。暂不降价。"
            )

        elif e < exposure_target:

            state = "低曝光"
            priority = "P1"

            advice = (
                "检查类目、属性和俄语核心搜索词，"
                "优化标题及配送时效。"
            )

        elif ctr < ctr_target:

            state = "高曝光低点击"
            priority = "P1"
            discount = 5

            advice = (
                "优先优化主图，对比同规格竞品，"
                "利润允许时测试5%降价。"
            )

        elif c < click_sample:

            state = "转化样本不足"
            priority = "P2"
            advice = "继续积累点击量，暂不大幅改价。"

        elif cvr < cvr_target:

            state = "高点击低转化"
            priority = "P1"
            discount = 8

            advice = (
                "完善材质、尺寸、详情页及物流信息，"
                "利润允许时测试8%优惠。"
            )

        else:

            state = "指标达标"
            priority = "P3"
            advice = "维持价格、库存及配送稳定。"

        suggested = None
        floor = None
        note = "暂不改价"

        current = row["当前售价(RUB)"]

        if discount:

            product = costs.get(row["货号"])

            if product is None:

                note = (
                    f"候选测试降价{discount}%，"
                    "尚未匹配已核实成本。"
                )

            elif pd.isna(current):

                note = "缺少明确的当前售价"

            else:

                floor = floor_price(
                    product["采购成本(CNY)"],
                    product["商品重量(g)"],
                    target_margin
                )

                if floor is None or floor >= current:

                    note = "暂无目标利润降价空间"

                else:

                    candidate = max(
                        floor,
                        math.ceil(current * (1 - discount / 100))
                    )

                    if candidate < current:

                        suggested = candidate

                        note = (
                            f"建议测试降价"
                            f"{(1-candidate/current)*100:.2f}%"
                        )

        item = row.to_dict()

        item.update({
            "点击率(%)": round(ctr, 2),
            "转化率(%)": round(cvr, 2),
            "诊断结果": state,
            "优先级": priority,
            "候选降价幅度(%)": discount,
            "目标利润最低价(RUB)": floor,
            "建议测试售价(RUB)": suggested,
            "改价说明": note,
            "优化建议": advice
        })

        rows.append(item)

    return pd.DataFrame(rows).sort_values(
        ["优先级", "曝光量"],
        ascending=[True, False]
    ).reset_index(drop=True)


# ============================================================
# 16. 驾驶舱历史数据记录
# 不伪造30天走势或环比涨幅
# ============================================================

def snapshot():

    raw = load_report("product_data")

    analyzed, _ = analyze_products(raw)

    selected = select_products(analyzed)

    today = date.today().isoformat()

    today_count = (
        int(selected["导入日期"].eq(today).sum())
        if not selected.empty
        else 0
    )

    payload = {
        "total": len(raw),
        "potential": today_count,
        "avg_profit": (
            float(analyzed["单件净利润(CNY)"].mean())
            if not analyzed.empty else None
        ),
        "avg_margin": (
            float(analyzed["净利率(%)"].mean())
            if not analyzed.empty else None
        ),
        "pending": pending_messages(),
        "rate": exchange_rate
    }

    with db() as conn:

        conn.execute("""
            INSERT INTO dashboard_history (day, payload)
            VALUES (?, ?)

            ON CONFLICT(day)
            DO UPDATE SET payload = excluded.payload
        """, (
            today,
            json.dumps(payload, ensure_ascii=False)
        ))

    return payload


def history_data():

    start = (
        date.today() - timedelta(days=29)
    ).isoformat()

    with db() as conn:

        rows = conn.execute("""
            SELECT day, payload
            FROM dashboard_history
            WHERE day >= ?
            ORDER BY day
        """, (start,)).fetchall()

    return pd.DataFrame([
        {"day": day, **json.loads(payload)}
        for day, payload in rows
    ])


# ============================================================
# 17. Plotly商业级图表组件
# ============================================================

def style_chart(fig, height=235):

    fig.update_layout(
        height=height,
        paper_bgcolor="#FFFFFF",
        plot_bgcolor="#FFFFFF",
        font=dict(
            color=MUTED,
            size=11
        ),
        margin=dict(
            l=12,
            r=12,
            t=15,
            b=15
        ),
        legend=dict(
            orientation="h",
            y=-0.12
        )
    )

    fig.update_xaxes(showgrid=False)

    fig.update_yaxes(gridcolor="#EDF1F6")

    return fig


def sparkline(values, color):

    values = pd.Series(values).dropna()

    fig = go.Figure()

    if not values.empty:

        fig.add_trace(go.Scatter(
            x=list(range(len(values))),
            y=values.tolist(),
            mode=(
                "lines"
                if len(values) > 1
                else "markers"
            ),
            line=dict(
                color=color,
                width=2.5,
                shape="spline",
                smoothing=0.8
            ),
            fill="tozeroy" if len(values) > 1 else None,
            fillcolor=(
                "rgba(24,185,130,0.08)"
                if color == GREEN
                else "rgba(242,85,85,0.08)"
            ),
            hoverinfo="skip"
        ))

    fig.update_layout(
        height=65,
        margin=dict(l=0, r=0, t=4, b=4),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        showlegend=False
    )

    fig.update_xaxes(visible=False)
    fig.update_yaxes(visible=False)

    return fig


def kpi_card(label, value, history, field, kind="number"):

    series = (
        history[field].dropna()
        if field in history.columns
        else pd.Series(dtype=float)
    )

    change = None

    if (
        len(series) >= 2
        and pd.notna(value)
        and series.iloc[-2] != 0
    ):

        change = (
            value - series.iloc[-2]
        ) / abs(series.iloc[-2]) * 100

    if pd.isna(value):

        display = "—"

    elif kind == "money":

        display = f"¥{value:,.2f}"

    elif kind == "rate":

        display = f"{value:.4f}"

    else:

        display = f"{value:,.0f}"

    if change is None:

        tag = "暂无环比"
        css = "delta-neutral"
        color = GREEN

    elif change > 0:

        tag = f"▲ {change:.1f}%"
        css = "delta-up"
        color = GREEN

    elif change < 0:

        tag = f"▼ {abs(change):.1f}%"
        css = "delta-down"
        color = RED

    else:

        tag = "持平"
        css = "delta-neutral"
        color = BLUE

    with st.container(border=True):

        st.markdown(
            f'<div class="kpi-label">{label}</div>',
            unsafe_allow_html=True
        )

        left, right = st.columns([1.35, 1])

        with left:

            st.markdown(
                f'<div class="kpi-value">{display}</div>'
                f'<span class="{css}">{tag}</span>',
                unsafe_allow_html=True
            )

        with right:

            st.plotly_chart(
                sparkline(series, color),
                use_container_width=True,
                config={"displayModeBar": False},
                key="spark_" + field
            )


def donut(labels, values, colors, center, subtitle):

    fig = go.Figure(go.Pie(
        labels=labels,
        values=values,
        hole=0.76,
        sort=False,
        direction="clockwise",
        textinfo="none",
        marker=dict(
            colors=colors,
            line=dict(color="#FFFFFF", width=2)
        )
    ))

    fig.add_annotation(
        text=(
            f"<b>{html.escape(str(center))}</b>"
            f"<br><span style='font-size:11px'>"
            f"{html.escape(subtitle)}</span>"
        ),
        x=0.5,
        y=0.5,
        showarrow=False,
        font=dict(size=25, color=TEXT)
    )

    fig.update_layout(
        showlegend=False
    )

    return style_chart(fig, 205)


def progress_item(label, value, maximum=100, suffix=""):

    percent = (
        max(0, min(100, value / maximum * 100))
        if maximum > 0 else 0
    )

    st.markdown(
        f"""
        <div class="progress-label">
            <span>{html.escape(str(label)[:45])}</span>
            <span>{value:.1f}{suffix}</span>
        </div>
        <div class="progress-track">
            <div class="progress-fill"
                 style="width:{percent}%">
            </div>
        </div>
        """,
        unsafe_allow_html=True
    )


def alert_item(message, color):

    st.markdown(
        f"""
        <div class="alert-item">
            <span class="status-dot"
                  style="background:{color}"></span>
            <span>{html.escape(message)}</span>
        </div>
        """,
        unsafe_allow_html=True
    )


# ============================================================
# 18. 初次加载本地影刀CSV
# ============================================================

if not st.session_state.initialized:

    st.session_state.initialized = True

    try:

        if (
            load_report("product_data").empty
            and AUTO_FILE.exists()
        ):

            raw = read_raw(
                AUTO_FILE.read_bytes(),
                AUTO_FILE.name
            )

            data, mapping, methods, head = infer_columns(raw)

            products = convert_products(
                data,
                mapping,
                methods
            )

            if not products.empty:

                save_report("product_data", products)

                st.session_state.raw_data = raw
                st.session_state.source_name = AUTO_FILE.name
                st.session_state.import_mapping = mapping
                st.session_state.import_header = head

                add_event(
                    f"自动读取本地CSV：{len(products)}条"
                )

    except Exception as error:

        st.info(f"本地文件读取提示：{error}")


# ============================================================
# PAGE 1：数据驾驶舱
# 严格采用 5 / 3 / 3 / 2 卡片网格布局
# ============================================================

def dashboard_page():

    page_header(
        "数据驾驶舱",
        "Ozon跨境电商全链路运营监控 · "
        + datetime.now().strftime("%Y年%m月%d日")
    )

    raw = load_report("product_data")
    traffic = load_report("traffic_data")
    pool = load_pool()

    analyzed, pending = analyze_products(raw)

    selected = select_products(analyzed)

    problems = diagnose(traffic, pool)

    current = snapshot()
    history = history_data()

    # --------------------------------------------------------
    # 第一行：5张KPI指标卡
    # --------------------------------------------------------

    columns = st.columns(5, gap="small")

    kpis = [
        (
            "监控选品总量",
            current["total"],
            "total",
            "number"
        ),
        (
            "今日高潜爆款",
            current["potential"],
            "potential",
            "number"
        ),
        (
            "平均预估净利",
            current["avg_profit"],
            "avg_profit",
            "money"
        ),
        (
            "待处理俄语咨询",
            current["pending"],
            "pending",
            "number"
        ),
        (
            "卢布汇率",
            current["rate"],
            "rate",
            "rate"
        )
    ]

    for col, item in zip(columns, kpis):

        with col:

            kpi_card(
                item[0],
                item[1],
                history,
                item[2],
                item[3]
            )

    st.caption(
        "环比基于上一条日度记录；"
        "高潜爆款为筛选标签，不代表实际爆款。"
        f" 汇率来源：{st.session_state.fx_source}"
        f" {st.session_state.fx_date}"
    )

    # --------------------------------------------------------
    # 第二行：达标率、类目机会榜、智能预警
    # --------------------------------------------------------

    c1, c2, c3 = st.columns(3)

    with c1:

        with st.container(border=True):

            card_title("选品池达标率")

            total = len(analyzed)
            qualified = len(selected)

            pass_rate = ratio(qualified, total)

            fig = donut(
                ["达标", "未达标"],
                (
                    [qualified, total - qualified]
                    if total else [0, 1]
                ),
                [BLUE, "#EAF0F8"],
                f"{pass_rate:.0f}%" if total else "—",
                "高潜选品占比"
            )

            st.plotly_chart(
                fig,
                use_container_width=True,
                config={"displayModeBar": False}
            )

            st.caption(
                f"已核算 {total} 件 ｜ 达标 {qualified} 件"
            )

    with c2:

        with st.container(border=True):

            card_title("各细分类目机会榜")

            if selected.empty:

                st.info("导入选品数据后自动生成机会榜。")

            else:

                temp = selected.copy()

                temp["类目"] = (
                    temp["类目"].replace("", "未分类")
                )

                scores = temp.groupby(
                    "类目"
                )["推荐指数"].mean().sort_values(
                    ascending=False
                )

                for name, score in scores.head(5).items():

                    progress_item(
                        name,
                        float(score),
                        100,
                        "分"
                    )

    with c3:

        with st.container(border=True):

            card_title("店铺智能预警")

            if not problems.empty:

                for state, color in [
                    ("零曝光", RED),
                    ("低曝光", ORANGE),
                    ("高曝光低点击", ORANGE),
                    ("高点击低转化", RED)
                ]:

                    count = int(
                        problems["诊断结果"].eq(state).sum()
                    )

                    if count:

                        alert_item(
                            f"{count}款商品存在{state}问题",
                            color
                        )

            else:

                alert_item(
                    "待导入Ozon后台流量报表",
                    BLUE
                )

            if not pending.empty:

                alert_item(
                    f"{len(pending)}条记录待补全名称或价格",
                    ORANGE
                )

            if not analyzed.empty:

                estimated = int(
                    analyzed["估算项数量"].gt(0).sum()
                )

                if estimated:

                    alert_item(
                        f"{estimated}款商品含估算数据",
                        ORANGE
                    )

            if not pool.empty:

                untranslated = int(
                    pool["俄语标题"].map(txt).eq("").sum()
                )

                alert_item(
                    f"{untranslated}款商品待翻译",
                    BLUE
                )

            alert_item(
                f"{pending_messages()}条咨询待处理",
                BLUE
            )

    # --------------------------------------------------------
    # 第三行：利润趋势、盈利结构、TOP5排行
    # --------------------------------------------------------

    c1, c2, c3 = st.columns(3)

    with c1:

        with st.container(border=True):

            card_title("近30天选品利润趋势")

            fig = go.Figure()

            if not history.empty:

                fig.add_trace(go.Scatter(
                    x=history["day"],
                    y=history["avg_profit"],
                    name="平均净利 ¥",
                    mode="lines+markers",
                    line=dict(
                        color=BLUE,
                        width=3,
                        shape="spline"
                    )
                ))

                fig.add_trace(go.Scatter(
                    x=history["day"],
                    y=history["avg_margin"],
                    name="平均净利率 %",
                    mode="lines+markers",
                    yaxis="y2",
                    line=dict(
                        color=GREEN,
                        width=3,
                        shape="spline"
                    )
                ))

            fig.update_layout(
                yaxis=dict(title="元"),
                yaxis2=dict(
                    title="%",
                    overlaying="y",
                    side="right",
                    showgrid=False
                )
            )

            st.plotly_chart(
                style_chart(fig, 240),
                use_container_width=True,
                config={"displayModeBar": False}
            )

            st.caption("仅显示已保存的真实测算记录。")

    with c2:

        with st.container(border=True):

            card_title("商品盈利结构分布")

            if analyzed.empty:

                values = [1]
                labels = ["暂无数据"]
                colors = ["#EAF0F8"]

            else:

                margin = analyzed["净利率(%)"]

                values = [
                    int(margin.ge(30).sum()),
                    int(((margin >= 15) & (margin < 30)).sum()),
                    int(((margin > 0) & (margin < 15)).sum()),
                    int(margin.le(0).sum())
                ]

                labels = [
                    "高利润",
                    "中利润",
                    "低利润",
                    "无正利润"
                ]

                colors = [BLUE, GREEN, ORANGE, RED]

            fig = donut(
                labels,
                values,
                colors,
                len(analyzed),
                "总SKU"
            )

            st.plotly_chart(
                fig,
                use_container_width=True,
                config={"displayModeBar": False}
            )

            st.caption(
                "🔵 高利润  🟢 中利润  🟠 低利润  🔴 无正利润"
            )

    with c3:

        with st.container(border=True):

            card_title("TOP5 蓝海爆款净利排行")

            if selected.empty:

                st.info("暂无符合筛选要求的商品。")

            else:

                top = selected.sort_values(
                    "单件净利润(CNY)",
                    ascending=False
                ).head(5)

                maximum = float(
                    top["单件净利润(CNY)"].max()
                )

                for _, row in top.iterrows():

                    progress_item(
                        row["商品名称"],
                        float(row["单件净利润(CNY)"]),
                        maximum,
                        "元"
                    )

    # --------------------------------------------------------
    # 第四行：商品全链路看板 + 运营动态
    # --------------------------------------------------------

    c1, c2 = st.columns([1.4, 1])

    with c1:

        with st.container(border=True):

            card_title("商品全链路推进看板")

            stages = {
                "影刀已抓取": [],
                "已核算净利": [],
                "已自动译俄语": [],
                "已生成上架表": []
            }

            pool_map = (
                {
                    row["商品ID"]: row
                    for _, row in pool.iterrows()
                }
                if not pool.empty
                else {}
            )

            seen = set()

            for _, row in pending.iterrows():

                stages["影刀已抓取"].append(
                    row["商品名称"]
                )

            for _, row in analyzed.iterrows():

                pid = row["商品ID"]
                seen.add(pid)

                item = pool_map.get(pid)

                if item is None:

                    stage = "已核算净利"

                elif item["上架表已生成"]:

                    stage = "已生成上架表"

                elif txt(item["俄语标题"]):

                    stage = "已自动译俄语"

                else:

                    stage = "已核算净利"

                stages[stage].append(
                    row["商品名称"]
                )

            for pid, item in pool_map.items():

                if pid in seen:
                    continue

                if item["上架表已生成"]:

                    stage = "已生成上架表"

                elif txt(item["俄语标题"]):

                    stage = "已自动译俄语"

                else:

                    stage = "已核算净利"

                stages[stage].append(
                    item["中文商品名称"]
                )

            stage_cols = st.columns(4)

            for col, (name, items) in zip(
                stage_cols,
                stages.items()
            ):

                with col:

                    st.markdown(
                        f'<div class="kanban-head">'
                        f'{name}<br>{len(items)} 件</div>',
                        unsafe_allow_html=True
                    )

                    for item in items[:4]:

                        st.markdown(
                            '<div class="kanban-item">'
                            + html.escape(str(item)[:65])
                            + '</div>',
                            unsafe_allow_html=True
                        )

                    if not items:

                        st.caption("暂无商品")

                    elif len(items) > 4:

                        st.caption(
                            f"另有 {len(items)-4} 件"
                        )

            st.caption("已生成上架表不代表已在Ozon发布。")

    with c2:

        with st.container(border=True):

            card_title("最新店铺动态与待办表")

            events = load_events()

            if events.empty:

                st.info("尚无本地运营记录。")

            else:

                table = """
                <table class="event-table">
                    <tr>
                        <th>运营动态</th>
                        <th>时间</th>
                        <th>状态</th>
                    </tr>
                """

                for _, row in events.iterrows():

                    status = row["状态"]

                    css = (
                        "tag-green"
                        if status == "完成"
                        else "tag-orange"
                        if status == "待处理"
                        else "tag-blue"
                    )

                    table += (
                        "<tr><td>"
                        + html.escape(str(row["运营动态"]))
                        + "</td><td>"
                        + html.escape(str(row["时间"]))
                        + f'</td><td><span class="{css}">'
                        + html.escape(str(status))
                        + "</span></td></tr>"
                    )

                table += "</table>"

                st.markdown(
                    table,
                    unsafe_allow_html=True
                )


# ============================================================
# PAGE 2：影刀抓数与智能选品
# ============================================================

def selection_page():

    page_header(
        "影刀抓数与智能选品",
        "原始Excel直读 · 智能字段识别 · 自动利润核算"
    )

    left, right = st.columns([1.5, 1])

    with left:

        with st.container(border=True):

            card_title("影刀RPA数据接入中心")

            upload = st.file_uploader(
                "上传影刀导出的原始Excel或CSV",
                type=["xlsx", "xlsm", "xls", "csv", "txt"],
                key="product_upload"
            )

            mode = st.selectbox(
                "表头识别方式",
                ["自动识别", "没有表头", "第一行是表头"]
            )

            encoding = st.selectbox(
                "CSV编码",
                [
                    "自动",
                    "utf-8-sig",
                    "gb18030",
                    "cp1251",
                    "utf-16"
                ]
            )

            sheet = 0

            if (
                upload is not None
                and upload.name.lower().endswith(
                    (".xlsx", ".xlsm", ".xls")
                )
            ):

                try:

                    sheets = excel_sheet_names(
                        upload.getvalue(),
                        upload.name
                    )

                    sheet = st.selectbox(
                        "Excel工作表",
                        sheets
                    )

                except Exception as error:

                    st.info(f"工作表读取提示：{error}")

            def import_file(content, name, selected_sheet):

                raw = read_raw(
                    content,
                    name,
                    selected_sheet,
                    encoding
                )

                if raw.empty:

                    st.info("文件没有可读取的数据。")
                    return

                data, mapping, methods, head = infer_columns(
                    raw,
                    mode
                )

                products = convert_products(
                    data,
                    mapping,
                    methods
                )

                if products.empty:

                    st.info("暂未识别到商品记录。")
                    return

                save_report("product_data", products)

                st.session_state.raw_data = raw
                st.session_state.source_name = name
                st.session_state.import_mapping = mapping
                st.session_state.import_header = head
                st.session_state.revision += 1

                add_event(
                    f"影刀导入 {len(products)} 条商品记录"
                )

                snapshot()

                refresh(
                    f"成功读取{len(products)}条商品，"
                    "缺失成本、重量、销量和评论已自动补全。"
                )

            if st.button(
                "自动读取并智能分析",
                type="primary",
                use_container_width=True
            ):

                if upload is None:

                    st.info("请先上传影刀文件。")

                else:

                    try:

                        import_file(
                            upload.getvalue(),
                            upload.name,
                            sheet
                        )

                    except Exception as error:

                        st.warning(f"文件读取提示：{error}")

            if st.button(
                "读取本地 ozon_auto_data.csv",
                use_container_width=True
            ):

                if AUTO_FILE.exists():

                    try:

                        import_file(
                            AUTO_FILE.read_bytes(),
                            AUTO_FILE.name,
                            0
                        )

                    except Exception as error:

                        st.warning(str(error))

                else:

                    st.info(
                        "请将ozon_auto_data.csv"
                        "放入app.py所在文件夹。"
                    )

    with right:

        with st.container(border=True):

            card_title("智能估算规则")

            st.dataframe(
                pd.DataFrame({
                    "项目": [
                        "采购成本",
                        "商品重量",
                        "月销量",
                        "评论数"
                    ],
                    "默认估算": [
                        f"人民币售价 × {cost_ratio}%",
                        f"{default_weight}g",
                        f"{default_sales}件",
                        f"{default_reviews}条"
                    ]
                }),
                hide_index=True,
                use_container_width=True
            )

            st.success(
                "支持无表头、俄语标题、重复价格列和₽符号。"
            )

            st.caption(
                "估算值不是平台实际销量或市场成本。"
            )

            sample = pd.DataFrame([
                [
                    "Шерстяной шарф",
                    "1 999 ₽",
                    "1 999 ₽",
                    "https://example.com/product/1"
                ],
                [
                    "Домашние тапочки",
                    "1 299 ₽",
                    "1 299 ₽",
                    "https://example.com/product/2"
                ]
            ])

            output = io.BytesIO()

            sample.to_excel(
                output,
                index=False,
                header=False,
                engine="openpyxl"
            )

            st.download_button(
                "下载影刀无表头测试文件",
                data=output.getvalue(),
                file_name="影刀原始数据示例.xlsx",
                mime=EXCEL_MIME,
                use_container_width=True
            )

    # --------------------------------------------------------
    # 原始表格预览及字段校正
    # --------------------------------------------------------

    raw = st.session_state.raw_data

    if raw is not None and not raw.empty:

        with st.expander("原始数据预览与字段校正"):

            data, auto_map, methods, head = infer_columns(
                raw,
                mode
            )

            if head is None:

                st.caption("无表头模式：保留第一条商品。")

            else:

                st.caption("已识别第一行为字段名称。")

            preview = raw.copy()

            preview.columns = [
                get_column_letter(i + 1) + "列"
                for i in range(len(preview.columns))
            ]

            st.dataframe(
                preview.head(20),
                hide_index=True,
                use_container_width=True
            )

            options = [None] + list(data.columns)

            def describe(col):

                if col is None:
                    return "不指定 / 自动估算"

                samples = [
                    txt(x)
                    for x in data[col].head(2)
                    if txt(x)
                ]

                return (
                    get_column_letter(col + 1)
                    + "列："
                    + " | ".join(samples)[:65]
                )

            with st.form("mapping_form"):

                mapping = {}
                cols = st.columns(3)

                for i, field in enumerate(PRODUCT_FIELDS):

                    detected = auto_map.get(field)

                    mapping[field] = cols[i % 3].selectbox(
                        field,
                        options,
                        index=(
                            options.index(detected)
                            if detected in options
                            else 0
                        ),
                        format_func=describe,
                        key=(
                            f"mapping_"
                            f"{st.session_state.revision}_"
                            f"{mode}_{field}"
                        )
                    )

                if st.form_submit_button(
                    "重新映射并计算",
                    type="primary"
                ):

                    used = [
                        col for col in mapping.values()
                        if col is not None
                    ]

                    if len(used) != len(set(used)):

                        st.info("请避免重复映射同一列。")

                    else:

                        products = convert_products(
                            data,
                            mapping,
                            {
                                field: "人工映射"
                                for field, col in mapping.items()
                                if col is not None
                            }
                        )

                        if products.empty:

                            st.info("当前映射没有商品记录。")

                        else:

                            save_report("product_data", products)

                            st.session_state.revision += 1
                            st.session_state.import_mapping = mapping

                            add_event("重新校正影刀字段")

                            snapshot()

                            refresh("字段映射已更新。")

    # --------------------------------------------------------
    # 网页在线编辑
    # --------------------------------------------------------

    products = load_report("product_data")

    if products.empty:

        st.info("请先导入影刀商品文件。")
        return

    products = prepare_products(products)

    with st.container(border=True):

        card_title("商品成本与采集数据编辑中心")

        st.caption(
            "双击修改采购成本、售价、重量、销量及评论。"
            "保存后自动重新计算利润。"
        )

        editor_hash = digest(
            products.to_json(
                force_ascii=False,
                orient="records"
            )
        )

        with st.form("product_editor_form"):

            edited = st.data_editor(
                products,
                hide_index=True,
                height=350,
                use_container_width=True,
                disabled=[
                    *SOURCES.values(),
                    "导入日期",
                    "导入序号"
                ],
                key="product_edit_" + editor_hash,
                column_config={
                    "商品名称":
                        st.column_config.TextColumn(
                            width="large"
                        ),
                    "卢布售价(RUB)":
                        st.column_config.NumberColumn(
                            min_value=0.01,
                            format="%.2f ₽"
                        ),
                    "采购成本(CNY)":
                        st.column_config.NumberColumn(
                            min_value=0.0,
                            format="¥%.2f"
                        ),
                    "商品重量(g)":
                        st.column_config.NumberColumn(
                            min_value=1.0
                        ),
                    "月销量":
                        st.column_config.NumberColumn(
                            min_value=0.0,
                            step=1.0
                        ),
                    "评论数":
                        st.column_config.NumberColumn(
                            min_value=0.0,
                            step=1.0
                        )
                }
            )

            if st.form_submit_button(
                "保存修改并重新计算利润",
                type="primary",
                use_container_width=True
            ):

                for idx in edited.index:

                    for field, source in SOURCES.items():

                        old = products.at[idx, field]
                        new = edited.at[idx, field]

                        changed = (
                            False
                            if pd.isna(old) and pd.isna(new)
                            else True
                            if pd.isna(old) or pd.isna(new)
                            else old != new
                        )

                        if changed:

                            edited.at[idx, source] = "人工修改"

                save_report(
                    "product_data",
                    prepare_products(edited)
                )

                add_event("修改商品成本与选品参数")

                st.session_state.revision += 1

                snapshot()

                refresh("商品资料已保存，利润重新计算完成。")

    analyzed, pending = analyze_products(products)

    if not pending.empty:

        st.info(
            f"{len(pending)}条记录需要补全名称或售价。"
        )

        with st.expander("查看待补全记录"):

            st.dataframe(
                pending,
                hide_index=True,
                use_container_width=True
            )

    if analyzed.empty:

        st.info("暂无可核算商品，请补充名称与售价。")
        return

    selected = select_products(analyzed)
    pool = load_pool()

    # 选品KPI
    with st.container(border=True):

        c1, c2, c3, c4, c5 = st.columns(5)

        c1.metric("有效商品", len(analyzed))
        c2.metric("高潜商品", len(selected))

        c3.metric(
            "平均预估净利",
            f"¥{analyzed['单件净利润(CNY)'].mean():.2f}"
        )

        c4.metric(
            "平均净利率",
            f"{analyzed['净利率(%)'].mean():.2f}%"
        )

        c5.metric("待上架库", len(pool))

    # --------------------------------------------------------
    # 全部商品始终展示，避免筛选后误认为无数据
    # --------------------------------------------------------

    visible = [
        "商品名称",
        "类目",
        "卢布售价(RUB)",
        "人民币售价(CNY)",
        "采购成本(CNY)",
        "商品重量(g)",
        "跨境运费(CNY)",
        "单件净利润(CNY)",
        "净利率(%)",
        "月销量",
        "评论数",
        "推荐指数",
        "数据可靠性",
        "商品链接"
    ]

    config = {
        "商品链接":
            st.column_config.LinkColumn(
                display_text="查看商品"
            ),
        "推荐指数":
            st.column_config.ProgressColumn(
                min_value=0,
                max_value=100,
                format="%.1f"
            ),
        "单件净利润(CNY)":
            st.column_config.NumberColumn(
                format="¥%.2f"
            ),
        "净利率(%)":
            st.column_config.NumberColumn(
                format="%.2f%%"
            )
    }

    with st.container(border=True):

        card_title("全部商品智能利润分析")

        st.dataframe(
            analyzed[visible].round(2),
            hide_index=True,
            height=420,
            use_container_width=True,
            column_config=config
        )

    with st.container(border=True):

        card_title("高潜商品筛选与一键入库")

        if selected.empty:

            st.info(
                "当前没有符合筛选条件的商品，"
                "请调整左侧财务或选品参数。"
            )

        else:

            existing = (
                set(pool["商品ID"])
                if not pool.empty
                else set()
            )

            display = selected[
                ["商品ID"] + visible
            ].copy()

            display.insert(0, "勾选", False)

            display.insert(
                1,
                "入库状态",
                display["商品ID"].map(
                    lambda x:
                    "已入库" if x in existing else "待选择"
                )
            )

            with st.form("add_pool_form"):

                checked = st.data_editor(
                    display,
                    hide_index=True,
                    use_container_width=True,
                    height=400,
                    disabled=[
                        field for field in display.columns
                        if field != "勾选"
                    ],
                    key="pick_" + digest(
                        display.to_json(
                            orient="records",
                            force_ascii=False
                        )
                    ),
                    column_config={
                        **config,
                        "商品ID": None,
                        "勾选":
                            st.column_config.CheckboxColumn(
                                default=False
                            )
                    }
                )

                if st.form_submit_button(
                    "一键加入待上架商品库",
                    type="primary",
                    use_container_width=True
                ):

                    ids = checked.loc[
                        checked["勾选"],
                        "商品ID"
                    ]

                    rows = selected[
                        selected["商品ID"].isin(ids)
                    ]

                    if rows.empty:

                        st.info("请先勾选商品。")

                    else:

                        added = add_pool(rows)

                        add_event(
                            f"新增{added}款待上架商品"
                        )

                        st.session_state.pool_revision += 1
                        st.session_state.generated_export = None

                        refresh(
                            f"成功入库{added}款，"
                            f"跳过{len(rows)-added}款重复商品。"
                        )

    download_excel(
        "导出完整智能选品报告",
        "Ozon智能选品报告V60.xlsx",
        {
            "全部商品": analyzed,
            "高潜商品": selected,
            "待补全商品": pending
        },
        "selection_export"
    )

    st.caption(
        "利润未包含未录入的税费、广告、退货等成本。"
        "默认销量和评论数仅供初步筛选。"
    )


# ============================================================
# PAGE 3：自动译俄语上架
# ============================================================

def listing_page():

    page_header(
        "自动译俄语上架",
        "批量中俄翻译 · 智能定价 · 上架Excel生成"
    )

    pool = load_pool()

    if pool.empty:

        st.info(
            "请先在影刀抓数与智能选品页面勾选商品入库。"
        )
        return

    with st.container(border=True):

        c1, c2, c3, c4 = st.columns(4)

        c1.metric("待上架商品", len(pool))

        c2.metric(
            "已有俄语标题",
            int(pool["俄语标题"].map(txt).ne("").sum())
        )

        c3.metric("目标净利率", f"{target_margin}%")
        c4.metric("计划活动折扣", f"{discount_rate}%")

    allow_translation = st.checkbox(
        "允许将选中的商品文案发送至Google翻译服务",
        value=False
    )

    st.caption(
        "免费联网翻译不需要API Key；"
        "网络不可用时保留原文及已完成的翻译。"
    )

    with st.container(border=True):

        card_title("待上架商品批量编辑中心")

        display = pool.copy()

        display.insert(0, "勾选", False)

        with st.form("listing_edit_form"):

            edited = st.data_editor(
                display,
                hide_index=True,
                use_container_width=True,
                height=440,
                key=(
                    "pool_"
                    + str(st.session_state.pool_revision)
                    + digest(display.to_json(
                        orient="records",
                        force_ascii=False
                    ))
                ),
                disabled=[
                    "商品ID",
                    "推荐指数",
                    "数据可靠性",
                    "来源商品链接",
                    "翻译状态",
                    "上架表已生成",
                    "市场参考售价(RUB)"
                ],
                column_config={
                    "商品ID": None,
                    "中文商品名称":
                        st.column_config.TextColumn(
                            width="large"
                        ),
                    "中文卖点":
                        st.column_config.TextColumn(
                            width="large"
                        ),
                    "俄语标题":
                        st.column_config.TextColumn(
                            width="large"
                        ),
                    "俄语描述":
                        st.column_config.TextColumn(
                            width="large"
                        ),
                    "已核对成本重量":
                        st.column_config.CheckboxColumn(
                            help="真实采购成本与物流计费重量均已核实"
                        ),
                    "确认划线价真实":
                        st.column_config.CheckboxColumn(
                            help="价格真实且符合平台折扣规则"
                        )
                }
            )

            c1, c2, c3, c4 = st.columns(4)

            save = c1.form_submit_button(
                "保存商品修改",
                use_container_width=True
            )

            translate = c2.form_submit_button(
                "批量自动译俄语",
                type="primary",
                disabled=not allow_translation,
                use_container_width=True
            )

            pricing = c3.form_submit_button(
                "自动定价全部商品",
                use_container_width=True
            )

            remove = c4.form_submit_button(
                "移除勾选商品",
                use_container_width=True
            )

            if remove:

                ids = edited.loc[
                    edited["勾选"],
                    "商品ID"
                ].tolist()

                if ids:

                    delete_pool(ids)

                    st.session_state.pool_revision += 1
                    st.session_state.generated_export = None

                    add_event(f"移除{len(ids)}款待上架商品")

                    refresh("商品已移除。")

            if save or translate or pricing:

                try:

                    selected_rows = edited.index[
                        edited["勾选"]
                    ].tolist()

                    updated = edited.drop(
                        columns=["勾选"]
                    ).copy()

                    updated = validate_pool(updated)

                    for idx in updated.index:

                        if (
                            updated.at[idx, "采购成本(CNY)"]
                            != pool.at[idx, "采购成本(CNY)"]
                            or updated.at[idx, "商品重量(g)"]
                            != pool.at[idx, "商品重量(g)"]
                        ):

                            updated.at[
                                idx, "已核对成本重量"
                            ] = False

                        fields = [
                            "货号", "俄语标题", "俄语描述",
                            "目标定价(RUB)", "活动价(RUB)",
                            "划线原价(RUB)", "商品重量(g)",
                            "采购成本(CNY)", "主图链接",
                            "类目", "库存数量", "发货仓库",
                            "确认划线价真实"
                        ]

                        if any(
                            txt(updated.at[idx, field])
                            != txt(pool.at[idx, field])
                            for field in fields
                        ):

                            updated.at[
                                idx, "上架表已生成"
                            ] = False

                    # 免费批量翻译
                    if translate:

                        if not selected_rows:

                            st.info("请先勾选需要翻译的商品。")

                        else:

                            progress = st.progress(0.0)

                            success = 0

                            for i, idx in enumerate(
                                selected_rows
                            ):

                                title, title_ok = translate_text(
                                    updated.at[
                                        idx, "中文商品名称"
                                    ],
                                    "zh-CN",
                                    "ru"
                                )

                                features = txt(
                                    updated.at[idx, "中文卖点"]
                                )

                                if features:

                                    desc, desc_ok = translate_text(
                                        features,
                                        "zh-CN",
                                        "ru"
                                    )

                                else:

                                    desc = ""
                                    desc_ok = False

                                if title_ok:

                                    updated.at[
                                        idx, "俄语标题"
                                    ] = title

                                if desc_ok:

                                    updated.at[
                                        idx, "俄语描述"
                                    ] = desc

                                if title_ok and desc_ok:

                                    success += 1
                                    state = "已自动翻译"

                                elif title_ok:

                                    state = "标题已译-描述待补"

                                else:

                                    state = "翻译失败-待重试"

                                updated.at[
                                    idx, "翻译状态"
                                ] = state

                                updated.at[
                                    idx, "上架表已生成"
                                ] = False

                                progress.progress(
                                    (i + 1) / len(selected_rows)
                                )

                                # 分批保存，避免中途失败丢失结果
                                update_pool(
                                    updated.loc[[idx]]
                                )

                            add_event(
                                f"完成{success}款标题及卖点翻译"
                            )

                    # 目标净利率反推售价
                    if pricing:

                        for idx, row in updated.iterrows():

                            plan = price_plan(
                                row["采购成本(CNY)"],
                                row["商品重量(g)"]
                            )

                            for field, value in plan.items():

                                updated.at[idx, field] = value

                        add_event(
                            f"自动定价{len(updated)}款商品"
                        )

                    update_pool(
                        validate_pool(updated)
                    )

                    st.session_state.pool_revision += 1
                    st.session_state.generated_export = None

                    refresh("商品库已更新，请检查翻译状态与售价。")

                except Exception as error:

                    st.warning(str(error))

    # --------------------------------------------------------
    # 上架商品利润预览
    # --------------------------------------------------------

    pool = load_pool()

    if pool.empty:
        return

    with st.container(border=True):

        card_title("自动定价与活动利润测算")

        items = []

        for _, row in pool.iterrows():

            profit, margin = unit_profit(
                row["活动价(RUB)"],
                row["采购成本(CNY)"],
                row["商品重量(g)"]
            )

            items.append({
                "商品名称": row["中文商品名称"],
                "日常售价(RUB)": row["目标定价(RUB)"],
                "活动价(RUB)": row["活动价(RUB)"],
                "最低保本价(RUB)": floor_price(
                    row["采购成本(CNY)"],
                    row["商品重量(g)"]
                ),
                "预计净利润(CNY)": round(profit, 2),
                "净利率(%)": round(margin, 2)
            })

        st.dataframe(
            pd.DataFrame(items),
            hide_index=True,
            use_container_width=True
        )

        st.caption(
            "自动定价会保护设定的目标净利率。"
            "划线原价仅为候选值，未经核实不会导出。"
        )

    # --------------------------------------------------------
    # 批量上架草稿生成
    # --------------------------------------------------------

    with st.container(border=True):

        card_title("Ozon批量上架Excel生成")

        mode = st.radio(
            "导出价格类型",
            ["活动成交价", "日常售价"],
            horizontal=True
        )

        try:

            ozon_df, checks = make_ozon_export(
                pool,
                use_promo=(mode == "活动成交价")
            )

        except Exception as error:

            st.warning(f"请先核对商品数字字段：{error}")
            return

        st.dataframe(
            checks.drop(columns=["商品ID"]),
            hide_index=True,
            use_container_width=True
        )

        ready_count = int(
            checks["基础校验通过"].sum()
        )

        st.caption(
            f"基础校验通过 {ready_count}/{len(pool)} 款"
        )

        if st.button(
            "一键生成Ozon批量上架表",
            type="primary",
            use_container_width=True
        ):

            st.session_state.generated_export = {
                "data": excel_bytes({
                    "Ozon俄语上架字段": ozon_df,
                    "库存仓库及校验": checks,
                    "完整商品库": pool
                }),
                "mode": mode
            }

            updated = pool.copy()

            # 标记草稿已生成，不代表正式上架
            updated["上架表已生成"] = True

            update_pool(updated)

            add_event(
                f"生成{len(pool)}款Ozon上架草稿"
            )

            st.success("Excel草稿生成成功。")

        generated = st.session_state.generated_export

        if generated and generated["mode"] == mode:

            st.download_button(
                "下载Ozon批量上架Excel",
                data=generated["data"],
                file_name="Ozon批量上架表V60.xlsx",
                mime=EXCEL_MIME,
                use_container_width=True
            )

        st.caption(
            "该文件为通用俄语字段草稿，"
            "正式上架请使用对应类目的Ozon官方模板。"
        )

    # --------------------------------------------------------
    # 官方类目模板填充
    # --------------------------------------------------------

    with st.container(border=True):

        card_title("Ozon官方类目Excel模板填充")

        template = st.file_uploader(
            "上传Ozon卖家后台下载的官方Excel模板",
            type=["xlsx"],
            key="ozon_official_template"
        )

        ready = checks[
            checks["基础校验通过"]
        ]

        if ready.empty:

            st.info(
                "请先完成商品俄语标题、描述、类目、主图，"
                "并核实实际成本和重量。"
            )
            return

        category = st.selectbox(
            "选择本次上架类目",
            ready["类目"].unique().tolist()
        )

        skus = ready.loc[
            ready["类目"] == category,
            "货号"
        ]

        category_data = ozon_df[
            ozon_df["Артикул"].isin(skus)
        ]

        if template is None:
            return

        try:

            content = template.getvalue()

            workbook = load_workbook(
                io.BytesIO(content)
            )

            sheet = st.selectbox(
                "官方模板工作表",
                workbook.sheetnames
            )

            ws = workbook[sheet]

            head = st.number_input(
                "官方字段所在行",
                min_value=1,
                max_value=100,
                value=1
            )

            start = st.number_input(
                "商品数据起始空白行",
                min_value=2,
                max_value=100000,
                value=2
            )

            headers = {
                0: "不填写"
            }

            for idx in range(
                1,
                min(ws.max_column, 500) + 1
            ):

                headers[idx] = txt(
                    ws.cell(row=head, column=idx).value
                )

            workbook.close()

            options = list(headers.keys())

            mapping = {}

            for field in OZON_HEADERS:

                match = next(
                    (
                        idx
                        for idx, value in headers.items()
                        if idx > 0
                        and header_key(value) == header_key(field)
                    ),
                    0
                )

                mapping[field] = st.selectbox(
                    field,
                    options,
                    index=options.index(match),
                    format_func=lambda x:
                        "不填写"
                        if x == 0
                        else (
                            get_column_letter(x)
                            + "列："
                            + headers[x]
                        ),
                    key=(
                        f"official_{sheet}_{head}_{field}"
                    )
                )

            confirmed = st.checkbox(
                "确认类目、价格币种、重量单位及字段映射正确"
            )

            required = [
                field for field in OZON_HEADERS
                if field != "Цена до скидки"
            ]

            if confirmed:

                if start <= head:

                    st.info("数据起始行必须位于表头之后。")

                elif any(
                    mapping[field] == 0
                    for field in required
                ):

                    st.info("请完成基础字段映射。")

                else:

                    filled = fill_template(
                        content,
                        sheet,
                        start,
                        mapping,
                        category_data
                    )

                    st.download_button(
                        "导出已填充官方类目模板",
                        data=filled,
                        file_name="Ozon官方类目上传模板.xlsx",
                        mime=EXCEL_MIME,
                        use_container_width=True
                    )

            st.caption(
                "正式上传前还需补齐官方类目的必填属性。"
                "复杂Excel模板的特殊功能可能无法完整保留。"
            )

        except Exception as error:

            st.warning(f"官方模板处理提示：{error}")


# ============================================================
# PAGE 4：店铺诊断与促单
# ============================================================

def diagnosis_page():

    page_header(
        "店铺诊断与促单",
        "流量漏斗 · 商品瓶颈 · 利润保护式改价"
    )

    with st.container(border=True):

        card_title("Ozon后台真实流量报表接入")

        upload = st.file_uploader(
            "上传商品表现或流量转化报表",
            type=["xlsx", "xls", "csv"],
            key="traffic_upload"
        )

        if upload is not None:

            try:

                sheet = 0

                if upload.name.lower().endswith(
                    (".xlsx", ".xls")
                ):

                    sheet = st.selectbox(
                        "流量报表工作表",
                        excel_sheet_names(
                            upload.getvalue(),
                            upload.name
                        )
                    )

                raw = read_raw(
                    upload.getvalue(),
                    upload.name,
                    sheet
                )

                if raw.empty:

                    st.info("流量报表没有数据。")

                else:

                    auto_map, auto_skip = traffic_mapping(raw)

                    skip = st.number_input(
                        "跳过表头及说明行数",
                        min_value=0,
                        max_value=len(raw),
                        value=min(auto_skip, len(raw))
                    )

                    mapping = {}

                    options = [None] + list(raw.columns)

                    columns = st.columns(3)

                    for i, field in enumerate(TRAFFIC_FIELDS):

                        col = auto_map.get(field)

                        mapping[field] = columns[i % 3].selectbox(
                            field,
                            options,
                            index=options.index(col),
                            format_func=lambda x:
                                "不指定"
                                if x is None
                                else get_column_letter(x + 1) + "列",
                            key=(
                                "traffic_"
                                + digest(upload.name)
                                + field
                            )
                        )

                    with st.expander("查看原始报表"):

                        st.dataframe(
                            raw.head(15),
                            use_container_width=True
                        )

                    if st.button(
                        "自动诊断店铺商品",
                        type="primary",
                        use_container_width=True
                    ):

                        used = [
                            x for x in mapping.values()
                            if x is not None
                        ]

                        if len(used) != len(set(used)):

                            st.info("字段映射存在重复列。")

                        else:

                            traffic = prepare_traffic(
                                raw,
                                mapping,
                                skip
                            )

                            if traffic.empty:

                                st.info(
                                    "暂无完整有效的曝光、点击、"
                                    "订单记录，请检查映射。"
                                )

                            else:

                                save_report(
                                    "traffic_data",
                                    traffic
                                )

                                add_event(
                                    f"导入{len(traffic)}条店铺流量记录"
                                )

                                refresh("店铺流量报表导入成功。")

            except Exception as error:

                st.warning(f"读取提示：{error}")

    traffic = load_report("traffic_data")

    if traffic.empty:

        st.info("尚未导入真实店铺流量报表。")
        return

    needed = [
        "商品名称", "曝光量",
        "点击量", "订单量"
    ]

    if any(field not in traffic for field in needed):

        st.info("请重新导入并映射历史流量报表。")
        return

    pool = load_pool()
    result = diagnose(traffic, pool)

    exposure = traffic["曝光量"].sum()
    clicks = traffic["点击量"].sum()
    orders = traffic["订单量"].sum()

    with st.container(border=True):

        cols = st.columns(5)

        cols[0].metric("商品曝光", f"{exposure:,.0f}")
        cols[1].metric("商品点击", f"{clicks:,.0f}")
        cols[2].metric("订单数量", f"{orders:,.0f}")

        cols[3].metric(
            "点击率",
            f"{ratio(clicks, exposure):.2f}%"
            if exposure else "—"
        )

        cols[4].metric(
            "订单转化率",
            f"{ratio(orders, clicks):.2f}%"
            if clicks else "—"
        )

    left, right = st.columns(2)

    with left:

        with st.container(border=True):

            card_title("店铺销售转化漏斗")

            if exposure >= clicks >= orders and exposure > 0:

                fig = go.Figure(go.Funnel(
                    y=[
                        "曝光量",
                        "点击量",
                        "订单量"
                    ],
                    x=[
                        exposure,
                        clicks,
                        orders
                    ],
                    marker=dict(
                        color=[BLUE, "#79A9FF", GREEN]
                    ),
                    textinfo="value+percent initial"
                ))

                st.plotly_chart(
                    style_chart(fig, 300),
                    use_container_width=True
                )

            else:

                st.info(
                    "当前数据为零或统计口径不适合绘制漏斗。"
                )

    with right:

        with st.container(border=True):

            card_title("商品运营问题分布")

            counts = result["诊断结果"].value_counts()

            fig = px.bar(
                x=counts.values,
                y=counts.index,
                orientation="h",
                labels={
                    "x": "商品数量",
                    "y": "诊断问题"
                },
                color_discrete_sequence=[BLUE]
            )

            st.plotly_chart(
                style_chart(fig, 300),
                use_container_width=True
            )

    with st.container(border=True):

        card_title("逐商品智能诊断与促单方案")

        st.dataframe(
            result,
            hide_index=True,
            use_container_width=True,
            height=420
        )

    with st.container(border=True):

        card_title("运营任务执行清单")

        tasks = result[
            result["优先级"] != "P3"
        ].copy()

        tasks.insert(0, "已完成", False)

        tasks["负责人"] = ""
        tasks["复盘记录"] = ""

        edited = st.data_editor(
            tasks,
            hide_index=True,
            use_container_width=True,
            disabled=[
                field for field in tasks.columns
                if field not in [
                    "已完成", "负责人", "复盘记录"
                ]
            ],
            key="task_" + digest(
                tasks.to_json(
                    orient="records",
                    force_ascii=False
                )
            )
        )

        download_excel(
            "导出诊断及改价执行清单",
            "Ozon诊断促单方案V60.xlsx",
            {
                "商品诊断": result,
                "运营执行清单": edited
            },
            "diagnosis_export"
        )

    st.caption(
        "5%和8%降价为运营测试假设。"
        "只有匹配已核实成本的商品才生成具体改价金额。"
        "系统不会自动修改Ozon平台价格。"
    )


# ============================================================
# 19. 离线俄语客服模板库
# 25种常见客服场景
# ============================================================

SERVICE_LIBRARY = [
    (
        "售前咨询", "товар|咨询|商品",
        "Здравствуйте! Уточните, пожалуйста, Ваш вопрос.",
        "您好！请进一步说明您想咨询的问题。"
    ),
    (
        "商品材质", "материал|состав|шерсть|材质",
        "Пожалуйста, ознакомьтесь с составом товара в его карточке.",
        "请查看商品详情中的材质成分。"
    ),
    (
        "商品尺寸", "размер|длина|ширина|尺寸",
        "Размеры указаны в характеристиках товара.",
        "商品尺寸请查看商品属性。"
    ),
    (
        "商品颜色", "цвет|оттенок|颜色",
        "Пожалуйста, выберите нужный цвет в карточке товара.",
        "请在商品页面选择所需颜色。"
    ),
    (
        "询问库存", "наличие|наличии|库存",
        "Актуальное наличие товара отображается на Ozon.",
        "最新库存以Ozon页面显示为准。"
    ),
    (
        "询问补货", "когда появится|补货",
        "Точная дата пополнения пока не подтверждена.",
        "目前具体补货日期尚未确认。"
    ),
    (
        "询问售价", "цена|стоимость|价格",
        "Актуальная цена указана на странице товара.",
        "当前价格以商品页面为准。"
    ),
    (
        "询问折扣", "скидка|акция|折扣",
        "Доступные скидки отображаются при оформлении заказа.",
        "可用优惠请查看订单结算页面。"
    ),
    (
        "物流查询", "где мой заказ|отследить|物流",
        "Актуальный статус доставки можно проверить в разделе заказов Ozon.",
        "您可以在Ozon订单页面查看最新物流状态。"
    ),
    (
        "催促发货", "когда отправите|не отправили|催发货",
        "Понимаем Ваше ожидание. Постараемся уточнить информацию об отправке.",
        "我们理解您的等待，会尽力核实发货情况。"
    ),
    (
        "送达时间", "когда доставят|срок доставки|送达",
        "Предполагаемая дата доставки указана в Вашем заказе.",
        "预计送达时间请查看订单页面。"
    ),
    (
        "物流延迟", "задержка|долго|延迟",
        "Нам жаль, что доставка занимает больше времени. Спасибо за терпение.",
        "很抱歉配送时间超出预期，感谢您的耐心等待。"
    ),
    (
        "未收到商品", "не получил|не пришел|未收到",
        "Проверьте статус заказа и при необходимости обратитесь в поддержку Ozon.",
        "请检查订单状态，必要时联系Ozon客服。"
    ),
    (
        "包装破损", "повреждена упаковка|破损",
        "Приносим извинения. Пожалуйста, зафиксируйте состояние товара и оформите обращение через Ozon.",
        "很抱歉，请记录商品状态并通过Ozon提交申请。"
    ),
    (
        "商品发错", "не тот товар|перепутали|发错",
        "Нам жаль, что возникла такая ситуация. Уточните, пожалуйста, чем товар отличается от заказанного.",
        "很抱歉，请说明收到的商品与所订商品的差异。"
    ),
    (
        "质量问题", "брак|дефект|质量|瑕疵",
        "Пожалуйста, опишите обнаруженный дефект. Постараемся помочь в рамках правил Ozon.",
        "请描述具体瑕疵，我们会根据平台规则协助处理。"
    ),
    (
        "尺寸不合适", "не подошел размер|尺寸不合适",
        "Нам жаль, что размер Вам не подошёл. Проверьте доступные варианты возврата.",
        "很遗憾尺寸不合适，请查看订单中的退货选项。"
    ),
    (
        "申请退货", "вернуть товар|возврат товара|退货",
        "Для оформления возврата откройте заказ и следуйте инструкциям Ozon.",
        "如需退货，请打开订单并按照Ozon指引操作。"
    ),
    (
        "申请退款", "вернуть деньги|возврат денег|退款",
        "Пожалуйста, оформите обращение по возврату средств через Ozon.",
        "请通过Ozon订单页面提交退款申请。"
    ),
    (
        "退款进度", "когда вернут деньги|деньги не вернули|退款进度",
        "Статус возврата средств можно проверить в заказе или уточнить у поддержки Ozon.",
        "退款进度请查看订单状态或联系平台客服。"
    ),
    (
        "取消订单", "отменить заказ|отмена|取消订单",
        "Возможность отмены зависит от текущего статуса заказа.",
        "能否取消订单取决于订单当前状态。"
    ),
    (
        "好评感谢", "спасибо|отлично|понравилось|好评",
        "Большое спасибо за Ваш отзыв! Благодарим Вас за доверие.",
        "非常感谢您的评价，感谢您的信任。"
    ),
    (
        "中评沟通", "нормально|неплохо|中评",
        "Спасибо за Ваш отзыв! Будем благодарны за уточнение, что можно улучшить.",
        "感谢您的评价，欢迎告诉我们可以改进的地方。"
    ),
    (
        "差评挽回", "не понравилось|не рекомендую|плохо|差评",
        "Нам жаль, что товар не оправдал Ваших ожиданий. Уточните, пожалуйста, что именно Вас не устроило.",
        "很遗憾商品未达到您的预期，请说明具体不满意的地方。"
    ),
    (
        "通用问题", "",
        "Здравствуйте! Спасибо за обращение. Уточните, пожалуйста, Ваш вопрос.",
        "您好！感谢您的咨询，请进一步说明问题。"
    )
]


def match_service(message):

    text = norm(message).casefold().replace("ё", "е")

    scored = []

    for item in SERVICE_LIBRARY:

        score = sum(
            len(word) ** 2
            for word in item[1].split("|")
            if word
            and word.casefold().replace("ё", "е") in text
        )

        if item[0] == "好评感谢" and any(
            x in text for x in [
                "не понравилось",
                "не рекомендую",
                "不满意",
                "差评"
            ]
        ):

            score = 0

        if score > 0:
            scored.append((score, item))

    if not scored:
        return SERVICE_LIBRARY[-1]

    return max(
        scored,
        key=lambda x: x[0]
    )[1]


# ============================================================
# PAGE 5：双语客服与评价
# ============================================================

def service_page():

    page_header(
        "双语客服与评价",
        "俄语自动译中文 · 中文自动译俄语 · 离线客服话术"
    )

    allow = st.checkbox(
        "允许将本次输入发送至Google翻译服务",
        value=False,
        key="service_translation_permission"
    )

    st.caption(
        "请先删除买家的姓名、电话、地址、"
        "订单号等个人信息，再使用翻译功能。"
    )

    left, right = st.columns(2)

    with left:

        with st.container(border=True):

            card_title("买家俄语消息 → 中文翻译")

            message = st.text_area(
                "粘贴买家俄语消息或评价",
                height=160,
                placeholder="Здравствуйте! Где мой заказ?"
            )

            if st.button(
                "一键翻译成中文",
                type="primary",
                disabled=not allow,
                use_container_width=True
            ):

                translation, success = translate_text(
                    message,
                    "ru",
                    "zh-CN"
                )

                st.session_state.buyer_translation = translation

                if not success:

                    st.info(
                        "可使用下方离线场景话术作为替代。"
                    )

            st.text_area(
                "中文翻译结果",
                value=st.session_state.buyer_translation,
                height=130,
                disabled=True
            )

    with right:

        with st.container(border=True):

            card_title("中文回复 → 礼貌俄语")

            reply_cn = st.text_area(
                "输入需要回复买家的中文内容",
                height=160,
                placeholder=(
                    "您好，感谢您的耐心等待，"
                    "请查看订单页面的最新物流状态。"
                )
            )

            if st.button(
                "一键生成礼貌俄语回复",
                type="primary",
                disabled=not allow,
                use_container_width=True
            ):

                reply, success = translate_text(
                    reply_cn,
                    "zh-CN",
                    "ru"
                )

                st.session_state.reply_translation = (
                    russian_polite(reply)
                    if success
                    else reply
                )

            st.code(
                st.session_state.reply_translation
                or "俄语回复将在此处显示",
                language=None
            )

            st.caption("点击代码框右上角即可复制。")

    # --------------------------------------------------------
    # 离线客服模板
    # --------------------------------------------------------

    with st.container(border=True):

        card_title("智能客服场景匹配")

        scene = st.selectbox(
            "选择客服场景",
            ["自动识别"]
            + [item[0] for item in SERVICE_LIBRARY]
        )

        if scene == "自动识别":

            item = match_service(message)

        else:

            item = next(
                row for row in SERVICE_LIBRARY
                if row[0] == scene
            )

        st.success("推荐场景：" + item[0])

        c1, c2 = st.columns(2)

        with c1:

            st.markdown("**俄语标准回复**")

            st.code(
                item[2],
                language=None
            )

        with c2:

            st.markdown("**中文对照**")

            st.write(item[3])

        if st.button(
            "加入客服待办",
            use_container_width=True
        ):

            if not message.strip():

                st.info("请先输入买家消息。")

            else:

                save_customer_task(
                    message,
                    st.session_state.buyer_translation,
                    item[2]
                )

                add_event(
                    "新增俄语客服待办",
                    "待处理"
                )

                snapshot()

                refresh("已加入本地客服待办。")

    # --------------------------------------------------------
    # 客服咨询待办管理
    # --------------------------------------------------------

    with st.container(border=True):

        card_title("待处理俄语咨询管理")

        tasks = load_customer_tasks()

        st.metric(
            "待处理咨询",
            pending_messages()
        )

        if not tasks.empty:

            edited = st.data_editor(
                tasks,
                hide_index=True,
                use_container_width=True,
                disabled=[
                    field for field in tasks.columns
                    if field != "状态"
                ],
                column_config={
                    "状态":
                        st.column_config.SelectboxColumn(
                            options=["待处理", "已完成"],
                            required=True
                        )
                },
                key="service_tasks_" + digest(
                    tasks.to_json(
                        orient="records",
                        force_ascii=False
                    )
                )
            )

            if st.button("保存客服处理状态"):

                with db() as conn:

                    for _, row in edited.iterrows():

                        conn.execute("""
                            UPDATE customer_tasks
                            SET status = ?
                            WHERE id = ?
                        """, (
                            row["状态"],
                            int(row["id"])
                        ))

                add_event("更新客服待办处理状态")

                snapshot()

                refresh("客服状态已更新。")

        else:

            st.info("目前没有本地客服待办。")

    with st.expander("查看全部25种中俄双语客服话术"):

        query = st.text_input(
            "搜索关键词",
            placeholder="退款、物流、材质、好评"
        )

        for item in SERVICE_LIBRARY:

            if (
                query
                and query.casefold()
                not in " ".join(item).casefold()
            ):

                continue

            st.markdown("**" + item[0] + "**")

            st.code(item[2], language=None)

            st.write(item[3])

            st.divider()

        download_excel(
            "导出完整中俄双语客服话术",
            "Ozon中俄双语客服话术库.xlsx",
            {
                "客服话术": pd.DataFrame(
                    SERVICE_LIBRARY,
                    columns=[
                        "客服场景",
                        "关键词",
                        "俄语回复",
                        "中文对照"
                    ]
                )
            },
            "service_library_export"
        )

    st.caption(
        "离线关键词匹配不是完整翻译。"
        "在线翻译可能存在语义偏差，发送前请人工核对。"
        "本系统不会自动发送买家消息。"
    )


# ============================================================
# 20. 页面路由
# ============================================================

try:

    if page == "数据驾驶舱":

        dashboard_page()

    elif page == "影刀抓数与智能选品":

        selection_page()

    elif page == "自动译俄语上架":

        listing_page()

    elif page == "店铺诊断与促单":

        diagnosis_page()

    elif page == "双语客服与评价":

        service_page()

except Exception as error:

    st.warning(
        f"当前模块处理提示：{error}"
    )

    st.info(
        "请检查数据格式或财务参数，"
        "也可以切换其他运营模块继续使用。"
    )


# ============================================================
# 21. 系统页脚
# ============================================================

st.markdown("""
<div style="
    text-align:center;
    color:#A0ABBC;
    font-size:12px;
    padding:25px 0 10px 0;
">
    Ozon 智选 ERP V6.0 · 智能跨境电商运营系统
    · Streamlit + SQLite + Plotly
    · 非Ozon官方软件
</div>
""", unsafe_allow_html=True)
python -m pip install -r requirements.txt
python -m streamlit run app.py
