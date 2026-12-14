# -*- coding: utf-8 -*-
# ============================================================
# 鹤芸呈 ERP V8.1
# 真实品牌Logo · 翡翠绿商业SaaS驾驶舱
# 影刀Excel自动同步 · Ozon智能选品 · 中俄双向翻译
# ============================================================

import io
import re
import csv
import json
import math
import html
import base64
import hashlib
import sqlite3
import unicodedata

from pathlib import Path
from datetime import datetime, date, timedelta
from contextlib import contextmanager
from urllib.parse import urlsplit

import pandas as pd
import streamlit as st
import plotly.graph_objects as go

from streamlit_option_menu import option_menu
from deep_translator import GoogleTranslator
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


# ============================================================
# 01. 系统基础配置与真实Logo自动加载
# ============================================================

BASE_DIR = Path(__file__).resolve().parent

AUTO_FILE = BASE_DIR / "ozon_auto_data.xlsx"
MONITOR_FILE = BASE_DIR / "store_monitor.json"
DB_FILE = BASE_DIR / "ozon_erp.db"

PREFERRED_LOGO = "2026-12-15 07.30.55.jpg"

GREEN = "#0F6C5D"
EMERALD = "#00E676"
TEAL = "#20B89A"
BLUE = "#4389F8"
RED = "#EF5350"
ORANGE = "#F59E0B"
PURPLE = "#8B72F6"
TEXT = "#243447"
MUTED = "#8492A6"
BG = "#F4F6F9"

EXCEL_MIME = (
    "application/vnd.openxmlformats-officedocument."
    "spreadsheetml.sheet"
)


def logo_candidates():
    """优先指定Logo，其次logo.png，最后目录内其他图片。"""

    paths = [
        BASE_DIR / PREFERRED_LOGO,
        BASE_DIR / "logo.png"
    ]

    try:
        paths.extend(sorted(
            (
                p for p in BASE_DIR.iterdir()
                if p.is_file()
                and p.suffix.lower() in (
                    ".jpg", ".jpeg", ".png"
                )
            ),
            key=lambda p: p.name.casefold()
        ))
    except OSError:
        pass

    return list(dict.fromkeys(paths))


def read_logo(path):
    """读取Logo字节，并识别真实图片格式。"""

    try:
        if not path.is_file():
            return None, None

        content = path.read_bytes()

        if (
            content.startswith(b"\x89PNG\r\n\x1a\n")
            and b"IEND" in content[-32:]
        ):
            return content, "image/png"

        if (
            content.startswith(b"\xff\xd8\xff")
            and content.rstrip().endswith(b"\xff\xd9")
        ):
            return content, "image/jpeg"

    except OSError:
        pass

    return None, None


LOGO_PATH = None
LOGO_BYTES = None
LOGO_MIME = None

# 浏览器标签页自动使用真实Logo
# 必须在其他Streamlit页面组件之前执行

for candidate in logo_candidates():

    content, mime = read_logo(candidate)

    if content is None:
        continue

    try:
        st.set_page_config(
            page_title="鹤芸呈 ERP",
            page_icon=io.BytesIO(content),
            layout="wide",
            initial_sidebar_state="expanded"
        )

        LOGO_PATH = candidate
        LOGO_BYTES = content
        LOGO_MIME = mime
        break

    except Exception:
        continue

# 找不到可用图片时使用备用图标
if LOGO_BYTES is None:

    st.set_page_config(
        page_title="鹤芸呈 ERP",
        page_icon="🌿",
        layout="wide",
        initial_sidebar_state="expanded"
    )


def brand_html():
    """Base64内嵌真实图片，避免本地路径无法显示。"""

    if LOGO_BYTES is not None:

        encoded = base64.b64encode(
            LOGO_BYTES
        ).decode("ascii")

        logo = (
            f'<img class="brand-image" '
            f'src="data:{LOGO_MIME};base64,{encoded}" '
            f'alt="鹤芸呈品牌Logo">'
        )

    else:

        logo = (
            '<div class="brand-fallback">鹤</div>'
        )

    return f"""
    <div class="brand-card">
        {logo}
        <div class="brand-content">
            <div class="brand-name">鹤芸呈 ERP</div>
            <div class="brand-subtitle">
                HEYUNCHENG SMART ERP
            </div>
        </div>
    </div>
    """


PAGES = [
    "工作台驾驶舱",
    "影刀抓数与选品",
    "自动译俄语上架",
    "店铺异常诊断",
    "双语客服与评价"
]


# ============================================================
# 02. 商业ERP视觉样式
# ============================================================

st.markdown("""
<style>

:root {
    --erp-green: #0F6C5D;
    --erp-bg: #F4F6F9;
    --erp-text: #243447;
}

.stApp {
    background: #F4F6F9;
    color: #243447;
}

[data-testid="stHeader"] {
    background: transparent !important;
}

[data-testid="stDecoration"] {
    display: none !important;
}

[data-testid="stToolbar"] {
    visibility: hidden;
}

#MainMenu, footer {
    visibility: hidden;
}

.block-container {
    max-width: 100% !important;
    padding: 1.8rem 1.8rem 2rem;
}

[data-testid="stSidebar"] {
    background: #FFFFFF !important;
    border-right: 1px solid #E8EDF2;
}

[data-testid="stSidebar"] > div {
    background: #FFFFFF;
}

[data-testid="stSidebar"] [data-testid="stVerticalBlock"] {
    gap: 0.65rem;
}

[data-testid="stVerticalBlockBorderWrapper"],
div[data-testid="stVerticalBlock"][style*="border"] {
    background: #FFFFFF;
    border-radius: 10px !important;
    border-color: #E8EDF2 !important;
    box-shadow: 0 2px 8px rgba(0,0,0,0.04);
}

[data-testid="stDataFrame"] {
    background-color: #FFFFFF;
    border-radius: 8px;
}

.stButton > button,
.stDownloadButton > button {
    min-height: 42px;
    border-radius: 8px;
    font-weight: 600;
}

.stButton > button[kind="primary"] {
    background: #0F6C5D;
    color: #FFFFFF;
    border-color: #0F6C5D;
}

.stButton > button:hover {
    border-color: #20B89A;
}

[data-testid="stTextInput"] input {
    border-radius: 20px;
}

h1,h2,h3,h4 {
    color: #243447;
}

/* 真实品牌Logo */

.brand-card {
    display: flex;
    flex-direction: row;
    align-items: center;
    justify-content: flex-start;
    gap: 11px;
    padding: 14px 6px 20px;
    margin-bottom: 10px;
}

.brand-image {
    display: block;
    width: 48px !important;
    height: 48px !important;
    min-width: 48px;
    flex-shrink: 0;
    object-fit: contain;
    background: #FFFFFF;
    border-radius: 12px;
    border: 1px solid rgba(0,230,118,0.25);
    box-shadow: 0 3px 12px rgba(15,108,93,0.18);
}

.brand-fallback {
    width: 48px;
    height: 48px;
    flex-shrink: 0;
    border-radius: 12px;
    background: linear-gradient(
        145deg,#064E3B,#0F6C5D,#20B89A
    );
    display: flex;
    align-items: center;
    justify-content: center;
    color: #FFFFFF;
    font-size: 25px;
    font-weight: 900;
}

.brand-content {
    min-width: 0;
}

/* 翡翠绿品牌发光渐变文字 */

.brand-name {
    font-size: 23px;
    font-weight: 900;
    letter-spacing: 0.5px;
    line-height: 1.35;
    color: #00E676;
    background: linear-gradient(
        100deg,
        #00A85A 0%,
        #00E676 50%,
        #20CF87 100%
    );
    -webkit-background-clip: text;
    background-clip: text;
    -webkit-text-fill-color: transparent;
    text-shadow: 0 0 12px rgba(0,230,118,0.5);
    white-space: nowrap;
}

.brand-subtitle {
    font-size: 9px;
    font-weight: 500;
    color: #8492A6;
    letter-spacing: 0.8px;
    margin-top: 4px;
}

.greeting {
    font-size: 28px;
    font-weight: 750;
    color: #243447;
}

.subtitle {
    font-size: 13px;
    color: #8492A6;
    margin-bottom: 15px;
}

.card-title {
    font-size: 15px;
    font-weight: 750;
    color: #243447;
    margin-bottom: 14px;
}

.kpi-label {
    font-size: 13px;
    color: #8492A6;
    margin: 5px 0 4px;
}

.kpi-value {
    font-size: 28px;
    font-weight: 800;
    color: #243447;
    line-height: 1.3;
}

.kpi-icon {
    width: 35px;
    height: 35px;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    border-radius: 9px;
    font-size: 19px;
}

.sync-ok {
    padding: 12px 16px;
    border-radius: 9px;
    background: #E9F8F1;
    color: #0F6C5D;
    border: 1px solid #D1EDE1;
    font-size: 13px;
    margin-bottom: 14px;
}

.sync-wait {
    padding: 12px 16px;
    border-radius: 9px;
    background: #FFFFFF;
    color: #8492A6;
    border: 1px solid #E5EAF0;
    font-size: 13px;
    margin-bottom: 14px;
}

.flow-wrap {
    display: flex;
    justify-content: space-between;
    align-items: flex-start;
    gap: 5px;
    margin: 10px 0 20px;
}

.flow-node {
    flex: 1;
    text-align: center;
    min-width: 0;
}

.flow-circle {
    width: 13px;
    height: 13px;
    border-radius: 50%;
    margin: 8px auto;
}

.flow-number {
    font-size: 23px;
    font-weight: 800;
    color: #243447;
}

.flow-label {
    font-size: 11px;
    color: #8492A6;
    overflow-wrap: anywhere;
}

.flow-arrow {
    color: #B2C1CB;
    padding-top: 10px;
}

.notice-item {
    display: flex;
    gap: 10px;
    align-items: flex-start;
    padding: 12px 0;
    border-bottom: 1px solid #EDF1F5;
}

.notice-dot {
    width: 8px;
    height: 8px;
    border-radius: 50%;
    flex-shrink: 0;
    margin-top: 6px;
}

.notice-text {
    font-size: 13px;
    color: #42536A;
    overflow-wrap: anywhere;
}

.notice-time {
    font-size: 11px;
    color: #A0ADBD;
    margin-top: 4px;
}

.erp-table {
    width: 100%;
    font-size: 12px;
    border-collapse: collapse;
}

.erp-table th {
    background: #F5F8FB;
    color: #8492A6;
    font-weight: 600;
}

.erp-table td,
.erp-table th {
    text-align: left;
    border-bottom: 1px solid #EDF1F5;
    padding: 11px 8px;
}

.progress-track {
    background: #EAF1F1;
    border-radius: 10px;
    width: 85px;
    height: 7px;
    overflow: hidden;
    display: inline-block;
}

.progress-fill {
    height: 7px;
    border-radius: 10px;
    background: linear-gradient(
        90deg,#0F6C5D,#30C8A7
    );
}

.pill {
    padding: 4px 8px;
    border-radius: 20px;
    font-size: 11px;
    white-space: nowrap;
}

.pill-green {
    background: #E4F6EE;
    color: #0F6C5D;
}

.pill-orange {
    background: #FFF2DD;
    color: #B77915;
}

.pill-red {
    background: #FDEBEC;
    color: #E05252;
}

.pill-gray {
    background: #EDF1F5;
    color: #8492A6;
}

.system-status {
    background: #EAF8F1;
    border-radius: 9px;
    color: #0F6C5D;
    padding: 13px;
    margin-top: 18px;
    font-size: 12px;
}

</style>
""", unsafe_allow_html=True)


# ============================================================
# 03. SQLite数据库
# 兼容原有V6.0、V6.1及V8.0数据库
# ============================================================

@contextmanager
def db():

    conn = sqlite3.connect(
        str(DB_FILE), timeout=30
    )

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
        CREATE TABLE IF NOT EXISTS imported_reports (
            report_name TEXT PRIMARY KEY,
            payload TEXT NOT NULL,
            updated_at TEXT DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS listing_pool (
            product_id TEXT PRIMARY KEY,
            payload TEXT NOT NULL,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at TEXT DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS sync_metadata (
            name TEXT PRIMARY KEY,
            value TEXT NOT NULL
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

        CREATE TABLE IF NOT EXISTS v8_translation_cache (
            cache_key TEXT PRIMARY KEY,
            result TEXT NOT NULL
        );
        """)


def now():

    return datetime.now().strftime(
        "%Y-%m-%d %H:%M:%S"
    )


def save_report_conn(conn, name, df):

    conn.execute("""
        INSERT INTO imported_reports
        (report_name, payload)
        VALUES (?, ?)
        ON CONFLICT(report_name)
        DO UPDATE SET
            payload = excluded.payload,
            updated_at = CURRENT_TIMESTAMP
    """, (
        name,
        df.to_json(
            orient="records",
            force_ascii=False,
            date_format="iso"
        )
    ))


def save_report(name, df):

    with db() as conn:
        save_report_conn(conn, name, df)


def load_report_conn(conn, name):

    row = conn.execute("""
        SELECT payload
        FROM imported_reports
        WHERE report_name = ?
    """, (name,)).fetchone()

    return (
        pd.DataFrame(json.loads(row[0]))
        if row else pd.DataFrame()
    )


def load_report(name):

    with db() as conn:
        return load_report_conn(conn, name)


def meta_conn(conn, key, default=""):

    row = conn.execute("""
        SELECT value
        FROM sync_metadata
        WHERE name = ?
    """, (key,)).fetchone()

    return row[0] if row else default


def meta(key, default=""):

    with db() as conn:
        return meta_conn(conn, key, default)


def set_meta_conn(conn, key, value):

    conn.execute("""
        INSERT INTO sync_metadata(name, value)
        VALUES (?, ?)
        ON CONFLICT(name)
        DO UPDATE SET value = excluded.value
    """, (key, str(value)))


def log_conn(conn, message, status="完成"):

    conn.execute("""
        INSERT INTO operation_events
        (event_time, event_name, event_status)
        VALUES (?, ?, ?)
    """, (now(), message, status))


def log_event(message, status="完成"):

    with db() as conn:
        log_conn(conn, message, status)


def load_events():

    with db() as conn:

        return pd.read_sql_query("""
            SELECT
                event_time AS 时间,
                event_name AS 动态,
                event_status AS 状态
            FROM operation_events
            ORDER BY id DESC
            LIMIT 10
        """, conn)


init_db()


# ============================================================
# 04. 左侧真实品牌Logo与导航
# ============================================================

def jump_to(index):

    st.session_state["navigation_request"] = index


with st.sidebar:

    # 使用真实图片，不再使用旧版SVG图标
    st.markdown(
        brand_html(),
        unsafe_allow_html=True
    )

    requested_page = st.session_state.pop(
        "navigation_request", None
    )

    page = option_menu(
        menu_title=None,
        options=PAGES,
        icons=[
            "grid-1x2",
            "database",
            "translate",
            "activity",
            "chat-dots"
        ],
        default_index=0,
        manual_select=requested_page,
        key="main_navigation",
        styles={
            "container": {
                "padding": "0px",
                "background-color": "#FFFFFF"
            },
            "icon": {
                "font-size": "17px"
            },
            "nav-link": {
                "font-size": "14px",
                "text-align": "left",
                "padding": "13px 12px",
                "margin": "5px 0px",
                "border-radius": "24px",
                "--hover-color": "#E9F6F1"
            },
            "nav-link-selected": {
                "background-color": "#0F6C5D",
                "color": "#FFFFFF",
                "border-radius": "24px",
                "font-weight": "600"
            }
        }
    )

    st.divider()

    with st.expander("财务核算参数", expanded=True):

        exchange_rate = st.number_input(
            "人民币兑卢布汇率",
            min_value=0.01,
            value=13.5,
            step=0.1
        )

        commission = st.slider(
            "Ozon佣金率（%）",
            0.0, 60.0, 15.0
        )

        withdrawal = st.slider(
            "提现汇损率（%）",
            0.0, 20.0, 2.0
        )

        first_fee = st.slider(
            "物流基础费用（元）",
            0.0, 100.0, 15.0
        )

        extra_fee = st.slider(
            "每100克续重费（元）",
            0.0, 30.0, 3.0
        )

        other_fee = st.number_input(
            "其他单件费用（元）",
            min_value=0.0,
            value=0.0
        )

    with st.expander("智能估算参数"):

        cost_ratio = st.slider(
            "预估采购成本比例（%）",
            0, 100, 35
        )

        default_weight = st.number_input(
            "默认商品重量（克）",
            min_value=1,
            value=350,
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

    with st.expander("选品及定价策略"):

        min_profit = st.number_input(
            "最低单件净利润（元）",
            value=15.0
        )

        min_margin = st.slider(
            "最低净利率（%）",
            0, 80, 20
        )

        target_margin = st.slider(
            "目标上架净利率（%）",
            0, 80, 25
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

        allow_estimates = st.checkbox(
            "估算数据参与初步筛选",
            value=True
        )

    st.markdown("""
        <div class="system-status">
            ● 新店免API模式 · 运行中
            <br>GitHub文件自动同步
            <br>鹤芸呈 ERP V8.1
        </div>
    """, unsafe_allow_html=True)

    if LOGO_PATH is not None:

        st.caption(
            "品牌图片：" + LOGO_PATH.name
        )

    else:

        st.caption("未找到品牌图片，使用备用标志")

    st.caption(
        "汇率及平台费用为可调整测算参数。"
    )


# ============================================================
# 05. 通用数据清洗
# ============================================================

def txt(value):

    if value is None:
        return ""

    if pd.isna(value):
        return ""

    return str(value).strip()


def norm(value):

    return unicodedata.normalize(
        "NFKC", txt(value)
    ).strip()


def digest(value):

    return hashlib.sha256(
        str(value).encode("utf-8")
    ).hexdigest()[:20]


def header_key(value):

    return re.sub(
        r"[\s_\-(),.，。:/]+",
        "",
        norm(value).casefold()
    )


def get_url(value):

    urls = re.findall(
        r'https?://[^\s<>"\'，。；]+',
        txt(value),
        flags=re.I
    )

    if not urls:
        return ""

    products = [
        u for u in urls
        if "/product/" in u.lower()
    ]

    return (
        products[0] if products else urls[0]
    ).rstrip(".,;)]}")


def has_ruble(value):

    return bool(re.search(
        r"₽|\bRUB\b|руб\.?",
        norm(value),
        re.I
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
        r"[+-]?\d{1,3}(?:\.\d{3})+,\d+",
        s
    ):

        s = s.replace(".", "").replace(",", ".")

    elif re.fullmatch(
        r"[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?",
        s
    ):

        s = s.replace(",", "")

    elif re.fullmatch(
        r"[+-]?\d+,\d{1,2}", s
    ):

        s = s.replace(",", ".")

    try:

        n = float(s)
        return n if math.isfinite(n) else math.nan

    except (ValueError, TypeError):

        return math.nan


def price_number(value):

    s = norm(value)

    if has_ruble(s):

        cleaned = re.sub(
            r"(?i)(₽|RUB|руб\.?)",
            "",
            s
        ).strip()

        if re.fullmatch(
            r"\d{1,3}(?:\.\d{3})+",
            cleaned
        ):

            return float(
                cleaned.replace(".", "")
            )

    direct = number(value)

    if math.isfinite(direct) and direct > 0:
        return direct

    token = (
        r"\d{1,3}(?:[ \u00a0\u202f.,]\d{3})+"
        r"(?:[.,]\d{1,2})?"
        r"|\d+(?:[.,]\d{1,2})?"
    )

    pattern = (
        rf"({token})\s*(?:₽|RUB|руб\.?)"
        rf"|(?:₽|RUB|руб\.?)\s*({token})"
    )

    for match in re.finditer(pattern, s, re.I):

        candidate = match.group(1) or match.group(2)

        if re.fullmatch(
            r"\d{1,3}(?:\.\d{3})+", candidate
        ):

            candidate = candidate.replace(".", "")

        n = number(candidate)

        if math.isfinite(n) and n > 0:
            return n

    return math.nan


def weight_number(value):

    s = norm(value)

    if re.search(
        r"(?i)(kg|кг|公斤|千克)$", s
    ):

        return number(re.sub(
            r"(?i)(kg|кг|公斤|千克)$",
            "",
            s
        )) * 1000

    return number(value)


def count_number(value):

    s = norm(value).casefold()

    match = re.fullmatch(
        r"(\d+(?:[.,]\d+)?)\s*(k|тыс\.?|万)",
        s
    )

    if match:

        multiplier = (
            10000
            if match.group(2) == "万"
            else 1000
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


# ============================================================
# 06. 影刀原始Excel与CSV读取引擎
# ============================================================

FIELDS = [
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

ALIASES = {
    "商品名称": [
        "商品标题", "标题", "名称",
        "产品名称", "name", "title",
        "product_name", "Название",
        "Название товара"
    ],
    "商品编号": [
        "SKU", "商品ID", "product_id", "Артикул"
    ],
    "类目": [
        "分类", "category", "Категория"
    ],
    "卢布售价(RUB)": [
        "售价", "价格", "卢布售价",
        "现价", "price", "price_rub",
        "Цена", "Цена, руб."
    ],
    "采购成本(CNY)": [
        "采购成本", "采购价",
        "成本", "cost", "cost_cny"
    ],
    "商品重量(g)": [
        "重量", "重量(g)",
        "weight", "weight_g", "Вес, г"
    ],
    "月销量": [
        "30天销量", "monthly_sales", "sales_30d"
    ],
    "评论数": [
        "评价数", "评论数量",
        "reviews", "review_count", "Отзывы"
    ],
    "商品链接": [
        "链接", "网址", "url",
        "product_url", "Ссылка"
    ],
    "中文卖点": [
        "卖点", "描述", "description", "Описание"
    ]
}

LOOKUP = {
    header_key(alias): field
    for field, aliases in ALIASES.items()
    for alias in [field] + aliases
}

SOURCE_FIELDS = {
    "商品名称": "名称来源",
    "卢布售价(RUB)": "售价来源",
    "采购成本(CNY)": "成本来源",
    "商品重量(g)": "重量来源",
    "月销量": "销量来源",
    "评论数": "评论来源"
}

EST_FIELDS = {
    field: source
    for field, source in SOURCE_FIELDS.items()
    if field not in (
        "商品名称", "卢布售价(RUB)"
    )
}


def read_raw(content, filename, sheet=0):

    suffix = Path(filename).suffix.lower()

    if suffix in (".xlsx", ".xlsm"):

        raw = pd.read_excel(
            io.BytesIO(content),
            sheet_name=sheet,
            header=None,
            dtype=object,
            keep_default_na=False,
            engine="openpyxl"
        )

    elif suffix == ".csv":

        text = None

        codecs = [
            "utf-8-sig", "gb18030", "cp1251"
        ]

        if content.startswith(
            (b"\xff\xfe", b"\xfe\xff")
        ):
            codecs.insert(0, "utf-16")

        for codec in codecs:

            try:

                candidate = content.decode(codec)

                if "\x00" not in candidate:
                    text = candidate
                    break

            except UnicodeError:
                continue

        if text is None:
            raise ValueError("无法识别CSV编码")

        try:

            delimiter = csv.Sniffer().sniff(
                text[:10000],
                delimiters=",;\t|"
            ).delimiter

        except csv.Error:

            delimiter = max(
                [",", ";", "\t", "|"],
                key=lambda x: text.count(x)
            )

        rows = list(csv.reader(
            io.StringIO(text),
            delimiter=delimiter
        ))

        if not rows:
            return pd.DataFrame()

        width = max(map(len, rows))

        raw = pd.DataFrame([
            row + [""] * (width - len(row))
            for row in rows
        ])

    else:

        raise ValueError(
            "请使用XLSX、XLSM或CSV文件"
        )

    if raw.empty:
        return raw

    return raw.loc[
        raw.apply(
            lambda row: any(txt(v) for v in row),
            axis=1
        )
    ].reset_index(drop=True)


def infer_columns(raw, mode="自动识别"):

    if raw.empty:
        return raw, {}, {}

    first = raw.iloc[0].tolist()

    recognized = {
        LOOKUP[header_key(v)]
        for v in first
        if header_key(v) in LOOKUP
    }

    data_like = any(
        get_url(v)
        or math.isfinite(price_number(v))
        for v in first
    )

    values = [
        txt(v) for v in first if txt(v)
    ]

    generic = bool(values) and all(
        re.fullmatch(
            r"(column|col|field|列|字段)"
            r"[\s_-]*\d+",
            v, re.I
        )
        for v in values
    )

    has_header = (
        (len(recognized) >= 2 and not data_like)
        or generic
    )

    if mode == "没有表头":
        has_header = False

    elif mode == "第一行是表头":
        has_header = True

    data = (
        raw.iloc[1:].copy()
        if has_header
        else raw.copy()
    ).reset_index(drop=True)

    mapping = {}
    methods = {}

    if has_header:

        for col, name in zip(raw.columns, first):

            field = LOOKUP.get(
                header_key(name)
            )

            if field and field not in mapping:

                mapping[field] = col
                methods[field] = "原表字段"

    stats = {}

    for col in data.columns:

        values = [
            txt(v)
            for v in data[col].head(200)
            if txt(v)
        ]

        total = max(len(values), 1)

        prices = [
            price_number(v)
            for v in values
        ]

        valid_prices = [
            p for p in prices
            if math.isfinite(p)
        ]

        urls = [
            get_url(v)
            for v in values
        ]

        words = [
            v for v in values
            if re.search(
                r"[A-Za-zА-Яа-яЁё\u4e00-\u9fff]",
                v
            )
            and not get_url(v)
            and not has_ruble(v)
            and not math.isfinite(number(v))
        ]

        stats[col] = {
            "ruble": sum(
                has_ruble(v) and math.isfinite(p)
                for v, p in zip(values, prices)
            ) / total,

            "numeric": len(valid_prices) / total,

            "median": (
                float(pd.Series(valid_prices).median())
                if valid_prices else 0
            ),

            "url": sum(
                bool(v) for v in urls
            ) / total,

            "product_url": sum(
                "/product/" in v.lower()
                for v in urls
            ) / total,

            "text": len(words) / total,

            "language": sum(
                bool(re.search(
                    r"[А-Яа-яЁё\u4e00-\u9fff]", v
                ))
                for v in words
            ) / total,

            "length": (
                sum(map(len, words)) / len(words)
                if words else 0
            )
        }

    def available():

        return [
            col for col in data.columns
            if col not in mapping.values()
        ]

    # 自动识别商品链接
    if "商品链接" not in mapping:

        candidates = [
            c for c in available()
            if stats[c]["url"] > 0
        ]

        if candidates:

            mapping["商品链接"] = max(
                candidates,
                key=lambda c:
                stats[c]["product_url"] * 5
                + stats[c]["url"]
            )

    # 自动识别卢布价格
    # 重复价格列取第一列
    if "卢布售价(RUB)" not in mapping:

        candidates = available()

        ruble_cols = [
            c for c in candidates
            if stats[c]["ruble"] > 0
        ]

        if ruble_cols:

            best = ruble_cols[0]

            reference = data[best].map(
                price_number
            )

            for col in candidates:

                if col >= best:
                    break

                other = data[col].map(
                    price_number
                )

                valid = (
                    reference.notna()
                    & other.notna()
                )

                if (
                    valid.sum() >= max(1, len(data) * 0.6)
                    and (
                        reference[valid] - other[valid]
                    ).abs().le(0.01).all()
                ):

                    best = col
                    break

            mapping["卢布售价(RUB)"] = best

            methods["卢布售价(RUB)"] = (
                "卢布价格识别"
            )

        else:

            numeric_cols = [
                c for c in candidates
                if stats[c]["numeric"] >= 0.6
                and 10 <= stats[c]["median"] <= 1000000
            ]

            if numeric_cols:

                mapping["卢布售价(RUB)"] = (
                    numeric_cols[0]
                )

                methods["卢布售价(RUB)"] = (
                    "纯数字价格推断"
                )

    # 自动识别中文及俄语商品长文本
    if "商品名称" not in mapping:

        candidates = [
            c for c in available()
            if stats[c]["text"] > 0
        ]

        if candidates:

            mapping["商品名称"] = max(
                candidates,
                key=lambda c:
                stats[c]["language"] * 5
                + stats[c]["text"] * 3
                + min(stats[c]["length"], 150) / 20
            )

            methods["商品名称"] = (
                "长文本智能识别"
            )

    return data, mapping, methods


# ============================================================
# 07. 商品数据补全及去重
# ============================================================

def product_id(row):

    sku = txt(row.get("商品编号"))
    link = txt(row.get("商品链接"))
    name = txt(row.get("商品名称"))

    if sku:

        identity = "id:" + sku

    elif link:

        try:

            parsed = urlsplit(link)

            identity = (
                "url:"
                + parsed.netloc.lower()
                + parsed.path.rstrip("/")
            )

            if parsed.query:
                identity += "?" + parsed.query

        except ValueError:

            identity = name

    else:

        identity = (
            name + "|" + txt(row.get("类目"))
        )

    return digest(identity)


def dedup_key(row):

    sku = txt(row.get("商品编号"))
    link = txt(row.get("商品链接"))

    if sku:
        return "sku:" + sku

    if link:

        try:

            url = urlsplit(link)

            match = re.search(
                r"/product/.*?(\d{5,})/?$",
                url.path
            )

            if (
                match
                and (
                    url.hostname == "ozon.ru"
                    or (url.hostname or "").endswith(
                        ".ozon.ru"
                    )
                )
            ):

                return "ozon:" + match.group(1)

            return (
                "url:"
                + url.netloc.lower()
                + url.path.rstrip("/")
            )

        except ValueError:
            pass

    return (
        "name:"
        + norm(row.get("商品名称")).casefold()
        + "|"
        + norm(row.get("类目")).casefold()
    )


def prepare_products(raw):

    df = raw.copy().reset_index(drop=True)

    for field in FIELDS:

        if field not in df.columns:
            df[field] = ""

    for source in SOURCE_FIELDS.values():

        if source not in df.columns:
            df[source] = "历史数据-待核实"

    if "导入日期" not in df.columns:
        df["导入日期"] = ""

    if "导入序号" not in df.columns:
        df["导入序号"] = range(1, len(df) + 1)

    for field in [
        "商品名称", "商品编号",
        "类目", "中文卖点", "导入日期"
    ]:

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
        price = df.at[idx, "卢布售价(RUB)"]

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

        if not math.isfinite(price) or price <= 0:

            df.at[idx, "卢布售价(RUB)"] = math.nan
            df.at[idx, "售价来源"] = "待补全"

        defaults = {
            "采购成本(CNY)": (
                round(
                    price / exchange_rate
                    * cost_ratio / 100,
                    2
                )
                if math.isfinite(price) and price > 0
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
        FIELDS
        + list(SOURCE_FIELDS.values())
        + ["导入日期", "导入序号"]
    ]


def deduplicate(df):

    if df.empty:
        return df

    valid = (
        df["名称来源"].ne("待补全")
        & df["卢布售价(RUB)"].notna()
    )

    good = df.loc[valid].copy()
    pending = df.loc[~valid].copy()

    if not good.empty:

        good["_key"] = good.apply(
            dedup_key, axis=1
        )

        good = good.drop_duplicates(
            "_key", keep="first"
        ).drop(columns=["_key"])

    return pd.concat(
        [good, pending],
        ignore_index=True
    )


def convert_products(data, mapping, methods):

    result = pd.DataFrame(
        index=range(len(data))
    )

    for field in FIELDS:

        col = mapping.get(field)

        result[field] = (
            data[col].tolist()
            if col is not None and col in data.columns
            else ""
        )

    for field, source in SOURCE_FIELDS.items():

        result[source] = methods.get(
            field,
            (
                "自动估算"
                if field in EST_FIELDS
                and field not in mapping
                else "原表字段"
                if field in mapping
                else "待补全"
            )
        )

    result["导入日期"] = date.today().isoformat()

    result["导入序号"] = range(
        1, len(result) + 1
    )

    return deduplicate(
        prepare_products(result)
    )


def preserve_manual_data(new, previous):

    if new.empty or previous.empty:
        return new

    previous = prepare_products(previous)

    old_map = {
        dedup_key(row): row
        for _, row in previous.iterrows()
        if row["名称来源"] != "待补全"
    }

    result = new.copy()

    for idx, row in result.iterrows():

        old = old_map.get(dedup_key(row))

        if old is None:
            continue

        # 新售价以影刀最新数据为准
        # 人工核实的成本、重量、销量继续保留

        for field, source in EST_FIELDS.items():

            if old[source] in (
                "人工修改", "人工核实"
            ):

                result.at[idx, field] = old[field]
                result.at[idx, source] = old[source]

        for field in ["类目", "中文卖点"]:

            if not txt(row[field]):
                result.at[idx, field] = old[field]

    return prepare_products(result)


# ============================================================
# 08. GitHub影刀Excel自动同步
# ============================================================

def stable_read(path):

    before = path.stat()
    content = path.read_bytes()
    after = path.stat()

    if (
        before.st_size != after.st_size
        or before.st_mtime_ns != after.st_mtime_ns
    ):

        raise ValueError(
            "文件正在同步，请刷新后重试"
        )

    return content


def validate_import(products):

    if products.empty:
        raise ValueError("Excel中暂无商品数据")

    valid = (
        products["名称来源"].ne("待补全")
        & products["卢布售价(RUB)"].notna()
    )

    if not valid.any():

        raise ValueError(
            "未识别到有效商品名称及售价"
        )


def auto_sync(force=False):

    if not AUTO_FILE.exists():

        return {
            "status": "missing",
            "message": "等待影刀推送商品数据"
        }

    try:

        content = stable_read(AUTO_FILE)

        fingerprint = hashlib.sha256(
            content
        ).hexdigest()

        if (
            not force
            and fingerprint == meta("auto_file_hash")
            and not load_report("product_data").empty
        ):

            return {
                "status": "unchanged",
                "message": "影刀文件已经同步"
            }

        products = pd.DataFrame()

        with pd.ExcelFile(
            io.BytesIO(content),
            engine="openpyxl"
        ) as workbook:

            sheets = workbook.sheet_names

        for sheet in sheets:

            raw = read_raw(
                content, AUTO_FILE.name, sheet
            )

            data, mapping, methods = infer_columns(raw)

            candidate = convert_products(
                data, mapping, methods
            )

            try:

                validate_import(candidate)
                products = candidate
                break

            except ValueError:
                continue

        validate_import(products)

        with db() as conn:

            conn.execute("BEGIN IMMEDIATE")

            if (
                not force
                and meta_conn(
                    conn, "auto_file_hash"
                ) == fingerprint
                and not load_report_conn(
                    conn, "product_data"
                ).empty
            ):

                return {
                    "status": "unchanged",
                    "message": "影刀文件已经同步"
                }

            previous = load_report_conn(
                conn, "product_data"
            )

            products = preserve_manual_data(
                products, previous
            )

            save_report_conn(
                conn, "product_data", products
            )

            set_meta_conn(
                conn, "auto_file_hash", fingerprint
            )

            set_meta_conn(
                conn, "auto_sync_time", now()
            )

            set_meta_conn(
                conn, "active_source", AUTO_FILE.name
            )

            set_meta_conn(
                conn, "active_mode", "auto"
            )

            log_conn(
                conn,
                f"影刀自动同步成功：{len(products)}条商品"
            )

        return {
            "status": "success",
            "message": "已自动同步影刀最新抓数数据"
        }

    except Exception as error:

        return {
            "status": "error",
            "message": str(error)
        }


# 每次打开、刷新、操作页面均自动检查
sync_result = auto_sync()


# ============================================================
# 09. 利润自动核算
# ============================================================

def shipping(weight):

    return (
        first_fee
        + weight / 100 * extra_fee
    )


def unit_profit(price, cost, weight):

    if not all(
        math.isfinite(float(x))
        for x in [price, cost, weight]
    ):

        return math.nan, math.nan

    if price <= 0 or cost < 0 or weight <= 0:

        return math.nan, math.nan

    revenue = price / exchange_rate

    profit = (
        revenue
        - cost
        - revenue * commission / 100
        - revenue * withdrawal / 100
        - shipping(weight)
        - other_fee
    )

    return profit, profit / revenue * 100


def target_price(cost, weight):

    denominator = (
        1
        - commission / 100
        - withdrawal / 100
        - target_margin / 100
    )

    if denominator <= 0:
        return None

    fixed = (
        cost + shipping(weight) + other_fee
    )

    return max(
        1,
        math.ceil(
            fixed / denominator * exchange_rate
        )
    )


def analyze_products(raw):

    df = prepare_products(raw)

    df["估算项数量"] = sum(
        df[source].eq("自动估算").astype(int)
        for source in EST_FIELDS.values()
    )

    valid = (
        df["名称来源"].ne("待补全")
        & df["卢布售价(RUB)"].notna()
        & df["采购成本(CNY)"].notna()
    )

    pending = df.loc[~valid].copy()
    result = df.loc[valid].copy()

    if result.empty:
        return result, pending

    result["_dedup"] = result.apply(
        dedup_key, axis=1
    )

    result = result.drop_duplicates(
        "_dedup"
    ).drop(columns=["_dedup"])

    result["商品ID"] = result.apply(
        product_id, axis=1
    )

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
        / result["人民币售价(CNY)"] * 100
    )

    result["建议上架价(RUB)"] = result.apply(
        lambda row: target_price(
            row["采购成本(CNY)"],
            row["商品重量(g)"]
        ),
        axis=1
    )

    max_volume = result["月销量"].max()

    sales_score = (
        result["月销量"].map(math.log1p)
        / math.log1p(max_volume) * 40
        if max_volume > 0
        else result["月销量"] * 0
    )

    result["推荐指数"] = (
        sales_score
        + 100 / (100 + result["评论数"]) * 25
        + result["净利率(%)"].clip(0, 100)
        / 100 * 35
    ).clip(0, 100)

    result["推荐等级"] = result["推荐指数"].map(
        lambda score:
        "S级" if score >= 80
        else "A级" if score >= 65
        else "B级" if score >= 50
        else "C级"
    )

    result.loc[
        result["单件净利润(CNY)"] <= 0,
        "推荐等级"
    ] = "D级"

    result["数据说明"] = result["估算项数量"].map(
        lambda n:
        f"含{n}项估算"
        if n > 0
        else "原表或人工数据"
    )

    return result.sort_values(
        "推荐指数",
        ascending=False
    ).reset_index(drop=True), pending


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
# 10. 待上架商品库
# ============================================================

POOL_DEFAULTS = {
    "货号": "",
    "中文商品名称": "",
    "中文卖点": "",
    "类目": "",
    "俄语标题": "",
    "俄语描述": "",
    "采购成本(CNY)": 0.0,
    "商品重量(g)": 350.0,
    "市场参考售价(RUB)": 0.0,
    "目标定价(RUB)": 0.0,
    "活动价(RUB)": 0.0,
    "库存数量": 0,
    "主图链接": "",
    "品牌": "",
    "长度(mm)": 0.0,
    "宽度(mm)": 0.0,
    "高度(mm)": 0.0,
    "来源商品链接": "",
    "已核对成本重量": False,
    "已核实商品资料": False,
    "翻译状态": "待翻译",
    "上架表已生成": False
}


def load_pool():

    with db() as conn:

        rows = conn.execute("""
            SELECT product_id, payload
            FROM listing_pool
            ORDER BY created_at
        """).fetchall()

    result = []

    for pid, payload in rows:

        item = {
            **POOL_DEFAULTS,
            **json.loads(payload)
        }

        item["商品ID"] = pid

        for field, default in POOL_DEFAULTS.items():

            if item[field] is None:
                item[field] = default

        result.append(item)

    return pd.DataFrame(
        result,
        columns=list(dict.fromkeys(
            ["商品ID"]
            + list(POOL_DEFAULTS)
            + [
                key for row in result
                for key in row
            ]
        ))
    )


def add_pool(products):

    count = 0

    with db() as conn:

        for _, row in products.iterrows():

            pid = row["商品ID"]

            price = target_price(
                row["采购成本(CNY)"],
                row["商品重量(g)"]
            )

            item = {
                **POOL_DEFAULTS,
                "商品ID": pid,
                "货号": "HYC-" + pid[:12].upper(),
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
                    price or row["卢布售价(RUB)"]
                ),
                "活动价(RUB)": float(
                    price or row["卢布售价(RUB)"]
                ),
                "来源商品链接": row["商品链接"]
            }

            cursor = conn.execute("""
                INSERT OR IGNORE INTO listing_pool
                (product_id, payload)
                VALUES (?, ?)
            """, (
                pid,
                json.dumps(item, ensure_ascii=False)
            ))

            count += cursor.rowcount

    return count


def save_pool(df):

    rows = json.loads(
        df.to_json(
            orient="records",
            force_ascii=False
        )
    )

    with db() as conn:

        for row in rows:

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
        """, [(pid,) for pid in ids])


def validate_pool(df):

    result = df.copy()

    numeric = [
        "采购成本(CNY)",
        "商品重量(g)",
        "目标定价(RUB)",
        "活动价(RUB)",
        "库存数量",
        "长度(mm)",
        "宽度(mm)",
        "高度(mm)"
    ]

    for field in numeric:

        result[field] = result[field].map(number)

    if result[numeric].isna().any().any():

        raise ValueError("部分商品数字无效")

    if (
        (result["采购成本(CNY)"] < 0).any()
        or (result["商品重量(g)"] <= 0).any()
        or (result["目标定价(RUB)"] <= 0).any()
        or (result["活动价(RUB)"] <= 0).any()
        or (result["库存数量"] < 0).any()
        or (result["库存数量"] % 1 != 0).any()
        or (
            result[
                ["长度(mm)", "宽度(mm)", "高度(mm)"]
            ] < 0
        ).any().any()
        or (
            result["活动价(RUB)"]
            > result["目标定价(RUB)"]
        ).any()
    ):

        raise ValueError(
            "请检查售价、成本、库存及商品尺寸"
        )

    result["货号"] = result["货号"].map(txt)

    if (
        result["货号"].eq("").any()
        or result["货号"].duplicated().any()
    ):

        raise ValueError("货号不能为空或重复")

    return result


# ============================================================
# 11. GoogleTranslator自动翻译
# ============================================================

def translate_text(
    text,
    source="zh-CN",
    target="ru",
    use_cache=True
):

    text = txt(text)

    if not text:
        return "", False

    if (
        target == "ru"
        and re.search(r"[А-Яа-яЁё]", text)
        and not re.search(r"[\u4e00-\u9fff]", text)
    ):

        return text, True

    if len(text) > 4500:
        return "", False

    key = digest(
        source + "|" + target + "|" + text
    )

    if use_cache:

        with db() as conn:

            row = conn.execute("""
                SELECT result
                FROM v8_translation_cache
                WHERE cache_key = ?
            """, (key,)).fetchone()

        if row:
            return row[0], True

    try:

        result = GoogleTranslator(
            source=source,
            target=target
        ).translate(text)

        if not result or not result.strip():

            return "", False

        if (
            target == "ru"
            and re.search(r"[\u4e00-\u9fff]", result)
        ):

            return "", False

        if use_cache:

            with db() as conn:

                conn.execute("""
                    INSERT OR REPLACE INTO
                    v8_translation_cache
                    (cache_key, result)
                    VALUES (?, ?)
                """, (key, result))

        return result, True

    except Exception:

        return "", False


# ============================================================
# 12. Excel导出
# ============================================================

def excel_bytes(sheets):

    output = io.BytesIO()

    with pd.ExcelWriter(
        output, engine="openpyxl"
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
                    color="FFFFFF", bold=True
                )

                cell.fill = PatternFill(
                    fill_type="solid",
                    fgColor="0F6C5D"
                )

            for idx, cells in enumerate(
                ws.columns, start=1
            ):

                width = 12

                for cell in cells:

                    if cell.data_type == "f":
                        cell.data_type = "s"

                    if cell.value is not None:

                        width = max(
                            width,
                            len(str(cell.value))
                        )

                ws.column_dimensions[
                    get_column_letter(idx)
                ].width = min(width + 4, 50)

    return output.getvalue()


def download_excel(
    label, filename, sheets, key
):

    st.download_button(
        label,
        data=excel_bytes(sheets),
        file_name=filename,
        mime=EXCEL_MIME,
        key=key,
        use_container_width=True
    )


# ============================================================
# 13. 店铺后台监控与异常诊断
# ============================================================

MONITOR_ALIASES = {
    "商品名称": [
        "商品名称", "名称",
        "商品标题", "name", "title", "Название"
    ],
    "货号": [
        "货号", "sku", "offer_id", "Артикул"
    ],
    "曝光量": [
        "曝光量", "展示次数", "impressions", "Показы"
    ],
    "点击量": [
        "点击量", "点击次数", "clicks", "Клики"
    ],
    "订单量": [
        "订单量", "订单数", "orders", "Заказы"
    ],
    "库存": [
        "库存", "库存数量", "stock", "Остаток"
    ],
    "当前售价(RUB)": [
        "当前售价(RUB)", "售价",
        "price_rub", "price", "Цена"
    ]
}


def normalize_monitor(rows):

    lookup = {
        header_key(alias): field
        for field, aliases in MONITOR_ALIASES.items()
        for alias in aliases
    }

    output = []

    for row in rows:

        if not isinstance(row, dict):
            continue

        item = {}

        for field, value in row.items():

            standard = lookup.get(
                header_key(field)
            )

            if standard and standard not in item:

                item[standard] = value

        if not (
            txt(item.get("商品名称"))
            or txt(item.get("货号"))
        ):

            continue

        for field in MONITOR_ALIASES:

            if field not in item:
                item[field] = None

        for field in [
            "曝光量", "点击量", "订单量", "库存"
        ]:

            value = count_number(item[field])

            item[field] = (
                value if value >= 0 else math.nan
            )

        item["当前售价(RUB)"] = price_number(
            item["当前售价(RUB)"]
        )

        item["商品名称"] = (
            txt(item["商品名称"])
            or txt(item["货号"])
        )

        item["货号"] = txt(item["货号"])

        output.append(item)

    return pd.DataFrame(
        output,
        columns=list(MONITOR_ALIASES)
    )


def load_monitor():

    fallback = normalize_monitor(
        load_report("traffic_data").to_dict("records")
    )

    if not MONITOR_FILE.exists():

        return (
            fallback,
            "",
            "未检测到自动监控文件，使用手动报表"
        )

    try:

        data = json.loads(
            stable_read(MONITOR_FILE).decode(
                "utf-8-sig"
            )
        )

        if not isinstance(data, dict):

            raise ValueError("监控文件应为JSON对象")

        products = data.get(
            "products",
            data.get("商品", [])
        )

        if not isinstance(products, list):

            raise ValueError("products字段应为列表")

        return (
            normalize_monitor(products),
            txt(data.get("updated_at")),
            "已读取影刀后台监控文件"
        )

    except Exception as error:

        return (
            fallback,
            "",
            f"后台监控读取提示：{error}"
        )


def diagnose_store(monitor, pool):

    result = []

    verified_costs = {
        row["货号"]: row
        for _, row in pool.iterrows()
        if row["已核对成本重量"]
        and txt(row["货号"])
    }

    for _, row in monitor.iterrows():

        exposure = row["曝光量"]
        clicks = row["点击量"]
        orders = row["订单量"]
        stock = row["库存"]
        current = row["当前售价(RUB)"]

        def add(issue, priority, advice, discount=0):

            suggested = None

            verified = verified_costs.get(
                row["货号"]
            )

            if (
                discount > 0
                and verified is not None
                and pd.notna(current)
                and current > 0
            ):

                cost = number(
                    verified["采购成本(CNY)"]
                )

                weight = number(
                    verified["商品重量(g)"]
                )

                if (
                    math.isfinite(cost)
                    and math.isfinite(weight)
                    and cost >= 0
                    and weight > 0
                ):

                    floor = target_price(cost, weight)

                    if floor is not None:

                        candidate = max(
                            floor,
                            math.ceil(
                                current * (1 - discount / 100)
                            )
                        )

                        if candidate < current:

                            suggested = candidate

            result.append({
                "优先级": priority,
                "商品名称": row["商品名称"],
                "货号": row["货号"],
                "异常类型": issue,
                "曝光量": exposure,
                "库存": stock,
                "当前售价(RUB)": current,
                "建议测试售价(RUB)": suggested,
                "处理建议": advice
            })

        if pd.notna(stock) and stock == 0:

            add(
                "缺货", "P0",
                "核实真实仓库库存后补充可售库存"
            )

            continue

        if exposure == 0:

            add(
                "零曝光", "P0",
                "检查审核、物流渠道及商品可售状态"
            )

            continue

        if (
            pd.notna(exposure)
            and pd.notna(clicks)
            and clicks > exposure
        ):

            add(
                "统计异常", "P0",
                "核对曝光和点击的统计口径"
            )

            continue

        if (
            pd.notna(exposure)
            and 0 < exposure < 50
        ):

            add(
                "低曝光", "P1",
                "优化标题及配送时效，"
                "可售状态正常后评估10%降价测试",
                10
            )

        if (
            pd.notna(exposure)
            and pd.notna(clicks)
            and exposure >= 1000
            and 0 <= clicks <= exposure
            and clicks / exposure < 0.015
        ):

            add(
                "低点击", "P1",
                "优化主图、标题及同规格商品价格",
                5
            )

        if (
            pd.notna(clicks)
            and pd.notna(orders)
            and clicks >= 30
            and 0 <= orders <= clicks
            and orders / clicks < 0.02
        ):

            add(
                "低转化", "P1",
                "优化详情页、尺寸材质及物流时效",
                8
            )

    result = pd.DataFrame(result)

    if not result.empty:

        result = result.sort_values(
            "优先级"
        ).reset_index(drop=True)

    return result


# ============================================================
# 14. 全站最新数据
# ============================================================

raw_products = load_report("product_data")

analyzed, pending = analyze_products(raw_products)

qualified = select_products(analyzed)

pool = load_pool()

monitor, monitor_time, monitor_status = (
    load_monitor()
)

issues = diagnose_store(monitor, pool)


def pending_customers():

    with db() as conn:

        return conn.execute("""
            SELECT COUNT(*)
            FROM customer_tasks
            WHERE status = '待处理'
        """).fetchone()[0]


# ============================================================
# 15. 近7日真实数据快照
# ============================================================

def save_snapshot():

    values = {
        "total": len(raw_products),
        "qualified": len(qualified),
        "issues": len(issues),
        "total_profit": (
            float(analyzed["单件净利润(CNY)"].sum())
            if not analyzed.empty
            else 0.0
        )
    }

    with db() as conn:

        # 没有导入数据时，不伪造历史经营记录
        if not raw_products.empty or not monitor.empty:

            conn.execute("""
                INSERT INTO dashboard_history
                (day, payload)
                VALUES (?, ?)
                ON CONFLICT(day)
                DO UPDATE SET
                    payload = excluded.payload
            """, (
                date.today().isoformat(),
                json.dumps(values, ensure_ascii=False)
            ))

        rows = conn.execute("""
            SELECT day, payload
            FROM dashboard_history
            WHERE day >= ?
            ORDER BY day
        """, (
            (
                date.today() - timedelta(days=6)
            ).isoformat(),
        )).fetchall()

    history = pd.DataFrame([
        {"day": day, **json.loads(payload)}
        for day, payload in rows
    ])

    return values, history


# ============================================================
# 16. 驾驶舱图表组件
# ============================================================

def card_title(title):

    st.markdown(
        f'<div class="card-title">'
        f'{html.escape(title)}</div>',
        unsafe_allow_html=True
    )


def chart_style(fig, height=210):

    fig.update_layout(
        height=height,
        paper_bgcolor="#FFFFFF",
        plot_bgcolor="#FFFFFF",
        font=dict(
            color=MUTED, size=11
        ),
        margin=dict(
            l=10, r=10, t=10, b=15
        ),
        showlegend=False
    )

    fig.update_xaxes(showgrid=False)
    fig.update_yaxes(gridcolor="#EDF1F5")

    return fig


def sparkline(values, color):

    values = pd.Series(
        values, dtype=float
    ).dropna()

    fig = go.Figure()

    if not values.empty:

        fig.add_trace(go.Scatter(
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
            hoverinfo="skip"
        ))

    fig.update_xaxes(visible=False)
    fig.update_yaxes(visible=False)

    return chart_style(fig, 68)


def kpi_card(
    label, value, field,
    icon, color, history, money=False
):

    with st.container(border=True):

        st.markdown(
            f'<div class="kpi-icon" '
            f'style="background:{color}15;'
            f'color:{color}">{icon}</div>'
            f'<div class="kpi-label">{label}</div>',
            unsafe_allow_html=True
        )

        left, right = st.columns([1.5, 1])

        display = (
            f"¥{value:,.2f}"
            if money
            else f"{value:,}"
        )

        with left:

            st.markdown(
                f'<div class="kpi-value">'
                f'{display}</div>',
                unsafe_allow_html=True
            )

        with right:

            series = (
                history[field]
                if field in history.columns
                else []
            )

            st.plotly_chart(
                sparkline(series, color),
                use_container_width=True,
                config={"displayModeBar": False},
                key="spark_" + field
            )


def donut_chart(passed, total):

    values = (
        [passed, total - passed]
        if total
        else [0, 1]
    )

    percent = (
        passed / total * 100
        if total else 0
    )

    fig = go.Figure(go.Pie(
        labels=["达标", "未达标"],
        values=values,
        hole=0.78,
        sort=False,
        textinfo="none",
        marker=dict(
            colors=[GREEN, "#E8EFEE"]
        )
    ))

    fig.add_annotation(
        x=0.5,
        y=0.5,
        text=(
            f"<b>{percent:.0f}%</b>"
            if total else "—"
        ),
        font=dict(
            size=28, color=GREEN
        ),
        showarrow=False
    )

    return chart_style(fig, 185)


def notice(text, timestamp="", color=GREEN):

    st.markdown(
        f"""
        <div class="notice-item">
            <span class="notice-dot"
                  style="background:{color}">
            </span>
            <div>
                <div class="notice-text">
                    {html.escape(str(text))}
                </div>
                <div class="notice-time">
                    {html.escape(str(timestamp))}
                </div>
            </div>
        </div>
        """,
        unsafe_allow_html=True
    )


def status_pill(text, color="green"):

    return (
        f'<span class="pill pill-{color}">'
        f'{html.escape(str(text))}</span>'
    )


def sync_banner():

    mode = meta("active_mode")

    if sync_result["status"] == "error":

        st.warning(
            "自动同步提示："
            + sync_result["message"]
            + "。历史数据已保留。"
        )

    elif (
        sync_result["status"] in (
            "success", "unchanged"
        )
        and mode != "manual"
    ):

        updated = meta("auto_sync_time", "暂无")

        st.markdown(
            f"""
            <div class="sync-ok">
                ✓ 已自动同步影刀最新抓数数据
                ｜ 最近同步：{html.escape(updated)}
                ｜ ozon_auto_data.xlsx
            </div>
            """,
            unsafe_allow_html=True
        )

    elif mode == "manual":

        st.info(
            "当前使用手动导入数据，"
            "影刀文件出现新版本后自动同步。"
        )

    else:

        st.markdown("""
        <div class="sync-wait">
            ● 等待影刀推送 ozon_auto_data.xlsx
            ｜ 驾驶舱已正常启动
            ｜ 支持手动上传备用数据
        </div>
        """, unsafe_allow_html=True)


# ============================================================
# PAGE 1：工作台驾驶舱
# 保留V8.0的4 / 70:30 / 4布局
# ============================================================

def dashboard_page():

    left, search_col, notice_col = st.columns(
        [5, 2.2, 0.8]
    )

    with left:

        st.markdown("""
        <div class="greeting">上午好！</div>
        <div class="subtitle">
            欢迎使用鹤芸呈智能跨境电商运营工作台
        </div>
        """, unsafe_allow_html=True)

    with search_col:

        search = st.text_input(
            "搜索商品",
            placeholder="🔍 搜索商品名称或货号",
            label_visibility="collapsed"
        )

    with notice_col:

        with st.popover(
            f"🔔 {len(issues) + pending_customers()}"
        ):

            st.write(
                f"店铺异常：{len(issues)}项"
            )

            st.write(
                f"客服待办：{pending_customers()}条"
            )

            st.button(
                "查看异常",
                on_click=jump_to,
                args=(3,),
                key="notification_jump"
            )

    sync_banner()

    current, history = save_snapshot()

    # 第一行：4张KPI卡片

    kpis = [
        (
            "监控选品总量",
            current["total"],
            "total", "▤", BLUE, False
        ),
        (
            "高潜爆款SKU",
            current["qualified"],
            "qualified", "✦", GREEN, False
        ),
        (
            "待处理店铺异常",
            current["issues"],
            "issues", "!", ORANGE, False
        ),
        (
            "预估总净利润",
            current["total_profit"],
            "total_profit", "¥", TEAL, True
        )
    ]

    for col, item in zip(st.columns(4), kpis):

        with col:

            kpi_card(
                item[0], item[1], item[2],
                item[3], item[4], history, item[5]
            )

    st.caption(
        "预估总净利润为每个有效SKU各销售1件的利润合计，"
        "不代表实际月度收益。"
    )

    # 第二行：全链路主看板和右侧动态

    main, side = st.columns([7, 3])

    with main:

        with st.container(border=True):

            card_title("全链路运营推进看板")

            pool_map = {
                row["商品ID"]: row
                for _, row in pool.iterrows()
            }

            translated = sum(
                bool(txt(row["俄语标题"]))
                and bool(txt(row["俄语描述"]))
                for _, row in pool.iterrows()
            )

            exported = sum(
                bool(row["上架表已生成"])
                for _, row in pool.iterrows()
            )

            monitoring_count = (
                monitor["货号"]
                .replace("", pd.NA)
                .nunique()
                if not monitor.empty
                else 0
            )

            stages = [
                (
                    "影刀已抓数",
                    len(raw_products),
                    BLUE
                ),
                (
                    "利润已核算",
                    len(analyzed),
                    TEAL
                ),
                (
                    "俄语已翻译",
                    translated,
                    GREEN
                ),
                (
                    "上架表已生成",
                    exported,
                    PURPLE
                ),
                (
                    "后台监控中",
                    monitoring_count,
                    ORANGE
                )
            ]

            flow = '<div class="flow-wrap">'

            for index, (label, count, color) in enumerate(
                stages
            ):

                flow += f"""
                    <div class="flow-node">
                        <div class="flow-circle"
                             style="background:{color}">
                        </div>
                        <div class="flow-number">{count}</div>
                        <div class="flow-label">{label}</div>
                    </div>
                """

                if index < len(stages) - 1:

                    flow += (
                        '<div class="flow-arrow">→</div>'
                    )

            flow += "</div>"

            st.markdown(
                flow,
                unsafe_allow_html=True
            )

            st.caption(
                "各节点为模块当前数量，"
                "并非同一批商品的严格转化漏斗。"
            )

            card_title("爆款选品实时进度表")

            qualified_ids = (
                set(qualified["商品ID"])
                if not qualified.empty
                else set()
            )

            view = analyzed.copy()

            if search.strip() and not view.empty:

                term = search.strip()

                view = view.loc[
                    view["商品名称"].str.contains(
                        term,
                        case=False,
                        regex=False,
                        na=False
                    )
                    | view["商品编号"].str.contains(
                        term,
                        case=False,
                        regex=False,
                        na=False
                    )
                ]

            table = """
            <table class="erp-table">
                <tr>
                    <th>商品名称</th>
                    <th>卢布售价</th>
                    <th>预估净利</th>
                    <th>推荐指数</th>
                    <th>流转状态</th>
                </tr>
            """

            if view.empty:

                table += """
                <tr>
                    <td colspan="5"
                        style="text-align:center;
                               padding:32px;
                               color:#8492A6">
                        等待影刀商品数据或暂无匹配商品
                    </td>
                </tr>
                """

            else:

                for _, row in view.head(8).iterrows():

                    pid = row["商品ID"]
                    item = pool_map.get(pid)

                    if (
                        item is not None
                        and item["上架表已生成"]
                    ):

                        status = status_pill(
                            "已生成上架表"
                        )

                    elif (
                        item is not None
                        and txt(item["俄语标题"])
                        and txt(item["俄语描述"])
                    ):

                        status = status_pill("已翻译")

                    elif pid in qualified_ids:

                        status = status_pill("利润达标")

                    else:

                        status = status_pill(
                            "待优化", "orange"
                        )

                    name = html.escape(
                        row["商品名称"][:42]
                    )

                    score = max(
                        0, min(
                            100,
                            float(row["推荐指数"])
                        )
                    )

                    profit = row["单件净利润(CNY)"]

                    profit_color = (
                        GREEN if profit >= 0 else RED
                    )

                    table += f"""
                    <tr>
                        <td>{name}</td>
                        <td>{row['卢布售价(RUB)']:,.0f} ₽</td>
                        <td style="color:{profit_color}">
                            ¥{profit:.2f}
                        </td>
                        <td>
                            <div class="progress-track">
                                <div class="progress-fill"
                                     style="width:{score}%">
                                </div>
                            </div>
                            {score:.0f}
                        </td>
                        <td>{status}</td>
                    </tr>
                    """

            table += "</table>"

            st.markdown(
                table,
                unsafe_allow_html=True
            )

            st.button(
                "查看全部智能选品",
                on_click=jump_to,
                args=(1,),
                key="dashboard_products",
                use_container_width=True
            )

    with side:

        with st.container(border=True):

            card_title("今日动态与预警")

            shown = 0

            if not issues.empty:

                for _, row in issues.head(4).iterrows():

                    notice(
                        row["商品名称"][:32]
                        + "：" + row["异常类型"],
                        monitor_time or "报表时间未提供",
                        RED
                        if row["优先级"] == "P0"
                        else ORANGE
                    )

                    shown += 1

            events = load_events()

            if not events.empty:

                today_events = events[
                    events["时间"].str.startswith(
                        date.today().isoformat()
                    )
                ]

                for _, row in today_events.head(5).iterrows():

                    notice(
                        row["动态"],
                        row["时间"],
                        GREEN
                        if row["状态"] == "完成"
                        else ORANGE
                    )

                    shown += 1

            if pending_customers():

                notice(
                    f"{pending_customers()}条客服待办",
                    "本地待办",
                    ORANGE
                )

                shown += 1

            if not AUTO_FILE.exists():

                notice(
                    "等待影刀推送商品数据",
                    "",
                    ORANGE
                )

                shown += 1

            if monitor.empty:

                notice(
                    "暂无有效后台监控数据",
                    "",
                    ORANGE
                )

                shown += 1

            if shown == 0:

                st.caption("暂无新增运营动态")

    # 第三行：4张底部功能卡片

    c1, c2, c3, c4 = st.columns(4)

    with c1:

        with st.container(border=True):

            card_title("选品达标占比")

            st.plotly_chart(
                donut_chart(
                    len(qualified), len(analyzed)
                ),
                use_container_width=True,
                config={"displayModeBar": False}
            )

            st.caption(
                f"已核算 {len(analyzed)} ｜ "
                f"达标 {len(qualified)}"
            )

    with c2:

        with st.container(border=True):

            card_title("近7日抓数利润趋势")

            fig = go.Figure()

            if (
                not history.empty
                and "total_profit" in history
            ):

                h = history.dropna(
                    subset=["total_profit"]
                )

                fig.add_trace(go.Bar(
                    x=h["day"].map(
                        lambda x: str(x)[5:]
                    ),
                    y=h["total_profit"],
                    marker=dict(color=GREEN),
                    hovertemplate=(
                        "%{x}<br>预估利润："
                        "¥%{y:.2f}<extra></extra>"
                    )
                ))

            st.plotly_chart(
                chart_style(fig, 185),
                use_container_width=True,
                config={"displayModeBar": False}
            )

            st.caption(
                "仅显示实际保存的日度测算记录"
            )

    with c3:

        with st.container(border=True):

            card_title("库存与监控预警")

            stock_alerts = (
                issues[
                    issues["异常类型"].isin([
                        "缺货", "低曝光", "零曝光"
                    ])
                ]
                if not issues.empty
                else pd.DataFrame()
            )

            if stock_alerts.empty:

                st.caption("暂无库存及曝光预警记录")

            else:

                for _, row in stock_alerts.head(5).iterrows():

                    label = status_pill(
                        row["异常类型"],
                        "red"
                        if row["异常类型"] == "缺货"
                        else "orange"
                    )

                    name = html.escape(
                        row["商品名称"][:23]
                    )

                    st.markdown(
                        '<div style="padding:10px 0;'
                        'border-bottom:1px solid #EDF1F5">'
                        f'{label} {name}</div>',
                        unsafe_allow_html=True
                    )

            st.button(
                "查看全部预警",
                on_click=jump_to,
                args=(3,),
                key="inventory_alerts",
                use_container_width=True
            )

    with c4:

        with st.container(border=True):

            card_title("快捷操作入口")

            q1, q2 = st.columns(2)

            q1.button(
                "▤ 智能选品",
                on_click=jump_to,
                args=(1,),
                key="quick_selection",
                use_container_width=True
            )

            q2.button(
                "译 俄语上架",
                on_click=jump_to,
                args=(2,),
                key="quick_listing",
                use_container_width=True
            )

            q3, q4 = st.columns(2)

            q3.button(
                "⚠ 异常诊断",
                on_click=jump_to,
                args=(3,),
                key="quick_diagnosis",
                use_container_width=True
            )

            q4.button(
                "✉ 双语客服",
                on_click=jump_to,
                args=(4,),
                key="quick_service",
                use_container_width=True
            )

            st.divider()

            st.button(
                "↻ 检查影刀最新文件",
                key="quick_sync",
                use_container_width=True
            )

            st.caption(
                "每次网页刷新自动检查最新数据"
            )


# ============================================================
# PAGE 2：影刀抓数与智能选品
# ============================================================

def selection_page():

    st.title("影刀抓数与选品")

    sync_banner()

    with st.container(border=True):

        card_title("影刀自动数据接入中心")

        c1, c2 = st.columns(2)

        with c1:

            st.write(
                "监控文件：`ozon_auto_data.xlsx`"
            )

            st.caption(
                "最近同步："
                + meta("auto_sync_time", "暂无")
            )

            if AUTO_FILE.exists():

                st.success("已检测到影刀数据文件")

            else:

                st.info("等待GitHub推送文件")

        with c2:

            if st.button(
                "立即重新同步影刀Excel",
                type="primary",
                use_container_width=True
            ):

                result = auto_sync(force=True)

                if result["status"] == "success":

                    st.rerun()

                else:

                    st.warning(result["message"])

            st.caption(
                "重新读取最新文件，保留已人工修改的成本和重量"
            )

    # 手动上传备用入口

    with st.expander("手动上传备用文件及字段校正"):

        upload = st.file_uploader(
            "上传影刀Excel或CSV",
            type=["xlsx", "xlsm", "csv"]
        )

        use_local = st.checkbox(
            "校正当前自动同步Excel字段"
        )

        content = None
        filename = ""

        try:

            if use_local and AUTO_FILE.exists():

                content = stable_read(AUTO_FILE)
                filename = AUTO_FILE.name

            elif upload is not None:

                content = upload.getvalue()
                filename = upload.name

            if content is not None:

                mode = st.selectbox(
                    "表头模式",
                    [
                        "自动识别",
                        "没有表头",
                        "第一行是表头"
                    ]
                )

                sheet = 0

                if filename.lower().endswith(
                    (".xlsx", ".xlsm")
                ):

                    with pd.ExcelFile(
                        io.BytesIO(content),
                        engine="openpyxl"
                    ) as workbook:

                        sheet = st.selectbox(
                            "工作表",
                            workbook.sheet_names
                        )

                raw = read_raw(
                    content, filename, sheet
                )

                data, mapping, methods = infer_columns(
                    raw, mode
                )

                st.dataframe(
                    raw.head(10),
                    use_container_width=True
                )

                options = [None] + list(data.columns)

                with st.form("manual_import"):

                    custom = {}

                    cols = st.columns(3)

                    for i, field in enumerate(FIELDS):

                        custom[field] = cols[i % 3].selectbox(
                            field,
                            options,
                            index=options.index(
                                mapping.get(field)
                            ),
                            format_func=lambda x:
                            "自动补全"
                            if x is None
                            else get_column_letter(x + 1)
                            + "列",
                            key="mapping_" + field
                        )

                    if st.form_submit_button(
                        "导入并更新数据库",
                        type="primary"
                    ):

                        used = [
                            c for c in custom.values()
                            if c is not None
                        ]

                        if len(used) != len(set(used)):

                            st.info("不能重复映射同一列")

                        else:

                            products = convert_products(
                                data,
                                custom,
                                {
                                    field: "人工映射"
                                    for field, col
                                    in custom.items()
                                    if col is not None
                                }
                            )

                            validate_import(products)

                            with db() as conn:

                                save_report_conn(
                                    conn,
                                    "product_data",
                                    products
                                )

                                set_meta_conn(
                                    conn,
                                    "active_mode",
                                    "manual"
                                )

                                set_meta_conn(
                                    conn,
                                    "active_source",
                                    filename
                                )

                                if use_local:

                                    set_meta_conn(
                                        conn,
                                        "auto_file_hash",
                                        hashlib.sha256(
                                            content
                                        ).hexdigest()
                                    )

                                log_conn(
                                    conn,
                                    f"手动导入{len(products)}条商品"
                                )

                            st.rerun()

        except Exception as error:

            st.warning(
                f"文件读取提示：{error}"
            )

    raw = load_report("product_data")

    if raw.empty:

        st.info(
            "尚无商品数据，影刀文件推送后自动展示。"
        )

        return

    products = prepare_products(raw)

    # 商品在线编辑

    with st.container(border=True):

        card_title("商品数据在线编辑")

        st.caption(
            "双击修改采购成本、重量、售价、销量及评论，"
            "保存后自动重新计算利润。"
        )

        with st.form("product_edit"):

            edited = st.data_editor(
                products,
                hide_index=True,
                height=350,
                use_container_width=True,
                key="products_" + digest(
                    products.to_json(force_ascii=False)
                ),
                disabled=[
                    *SOURCE_FIELDS.values(),
                    "导入日期",
                    "导入序号"
                ],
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
                "保存修改并重新计算",
                type="primary",
                use_container_width=True
            ):

                for idx in edited.index:

                    for field, source in SOURCE_FIELDS.items():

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

                            edited.at[
                                idx, source
                            ] = "人工修改"

                save_report(
                    "product_data",
                    deduplicate(
                        prepare_products(edited)
                    )
                )

                log_event("商品资料已修改并重新核算")

                st.rerun()

    result, incomplete = analyze_products(
        load_report("product_data")
    )

    if not incomplete.empty:

        with st.expander(
            f"{len(incomplete)}条待补全记录"
        ):

            st.dataframe(
                incomplete,
                hide_index=True
            )

    if result.empty:

        st.info("暂无可计算利润的商品")

        return

    selected = select_products(result)

    cols = st.columns(4)

    cols[0].metric("有效商品", len(result))
    cols[1].metric("高潜商品", len(selected))

    cols[2].metric(
        "平均预估净利",
        f"¥{result['单件净利润(CNY)'].mean():.2f}"
    )

    cols[3].metric(
        "平均净利率",
        f"{result['净利率(%)'].mean():.2f}%"
    )

    visible = [
        "商品名称",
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
        "推荐等级",
        "数据说明",
        "商品链接"
    ]

    with st.container(border=True):

        card_title("全部商品最新利润分析")

        st.dataframe(
            result[visible].round(2),
            hide_index=True,
            height=400,
            use_container_width=True,
            column_config={
                "商品链接":
                    st.column_config.LinkColumn(
                        display_text="查看商品"
                    ),
                "推荐指数":
                    st.column_config.ProgressColumn(
                        min_value=0,
                        max_value=100,
                        format="%.1f"
                    )
            }
        )

    with st.container(border=True):

        card_title("达标爆款勾选入库")

        if selected.empty:

            st.info(
                "暂无符合选品条件的商品，"
                "可以调整左侧参数"
            )

        else:

            display = selected[
                ["商品ID"] + visible
            ].copy()

            display.insert(0, "勾选", False)

            existing = set(
                load_pool()["商品ID"]
            )

            display.insert(
                1,
                "入库状态",
                display["商品ID"].map(
                    lambda pid:
                    "已入库"
                    if pid in existing
                    else "未入库"
                )
            )

            with st.form("selection_to_pool"):

                picked = st.data_editor(
                    display,
                    hide_index=True,
                    height=380,
                    use_container_width=True,
                    disabled=[
                        c for c in display.columns
                        if c != "勾选"
                    ],
                    column_config={
                        "商品ID": None
                    },
                    key="pick_" + digest(
                        display.to_json(force_ascii=False)
                    )
                )

                if st.form_submit_button(
                    "加入自动译俄语上架队列",
                    type="primary",
                    use_container_width=True
                ):

                    ids = picked.loc[
                        picked["勾选"],
                        "商品ID"
                    ]

                    chosen = selected[
                        selected["商品ID"].isin(ids)
                    ]

                    if chosen.empty:

                        st.info("请先勾选商品")

                    else:

                        count = add_pool(chosen)

                        log_event(
                            f"{count}款商品加入待上架队列"
                        )

                        st.rerun()

    download_excel(
        "导出全部选品分析Excel",
        "鹤芸呈_Ozon智能选品.xlsx",
        {
            "全部商品": result,
            "高潜商品": selected,
            "待补全商品": incomplete
        },
        "selection_export"
    )

    st.caption(
        "估算销量和评论不是实际平台数据。"
        "未录入的税费、广告及退货费用不包含在利润中。"
    )


# ============================================================
# PAGE 3：自动译俄语上架
# ============================================================

OZON_MAPPING = {
    "Артикул": "货号",
    "Название": "俄语标题",
    "Цена, руб.": "活动价(RUB)",
    "Вес, г": "商品重量(g)",
    "Описание": "俄语描述",
    "Ссылка на главное фото": "主图链接",
    "Бренд": "品牌",
    "Длина, мм": "长度(mm)",
    "Ширина, мм": "宽度(mm)",
    "Высота, мм": "高度(mm)"
}


def listing_page():

    st.title("自动译俄语上架")

    sync_banner()

    current_pool = load_pool()

    if current_pool.empty:

        st.info("请先从智能选品页面勾选商品入库")

        return

    cols = st.columns(3)

    cols[0].metric(
        "待上架SKU", len(current_pool)
    )

    cols[1].metric(
        "已有俄语标题",
        int(
            current_pool["俄语标题"]
            .map(txt).ne("").sum()
        )
    )

    cols[2].metric(
        "目标净利率",
        f"{target_margin}%"
    )

    permission = st.checkbox(
        "允许将选中的商品文案发送至Google翻译服务"
    )

    with st.container(border=True):

        card_title("商品上架资料及俄语翻译")

        display = current_pool.copy()

        display.insert(0, "勾选", False)

        with st.form("listing_edit_form"):

            edited = st.data_editor(
                display,
                hide_index=True,
                height=450,
                use_container_width=True,
                key="listing_" + digest(
                    display.to_json(force_ascii=False)
                ),
                disabled=[
                    "商品ID",
                    "翻译状态",
                    "上架表已生成",
                    "来源商品链接",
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
                        )
                }
            )

            a, b, c, d = st.columns(4)

            save = a.form_submit_button(
                "保存商品资料"
            )

            translate = b.form_submit_button(
                "一键批量译俄语",
                type="primary",
                disabled=not permission
            )

            pricing = c.form_submit_button(
                "自动反推上架价"
            )

            remove = d.form_submit_button(
                "移除勾选商品"
            )

            if remove:

                ids = edited.loc[
                    edited["勾选"], "商品ID"
                ].tolist()

                delete_pool(ids)

                st.rerun()

            if save or translate or pricing:

                try:

                    indexes = edited.index[
                        edited["勾选"]
                    ].tolist()

                    updated = validate_pool(
                        edited.drop(columns=["勾选"])
                    )

                    for idx in updated.index:

                        if any(
                            updated.at[idx, field]
                            != current_pool.at[idx, field]
                            for field in [
                                "采购成本(CNY)",
                                "商品重量(g)"
                            ]
                        ):

                            updated.at[
                                idx,
                                "已核对成本重量"
                            ] = False

                        if any(
                            txt(updated.at[idx, field])
                            != txt(current_pool.at[idx, field])
                            for field in [
                                "中文商品名称",
                                "中文卖点",
                                "俄语标题",
                                "俄语描述",
                                "类目",
                                "主图链接",
                                "品牌",
                                "长度(mm)",
                                "宽度(mm)",
                                "高度(mm)"
                            ]
                        ):

                            updated.at[
                                idx,
                                "已核实商品资料"
                            ] = False

                    updated["上架表已生成"] = False

                    if translate:

                        if not indexes:

                            st.info("请勾选需要翻译的商品")

                        else:

                            progress = st.progress(0.0)

                            for i, idx in enumerate(indexes):

                                title, ok1 = translate_text(
                                    updated.at[
                                        idx,
                                        "中文商品名称"
                                    ]
                                )

                                desc, ok2 = translate_text(
                                    updated.at[
                                        idx,
                                        "中文卖点"
                                    ]
                                )

                                if ok1:

                                    updated.at[
                                        idx,
                                        "俄语标题"
                                    ] = title

                                if ok2:

                                    updated.at[
                                        idx,
                                        "俄语描述"
                                    ] = desc

                                updated.at[
                                    idx,
                                    "翻译状态"
                                ] = (
                                    "已完成"
                                    if ok1 and ok2
                                    else "待补卖点或翻译重试"
                                )

                                updated.at[
                                    idx,
                                    "已核实商品资料"
                                ] = False

                                save_pool(
                                    updated.loc[[idx]]
                                )

                                progress.progress(
                                    (i + 1) / len(indexes)
                                )

                    if pricing:

                        for idx, row in updated.iterrows():

                            price = target_price(
                                row["采购成本(CNY)"],
                                row["商品重量(g)"]
                            )

                            if price is None:

                                raise ValueError(
                                    "佣金、汇损及目标利润率合计过高"
                                )

                            updated.at[
                                idx,
                                "目标定价(RUB)"
                            ] = price

                            updated.at[
                                idx,
                                "活动价(RUB)"
                            ] = price

                    save_pool(
                        validate_pool(updated)
                    )

                    log_event("更新俄语商品及上架资料")

                    st.rerun()

                except Exception as error:

                    st.warning(str(error))

    # Ozon上架Excel校验

    current_pool = load_pool()

    export_rows = []
    check_rows = []

    for _, row in current_pool.iterrows():

        price = number(row["活动价(RUB)"])
        cost = number(row["采购成本(CNY)"])
        weight = number(row["商品重量(g)"])

        profit, margin = unit_profit(
            price, cost, weight
        )

        problems = []

        if not re.search(
            r"[А-Яа-яЁё]",
            txt(row["俄语标题"])
        ):

            problems.append("俄语标题待补全")

        if not re.search(
            r"[А-Яа-яЁё]",
            txt(row["俄语描述"])
        ):

            problems.append("俄语卖点待补全")

        if not txt(row["类目"]):

            problems.append("类目待补全")

        if not txt(row["主图链接"]).startswith(
            ("http://", "https://")
        ):

            problems.append("自有主图待补全")

        if not row["已核对成本重量"]:

            problems.append("成本及重量未核实")

        if not row["已核实商品资料"]:

            problems.append("商品资料及图片权利未核实")

        for field in [
            "长度(mm)", "宽度(mm)", "高度(mm)"
        ]:

            size = number(row[field])

            if not math.isfinite(size) or size <= 0:

                problems.append(field + "待补全")

        if (
            not math.isfinite(profit)
            or not math.isfinite(margin)
            or profit < min_profit
            or margin < target_margin - 0.000001
        ):

            problems.append("利润未达标")

        export_rows.append({
            target: row.get(source, "")
            for target, source in OZON_MAPPING.items()
        })

        check_rows.append({
            "商品ID": row["商品ID"],
            "货号": row["货号"],
            "商品名称": row["中文商品名称"],
            "类目": row["类目"],
            "预估净利润(CNY)": round(profit, 2),
            "净利率(%)": round(margin, 2),
            "基础校验通过": not bool(problems),
            "校验状态": (
                "通过"
                if not problems
                else "；".join(problems)
            )
        })

    export_df = pd.DataFrame(export_rows)
    checks = pd.DataFrame(check_rows)

    with st.container(border=True):

        card_title("Ozon批量上架Excel")

        st.dataframe(
            checks.drop(columns=["商品ID"]),
            hide_index=True,
            use_container_width=True
        )

        if st.button(
            "一键生成俄语上架草稿",
            type="primary",
            use_container_width=True
        ):

            current_pool["上架表已生成"] = True

            save_pool(current_pool)

            log_event("生成Ozon俄语批量上架草稿")

            st.success("上架草稿已生成")

        download_excel(
            "下载Ozon批量上架Excel草稿",
            "ozon_upload_draft.xlsx",
            {
                "Ozon俄语商品字段": export_df,
                "上架校验": checks,
                "完整商品资料": current_pool
            },
            "listing_export"
        )

        st.caption(
            "通用俄语草稿并非完整的官方类目上传模板。"
        )

    # Ozon官方类目模板填充

    with st.expander("填充Ozon官方类目Excel模板"):

        ready = checks[
            checks["基础校验通过"]
        ]

        if ready.empty:

            st.info("请先完成商品基础资料校验")

            return

        template = st.file_uploader(
            "上传Ozon卖家后台下载的官方模板",
            type=["xlsx"],
            key="official_template"
        )

        category = st.selectbox(
            "选择上架类目",
            ready["类目"].unique().tolist()
        )

        skus = ready.loc[
            ready["类目"] == category,
            "货号"
        ]

        approved_rows = export_df[
            export_df["Артикул"].isin(skus)
        ]

        if template is not None:

            workbook = None

            try:

                workbook = load_workbook(
                    io.BytesIO(template.getvalue())
                )

                sheet = st.selectbox(
                    "官方工作表",
                    workbook.sheetnames
                )

                ws = workbook[sheet]

                header_row = st.number_input(
                    "字段表头所在行",
                    min_value=1,
                    value=1
                )

                start_row = st.number_input(
                    "商品数据起始空白行",
                    min_value=2,
                    value=2
                )

                headers = {
                    idx: txt(
                        ws.cell(header_row, idx).value
                    )
                    for idx in range(
                        1, min(ws.max_column, 500) + 1
                    )
                }

                options = [0] + list(headers.keys())

                mapping = {}

                for field in OZON_MAPPING:

                    match = next(
                        (
                            idx
                            for idx, name in headers.items()
                            if header_key(name)
                            == header_key(field)
                        ),
                        0
                    )

                    mapping[field] = st.selectbox(
                        field,
                        options,
                        index=options.index(match),
                        format_func=lambda idx:
                        "不填写"
                        if idx == 0
                        else (
                            get_column_letter(idx)
                            + "列：" + headers[idx]
                        ),
                        key=(
                            f"official_{sheet}_"
                            f"{header_row}_{field}"
                        )
                    )

                confirmed = st.checkbox(
                    "确认官方类目、币种、单位及字段映射正确"
                )

                if confirmed:

                    required = [
                        f for f in OZON_MAPPING
                        if f != "Бренд"
                    ]

                    used = [
                        c for c in mapping.values()
                        if c > 0
                    ]

                    if (
                        start_row <= header_row
                        or len(used) != len(set(used))
                        or any(
                            mapping[f] == 0
                            for f in required
                        )
                    ):

                        st.info("请检查起始行及字段映射")

                    else:

                        for offset, (_, row) in enumerate(
                            approved_rows.iterrows()
                        ):

                            for field, col in mapping.items():

                                if col == 0:
                                    continue

                                value = row[field]

                                if pd.isna(value):
                                    continue

                                cell = ws.cell(
                                    start_row + offset, col
                                )

                                if cell.value not in (None, ""):

                                    raise ValueError(
                                        f"{cell.coordinate}已有内容"
                                    )

                                if hasattr(value, "item"):
                                    value = value.item()

                                cell.value = value

                                if isinstance(value, str):
                                    cell.data_type = "s"

                        output = io.BytesIO()

                        workbook.save(output)

                        st.download_button(
                            "下载已填充官方上架模板",
                            data=output.getvalue(),
                            file_name="ozon_upload_ready.xlsx",
                            mime=EXCEL_MIME,
                            use_container_width=True
                        )

                st.caption(
                    "正式上传前需补齐官方模板的其他类目必填属性。"
                )

            except Exception as error:

                st.warning(
                    f"官方模板处理提示：{error}"
                )

            finally:

                if workbook is not None:
                    workbook.close()


# ============================================================
# PAGE 4：店铺异常诊断
# ============================================================

def diagnosis_page():

    st.title("店铺异常诊断")

    st.caption(monitor_status)

    if monitor_time:

        st.caption(
            "后台更新时间：" + monitor_time
        )

    with st.expander("手动上传后台报表备用入口"):

        upload = st.file_uploader(
            "上传店铺商品表现Excel或CSV",
            type=["xlsx", "csv"],
            key="monitor_upload"
        )

        if upload is not None:

            try:

                raw = read_raw(
                    upload.getvalue(),
                    upload.name
                )

                if not raw.empty:

                    lookup = {
                        header_key(alias): field
                        for field, aliases
                        in MONITOR_ALIASES.items()
                        for alias in aliases
                    }

                    best_index = 0
                    best_hits = 0

                    for idx in range(
                        min(10, len(raw))
                    ):

                        hits = sum(
                            header_key(v) in lookup
                            for v in raw.iloc[idx]
                        )

                        if hits > best_hits:

                            best_index = idx
                            best_hits = hits

                    if best_hits < 2:

                        st.info(
                            "请提供包含商品名称、货号、"
                            "曝光量或库存等字段的报表"
                        )

                    else:

                        data = raw.iloc[
                            best_index + 1:
                        ].copy()

                        data.columns = [
                            txt(v)
                            for v in raw.iloc[best_index]
                        ]

                        data = data.loc[
                            :,
                            ~data.columns.duplicated()
                        ]

                        cleaned = normalize_monitor(
                            data.to_dict("records")
                        )

                        st.dataframe(
                            cleaned.head(15),
                            hide_index=True
                        )

                        if st.button(
                            "导入后台数据并诊断",
                            type="primary"
                        ):

                            if not cleaned.empty:

                                save_report(
                                    "traffic_data", cleaned
                                )

                                log_event(
                                    "更新店铺后台监控报表"
                                )

                                st.rerun()

                            else:

                                st.info("暂无有效记录")

            except Exception as error:

                st.warning(str(error))

    c1, c2, c3, c4 = st.columns(4)

    c1.metric("监控商品记录", len(monitor))

    c2.metric(
        "缺货预警",
        int(issues["异常类型"].eq("缺货").sum())
        if not issues.empty else 0
    )

    c3.metric(
        "低曝光预警",
        int(
            issues["异常类型"].isin([
                "低曝光", "零曝光"
            ]).sum()
        )
        if not issues.empty else 0
    )

    c4.metric("待处理问题", len(issues))

    with st.container(border=True):

        card_title("商品异常与自动处理建议")

        if monitor.empty:

            st.info(
                "暂无真实后台数据。"
                "等待影刀生成store_monitor.json，"
                "或者手动上传后台报表。"
            )

        elif issues.empty:

            st.info(
                "当前已读取数据中未识别到指定异常，"
                "请确认采集指标完整且未过期。"
            )

        else:

            st.dataframe(
                issues,
                hide_index=True,
                height=420,
                use_container_width=True
            )

            download_excel(
                "导出店铺异常处理建议",
                "鹤芸呈_店铺异常诊断.xlsx",
                {"异常处理": issues},
                "diagnosis_export"
            )

    st.caption(
        "低曝光不一定代表滞销。"
        "降价幅度仅为运营测试方案，"
        "具体改价金额需基于已核实成本。"
    )


# ============================================================
# PAGE 5：双语客服与评价
# ============================================================

SERVICE_LIBRARY = [
    (
        "物流查询",
        ["где мой заказ", "доставка", "物流"],
        "Здравствуйте! Актуальный статус доставки "
        "можно проверить в разделе заказов Ozon."
    ),
    (
        "催促发货",
        ["когда отправите", "催发货"],
        "Здравствуйте! Понимаем Ваше ожидание. "
        "Постараемся уточнить информацию об отправке."
    ),
    (
        "商品材质",
        ["состав", "материал", "шерсть", "材质"],
        "Здравствуйте! Информация о составе указана "
        "в характеристиках товара."
    ),
    (
        "尺寸咨询",
        ["размер", "длина", "尺寸"],
        "Здравствуйте! Размеры указаны "
        "в карточке товара."
    ),
    (
        "库存咨询",
        ["наличие", "наличии", "库存"],
        "Здравствуйте! Актуальное наличие товара "
        "отображается на Ozon."
    ),
    (
        "价格咨询",
        ["цена", "стоимость", "价格"],
        "Здравствуйте! Актуальная цена указана "
        "на странице товара."
    ),
    (
        "质量问题",
        ["брак", "дефект", "质量"],
        "Здравствуйте! Нам жаль, что возникла "
        "такая ситуация. "
        "Пожалуйста, опишите обнаруженный дефект."
    ),
    (
        "申请退货",
        ["вернуть товар", "возврат товара", "退货"],
        "Здравствуйте! Для оформления возврата "
        "откройте заказ и следуйте инструкциям Ozon."
    ),
    (
        "申请退款",
        ["вернуть деньги", "возврат денег", "退款"],
        "Здравствуйте! Пожалуйста, оформите обращение "
        "по возврату средств через Ozon."
    ),
    (
        "差评回复",
        ["не понравилось", "не рекомендую", "差评"],
        "Спасибо за Ваш отзыв! Нам жаль, "
        "что товар не оправдал Ваших ожиданий. "
        "Уточните, пожалуйста, что именно "
        "Вас не устроило."
    ),
    (
        "好评感谢",
        ["спасибо", "отлично", "понравилось", "好评"],
        "Большое спасибо за Ваш отзыв! "
        "Благодарим Вас за доверие."
    ),
    (
        "通用咨询",
        [],
        "Здравствуйте! Спасибо за Ваше обращение. "
        "Уточните, пожалуйста, Ваш вопрос."
    )
]


def match_service(message):

    text = norm(message).casefold().replace(
        "ё", "е"
    )

    best = SERVICE_LIBRARY[-1]
    highest = 0

    for item in SERVICE_LIBRARY:

        score = sum(
            len(word) ** 2
            for word in item[1]
            if word.replace("ё", "е") in text
        )

        if item[0] == "好评感谢" and any(
            phrase in text
            for phrase in [
                "не понравилось",
                "не рекомендую",
                "неплохо",
                "差评"
            ]
        ):

            score = 0

        if score > highest:

            best = item
            highest = score

    return best


def service_page():

    st.title("双语客服与评价")

    st.caption(
        "俄语译中文、中文译俄语、标准客服回复及待办管理"
    )

    permission = st.checkbox(
        "已删除买家姓名、电话、地址、订单号等个人信息，"
        "并允许使用联网翻译"
    )

    left, right = st.columns(2)

    with left:

        with st.container(border=True):

            card_title("买家俄语 → 中文")

            message = st.text_area(
                "输入买家俄语消息",
                placeholder=(
                    "Здравствуйте! Где мой заказ?"
                ),
                height=180
            )

            if st.button(
                "自动翻译成中文",
                type="primary",
                disabled=not permission,
                use_container_width=True
            ):

                translation, success = translate_text(
                    message,
                    source="ru",
                    target="zh-CN",
                    use_cache=False
                )

                st.session_state["buyer_text"] = message

                st.session_state["buyer_cn"] = (
                    translation if success else ""
                )

                if not success:

                    st.info("翻译服务暂不可用，请重试")

            chinese_result = (
                st.session_state.get("buyer_cn", "")
                if st.session_state.get("buyer_text")
                == message
                else ""
            )

            st.write(
                chinese_result
                or "中文翻译将在此显示"
            )

    with right:

        with st.container(border=True):

            card_title("中文回复 → 礼貌俄语")

            reply_cn = st.text_area(
                "输入中文客服回复",
                placeholder="您好，感谢您的耐心等待。",
                height=180
            )

            if st.button(
                "自动生成俄语回复",
                type="primary",
                disabled=not permission,
                use_container_width=True
            ):

                russian, success = translate_text(
                    reply_cn,
                    source="zh-CN",
                    target="ru",
                    use_cache=False
                )

                if success:

                    if not re.match(
                        r"^(Здравствуйте|Добрый день|"
                        r"Доброе утро|Добрый вечер)",
                        russian,
                        re.I
                    ):

                        russian = (
                            "Здравствуйте! " + russian
                        )

                st.session_state["reply_cn_source"] = (
                    reply_cn
                )

                st.session_state["reply_ru"] = (
                    russian if success else ""
                )

                if not success:

                    st.info("翻译失败，请重试")

            translated_reply = (
                st.session_state.get("reply_ru", "")
                if st.session_state.get(
                    "reply_cn_source"
                ) == reply_cn
                else ""
            )

            st.code(
                translated_reply
                or "俄语翻译将在此显示",
                language=None
            )

            st.caption(
                "点击代码框右上角即可复制俄语"
            )

    with st.container(border=True):

        card_title("智能客服标准回复")

        scene = match_service(message)

        st.caption(
            "自动识别场景：" + scene[0]
        )

        reply = st.text_area(
            "核对并编辑俄语回复",
            value=translated_reply or scene[2],
            height=130,
            key="reply_" + digest(
                message + translated_reply
            )
        )

        st.code(reply, language=None)

        if st.button(
            "加入客服处理待办",
            use_container_width=True
        ):

            if not message.strip():

                st.info("请先输入买家消息")

            elif not reply.strip():

                st.info("回复内容不能为空")

            else:

                with db() as conn:

                    conn.execute("""
                        INSERT INTO customer_tasks
                        (
                            message,
                            translation,
                            reply,
                            created_at
                        )
                        VALUES (?, ?, ?, ?)
                    """, (
                        message,
                        chinese_result,
                        reply,
                        now()
                    ))

                    log_conn(
                        conn,
                        "新增客服待办",
                        "待处理"
                    )

                st.rerun()

    with st.container(border=True):

        card_title("客服待办与评价处理")

        with db() as conn:

            tasks = pd.read_sql_query("""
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

        if tasks.empty:

            st.info("暂无客服待办")

        else:

            edited = st.data_editor(
                tasks,
                hide_index=True,
                use_container_width=True,
                key="tasks_" + digest(
                    tasks.to_json(force_ascii=False)
                ),
                disabled=[
                    c for c in tasks.columns
                    if c != "状态"
                ],
                column_config={
                    "状态":
                        st.column_config.SelectboxColumn(
                            options=["待处理", "已完成"]
                        )
                }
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

                log_event("更新客服处理状态")

                st.rerun()

    st.caption(
        "免费翻译需要联网，可能出现访问限制。"
        "发送前需人工核对俄语含义及实际订单情况。"
    )


# ============================================================
# 17. 五大功能页面路由
# ============================================================

try:

    if page == "工作台驾驶舱":

        dashboard_page()

    elif page == "影刀抓数与选品":

        selection_page()

    elif page == "自动译俄语上架":

        listing_page()

    elif page == "店铺异常诊断":

        diagnosis_page()

    elif page == "双语客服与评价":

        service_page()

except Exception as error:

    st.warning(
        f"当前模块处理提示：{error}"
    )

    st.info(
        "其他功能页面仍可切换，"
        "请检查文件格式、网络及财务参数。"
    )


# ============================================================
# 18. 专属品牌页脚
# ============================================================

st.markdown("""
<div style="
    text-align:center;
    color:#A0ADBD;
    font-size:12px;
    padding:25px 0 10px;
">
    鹤芸呈 ERP V8.1
    · HEYUNCHENG SMART ERP
    · 跨境电商全链路智能运营系统
    · 非Ozon官方软件
</div>
""", unsafe_allow_html=True)
