# -*- coding: utf-8 -*-
# ============================================================
# 鹤芸呈 ERP V8.2
# 商业级深青绿驾驶舱 · 真实Logo · 影刀自动同步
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
import textwrap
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
# 01. 系统配置及真实品牌Logo
# ============================================================

BASE_DIR = Path(__file__).resolve().parent
AUTO_FILE = BASE_DIR / "ozon_auto_data.xlsx"
MONITOR_FILE = BASE_DIR / "store_monitor.json"
DB_FILE = BASE_DIR / "ozon_erp.db"

GREEN = "#0F6C5D"
TEAL = "#148F77"
BLUE = "#508CC8"
RED = "#E65C54"
ORANGE = "#E9A23B"
PURPLE = "#9470C8"
MUTED = "#84909C"
TEXT = "#263238"
BG = "#F4F6F9"

EXCEL_MIME = (
    "application/vnd.openxmlformats-officedocument."
    "spreadsheetml.sheet"
)

PAGES = [
    "工作台驾驶舱",
    "影刀抓数与选品",
    "自动译俄语上架",
    "店铺异常诊断",
    "双语客服与评价"
]


def load_brand_logo():
    candidates = [
        BASE_DIR / "2026-12-15 07.30.55.jpg",
        BASE_DIR / "logo.png"
    ]

    candidates += sorted(
        [
            p for p in BASE_DIR.iterdir()
            if p.is_file()
            and p.suffix.lower() in (
                ".jpg", ".jpeg", ".png"
            )
        ],
        key=lambda p: p.name.casefold()
    )

    for path in dict.fromkeys(candidates):
        try:
            data = path.read_bytes()

            if (
                data.startswith(b"\xff\xd8\xff")
                and data.rstrip().endswith(b"\xff\xd9")
            ):
                return path, data, "image/jpeg"

            if (
                data.startswith(b"\x89PNG\r\n\x1a\n")
                and b"IEND" in data[-32:]
            ):
                return path, data, "image/png"

        except OSError:
            continue

    return None, None, None


LOGO_PATH, LOGO_BYTES, LOGO_MIME = load_brand_logo()

try:
    st.set_page_config(
        page_title="鹤芸呈 ERP",
        page_icon=(
            io.BytesIO(LOGO_BYTES)
            if LOGO_BYTES else "🌿"
        ),
        layout="wide",
        initial_sidebar_state="expanded"
    )
except Exception:
    LOGO_PATH = LOGO_BYTES = LOGO_MIME = None

    st.set_page_config(
        page_title="鹤芸呈 ERP",
        page_icon="🌿",
        layout="wide",
        initial_sidebar_state="expanded"
    )


# ============================================================
# 02. 统一HTML渲染引擎
# 彻底避免Markdown缩进导致HTML源码外露
# ============================================================

def render_html(content):
    st.html(textwrap.dedent(content).strip())


def esc(value):
    return html.escape(str(value), quote=True)


def brand_html(sidebar=False):
    if LOGO_BYTES:
        encoded = base64.b64encode(
            LOGO_BYTES
        ).decode("ascii")

        image = (
            f'<img class="brand-logo" '
            f'src="data:{LOGO_MIME};base64,{encoded}" '
            f'alt="鹤芸呈Logo">'
        )
    else:
        image = '<div class="brand-fallback">鹤</div>'

    css_class = (
        "brand-banner sidebar-brand"
        if sidebar else "brand-banner main-brand"
    )

    return f"""
    <div class="{css_class}">
        {image}
        <div class="brand-text">
            <div class="brand-title">鹤芸呈 ERP</div>
            <div class="brand-subtitle">
                Ozon 全自动智能选品与跨境运营系统
            </div>
        </div>
    </div>
    """


# ============================================================
# 03. 商业ERP全局CSS
# ============================================================

render_html("""
<style>

:root {
    --green: #0F6C5D;
    --teal: #148F77;
    --background: #F4F6F9;
    --border: #E9EDF0;
    --text: #263238;
}

.stApp {
    background: #F4F6F9;
    color: #263238;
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
    padding: 1rem 1.35rem 1.5rem;
}

[data-testid="stSidebar"] {
    background: #F8FAFA !important;
    border-right: 1px solid #E5EBEA;
}

[data-testid="stSidebar"] [data-testid="stVerticalBlock"] {
    gap: 0.35rem;
}

[data-testid="stVerticalBlockBorderWrapper"],
div[data-testid="stVerticalBlock"][style*="border"] {
    background: #FFFFFF;
    border: 1px solid #E9EDF0 !important;
    border-radius: 9px !important;
    box-shadow: 0 2px 8px rgba(0,0,0,0.025);
}

[data-testid="stVerticalBlock"] {
    gap: 0.65rem;
}

.stButton > button,
.stDownloadButton > button {
    border-radius: 7px;
    min-height: 38px;
    font-size: 13px;
    font-weight: 600;
}

.stButton > button[kind="primary"] {
    background: #0F6C5D;
    color: white;
    border-color: #0F6C5D;
}

.stButton > button:hover {
    border-color: #148F77;
    color: #0F6C5D;
}

[data-testid="stTextInput"] input {
    border-radius: 12px;
}

/* 主界面与侧边栏品牌横幅 */

.brand-banner {
    display: flex;
    align-items: center;
    justify-content: flex-start;
    gap: 12px;
}

.main-brand {
    background: white;
    padding: 12px 18px;
    border-radius: 10px;
    border: 1px solid #E7EEEB;
    margin-bottom: 7px;
}

.sidebar-brand {
    padding: 8px 2px 20px;
}

.brand-logo,
.brand-fallback {
    width: 52px !important;
    height: 52px !important;
    min-width: 52px;
    flex-shrink: 0;
    object-fit: cover;
    border-radius: 50%;
    border: 2px solid rgba(0,230,118,0.45);
    box-shadow: 0 0 12px rgba(0,230,118,0.25);
}

.brand-fallback {
    display: flex;
    align-items: center;
    justify-content: center;
    background: linear-gradient(135deg,#064E3B,#148F77);
    color: white;
    font-size: 25px;
    font-weight: 900;
}

.brand-title {
    color: #00E676;
    font-size: 26px;
    font-weight: 900;
    line-height: 1.4;
    background: linear-gradient(
        100deg,#009B50,#00E676,#19C983
    );
    background-clip: text;
    -webkit-background-clip: text;
    -webkit-text-fill-color: transparent;
    text-shadow:
        0 0 12px rgba(0,230,118,0.6),
        0 0 24px rgba(0,230,118,0.3);
    white-space: nowrap;
}

.brand-subtitle {
    font-size: 11px;
    color: #82908E;
    margin-top: 2px;
}

.sidebar-brand .brand-title {
    font-size: 23px;
}

.sidebar-brand .brand-subtitle {
    font-size: 9px;
}

.greeting {
    font-size: 27px;
    font-weight: 800;
    color: #263238;
}

.subtitle {
    font-size: 12px;
    color: #8A969A;
}

.card-title {
    font-size: 15px;
    font-weight: 750;
    margin-bottom: 9px;
    color: #263238;
}

.kpi-icon {
    width: 39px;
    height: 39px;
    border-radius: 9px;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    font-weight: 800;
    font-size: 21px;
}

.kpi-label {
    font-size: 12px;
    color: #58676E;
    margin-top: 6px;
}

.kpi-value {
    font-size: 27px;
    font-weight: 800;
    line-height: 1.3;
    color: #17252A;
}

.kpi-caption {
    font-size: 11px;
    color: #8A969A;
    margin-top: 7px;
}

.sync-ok,
.sync-wait {
    font-size: 12px;
    border-radius: 7px;
    padding: 9px 12px;
}

.sync-ok {
    background: #E9F6F0;
    color: #0F6C5D;
    border: 1px solid #D6EDE2;
}

.sync-wait {
    background: #FFF8EB;
    color: #99732C;
    border: 1px solid #F4E8CC;
}

/* 横向全链路节点 */

.flow {
    display: flex;
    align-items: flex-start;
    justify-content: space-between;
    margin: 12px 0 20px;
}

.flow-node {
    flex: 1;
    position: relative;
    text-align: center;
    min-width: 0;
}

.flow-node:not(:last-child)::after {
    content: "";
    position: absolute;
    top: 17px;
    left: 70%;
    width: 60%;
    height: 2px;
    background: #DCE5E3;
}

.flow-icon {
    width: 34px;
    height: 34px;
    border-radius: 50%;
    margin: 0 auto 8px;
    color: white;
    display: flex;
    align-items: center;
    justify-content: center;
    font-size: 17px;
    font-weight: 700;
}

.flow-label {
    font-size: 12px;
    font-weight: 600;
    color: #37474F;
}

.flow-count {
    font-size: 14px;
    font-weight: 750;
    margin-top: 4px;
}

.flow-note {
    font-size: 10px;
    color: #8A969A;
}

/* 紧凑商业表格 */

.erp-table {
    width: 100%;
    border-collapse: collapse;
    font-size: 12px;
}

.erp-table th {
    text-align: left;
    font-weight: 500;
    color: #89969C;
    padding: 9px 6px;
    background: #FAFBFC;
}

.erp-table td {
    padding: 10px 6px;
    border-bottom: 1px solid #F0F2F4;
    color: #37474F;
}

.erp-table td:first-child {
    overflow-wrap: anywhere;
}

.table-scroll {
    width: 100%;
    overflow-x: auto;
}

.progress-track {
    display: inline-block;
    vertical-align: middle;
    width: 90px;
    max-width: 100%;
    height: 6px;
    border-radius: 8px;
    background: #EDF1EF;
    overflow: hidden;
}

.progress-fill {
    height: 6px;
    border-radius: 8px;
    background: linear-gradient(
        90deg,#0F6C5D,#148F77
    );
}

.pill {
    display: inline-block;
    padding: 3px 8px;
    font-size: 11px;
    border-radius: 5px;
    white-space: nowrap;
}

.pill-green {
    background: #E6F4EC;
    color: #0F6C5D;
}

.pill-orange {
    background: #FFF3DF;
    color: #B37A24;
}

.pill-red {
    background: #FCE9E7;
    color: #D9544B;
}

.pill-blue {
    background: #EAF2FC;
    color: #4784C4;
}

.pill-gray {
    background: #EEF1F4;
    color: #89969C;
}

/* 右侧今日动态 */

.notice {
    display: flex;
    align-items: flex-start;
    gap: 9px;
    padding: 12px 0;
    border-bottom: 1px solid #EFF2F3;
}

.notice-icon {
    width: 23px;
    height: 23px;
    flex-shrink: 0;
    border-radius: 50%;
    display: flex;
    justify-content: center;
    align-items: center;
    color: white;
    font-size: 12px;
}

.notice-body {
    flex: 1;
    min-width: 0;
}

.notice-title {
    font-size: 12px;
    font-weight: 700;
    color: #37474F;
}

.notice-desc {
    font-size: 11px;
    color: #839097;
    margin-top: 5px;
    overflow-wrap: anywhere;
}

.notice-time {
    font-size: 10px;
    color: #A1AAB0;
    white-space: nowrap;
}

.mini-stat {
    display: flex;
    justify-content: space-between;
    font-size: 12px;
    padding: 8px 0;
    color: #53646B;
}

</style>
""")


# ============================================================
# 04. SQLite数据库
# 兼容之前版本的商品库及历史记录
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


def save_report_conn(conn, name, frame):
    payload = frame.to_json(
        orient="records",
        force_ascii=False,
        date_format="iso"
    )

    conn.execute("""
        INSERT INTO imported_reports
        (report_name,payload)
        VALUES (?,?)
        ON CONFLICT(report_name)
        DO UPDATE SET
            payload=excluded.payload,
            updated_at=CURRENT_TIMESTAMP
    """, (name, payload))


def save_report(name, frame):
    with db() as conn:
        save_report_conn(conn, name, frame)


def load_report_conn(conn, name):
    row = conn.execute("""
        SELECT payload FROM imported_reports
        WHERE report_name=?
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
        SELECT value FROM sync_metadata
        WHERE name=?
    """, (key,)).fetchone()

    return row[0] if row else default


def meta(key, default=""):
    with db() as conn:
        return meta_conn(conn, key, default)


def set_meta_conn(conn, key, value):
    conn.execute("""
        INSERT INTO sync_metadata(name,value)
        VALUES (?,?)
        ON CONFLICT(name)
        DO UPDATE SET value=excluded.value
    """, (key, str(value)))


def log_conn(conn, message, status="完成"):
    conn.execute("""
        INSERT INTO operation_events
        (event_time,event_name,event_status)
        VALUES (?,?,?)
    """, (now(), message, status))


def log_event(message, status="完成"):
    with db() as conn:
        log_conn(conn, message, status)


def load_events():
    with db() as conn:
        return pd.read_sql_query("""
            SELECT event_time AS 时间,
                   event_name AS 动态,
                   event_status AS 状态
            FROM operation_events
            ORDER BY id DESC LIMIT 10
        """, conn)


init_db()


# ============================================================
# 05. 侧边栏及财务设置
# ============================================================

def jump_to(index):
    st.session_state["navigation_request"] = index


with st.sidebar:

    render_html(brand_html(sidebar=True))

    requested = st.session_state.pop(
        "navigation_request", None
    )

    page = option_menu(
        menu_title=None,
        options=PAGES,
        icons=[
            "house-door",
            "database",
            "translate",
            "activity",
            "chat-dots"
        ],
        default_index=0,
        manual_select=requested,
        key="erp_navigation",
        styles={
            "container": {
                "padding": "0",
                "background-color": "transparent"
            },
            "icon": {
                "font-size": "16px"
            },
            "nav-link": {
                "font-size": "14px",
                "text-align": "left",
                "padding": "12px",
                "margin": "3px 0",
                "border-radius": "8px",
                "--hover-color": "#E8F3F0"
            },
            "nav-link-selected": {
                "background-color": "#0F6C5D",
                "color": "#FFFFFF",
                "font-weight": "600"
            }
        }
    )

    st.divider()

    with st.expander("财务核算参数", expanded=False):

        exchange_rate = st.number_input(
            "人民币兑卢布汇率",
            min_value=0.01,
            value=13.5
        )

        commission = st.slider(
            "平台佣金率（%）",
            0.0, 60.0, 15.0
        )

        withdrawal = st.slider(
            "提现汇损（%）",
            0.0, 20.0, 2.0
        )

        first_fee = st.number_input(
            "物流基础费用（元）",
            min_value=0.0,
            value=15.0
        )

        extra_fee = st.number_input(
            "每100克续重费（元）",
            min_value=0.0,
            value=3.0
        )

        other_fee = st.number_input(
            "其他单件费用（元）",
            min_value=0.0,
            value=0.0
        )

    with st.expander("自动估算参数"):

        cost_ratio = st.slider(
            "预估采购成本比例（%）",
            0, 100, 35
        )

        default_weight = st.number_input(
            "默认重量（g）",
            min_value=1,
            value=350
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

    with st.expander("智能选品规则"):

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
            "允许估算数据参与初筛",
            value=True
        )

    st.divider()

    st.caption("● 新店免API模式")
    st.caption("鹤芸呈 ERP V8.2")

    if LOGO_PATH:
        st.caption("品牌图片：" + LOGO_PATH.name)


# ============================================================
# 06. 主内容区域最顶部品牌横幅
# 所有页面都显示，不再仅在侧边栏显示
# ============================================================

render_html(brand_html(sidebar=False))


# ============================================================
# 07. 数据清洗工具
# ============================================================

def txt(value):
    if value is None or pd.isna(value):
        return ""

    return str(value).strip()


def norm(value):
    return unicodedata.normalize(
        "NFKC", txt(value)
    )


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
        re.I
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


def valid_url(value):
    try:
        url = urlsplit(txt(value))

        return (
            url.scheme in ("http", "https")
            and bool(url.hostname)
        )
    except ValueError:
        return False


def has_ruble(value):
    return bool(re.search(
        r"₽|\bRUB\b|руб\.?",
        norm(value), re.I
    ))


def number(value):
    if isinstance(value, bool):
        return math.nan

    s = norm(value)

    if not s or get_url(s):
        return math.nan

    s = re.sub(
        r"(?i)^(₽|RUB|CNY|¥|￥)\s*",
        "", s
    )

    s = re.sub(
        r"(?i)\s*(₽|RUB|CNY|руб\.?|¥|￥|元|克|件|条|g|г)$",
        "", s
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

    elif re.fullmatch(r"[+-]?\d+,\d{1,2}", s):
        s = s.replace(",", ".")

    try:
        value = float(s)
        return value if math.isfinite(value) else math.nan
    except (ValueError, TypeError):
        return math.nan


def price_number(value):
    s = norm(value)

    if has_ruble(s):
        cleaned = re.sub(
            r"(?i)(₽|RUB|руб\.?)",
            "", s
        ).strip()

        if re.fullmatch(
            r"\d{1,3}(?:\.\d{3})+",
            cleaned
        ):
            return float(cleaned.replace(".", ""))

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

        value = number(candidate)

        if math.isfinite(value) and value > 0:
            return value

    return math.nan


def weight_number(value):
    s = norm(value)

    if re.search(r"(?i)(kg|кг|公斤|千克)$", s):
        return number(re.sub(
            r"(?i)(kg|кг|公斤|千克)$",
            "", s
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
            10000 if match.group(2) == "万"
            else 1000
        )

        return round(
            float(match.group(1).replace(",", "."))
            * multiplier
        )

    s = re.sub(
        r"\s*(отзывов|отзыва|отзыв|шт\.?)$",
        "", s
    )

    return number(s)


def stable_read(path):
    before = path.stat()
    content = path.read_bytes()
    after = path.stat()

    if (
        before.st_size != after.st_size
        or before.st_mtime_ns != after.st_mtime_ns
    ):
        raise ValueError("文件正在同步，请刷新重试")

    return content


# ============================================================
# 08. 影刀无表头兼容读取引擎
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
        "名称", "标题", "商品标题",
        "name", "title", "Название"
    ],
    "商品编号": [
        "SKU", "商品ID", "product_id", "Артикул"
    ],
    "类目": [
        "分类", "category", "Категория"
    ],
    "卢布售价(RUB)": [
        "价格", "售价", "卢布售价",
        "price", "price_rub", "Цена", "Цена, руб."
    ],
    "采购成本(CNY)": [
        "采购成本", "成本", "cost", "cost_cny"
    ],
    "商品重量(g)": [
        "重量", "重量(g)", "weight_g", "Вес, г"
    ],
    "月销量": [
        "30天销量", "monthly_sales", "sales_30d"
    ],
    "评论数": [
        "评价数", "reviews", "Отзывы"
    ],
    "商品链接": [
        "链接", "网址", "url", "product_url", "Ссылка"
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
    f: s for f, s in SOURCE_FIELDS.items()
    if f not in ("商品名称", "卢布售价(RUB)")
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
        decoded = None

        encodings = [
            "utf-8-sig", "gb18030", "cp1251"
        ]

        if content.startswith(
            (b"\xff\xfe", b"\xfe\xff")
        ):
            encodings.insert(0, "utf-16")

        for encoding in encodings:
            try:
                candidate = content.decode(encoding)

                if "\x00" not in candidate:
                    decoded = candidate
                    break
            except UnicodeError:
                continue

        if decoded is None:
            raise ValueError("无法识别CSV编码")

        try:
            delimiter = csv.Sniffer().sniff(
                decoded[:10000],
                delimiters=",;\t|"
            ).delimiter
        except csv.Error:
            delimiter = max(
                [",", ";", "\t", "|"],
                key=lambda x: decoded.count(x)
            )

        rows = list(csv.reader(
            io.StringIO(decoded),
            delimiter=delimiter
        ))

        if not rows:
            return pd.DataFrame()

        width = max(map(len, rows))

        raw = pd.DataFrame([
            row + [""] * (width-len(row))
            for row in rows
        ])

    else:
        raise ValueError("仅支持XLSX、XLSM及CSV")

    if raw.empty:
        return raw

    return raw.loc[
        raw.apply(
            lambda r: any(txt(v) for v in r),
            axis=1
        )
    ].reset_index(drop=True)


def infer_columns(raw, mode="自动识别"):
    if raw.empty:
        return raw, {}

    first = raw.iloc[0].tolist()

    hits = {
        LOOKUP[header_key(v)]
        for v in first
        if header_key(v) in LOOKUP
    }

    data_like = any(
        get_url(v)
        or math.isfinite(price_number(v))
        for v in first
    )

    has_header = (
        len(hits) >= 2 and not data_like
    )

    if mode == "没有表头":
        has_header = False

    elif mode == "第一行是表头":
        has_header = True

    data = (
        raw.iloc[1:].copy()
        if has_header else raw.copy()
    ).reset_index(drop=True)

    mapping = {}

    if has_header:
        for col, label in zip(raw.columns, first):
            field = LOOKUP.get(header_key(label))

            if field and field not in mapping:
                mapping[field] = col

    stats = {}

    for col in data.columns:
        values = [
            txt(v)
            for v in data[col].head(200)
            if txt(v)
        ]

        total = max(len(values), 1)

        nums = [
            price_number(v) for v in values
        ]

        valid = [
            v for v in nums
            if math.isfinite(v)
        ]

        words = [
            v for v in values
            if re.search(
                r"[A-Za-zА-Яа-яЁё\u4e00-\u9fff]", v
            )
            and not get_url(v)
            and not has_ruble(v)
            and not math.isfinite(number(v))
        ]

        urls = [get_url(v) for v in values]

        stats[col] = {
            "ruble": sum(
                has_ruble(v) and math.isfinite(n)
                for v, n in zip(values, nums)
            ) / total,

            "numeric": len(valid) / total,

            "median": (
                float(pd.Series(valid).median())
                if valid else 0
            ),

            "text": len(words) / total,

            "length": (
                sum(map(len, words)) / len(words)
                if words else 0
            ),

            "url": sum(bool(u) for u in urls) / total,

            "product_url": sum(
                "/product/" in u.lower()
                for u in urls
            ) / total
        }

    def free_columns():
        return [
            c for c in data.columns
            if c not in mapping.values()
        ]

    if "商品链接" not in mapping:
        candidates = [
            c for c in free_columns()
            if stats[c]["url"] > 0
        ]

        if candidates:
            mapping["商品链接"] = max(
                candidates,
                key=lambda c:
                stats[c]["product_url"] * 5
                + stats[c]["url"]
            )

    if "卢布售价(RUB)" not in mapping:
        candidates = free_columns()

        ruble_cols = [
            c for c in candidates
            if stats[c]["ruble"] > 0
        ]

        if ruble_cols:
            best = ruble_cols[0]
            reference = data[best].map(price_number)

            # 前方相同的重复价格列优先
            for col in candidates:
                if col >= best:
                    break

                other = data[col].map(price_number)

                valid = (
                    reference.notna() & other.notna()
                )

                if (
                    valid.sum() >= max(1, len(data)*0.6)
                    and (
                        reference[valid]-other[valid]
                    ).abs().le(0.01).all()
                ):
                    best = col
                    break

            mapping["卢布售价(RUB)"] = best

        else:
            candidates = [
                c for c in candidates
                if stats[c]["numeric"] >= 0.6
                and 10 <= stats[c]["median"] <= 1000000
            ]

            if candidates:
                mapping["卢布售价(RUB)"] = candidates[0]

    if "商品名称" not in mapping:
        candidates = [
            c for c in free_columns()
            if stats[c]["text"] > 0
        ]

        if candidates:
            mapping["商品名称"] = max(
                candidates,
                key=lambda c:
                stats[c]["text"] * 5
                + min(stats[c]["length"], 150)/20
            )

    return data, mapping


# ============================================================
# 09. 商品标准化及默认值
# ============================================================

def product_id(row):
    sku = txt(row.get("商品编号"))
    link = txt(row.get("商品链接"))
    name = txt(row.get("商品名称"))

    if sku:
        identity = "id:" + sku

    elif valid_url(link):
        url = urlsplit(link)

        identity = (
            "url:"
            + url.netloc.lower()
            + url.path.rstrip("/")
            + ("?" + url.query if url.query else "")
        )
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

    if valid_url(link):
        url = urlsplit(link)

        return (
            "url:"
            + url.netloc.lower()
            + url.path.rstrip("/")
        )

    return (
        "name:"
        + norm(row.get("商品名称")).casefold()
        + "|"
        + norm(row.get("类目")).casefold()
    )


def prepare_products(raw):
    df = raw.copy().reset_index(drop=True)

    for field in FIELDS:
        if field not in df:
            df[field] = ""

    for source in SOURCE_FIELDS.values():
        if source not in df:
            df[source] = "历史数据-待核实"

    if "导入日期" not in df:
        df["导入日期"] = ""

    if "导入序号" not in df:
        df["导入序号"] = range(1, len(df)+1)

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
                f"待补商品名称-{idx+1}"
            )
            df.at[idx, "名称来源"] = "待补全"

        if not math.isfinite(price) or price <= 0:
            df.at[idx, "卢布售价(RUB)"] = math.nan
            df.at[idx, "售价来源"] = "待补全"

        defaults = {
            "采购成本(CNY)": (
                round(
                    price/exchange_rate
                    * cost_ratio/100, 2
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

            if invalid or df.at[idx, source] == "自动估算":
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
        good["_key"] = good.apply(dedup_key, axis=1)

        good = good.drop_duplicates(
            "_key", keep="first"
        ).drop(columns=["_key"])

    return pd.concat(
        [good, pending],
        ignore_index=True
    )


def convert_products(data, mapping):
    result = pd.DataFrame(index=range(len(data)))

    for field in FIELDS:
        col = mapping.get(field)

        result[field] = (
            data[col].tolist()
            if col is not None and col in data.columns
            else ""
        )

    for field, source in SOURCE_FIELDS.items():
        result[source] = (
            "原表字段"
            if field in mapping
            else "自动估算"
            if field in EST_FIELDS
            else "待补全"
        )

    result["导入日期"] = date.today().isoformat()
    result["导入序号"] = range(1, len(result)+1)

    return deduplicate(
        prepare_products(result)
    )


def validate_import(df):
    if df.empty:
        raise ValueError("文件没有商品数据")

    valid = (
        df["名称来源"].ne("待补全")
        & df["卢布售价(RUB)"].notna()
    )

    if not valid.any():
        raise ValueError("未识别到有效商品名称及售价")


def preserve_manual(new, old):
    if new.empty or old.empty:
        return new

    old = prepare_products(old)

    old_map = {
        dedup_key(row): row
        for _, row in old.iterrows()
        if row["名称来源"] != "待补全"
    }

    result = new.copy()

    for idx, row in result.iterrows():
        previous = old_map.get(dedup_key(row))

        if previous is None:
            continue

        for field, source in EST_FIELDS.items():
            if previous[source] in (
                "人工修改", "人工核实"
            ):
                result.at[idx, field] = previous[field]
                result.at[idx, source] = previous[source]

        for field in ["类目", "中文卖点"]:
            if not txt(row[field]):
                result.at[idx, field] = previous[field]

    return prepare_products(result)


# ============================================================
# 10. GitHub影刀Excel自动同步
# ============================================================

def auto_sync(force=False):
    if not AUTO_FILE.exists():
        return "missing", "等待影刀推送Excel"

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
            return "unchanged", "文件已同步"

        with pd.ExcelFile(
            io.BytesIO(content),
            engine="openpyxl"
        ) as workbook:
            sheets = workbook.sheet_names

        products = pd.DataFrame()

        for sheet in sheets:
            raw = read_raw(
                content, AUTO_FILE.name, sheet
            )

            data, mapping = infer_columns(raw)

            candidate = convert_products(data, mapping)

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
                and fingerprint == meta_conn(
                    conn, "auto_file_hash"
                )
                and not load_report_conn(
                    conn, "product_data"
                ).empty
            ):
                return "unchanged", "文件已同步"

            previous = load_report_conn(
                conn, "product_data"
            )

            products = preserve_manual(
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
                conn, "active_mode", "auto"
            )

            set_meta_conn(
                conn, "active_source", AUTO_FILE.name
            )

            log_conn(
                conn,
                f"影刀自动同步成功：{len(products)}条商品"
            )

        return "success", "已自动同步影刀最新抓数数据"

    except Exception as error:
        return "error", str(error)


sync_status, sync_message = auto_sync()


def sync_banner():
    if sync_status == "error":
        st.warning(
            "自动同步失败：" + sync_message
            + "。历史数据已保留。"
        )

    elif meta("active_mode") == "manual":
        st.info(
            "当前使用手动导入数据，等待影刀下一次更新。"
        )

    elif sync_status in ("success", "unchanged"):
        render_html(f"""
        <div class="sync-ok">
            ✓ 已自动同步影刀最新抓数数据
            &nbsp; | &nbsp;
            最近同步：{esc(meta("auto_sync_time"))}
        </div>
        """)

    else:
        render_html("""
        <div class="sync-wait">
            ● 等待影刀推送 ozon_auto_data.xlsx，
            系统已正常启动。
        </div>
        """)


# ============================================================
# 11. 利润及推荐指数计算
# ============================================================

def shipping(weight):
    return first_fee + weight/100*extra_fee


def unit_profit(price, cost, weight):
    if not all(
        math.isfinite(float(x))
        for x in [price, cost, weight]
    ):
        return math.nan, math.nan

    if price <= 0 or cost < 0 or weight <= 0:
        return math.nan, math.nan

    revenue = price/exchange_rate

    profit = (
        revenue-cost
        - revenue*commission/100
        - revenue*withdrawal/100
        - shipping(weight)-other_fee
    )

    return profit, profit/revenue*100


def target_price(cost, weight):
    denominator = (
        1-commission/100
        - withdrawal/100
        - target_margin/100
    )

    profit_denominator = (
        1-commission/100-withdrawal/100
    )

    if denominator <= 0 or profit_denominator <= 0:
        return None

    fixed = cost+shipping(weight)+other_fee

    margin_price = fixed/denominator

    profit_price = (
        fixed+max(0, min_profit)
    )/profit_denominator

    return max(
        1,
        math.ceil(
            max(margin_price, profit_price)
            * exchange_rate
        )
    )


def analyze_products(raw):
    df = deduplicate(
        prepare_products(raw)
    )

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

    result["商品ID"] = result.apply(
        product_id, axis=1
    )

    result["人民币售价(CNY)"] = (
        result["卢布售价(RUB)"]/exchange_rate
    )

    result["平台佣金(CNY)"] = (
        result["人民币售价(CNY)"]*commission/100
    )

    result["提现汇损(CNY)"] = (
        result["人民币售价(CNY)"]*withdrawal/100
    )

    result["跨境运费(CNY)"] = (
        first_fee
        + result["商品重量(g)"]/100*extra_fee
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
        / result["人民币售价(CNY)"]*100
    )

    result["建议上架价(RUB)"] = result.apply(
        lambda r: target_price(
            r["采购成本(CNY)"],
            r["商品重量(g)"]
        ),
        axis=1
    )

    volume = result["月销量"].max()

    sales_score = (
        result["月销量"].map(math.log1p)
        / math.log1p(volume)*40
        if volume > 0
        else result["月销量"]*0
    )

    result["推荐指数"] = (
        sales_score
        + 100/(100+result["评论数"])*25
        + result["净利率(%)"].clip(0,100)/100*35
    ).clip(0,100)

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

    result["数据说明"] = result[
        "估算项数量"
    ].map(
        lambda x: f"含{x}项估算"
        if x else "原表或人工数据"
    )

    return result.sort_values(
        "推荐指数", ascending=False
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
# 12. 待上架商品数据库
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
            SELECT product_id,payload
            FROM listing_pool
            ORDER BY created_at
        """).fetchall()

    records = []

    for pid, payload in rows:
        item = {
            **POOL_DEFAULTS,
            **json.loads(payload)
        }

        item["商品ID"] = pid

        for field, default in POOL_DEFAULTS.items():
            if item[field] is None:
                item[field] = default

        records.append(item)

    columns = list(dict.fromkeys(
        ["商品ID"]
        + list(POOL_DEFAULTS)
        + [k for row in records for k in row]
    ))

    return pd.DataFrame(records, columns=columns)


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
                "货号": "HYC-"+pid[:12].upper(),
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
                (product_id,payload)
                VALUES (?,?)
            """, (
                pid,
                json.dumps(item, ensure_ascii=False)
            ))

            count += cursor.rowcount

    return count


def save_pool(df):
    records = json.loads(
        df.to_json(
            orient="records",
            force_ascii=False
        )
    )

    with db() as conn:
        for item in records:
            conn.execute("""
                UPDATE listing_pool
                SET payload=?,
                    updated_at=CURRENT_TIMESTAMP
                WHERE product_id=?
            """, (
                json.dumps(item, ensure_ascii=False),
                item["商品ID"]
            ))


def delete_pool(ids):
    with db() as conn:
        conn.executemany("""
            DELETE FROM listing_pool
            WHERE product_id=?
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
        raise ValueError("商品数字存在无效值")

    if (
        (result["采购成本(CNY)"] < 0).any()
        or (result["商品重量(g)"] <= 0).any()
        or (result["目标定价(RUB)"] <= 0).any()
        or (result["活动价(RUB)"] <= 0).any()
        or (result["库存数量"] < 0).any()
        or (result["库存数量"] % 1 != 0).any()
        or (
            result[
                ["长度(mm)","宽度(mm)","高度(mm)"]
            ] < 0
        ).any().any()
        or (
            result["活动价(RUB)"]
            > result["目标定价(RUB)"]
        ).any()
    ):
        raise ValueError("请核对成本、价格、库存和尺寸")

    result["货号"] = result["货号"].map(txt)

    if (
        result["货号"].eq("").any()
        or result["货号"].duplicated().any()
    ):
        raise ValueError("货号不能为空或重复")

    return result


# ============================================================
# 13. GoogleTranslator及Excel导出
# ============================================================

def translate_text(
    text,
    source="zh-CN",
    target="ru",
    use_cache=True
):
    text = txt(text)

    if not text or len(text) > 4500:
        return "", False

    if (
        target == "ru"
        and re.search(r"[А-Яа-яЁё]", text)
        and not re.search(r"[\u4e00-\u9fff]", text)
    ):
        return text, True

    key = digest(source+"|"+target+"|"+text)

    if use_cache:
        with db() as conn:
            row = conn.execute("""
                SELECT result
                FROM v8_translation_cache
                WHERE cache_key=?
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

        if use_cache:
            with db() as conn:
                conn.execute("""
                    INSERT OR REPLACE INTO
                    v8_translation_cache
                    (cache_key,result)
                    VALUES (?,?)
                """, (key, result))

        return result, True

    except Exception:
        return "", False


def excel_bytes(sheets):
    output = io.BytesIO()

    with pd.ExcelWriter(
        output, engine="openpyxl"
    ) as writer:

        for name, frame in sheets.items():
            frame.to_excel(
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
                ].width = min(width+4, 50)

    return output.getvalue()


def download_excel(label, filename, sheets, key):
    st.download_button(
        label,
        data=excel_bytes(sheets),
        file_name=filename,
        mime=EXCEL_MIME,
        key=key,
        use_container_width=True
    )


# ============================================================
# 14. 店铺后台监控和异常诊断
# ============================================================

MONITOR_ALIASES = {
    "商品名称": [
        "商品名称","名称","name","title","Название"
    ],
    "货号": [
        "货号","sku","offer_id","Артикул"
    ],
    "曝光量": [
        "曝光量","impressions","Показы"
    ],
    "点击量": [
        "点击量","clicks","Клики"
    ],
    "订单量": [
        "订单量","orders","Заказы"
    ],
    "库存": [
        "库存","库存数量","stock","Остаток"
    ],
    "当前售价(RUB)": [
        "当前售价(RUB)","售价","price_rub","price","Цена"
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

        item = {
            field: None
            for field in MONITOR_ALIASES
        }

        for key, value in row.items():
            field = lookup.get(header_key(key))

            if field:
                item[field] = value

        if not (
            txt(item["商品名称"])
            or txt(item["货号"])
        ):
            continue

        item["货号"] = txt(item["货号"])

        item["商品名称"] = (
            txt(item["商品名称"])
            or item["货号"]
        )

        for field in [
            "曝光量","点击量","订单量","库存"
        ]:
            value = count_number(item[field])

            item[field] = (
                value
                if math.isfinite(value) and value >= 0
                else math.nan
            )

        item["当前售价(RUB)"] = price_number(
            item["当前售价(RUB)"]
        )

        output.append(item)

    return pd.DataFrame(
        output, columns=list(MONITOR_ALIASES)
    )


def load_monitor():
    fallback = normalize_monitor(
        load_report("traffic_data").to_dict("records")
    )

    if not MONITOR_FILE.exists():
        return fallback, "", "等待影刀后台监控文件"

    try:
        data = json.loads(
            stable_read(MONITOR_FILE).decode("utf-8-sig")
        )

        if not isinstance(data, dict):
            raise ValueError("监控JSON格式不正确")

        products = data.get(
            "products", data.get("商品", [])
        )

        if not isinstance(products, list):
            raise ValueError("products必须为列表")

        return (
            normalize_monitor(products),
            txt(data.get("updated_at")),
            "已读取影刀后台监控文件"
        )

    except Exception as error:
        return fallback, "", str(error)


def diagnose_store(monitor, pool):
    output = []

    verified = {
        row["货号"]: row
        for _, row in pool.iterrows()
        if row["已核对成本重量"]
        and txt(row["货号"])
    }

    for _, row in monitor.iterrows():
        exposure = row["曝光量"]
        stock = row["库存"]
        clicks = row["点击量"]
        orders = row["订单量"]
        current = row["当前售价(RUB)"]

        def add(issue, level, advice, discount=0):
            suggested = None
            item = verified.get(row["货号"])

            if (
                discount and item is not None
                and pd.notna(current)
            ):
                cost = number(item["采购成本(CNY)"])
                weight = number(item["商品重量(g)"])

                if (
                    math.isfinite(cost)
                    and math.isfinite(weight)
                    and cost >= 0 and weight > 0
                ):
                    floor = target_price(cost, weight)

                    if floor is not None:
                        candidate = max(
                            floor,
                            math.ceil(
                                current*(1-discount/100)
                            )
                        )

                        if candidate < current:
                            suggested = candidate

            output.append({
                "优先级": level,
                "商品名称": row["商品名称"],
                "货号": row["货号"],
                "异常类型": issue,
                "库存": stock,
                "曝光量": exposure,
                "当前售价(RUB)": current,
                "建议测试售价(RUB)": suggested,
                "处理建议": advice
            })

        if pd.notna(stock) and stock == 0:
            add(
                "缺货","P0",
                "核实仓库后补充真实可售库存"
            )
            continue

        if exposure == 0:
            add(
                "零曝光","P0",
                "检查商品审核、库存及物流可售状态"
            )
            continue

        if (
            pd.notna(exposure)
            and pd.notna(clicks)
            and clicks > exposure
        ):
            add(
                "统计异常","P0",
                "检查曝光与点击的统计口径"
            )
            continue

        if pd.notna(exposure) and 0 < exposure < 50:
            add(
                "低曝光","P1",
                "检查可售状态后评估10%降价测试",
                10
            )

        if (
            pd.notna(exposure)
            and pd.notna(clicks)
            and exposure >= 1000
            and clicks/exposure < 0.015
        ):
            add(
                "低点击","P1",
                "优化商品主图、标题及价格",
                5
            )

        if (
            pd.notna(clicks)
            and pd.notna(orders)
            and clicks >= 30
            and 0 <= orders <= clicks
            and orders/clicks < 0.02
        ):
            add(
                "低转化","P1",
                "优化详情页及物流时效",
                8
            )

    result = pd.DataFrame(output)

    return (
        result.sort_values("优先级")
        .reset_index(drop=True)
        if not result.empty else result
    )


# ============================================================
# 15. 全站真实商品数据
# ============================================================

raw_products = load_report("product_data")

analyzed, pending = analyze_products(raw_products)
qualified = select_products(analyzed)

pool = load_pool()

monitor, monitor_time, monitor_status = load_monitor()
issues = diagnose_store(monitor, pool)


def pending_customers():
    with db() as conn:
        return conn.execute("""
            SELECT COUNT(*) FROM customer_tasks
            WHERE status='待处理'
        """).fetchone()[0]


# ============================================================
# 16. 六款驾驶舱演示数据
# 严禁写入真实商品库及正式上架队列
# ============================================================

def demo_products():
    rows = [
        ["纯羊毛保暖围巾", "DEMO001",
         "围巾", 2499, 68, 350, 586, 36],

        ["冬季加厚保暖棉拖鞋", "DEMO002",
         "鞋靴", 1499, 35, 350, 862, 58],

        ["法兰绒珊瑚绒毛毯", "DEMO003",
         "家纺", 2899, 78, 650, 456, 28],

        ["冬季针织保暖帽", "DEMO004",
         "帽子", 1299, 25, 150, 728, 96],

        ["家用纯棉毛巾套装", "DEMO005",
         "家纺", 1699, 68, 400, 268, 84],

        ["冬季保暖手套", "DEMO006",
         "手套", 999, 18, 180, 182, 620]
    ]

    frame = pd.DataFrame(
        rows,
        columns=[
            "商品名称",
            "商品编号",
            "类目",
            "卢布售价(RUB)",
            "采购成本(CNY)",
            "商品重量(g)",
            "月销量",
            "评论数"
        ]
    )

    frame["商品链接"] = ""
    frame["导入日期"] = date.today().isoformat()

    for source in SOURCE_FIELDS.values():
        frame[source] = "演示数据"

    return analyze_products(frame)[0]


def demo_alerts():
    return pd.DataFrame([
        {
            "商品名称": "冬季棉拖鞋",
            "异常类型": "缺货",
            "库存": 0,
            "曝光量": 125,
            "优先级": "P0"
        },
        {
            "商品名称": "纯羊毛保暖围巾",
            "异常类型": "低曝光",
            "库存": 28,
            "曝光量": 32,
            "优先级": "P1"
        },
        {
            "商品名称": "纯棉毛巾套装",
            "异常类型": "低曝光",
            "库存": 45,
            "曝光量": 18,
            "优先级": "P1"
        },
        {
            "商品名称": "冬季保暖手套",
            "异常类型": "缺货",
            "库存": 0,
            "曝光量": 64,
            "优先级": "P0"
        }
    ])


def store_metrics(monitor):
    def total(field):
        if monitor.empty or field not in monitor:
            return None

        values = pd.to_numeric(
            monitor[field], errors="coerce"
        ).dropna()

        return float(values.sum()) if not values.empty else None

    orders = total("订单量")
    clicks = total("点击量")
    prices = pd.to_numeric(
        monitor.get(
            "当前售价(RUB)",
            pd.Series(index=monitor.index, dtype=float)
        ),
        errors="coerce"
    )
    order_values = pd.to_numeric(
        monitor.get(
            "订单量",
            pd.Series(index=monitor.index, dtype=float)
        ),
        errors="coerce"
    )
    valid_sales = order_values.notna() & prices.notna()
    estimated_sales = (
        float((order_values[valid_sales] * prices[valid_sales]).sum())
        if valid_sales.any() else None
    )

    return {
        "monitor_products": len(monitor),
        "impressions": total("曝光量"),
        "clicks": clicks,
        "orders": orders,
        "estimated_sales_rub": estimated_sales,
        "conversion_rate": (
            orders / clicks * 100
            if orders is not None and clicks
            else None
        )
    }


def metrics_for(products, selected, alerts, monitor=None):
    monitor = (
        monitor if monitor is not None else pd.DataFrame()
    )

    return {
        "total": len(products),
        "qualified": len(selected),
        "issues": len(alerts),
        "total_profit": (
            float(products["单件净利润(CNY)"].sum())
            if not products.empty else 0.0
        ),
        **store_metrics(monitor)
    }


def demo_history(current):
    rows = []

    for i in range(7):
        factor = [
            0.52, 0.67, 0.61,
            0.79, 0.72, 0.92, 1.0
        ][i]

        total = round(current["total"]*factor)

        passed = min(
            total,
            round(current["qualified"]*factor)
        )

        rows.append({
            "day": (
                date.today()-timedelta(days=6-i)
            ).isoformat(),
            "total": total,
            "qualified": passed,
            "issues": round(
                current["issues"]*factor
            ),
            "total_profit": (
                current["total_profit"]*factor
            )
        })

    return pd.DataFrame(rows)


def real_history(current, days=7):
    with db() as conn:
        if not analyzed.empty or not monitor.empty:
            conn.execute("""
                INSERT INTO dashboard_history
                (day,payload)
                VALUES (?,?)
                ON CONFLICT(day)
                DO UPDATE SET payload=excluded.payload
            """, (
                date.today().isoformat(),
                json.dumps(current, ensure_ascii=False)
            ))

        rows = conn.execute("""
            SELECT day,payload
            FROM dashboard_history
            WHERE day>=?
            ORDER BY day
        """, (
            (date.today()-timedelta(days=days-1)).isoformat(),
        )).fetchall()

    return pd.DataFrame([
        {"day": day, **json.loads(payload)}
        for day, payload in rows
    ])


# ============================================================
# 17. 商业图表组件
# ============================================================

def card_title(title):
    render_html(
        f'<div class="card-title">{esc(title)}</div>'
    )


def chart_style(fig, height=175, legend=False):
    fig.update_layout(
        height=height,
        paper_bgcolor="white",
        plot_bgcolor="white",
        margin=dict(l=7,r=7,t=8,b=10),
        font=dict(color=MUTED,size=10),
        showlegend=legend
    )

    fig.update_xaxes(
        showgrid=False,
        zeroline=False
    )

    fig.update_yaxes(
        gridcolor="#EDF1F2",
        zeroline=False
    )

    return fig


def plot(fig, key):
    st.plotly_chart(
        fig,
        use_container_width=True,
        config={"displayModeBar": False},
        key=key
    )


def sparkline(values, color):
    values = pd.Series(
        values, dtype=float
    ).dropna().tolist()

    fig = go.Figure()

    if values:
        fig.add_trace(go.Scatter(
            y=values,
            mode="lines" if len(values)>1 else "markers",
            line=dict(
                color=color,
                width=1.8,
                shape="spline",
                smoothing=0.8
            ),
            hoverinfo="skip"
        ))

    fig.update_xaxes(visible=False)
    fig.update_yaxes(visible=False)

    return chart_style(fig, 62)


def kpi_card(label, value, field, icon, color, history):
    with st.container(border=True):

        render_html(f"""
        <div class="kpi-icon"
             style="background:{color}18;color:{color}">
            {esc(icon)}
        </div>
        <div class="kpi-label">{esc(label)}</div>
        """)

        left, right = st.columns([1.4,1])

        with left:
            display = (
                f"¥{value:,.2f}"
                if field == "total_profit"
                else f"{value:,}"
            )

            render_html(
                f'<div class="kpi-value">{display}</div>'
            )

            previous = (
                history[field].dropna()
                if field in history else pd.Series(dtype=float)
            )

            if len(previous) >= 2:
                old = float(previous.iloc[-2])

                if old != 0:
                    change = (value-old)/abs(old)*100

                    delta_color = (
                        GREEN if change >= 0 else RED
                    )

                    if field == "issues":
                        delta_color = (
                            RED if change > 0 else GREEN
                        )

                    arrow = "↑" if change >= 0 else "↓"

                    render_html(f"""
                    <div class="kpi-caption">
                        较上次记录
                        <span style="color:{delta_color}">
                            {arrow} {abs(change):.1f}%
                        </span>
                    </div>
                    """)
                else:
                    st.caption("较上次记录：—")

            else:
                st.caption("等待历史记录")

        with right:
            values = (
                history[field]
                if field in history else []
            )

            plot(
                sparkline(values, color),
                "kpi_"+field
            )


def ring_chart(passed, total):
    percent = passed/total*100 if total else 0

    fig = go.Figure(go.Pie(
        labels=["利润达标","暂未达标"],
        values=(
            [passed,total-passed]
            if total else [0,1]
        ),
        hole=0.77,
        sort=False,
        rotation=0,
        textinfo="none",
        marker=dict(
            colors=[TEAL, BLUE]
            if total else [TEAL,"#EDF1F2"]
        )
    ))

    fig.add_annotation(
        x=0.5,
        y=0.56,
        text=(
            f"<b>{percent:.0f}%</b>"
            if total else "—"
        ),
        font=dict(
            size=26,color="#263238"
        ),
        showarrow=False
    )

    fig.add_annotation(
        x=0.5,
        y=0.38,
        text="达标占比",
        font=dict(
            size=10,color=MUTED
        ),
        showarrow=False
    )

    return chart_style(fig, 155)


def trend_chart(history):
    # 参考图样式：
    # 深青绿与浅灰色堆叠垂直柱状图
    fig = go.Figure()

    required = ["day","total","qualified"]

    if (
        not history.empty
        and all(f in history for f in required)
    ):
        data = history.dropna(
            subset=["total","qualified"]
        )

        labels = data["day"].map(
            lambda x: str(x)[5:]
        )

        passed = data["qualified"]
        remaining = (
            data["total"]-passed
        ).clip(lower=0)

        fig.add_trace(go.Bar(
            name="利润达标",
            x=labels,
            y=passed,
            marker_color=GREEN
        ))

        fig.add_trace(go.Bar(
            name="待优化",
            x=labels,
            y=remaining,
            marker_color="#DCE4E2"
        ))

    fig.update_layout(
        barmode="stack",
        bargap=0.48,
        legend=dict(
            orientation="h",
            y=1.08,
            x=0.02,
            font=dict(size=10)
        )
    )

    return chart_style(
        fig, height=170, legend=True
    )


def store_trend_chart(history, fields):
    labels = {
        "impressions": ("曝光量", GREEN),
        "clicks": ("点击量", BLUE),
        "orders": ("订单量", ORANGE)
    }
    fig = go.Figure()

    if not history.empty:
        data = history.copy()
        data["day"] = data["day"].astype(str)

        for field in fields:
            if field not in labels or field not in data:
                continue

            values = pd.to_numeric(
                data[field], errors="coerce"
            )

            if values.notna().any():
                label, color = labels[field]
                fig.add_trace(go.Scatter(
                    x=data["day"],
                    y=values,
                    name=label,
                    mode="lines+markers",
                    line=dict(color=color, width=2.5),
                    marker=dict(size=6),
                    connectgaps=False
                ))

    fig.update_layout(hovermode="x unified")

    if not fig.data:
        fig.add_annotation(
            text="导入后台监控报表后，将逐日显示曝光、点击和订单趋势",
            x=0.5,
            y=0.5,
            xref="paper",
            yref="paper",
            showarrow=False,
            font=dict(color=MUTED, size=13)
        )

    fig.update_yaxes(rangemode="tozero")
    chart_style(fig, height=300, legend=bool(fig.data))
    fig.update_layout(
        margin=dict(l=12, r=12, t=42, b=12),
        legend=dict(
            orientation="h",
            y=1.12,
            x=0.01,
            font=dict(size=11)
        )
    )
    return fig


def pill(label, color="green"):
    return (
        f'<span class="pill pill-{color}">'
        f'{esc(label)}</span>'
    )


def notice(title, description, timestamp="", color=GREEN):
    render_html(f"""
    <div class="notice">
        <div class="notice-icon"
             style="background:{color}">!</div>
        <div class="notice-body">
            <div class="notice-title">{esc(title)}</div>
            <div class="notice-desc">{esc(description)}</div>
        </div>
        <div class="notice-time">{esc(timestamp)}</div>
    </div>
    """)


# ============================================================
# PAGE 1. 工作台驾驶舱
# 严格参考用户提供的商业ERP网格
# ============================================================

def dashboard_page():

    top1, top2, top3 = st.columns([5,3,1])

    with top1:
        render_html("""
        <div class="greeting">上午好！</div>
        <div class="subtitle">
            专注每一款商品，掌控每一个运营环节。
        </div>
        """)

    with top2:
        search = st.text_input(
            "搜索商品",
            placeholder="搜索商品 / 货号 / 类目",
            label_visibility="collapsed"
        )

    with top3:
        with st.popover(
            f"🔔 {len(issues)+pending_customers()}"
        ):
            st.write(f"真实店铺异常：{len(issues)}")
            st.write(f"客服待办：{pending_customers()}")

            st.button(
                "查看店铺异常",
                on_click=jump_to,
                args=(3,),
                key="notice_jump"
            )

    sync_banner()

    history_days = st.selectbox(
        "趋势周期",
        options=[7, 30],
        format_func=lambda days: f"近{days}天",
        index=0,
        key="dashboard_history_days"
    )

    actual_metrics = metrics_for(
        analyzed, qualified, issues, monitor
    )

    # 真实历史数据始终独立保存
    actual_history = real_history(
        actual_metrics, days=history_days
    )

    demo_mode = False

    if len(analyzed) < 10:
        demo_mode = st.checkbox(
            "展示六款演示商品及示例图表",
            value=True,
            key="dashboard_demo_mode"
        )

    if demo_mode:
        st.warning(
            f"驾驶舱演示模式｜真实有效商品：{len(analyzed)}款。"
            "以下为模拟数据，不代表Ozon实际销量及利润。"
            "取消勾选即可查看真实经营数据。"
        )

        products = demo_products()
        selected = select_products(products)
        alerts = demo_alerts()

        current = metrics_for(
            products, selected, alerts
        )

        history = demo_history(current)

    else:
        products = analyzed.copy()
        selected = qualified.copy()
        alerts = issues.copy()
        current = actual_metrics
        history = actual_history

    # --------------------------------------------------------
    # 店铺经营指标与趋势
    # --------------------------------------------------------

    st.subheader("店铺经营分析")

    def display_count(value):
        return "—" if value is None else f"{value:,.0f}"

    metrics = [
        ("监控商品", display_count(actual_metrics["monitor_products"])),
        ("曝光量", display_count(actual_metrics["impressions"])),
        ("点击量", display_count(actual_metrics["clicks"])),
        ("报表订单量", display_count(actual_metrics["orders"])),
        (
            "预估成交额（RUB）",
            "—" if actual_metrics["estimated_sales_rub"] is None
            else f"₽{actual_metrics['estimated_sales_rub']:,.2f}"
        ),
        (
            "点击转化率",
            "—" if actual_metrics["conversion_rate"] is None
            else f"{actual_metrics['conversion_rate']:.2f}%"
        )
    ]

    for column, (label, value) in zip(
        st.columns(6), metrics
    ):
        with column:
            with st.container(border=True):
                st.metric(label, value)

    st.caption(
        "成交额为订单量 × 当前售价的估算值，不等同于平台实收；"
        "指标范围取决于导入的后台报表。"
    )

    with st.container(border=True):
        chart_header, chart_options = st.columns([4, 1])

        with chart_header:
            card_title(f"店铺经营趋势（近{history_days}天）")

        with chart_options:
            trend_fields = st.multiselect(
                "显示指标",
                options=["impressions", "clicks", "orders"],
                default=["impressions", "clicks", "orders"],
                format_func={
                    "impressions": "曝光量",
                    "clicks": "点击量",
                    "orders": "订单量"
                }.get,
                label_visibility="collapsed",
                key="store_trend_fields"
            )

        plot(
            store_trend_chart(actual_history, trend_fields),
            f"store_trend_{history_days}"
        )

        st.caption(
            "趋势由每天打开系统时保存的后台报表快照累积；"
            "首次导入后需要逐日积累历史。"
        )

    # --------------------------------------------------------
    # 主区域：左侧约77% + 右侧约23%
    # 对应参考图的大流程区与右侧通知栏
    # --------------------------------------------------------

    main, side = st.columns([7.7,2.3])

    with main:

        # 全链路流程 + 商品实时进度表

        with st.container(border=True):

            card_title("商品全链路运营进度")

            if demo_mode:
                translated = min(3,len(selected))
                exported = min(2,translated)
                monitored = 4
            else:
                translated = sum(
                    bool(txt(r["俄语标题"]))
                    and bool(txt(r["俄语描述"]))
                    for _,r in pool.iterrows()
                )

                exported = int(
                    pool["上架表已生成"].fillna(False).sum()
                )

                monitored = (
                    monitor["货号"]
                    .replace("",pd.NA).nunique()
                    if not monitor.empty else 0
                )

            stages = [
                ("影刀已抓数",len(products),"▤",GREEN),
                ("利润已核算",len(products),"¥",TEAL),
                ("俄语已翻译",translated,"译",BLUE),
                ("上架表已生成",exported,"▧",PURPLE),
                ("后台监控中",monitored,"◎",ORANGE)
            ]

            nodes = []

            for label,count,icon,color in stages:
                nodes.append(f"""
                <div class="flow-node">
                    <div class="flow-icon"
                         style="background:{color}">
                        {esc(icon)}
                    </div>
                    <div class="flow-label">{esc(label)}</div>
                    <div class="flow-count">{count} 款</div>
                    <div class="flow-note">SKU</div>
                </div>
                """)

            render_html(
                '<div class="flow">'
                + "".join(nodes)
                + '</div>'
            )

            st.caption(
                "各节点显示对应模块数量，"
                "不代表同一批商品的严格转化率。"
            )

            card_title("爆款选品实时进度表")

            view = products.copy()

            if search.strip() and not view.empty:
                mask = (
                    view["商品名称"].str.contains(
                        search.strip(),
                        case=False,regex=False,na=False
                    )
                    | view["商品编号"].str.contains(
                        search.strip(),
                        case=False,regex=False,na=False
                    )
                    | view["类目"].str.contains(
                        search.strip(),
                        case=False,regex=False,na=False
                    )
                )

                view = view.loc[mask]

            selected_ids = (
                set(selected["商品ID"])
                if not selected.empty else set()
            )

            pool_map = {
                row["商品ID"]:row
                for _,row in pool.iterrows()
            }

            rows = []

            for index,(_,row) in enumerate(
                view.head(8).iterrows()
            ):
                item = pool_map.get(row["商品ID"])

                if demo_mode:
                    status = (
                        pill("演示：已翻译","blue")
                        if index < translated
                        else pill("演示：利润达标")
                        if row["商品ID"] in selected_ids
                        else pill("演示：待优化","orange")
                    )

                elif (
                    item is not None
                    and item["上架表已生成"]
                ):
                    status = pill("已生成草稿")

                elif (
                    item is not None
                    and txt(item["俄语标题"])
                    and txt(item["俄语描述"])
                ):
                    status = pill("已翻译","blue")

                elif row["商品ID"] in selected_ids:
                    status = pill("利润达标")

                else:
                    status = pill("待优化","orange")

                score = max(
                    0,min(100,float(row["推荐指数"]))
                )

                profit = row["单件净利润(CNY)"]

                risk = (
                    pill("高","red")
                    if profit <= 0
                    else pill("中","orange")
                    if row["商品ID"] not in selected_ids
                    else pill("低")
                )

                sku = (
                    txt(row["商品编号"])
                    or "HYC-"+row["商品ID"][:8]
                )

                rows.append(f"""
                <tr>
                    <td>{esc(sku)}</td>
                    <td>{esc(row["商品名称"][:28])}</td>
                    <td>{row["卢布售价(RUB)"]:,.0f} ₽</td>
                    <td>¥{profit:.2f}</td>
                    <td>{status}</td>
                    <td>
                        <div class="progress-track">
                            <div class="progress-fill"
                                 style="width:{score}%">
                            </div>
                        </div>
                        {score:.0f}
                    </td>
                    <td>{risk}</td>
                </tr>
                """)

            if not rows:
                rows.append("""
                <tr>
                    <td colspan="7"
                        style="padding:26px;text-align:center">
                        暂无匹配商品
                    </td>
                </tr>
                """)

            # 使用st.html统一渲染整个完整HTML表格
            table = """
            <div class="table-scroll">
            <table class="erp-table">
                <thead>
                    <tr>
                        <th>商品编号</th>
                        <th>商品名称</th>
                        <th>卢布售价</th>
                        <th>预估净利</th>
                        <th>当前阶段</th>
                        <th>推荐指数</th>
                        <th>风险等级</th>
                    </tr>
                </thead>
                <tbody>
            """ + "".join(rows) + """
                </tbody>
            </table>
            </div>
            """

            render_html(table)

            st.caption(
                "风险等级仅根据当前估算利润与筛选条件判断。"
            )

            st.button(
                "查看全部选品 →",
                on_click=jump_to,
                args=(1,),
                key="all_products"
            )

        # ----------------------------------------------------
        # 底部3列：圆环、堆叠柱、库存预警
        # ----------------------------------------------------

        bottom1,bottom2,bottom3 = st.columns(
            [1,1,1.15]
        )

        with bottom1:
            with st.container(border=True):

                card_title("选品进度总览")

                plot(
                    ring_chart(
                        len(selected),len(products)
                    ),
                    "selection_ring"
                )

                for label,value in [
                    ("已核算商品",len(products)),
                    ("利润达标SKU",len(selected)),
                    (
                        "待优化SKU",
                        len(products)-len(selected)
                    )
                ]:
                    render_html(f"""
                    <div class="mini-stat">
                        <span>{esc(label)}</span>
                        <strong>{value} 款</strong>
                    </div>
                    """)

                st.button(
                    "查看智能选品 →",
                    on_click=jump_to,
                    args=(1,),
                    key="ring_jump",
                    use_container_width=True
                )

        with bottom2:
            with st.container(border=True):

                card_title("抓数达标趋势（近7天）")

                plot(
                    trend_chart(history),
                    "seven_day_trend"
                )

                st.caption(
                    "绿色：利润达标｜灰色：待优化"
                )

                total_profit = (
                    float(products["单件净利润(CNY)"].sum())
                    if not products.empty else 0
                )

                render_html(f"""
                <div class="mini-stat">
                    <span>当前预估利润合计</span>
                    <strong style="color:#0F6C5D">
                        ¥{total_profit:,.2f}
                    </strong>
                </div>
                """)

                st.button(
                    "查看利润分析 →",
                    on_click=jump_to,
                    args=(1,),
                    key="trend_jump",
                    use_container_width=True
                )

        with bottom3:
            with st.container(border=True):

                card_title("库存与监控预警")

                alert_rows = []

                if not alerts.empty:
                    stock_alerts = alerts[
                        alerts["异常类型"].isin([
                            "缺货","低曝光","零曝光"
                        ])
                    ]

                    for _,row in stock_alerts.head(5).iterrows():
                        level = (
                            "red"
                            if row["异常类型"] in (
                                "缺货","零曝光"
                            )
                            else "orange"
                        )

                        value = (
                            row["库存"]
                            if row["异常类型"] == "缺货"
                            else row["曝光量"]
                        )

                        display = (
                            f"{value:.0f}"
                            if pd.notna(value) else "—"
                        )

                        alert_rows.append(f"""
                        <tr>
                            <td>{esc(row["商品名称"][:16])}</td>
                            <td>{display}</td>
                            <td>{pill(row["异常类型"],level)}</td>
                        </tr>
                        """)

                if not alert_rows:
                    alert_rows.append("""
                    <tr>
                        <td colspan="3">暂无预警记录</td>
                    </tr>
                    """)

                render_html("""
                <table class="erp-table">
                    <thead>
                        <tr>
                            <th>商品名称</th>
                            <th>当前数值</th>
                            <th>预警级别</th>
                        </tr>
                    </thead>
                    <tbody>
                """+"".join(alert_rows)+"""
                    </tbody>
                </table>
                """)

                st.button(
                    "查看全部预警 →",
                    on_click=jump_to,
                    args=(3,),
                    key="alerts_jump",
                    use_container_width=True
                )

    # --------------------------------------------------------
    # 右侧今日待处理 + 六个快捷操作
    # 对齐参考图右侧布局
    # --------------------------------------------------------

    with side:

        with st.container(border=True):

            card_title(
                f"今日待处理（{len(alerts)}）"
            )

            if demo_mode:

                notice(
                    "库存数量不足",
                    "2款演示商品缺货",
                    "10:24",RED
                )

                notice(
                    "商品曝光预警",
                    "2款演示商品曝光低于50",
                    "09:15",ORANGE
                )

                notice(
                    "俄语商品翻译",
                    "演示上架资料待核实",
                    "08:45",BLUE
                )

                notice(
                    "影刀抓数同步",
                    "六款模拟商品展示",
                    "08:30",GREEN
                )

            else:
                shown = 0

                for _,row in alerts.head(4).iterrows():
                    notice(
                        row["异常类型"],
                        row["商品名称"],
                        monitor_time[-5:]
                        if monitor_time else "—",
                        RED
                        if row["优先级"]=="P0"
                        else ORANGE
                    )

                    shown += 1

                events = load_events()

                if not events.empty:
                    events = events[
                        events["时间"].str.startswith(
                            date.today().isoformat()
                        )
                    ]

                    for _,row in events.head(3).iterrows():
                        notice(
                            "运营动态",
                            row["动态"],
                            row["时间"][11:16],
                            GREEN
                        )

                        shown += 1

                if shown == 0:
                    st.caption("暂无今日异常及运营记录")

            st.button(
                "查看全部待办 →",
                on_click=jump_to,
                args=(3,),
                key="all_notices",
                use_container_width=True
            )

        with st.container(border=True):

            card_title("快捷操作")

            quick_actions = [
                ("▤ 智能选品",1),
                ("译 俄语翻译",2),
                ("▧ 生成上架表",2),
                ("⚠ 异常诊断",3),
                ("◎ 库存监控",3),
                ("✉ 双语客服",4)
            ]

            for i in range(0,6,2):
                cols = st.columns(2)

                for offset,col in enumerate(cols):
                    label,index = quick_actions[i+offset]

                    col.button(
                        label,
                        on_click=jump_to,
                        args=(index,),
                        key=f"quick_{i+offset}",
                        use_container_width=True
                    )

            st.divider()

            st.button(
                "↻ 检查最新影刀数据",
                key="refresh_dashboard",
                use_container_width=True
            )


# ============================================================
# PAGE 2. 影刀抓数与智能选品
# ============================================================

def selection_page():
    st.title("影刀抓数与选品")

    sync_banner()

    with st.container(border=True):
        card_title("影刀自动数据接入中心")

        st.write("自动监控文件：`ozon_auto_data.xlsx`")
        st.caption(
            "最近同步："+meta("auto_sync_time","暂无")
        )

        if st.button(
            "立即重新同步影刀Excel",
            type="primary"
        ):
            status,message = auto_sync(force=True)

            if status == "success":
                st.rerun()

            st.warning(message)

    with st.expander("手动上传备用文件及字段校正"):

        upload = st.file_uploader(
            "上传XLSX或CSV",
            type=["xlsx","xlsm","csv"]
        )

        local = st.checkbox(
            "校正当前GitHub Excel字段"
        )

        try:
            content = None
            filename = ""

            if local and AUTO_FILE.exists():
                content = stable_read(AUTO_FILE)
                filename = AUTO_FILE.name

            elif upload is not None:
                content = upload.getvalue()
                filename = upload.name

            if content:
                mode = st.selectbox(
                    "表头识别模式",
                    [
                        "自动识别",
                        "没有表头",
                        "第一行是表头"
                    ]
                )

                sheet = 0

                if filename.lower().endswith(
                    (".xlsx",".xlsm")
                ):
                    with pd.ExcelFile(
                        io.BytesIO(content),
                        engine="openpyxl"
                    ) as workbook:
                        sheet = st.selectbox(
                            "选择工作表",
                            workbook.sheet_names
                        )

                raw = read_raw(
                    content,filename,sheet
                )

                data,mapping = infer_columns(raw,mode)

                st.dataframe(
                    raw.head(10),
                    use_container_width=True
                )

                options = [None]+list(data.columns)

                with st.form("manual_import"):

                    custom = {}
                    cols = st.columns(3)

                    for i,field in enumerate(FIELDS):
                        custom[field] = cols[i%3].selectbox(
                            field,
                            options,
                            index=options.index(
                                mapping.get(field)
                            ),
                            format_func=lambda x:
                            "不指定 / 自动估算"
                            if x is None
                            else get_column_letter(x+1)+"列",
                            key="mapping_"+field
                        )

                    if st.form_submit_button(
                        "导入并更新数据库",
                        type="primary"
                    ):
                        used = [
                            v for v in custom.values()
                            if v is not None
                        ]

                        if len(used)!=len(set(used)):
                            raise ValueError(
                                "字段映射存在重复列"
                            )

                        products = convert_products(
                            data,custom
                        )

                        validate_import(products)

                        with db() as conn:
                            save_report_conn(
                                conn,"product_data",products
                            )

                            set_meta_conn(
                                conn,"active_mode","manual"
                            )

                            set_meta_conn(
                                conn,"active_source",filename
                            )

                            if local:
                                set_meta_conn(
                                    conn,
                                    "auto_file_hash",
                                    hashlib.sha256(
                                        content
                                    ).hexdigest()
                                )

                            log_conn(
                                conn,
                                f"手动导入{len(products)}款商品"
                            )

                        st.rerun()

        except Exception as error:
            st.warning(str(error))

    actual = load_report("product_data")

    if actual.empty:
        st.info(
            "暂无真实商品数据，等待影刀自动同步。"
            "驾驶舱演示数据不会进入本页。"
        )
        return

    products = prepare_products(actual)

    with st.container(border=True):

        card_title("商品成本及资料在线编辑")

        with st.form("edit_products"):

            edited = st.data_editor(
                products,
                hide_index=True,
                height=340,
                use_container_width=True,
                disabled=[
                    *SOURCE_FIELDS.values(),
                    "导入日期","导入序号"
                ],
                key="product_edit_"+digest(
                    products.to_json(force_ascii=False)
                )
            )

            if st.form_submit_button(
                "保存修改并重新核算利润",
                type="primary"
            ):
                for idx in edited.index:
                    for field,source in SOURCE_FIELDS.items():
                        old = products.at[idx,field]
                        new = edited.at[idx,field]

                        changed = (
                            False
                            if pd.isna(old) and pd.isna(new)
                            else True
                            if pd.isna(old) or pd.isna(new)
                            else old != new
                        )

                        if changed:
                            edited.at[idx,source] = "人工修改"

                save_report(
                    "product_data",
                    deduplicate(
                        prepare_products(edited)
                    )
                )

                log_event("人工修改商品资料")
                st.rerun()

    result,incomplete = analyze_products(
        load_report("product_data")
    )

    if not incomplete.empty:
        with st.expander("待补全商品"):
            st.dataframe(
                incomplete,hide_index=True
            )

    if result.empty:
        st.info("暂无可计算利润的有效商品")
        return

    selected = select_products(result)

    c1,c2,c3,c4 = st.columns(4)

    c1.metric("有效商品",len(result))
    c2.metric("利润达标",len(selected))

    c3.metric(
        "平均净利润",
        f"¥{result['单件净利润(CNY)'].mean():.2f}"
    )

    c4.metric(
        "平均净利率",
        f"{result['净利率(%)'].mean():.2f}%"
    )

    visible = [
        "商品名称",
        "卢布售价(RUB)",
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

    if not selected.empty:

        card_title("达标商品一键加入待上架库")

        display = selected[
            ["商品ID"]+visible
        ].copy()

        display.insert(0,"勾选",False)

        with st.form("add_pool"):

            picked = st.data_editor(
                display,
                hide_index=True,
                use_container_width=True,
                disabled=[
                    c for c in display
                    if c!="勾选"
                ],
                column_config={
                    "商品ID":None
                },
                key="pick_"+digest(
                    display.to_json(force_ascii=False)
                )
            )

            if st.form_submit_button(
                "加入自动译俄语上架队列",
                type="primary"
            ):
                ids = picked.loc[
                    picked["勾选"],"商品ID"
                ]

                count = add_pool(
                    selected[
                        selected["商品ID"].isin(ids)
                    ]
                )

                log_event(f"新增{count}款待上架商品")
                st.success(f"新增{count}款商品")

    download_excel(
        "导出智能选品Excel",
        "鹤芸呈_Ozon选品分析.xlsx",
        {
            "全部商品":result,
            "高潜商品":selected,
            "待补全":incomplete
        },
        "products_export"
    )

    st.caption(
        "估算成本、销量及评论不代表真实市场数据。"
        "税费、广告、退货费用需另外计入。"
    )


# ============================================================
# PAGE 3. 自动译俄语上架
# ============================================================

OZON_MAPPING = {
    "Артикул":"货号",
    "Название":"俄语标题",
    "Цена, руб.":"活动价(RUB)",
    "Вес, г":"商品重量(g)",
    "Описание":"俄语描述",
    "Ссылка на главное фото":"主图链接",
    "Бренд":"品牌",
    "Длина, мм":"长度(mm)",
    "Ширина, мм":"宽度(mm)",
    "Высота, мм":"高度(mm)"
}


def listing_page():
    st.title("自动译俄语上架")

    current_pool = load_pool()

    if current_pool.empty:
        st.info("请先勾选真实达标商品入库")
        return

    permission = st.checkbox(
        "允许将商品文案发送至Google翻译服务"
    )

    display = current_pool.copy()
    display.insert(0,"勾选",False)

    with st.form("listing_form"):

        edited = st.data_editor(
            display,
            hide_index=True,
            height=440,
            use_container_width=True,
            disabled=[
                "商品ID",
                "翻译状态",
                "上架表已生成",
                "来源商品链接"
            ],
            column_config={
                "商品ID":None
            },
            key="listing_"+digest(
                display.to_json(force_ascii=False)
            )
        )

        a,b,c,d = st.columns(4)

        save = a.form_submit_button("保存资料")

        translate = b.form_submit_button(
            "一键译俄语",
            type="primary",
            disabled=not permission
        )

        pricing = c.form_submit_button(
            "自动核算售价"
        )

        remove = d.form_submit_button(
            "移除商品"
        )

        if remove:
            ids = edited.loc[
                edited["勾选"],"商品ID"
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
                        updated.at[idx,f]
                        != current_pool.at[idx,f]
                        for f in [
                            "采购成本(CNY)",
                            "商品重量(g)"
                        ]
                    ):
                        updated.at[
                            idx,"已核对成本重量"
                        ] = False

                    if any(
                        txt(updated.at[idx,f])
                        != txt(current_pool.at[idx,f])
                        for f in [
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
                            idx,"已核实商品资料"
                        ] = False

                updated["上架表已生成"] = False

                if translate:

                    if not indexes:
                        st.warning("请先勾选商品")
                        return

                    progress = st.progress(0.0)

                    for i,idx in enumerate(indexes):

                        title,ok1 = translate_text(
                            updated.at[idx,"中文商品名称"]
                        )

                        desc,ok2 = translate_text(
                            updated.at[idx,"中文卖点"]
                        )

                        if ok1:
                            updated.at[idx,"俄语标题"] = title

                        if ok2:
                            updated.at[idx,"俄语描述"] = desc

                        updated.at[idx,"翻译状态"] = (
                            "已完成"
                            if ok1 and ok2
                            else "待补卖点或翻译重试"
                        )

                        updated.at[
                            idx,"已核实商品资料"
                        ] = False

                        save_pool(updated.loc[[idx]])

                        progress.progress(
                            (i+1)/len(indexes)
                        )

                if pricing:

                    for idx,row in updated.iterrows():

                        price = target_price(
                            row["采购成本(CNY)"],
                            row["商品重量(g)"]
                        )

                        if price is None:
                            raise ValueError(
                                "佣金、汇损和目标利润率过高"
                            )

                        updated.at[
                            idx,"目标定价(RUB)"
                        ] = price

                        updated.at[
                            idx,"活动价(RUB)"
                        ] = price

                save_pool(validate_pool(updated))
                log_event("更新俄语上架商品资料")
                st.rerun()

            except Exception as error:
                st.warning(str(error))

    current_pool = load_pool()

    rows = []
    checks = []

    for _,row in current_pool.iterrows():

        price = number(row["活动价(RUB)"])
        cost = number(row["采购成本(CNY)"])
        weight = number(row["商品重量(g)"])

        profit,margin = unit_profit(
            price,cost,weight
        )

        problems = []

        if not re.search(
            r"[А-Яа-яЁё]",txt(row["俄语标题"])
        ):
            problems.append("俄语标题待补全")

        if not re.search(
            r"[А-Яа-яЁё]",txt(row["俄语描述"])
        ):
            problems.append("俄语描述待补全")

        if not txt(row["类目"]):
            problems.append("类目待补全")

        if not valid_url(row["主图链接"]):
            problems.append("自有主图待补全")

        if not row["已核对成本重量"]:
            problems.append("成本重量未核实")

        if not row["已核实商品资料"]:
            problems.append("商品资料及图片权利未核实")

        if number(row["库存数量"]) <= 0:
            problems.append("真实库存待补全")

        for field in [
            "长度(mm)","宽度(mm)","高度(mm)"
        ]:
            size = number(row[field])

            if not math.isfinite(size) or size <= 0:
                problems.append(field+"待补全")

        if (
            not math.isfinite(profit)
            or profit < min_profit
            or margin < target_margin-0.000001
        ):
            problems.append("利润未达标")

        rows.append({
            field:row.get(source,"")
            for field,source in OZON_MAPPING.items()
        })

        checks.append({
            "商品ID":row["商品ID"],
            "货号":row["货号"],
            "商品名称":row["中文商品名称"],
            "类目":row["类目"],
            "净利润(CNY)":round(profit,2),
            "净利率(%)":round(margin,2),
            "基础校验通过":not bool(problems),
            "校验状态":"；".join(problems) or "通过"
        })

    export_df = pd.DataFrame(rows)
    checks = pd.DataFrame(checks)

    card_title("Ozon批量上架Excel")

    st.dataframe(
        checks.drop(columns=["商品ID"]),
        hide_index=True,
        use_container_width=True
    )

    if st.button(
        "生成俄语批量上架草稿",
        type="primary"
    ):
        current_pool["上架表已生成"] = True
        save_pool(current_pool)

        log_event("生成俄语上架草稿")
        st.success("上架草稿已生成")

    download_excel(
        "下载Ozon俄语上架Excel草稿",
        "ozon_upload_draft.xlsx",
        {
            "俄语商品字段":export_df,
            "上架校验":checks,
            "完整资料":current_pool
        },
        "listing_download"
    )

    # 官方类目模板填充

    with st.expander("填充Ozon官方类目Excel模板"):

        ready = checks[
            checks["基础校验通过"]
        ]

        if ready.empty:
            st.info("请先完成商品基础资料校验")
            return

        template = st.file_uploader(
            "上传Ozon官方类目模板",
            type=["xlsx"]
        )

        category = st.selectbox(
            "上架类目",
            ready["类目"].unique().tolist()
        )

        skus = ready.loc[
            ready["类目"]==category,"货号"
        ]

        data = export_df[
            export_df["Артикул"].isin(skus)
        ]

        if template is not None:
            workbook = None

            try:
                workbook = load_workbook(
                    io.BytesIO(template.getvalue())
                )

                sheet = st.selectbox(
                    "工作表",
                    workbook.sheetnames
                )

                ws = workbook[sheet]

                header_row = st.number_input(
                    "表头行",
                    min_value=1,value=1
                )

                start_row = st.number_input(
                    "商品数据起始行",
                    min_value=2,value=2
                )

                headers = {
                    col:txt(
                        ws.cell(header_row,col).value
                    )
                    for col in range(
                        1,min(ws.max_column,500)+1
                    )
                }

                options = [0]+list(headers)
                mapping = {}

                for field in OZON_MAPPING:

                    match = next(
                        (
                            c for c,v in headers.items()
                            if header_key(v)==header_key(field)
                        ),
                        0
                    )

                    mapping[field] = st.selectbox(
                        field,
                        options,
                        index=options.index(match),
                        format_func=lambda col:
                        "不填写"
                        if col==0 else
                        get_column_letter(col)+"："+headers[col],
                        key=f"template_{sheet}_{field}"
                    )

                if st.checkbox(
                    "确认官方类目、币种、尺寸单位及映射正确"
                ):

                    required = [
                        f for f in OZON_MAPPING
                        if f!="Бренд"
                    ]

                    used = [
                        c for c in mapping.values()
                        if c>0
                    ]

                    if (
                        start_row<=header_row
                        or len(used)!=len(set(used))
                        or any(
                            mapping[f]==0 for f in required
                        )
                    ):
                        st.warning("请核对必填字段及映射")

                    else:
                        for offset,(_,row) in enumerate(
                            data.iterrows()
                        ):

                            for field,col in mapping.items():

                                if col==0:
                                    continue

                                value = row[field]

                                if pd.isna(value):
                                    continue

                                cell = ws.cell(
                                    start_row+offset,col
                                )

                                if cell.value not in (None,""):
                                    raise ValueError(
                                        f"{cell.coordinate}已有内容"
                                    )

                                if hasattr(value,"item"):
                                    value = value.item()

                                cell.value = value

                                if isinstance(value,str):
                                    cell.data_type = "s"

                        output = io.BytesIO()
                        workbook.save(output)

                        st.download_button(
                            "下载已填充官方模板",
                            data=output.getvalue(),
                            file_name="ozon_upload_ready.xlsx",
                            mime=EXCEL_MIME
                        )

                st.caption(
                    "正式上传前仍需补齐其他类目必填属性。"
                )

            except Exception as error:
                st.warning(str(error))

            finally:
                if workbook is not None:
                    workbook.close()


# ============================================================
# PAGE 4. 店铺异常诊断
# ============================================================

def diagnosis_page():
    st.title("店铺异常诊断")
    st.caption(monitor_status)

    if monitor_time:
        st.caption("数据更新时间："+monitor_time)

    with st.expander("手动上传后台监控报表"):

        upload = st.file_uploader(
            "上传后台Excel或CSV",
            type=["xlsx","csv"],
            key="monitor_upload"
        )

        if upload is not None:
            try:
                raw = read_raw(
                    upload.getvalue(),upload.name
                )

                if raw.empty:
                    st.info("报表暂无数据")
                else:
                    lookup = {
                        header_key(alias):field
                        for field,aliases
                        in MONITOR_ALIASES.items()
                        for alias in aliases
                    }

                    best = max(
                        range(min(10,len(raw))),
                        key=lambda i:sum(
                            header_key(x) in lookup
                            for x in raw.iloc[i]
                        )
                    )

                    hits = sum(
                        header_key(x) in lookup
                        for x in raw.iloc[best]
                    )

                    if hits<2:
                        st.warning("后台字段无法识别")

                    else:
                        data = raw.iloc[best+1:].copy()
                        data.columns = [
                            txt(v) for v in raw.iloc[best]
                        ]

                        data = data.loc[
                            :,~data.columns.duplicated()
                        ]

                        cleaned = normalize_monitor(
                            data.to_dict("records")
                        )

                        st.dataframe(
                            cleaned.head(15),
                            hide_index=True
                        )

                        if st.button("导入并诊断"):
                            if cleaned.empty:
                                st.warning("暂无有效记录")
                            else:
                                save_report(
                                    "traffic_data",cleaned
                                )

                                log_event("导入后台监控数据")
                                st.rerun()

            except Exception as error:
                st.warning(str(error))

    c1,c2,c3,c4 = st.columns(4)

    c1.metric("监控商品",len(monitor))

    c2.metric(
        "缺货商品",
        int(
            issues["异常类型"].eq("缺货").sum()
        ) if not issues.empty else 0
    )

    c3.metric(
        "低曝光商品",
        int(
            issues["异常类型"].isin([
                "低曝光","零曝光"
            ]).sum()
        ) if not issues.empty else 0
    )

    c4.metric("待处理异常",len(issues))

    with st.container(border=True):

        card_title("异常商品处理建议")

        if monitor.empty:
            st.info(
                "等待影刀生成store_monitor.json，"
                "或手动上传后台报表。"
            )

        elif issues.empty:
            st.info(
                "当前数据中未识别到指定异常，"
                "请确认监控指标完整。"
            )

        else:
            st.dataframe(
                issues,
                hide_index=True,
                use_container_width=True,
                height=420
            )

            download_excel(
                "导出异常处理Excel",
                "鹤芸呈_店铺异常.xlsx",
                {"异常诊断":issues},
                "issues_export"
            )

    st.caption(
        "低曝光不一定代表滞销。"
        "降价建议仅用于测试，实际售价受利润底线约束。"
    )


# ============================================================
# PAGE 5. 双语客服与评价
# ============================================================

SERVICE_LIBRARY = [
    (
        "物流查询",
        ["где мой заказ","доставка","物流"],
        "Здравствуйте! Актуальный статус доставки "
        "можно проверить в разделе заказов Ozon."
    ),
    (
        "催促发货",
        ["когда отправите","催发货"],
        "Здравствуйте! Постараемся уточнить "
        "информацию об отправке заказа."
    ),
    (
        "商品材质",
        ["состав","материал","шерсть","材质"],
        "Здравствуйте! Информация о составе "
        "указана в характеристиках товара."
    ),
    (
        "商品尺寸",
        ["размер","длина","尺寸"],
        "Здравствуйте! Размеры указаны "
        "в карточке товара."
    ),
    (
        "库存咨询",
        ["наличие","наличии","库存"],
        "Здравствуйте! Актуальное наличие товара "
        "отображается на странице Ozon."
    ),
    (
        "价格咨询",
        ["цена","стоимость","价格"],
        "Здравствуйте! Актуальная цена указана "
        "на странице товара."
    ),
    (
        "质量问题",
        ["брак","дефект","质量"],
        "Здравствуйте! Нам жаль, что возникла "
        "такая ситуация. Пожалуйста, "
        "опишите обнаруженный дефект."
    ),
    (
        "退货申请",
        ["вернуть товар","возврат товара","退货"],
        "Здравствуйте! Для оформления возврата "
        "откройте заказ и следуйте инструкциям Ozon."
    ),
    (
        "退款申请",
        ["вернуть деньги","возврат денег","退款"],
        "Здравствуйте! Пожалуйста, оформите "
        "обращение через Ваш заказ на Ozon."
    ),
    (
        "差评回复",
        ["не понравилось","не рекомендую","差评"],
        "Спасибо за Ваш отзыв! Нам жаль, "
        "что товар не оправдал Ваших ожиданий."
    ),
    (
        "好评感谢",
        ["спасибо","отлично","понравилось","好评"],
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
    text = norm(message).casefold().replace("ё","е")

    best = SERVICE_LIBRARY[-1]
    highest = 0

    for item in SERVICE_LIBRARY:
        score = sum(
            len(word)**2
            for word in item[1]
            if word.replace("ё","е") in text
        )

        if item[0]=="好评感谢" and any(
            phrase in text
            for phrase in [
                "не понравилось",
                "не рекомендую",
                "差评"
            ]
        ):
            score = 0

        if score>highest:
            best,highest = item,score

    return best


def service_page():
    st.title("双语客服与评价")

    permission = st.checkbox(
        "已删除买家个人信息，并允许联网翻译"
    )

    left,right = st.columns(2)

    with left:
        with st.container(border=True):

            card_title("俄语 → 中文")

            message = st.text_area(
                "买家俄语消息",
                height=170
            )

            if st.button(
                "翻译成中文",
                type="primary",
                disabled=not permission,
                use_container_width=True
            ):
                result,ok = translate_text(
                    message,
                    "ru","zh-CN",
                    use_cache=False
                )

                st.session_state["buyer_source"] = message

                st.session_state["buyer_cn"] = (
                    result if ok else ""
                )

                if not ok:
                    st.warning("翻译服务暂不可用")

            buyer_cn = (
                st.session_state.get("buyer_cn","")
                if st.session_state.get("buyer_source")
                ==message else ""
            )

            st.write(
                buyer_cn or "中文翻译将在此显示"
            )

    with right:
        with st.container(border=True):

            card_title("中文 → 俄语")

            reply_cn = st.text_area(
                "输入中文回复",
                height=170
            )

            if st.button(
                "生成礼貌俄语回复",
                type="primary",
                disabled=not permission,
                use_container_width=True
            ):
                result,ok = translate_text(
                    reply_cn,
                    use_cache=False
                )

                if ok and not re.match(
                    r"^(Здравствуйте|Добрый день|"
                    r"Доброе утро|Добрый вечер)",
                    result,re.I
                ):
                    result = "Здравствуйте! "+result

                st.session_state["reply_source"] = reply_cn

                st.session_state["reply_ru"] = (
                    result if ok else ""
                )

                if not ok:
                    st.warning("翻译失败，请重试")

            reply_ru = (
                st.session_state.get("reply_ru","")
                if st.session_state.get("reply_source")
                ==reply_cn else ""
            )

            if reply_ru:
                st.code(reply_ru,language=None)
                st.caption("点击右上角复制")

    with st.container(border=True):

        card_title("自动匹配俄语客服话术")

        scene = match_service(message)

        st.caption("识别场景："+scene[0])

        reply = st.text_area(
            "审核及编辑俄语回复",
            value=reply_ru or scene[2],
            height=130,
            key="service_reply_"+digest(
                message+reply_ru
            )
        )

        st.code(reply,language=None)

        if st.button("加入客服待办"):

            if not message.strip() or not reply.strip():
                st.info("请输入消息及回复内容")

            else:
                with db() as conn:
                    conn.execute("""
                        INSERT INTO customer_tasks
                        (message,translation,reply,created_at)
                        VALUES (?,?,?,?)
                    """, (
                        message,buyer_cn,reply,now()
                    ))

                    log_conn(
                        conn,"新增俄语客服待办","待处理"
                    )

                st.rerun()

    with st.container(border=True):

        card_title("客服及评价待办管理")

        with db() as conn:
            tasks = pd.read_sql_query("""
                SELECT id,
                    message AS 买家消息,
                    translation AS 中文翻译,
                    reply AS 俄语回复,
                    status AS 状态,
                    created_at AS 创建时间
                FROM customer_tasks
                ORDER BY id DESC
            """,conn)

        if tasks.empty:
            st.info("暂无客服待办")

        else:
            edited = st.data_editor(
                tasks,
                hide_index=True,
                use_container_width=True,
                disabled=[
                    c for c in tasks
                    if c!="状态"
                ],
                column_config={
                    "状态":
                        st.column_config.SelectboxColumn(
                            options=["待处理","已完成"]
                        )
                },
                key="customer_tasks_"+digest(
                    tasks.to_json(force_ascii=False)
                )
            )

            if st.button("保存客服状态"):
                with db() as conn:
                    for _,row in edited.iterrows():
                        conn.execute("""
                            UPDATE customer_tasks
                            SET status=?
                            WHERE id=?
                        """, (
                            row["状态"],int(row["id"])
                        ))

                st.rerun()

    st.caption(
        "翻译及客服话术需要人工核对，"
        "系统不会自动向买家发送消息。"
    )


# ============================================================
# 18. 页面路由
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
        f"当前模块运行提示：{error}"
    )

    st.info(
        "其他模块仍可切换，"
        "请检查数据文件及运行环境。"
    )


# ============================================================
# 19. 页脚
# ============================================================

render_html("""
<div style="
    text-align:center;
    font-size:11px;
    color:#9AA5AC;
    padding:18px 0 8px;
">
    鹤芸呈 ERP V8.2
    · HEYUNCHENG SMART ERP
    · 跨境电商全链路运营系统
    · 非Ozon官方软件
</div>
""")
