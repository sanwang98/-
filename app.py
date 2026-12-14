# -*- coding: utf-8 -*-
# ============================================================
# Ozon 智选 ERP V7.0
# 全自动无人值守实战版
#
# 网页模式：
# python -m streamlit run app.py
#
# 独立无人值守分析模式：
# python app.py --worker
# ============================================================

import io
import re
import os
import sys
import csv
import json
import math
import time
import uuid
import hashlib
import sqlite3
import tempfile
import subprocess
import unicodedata

from pathlib import Path
from datetime import datetime
from contextlib import contextmanager
from urllib.parse import urlsplit

import pandas as pd

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string


# ============================================================
# 01. 文件路径与系统配置
# ============================================================

BASE_DIR = Path(__file__).resolve().parent

PRODUCT_FILE = BASE_DIR / "ozon_auto_data.xlsx"
MONITOR_FILE = BASE_DIR / "store_monitor.json"

UPLOAD_FILE = BASE_DIR / "ozon_upload_ready.xlsx"
UPLOAD_MANIFEST = BASE_DIR / "ozon_upload_manifest.json"
UPLOAD_RECEIPT = BASE_DIR / "ozon_upload_receipt.json"

REPLY_FILE = BASE_DIR / "ozon_reply_ready.json"
REPLY_MANIFEST = BASE_DIR / "ozon_reply_manifest.json"
REPLY_RECEIPT = BASE_DIR / "ozon_reply_receipt.json"

TEMPLATE_FILE = BASE_DIR / "ozon_official_template.xlsx"
TEMPLATE_CONFIG = BASE_DIR / "template_config.json"

SETTINGS_FILE = BASE_DIR / "erp_settings.json"

DB_FILE = BASE_DIR / "ozon_erp.db"

ARCHIVE_DIR = BASE_DIR / "erp_archive"

ARCHIVE_DIR.mkdir(exist_ok=True)

REFRESH_SECONDS = 30

DEFAULT_SETTINGS = {
    "exchange_rate": 13.5,
    "commission": 15.0,
    "withdrawal": 2.0,
    "first_fee": 15.0,
    "extra_fee": 3.0,
    "other_fee": 0.0,
    "cost_ratio": 35.0,
    "default_weight": 400,
    "default_sales": 300,
    "default_reviews": 50,
    "min_profit": 15.0,
    "min_margin": 20.0,
    "target_margin": 25.0,
    "max_file_age_hours": 24,
    "translation_enabled": True,
    "translations_per_cycle": 3
}


# ============================================================
# 02. 安全读取及原子写入
# 避免影刀读取尚未写完的Excel
# ============================================================

def atomic_write(path, content):

    path = Path(path)

    fd, temp_path = tempfile.mkstemp(
        prefix=".erp_",
        suffix=".tmp",
        dir=str(path.parent)
    )

    try:

        with os.fdopen(fd, "wb") as f:

            f.write(content)
            f.flush()
            os.fsync(f.fileno())

        os.replace(temp_path, path)

    finally:

        if os.path.exists(temp_path):
            os.remove(temp_path)


def write_json(path, data):

    content = json.dumps(
        data,
        ensure_ascii=False,
        indent=2,
        allow_nan=False
    ).encode("utf-8")

    atomic_write(path, content)


def stable_read(path):

    path = Path(path)

    before = path.stat()

    content = path.read_bytes()

    after = path.stat()

    if (
        before.st_size != after.st_size
        or before.st_mtime_ns != after.st_mtime_ns
    ):

        raise ValueError(
            "文件正在同步更新，下次刷新重新读取。"
        )

    return content


def read_json(path, default=None):

    if not Path(path).exists():
        return default

    return json.loads(
        stable_read(path).decode("utf-8-sig")
    )


def now_text():

    return datetime.now().strftime(
        "%Y-%m-%d %H:%M:%S"
    )


def file_time(path):

    if not Path(path).exists():
        return "尚未生成"

    return datetime.fromtimestamp(
        Path(path).stat().st_mtime
    ).strftime("%Y-%m-%d %H:%M:%S")


def file_is_fresh(path, settings):

    if not Path(path).exists():
        return False

    age = (
        time.time()
        - Path(path).stat().st_mtime
    )

    return (
        0 <= age
        <= settings["max_file_age_hours"] * 3600
    )


def load_settings():

    config = read_json(SETTINGS_FILE, {})

    if not isinstance(config, dict):
        config = {}

    return {
        **DEFAULT_SETTINGS,
        **config
    }


# ============================================================
# 03. SQLite 持久化缓存
# ============================================================

@contextmanager
def db():

    conn = sqlite3.connect(
        str(DB_FILE),
        timeout=30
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
        CREATE TABLE IF NOT EXISTS v7_translations (
            cache_key TEXT PRIMARY KEY,
            result TEXT NOT NULL DEFAULT '',
            status TEXT NOT NULL,
            updated_at REAL NOT NULL
        );

        CREATE TABLE IF NOT EXISTS v7_queued (
            kind TEXT NOT NULL,
            item_key TEXT NOT NULL,
            batch_id TEXT NOT NULL,
            created_at TEXT NOT NULL,
            PRIMARY KEY(kind, item_key)
        );

        CREATE TABLE IF NOT EXISTS v7_events (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            event_time TEXT NOT NULL,
            message TEXT NOT NULL
        );
        """)


def log_event(message):

    with db() as conn:

        conn.execute("""
            INSERT INTO v7_events
            (event_time, message)
            VALUES (?, ?)
        """, (
            now_text(),
            message
        ))


def load_events():

    with db() as conn:

        return pd.read_sql_query("""
            SELECT
                event_time AS 时间,
                message AS 运行记录
            FROM v7_events
            ORDER BY id DESC
            LIMIT 30
        """, conn)


def queued_keys(kind):

    with db() as conn:

        return {
            row[0]
            for row in conn.execute("""
                SELECT item_key
                FROM v7_queued
                WHERE kind = ?
            """, (kind,))
        }


# ============================================================
# 04. 通用清洗工具
# ============================================================

def txt(value):

    if value is None or pd.isna(value):
        return ""

    return str(value).strip()


def normalize(value):

    return unicodedata.normalize(
        "NFKC",
        txt(value)
    )


def header_key(value):

    return re.sub(
        r"[\s_\-(),.，。:/]+",
        "",
        normalize(value).casefold()
    )


def digest(value):

    return hashlib.sha256(
        str(value).encode("utf-8")
    ).hexdigest()


def confirmed(value):

    return txt(value).casefold() in {
        "1", "1.0", "true", "yes",
        "是", "已核实", "确认"
    }


def get_url(value):

    urls = re.findall(
        r'https?://[^\s<>"\'，。；]+',
        txt(value),
        flags=re.I
    )

    if not urls:
        return ""

    products = [
        url for url in urls
        if "/product/" in url.lower()
    ]

    return (
        products[0]
        if products else urls[0]
    ).rstrip(".,;)]}")


def valid_url(value):

    try:

        url = urlsplit(txt(value))

        return (
            url.scheme in ("https", "http")
            and bool(url.hostname)
        )

    except ValueError:

        return False


def number(value, default=math.nan):

    if isinstance(value, bool):
        return default

    s = normalize(value)

    if not s or get_url(s):
        return default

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

    # 1.299,50
    if re.fullmatch(
        r"[+-]?\d{1,3}(?:\.\d{3})+,\d+",
        s
    ):

        s = s.replace(".", "").replace(",", ".")

    # 1,299.50
    elif re.fullmatch(
        r"[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?",
        s
    ):

        s = s.replace(",", "")

    # 1299,50
    elif re.fullmatch(
        r"[+-]?\d+,\d{1,2}",
        s
    ):

        s = s.replace(",", ".")

    try:

        n = float(s)

        return n if math.isfinite(n) else default

    except (ValueError, TypeError):

        return default


def price_number(value):

    s = normalize(value)

    has_currency = bool(
        re.search(
            r"₽|RUB|руб\.?",
            s,
            flags=re.I
        )
    )

    if has_currency:

        clean = re.sub(
            r"(?i)(₽|RUB|руб\.?)",
            "",
            s
        ).strip()

        if re.fullmatch(
            r"\d{1,3}(?:\.\d{3})+",
            clean
        ):

            return float(clean.replace(".", ""))

    direct = number(s)

    if math.isfinite(direct) and direct > 0:
        return direct

    # 一格存在多个卢布价格时，只取第一个
    if has_currency:

        match = re.search(
            r"(\d[\d \u00a0\u202f.,]*)\s*(?:₽|RUB|руб\.?)",
            s,
            flags=re.I
        )

        if match:

            result = number(match.group(1))

            if result > 0:
                return result

    return math.nan


# ============================================================
# 05. 影刀原始Excel自动读取
# ============================================================

ALIASES = {

    "商品名称": [
        "商品名称", "商品标题", "名称",
        "标题", "title", "name", "Название"
    ],

    "卢布售价(RUB)": [
        "卢布售价(RUB)", "售价", "价格",
        "卢布售价", "price", "price_rub", "Цена"
    ],

    "商品链接": [
        "商品链接", "链接", "url",
        "product_url", "Ссылка"
    ],

    "采购成本(CNY)": [
        "采购成本(CNY)", "采购成本",
        "采购价", "cost", "cost_cny"
    ],

    "商品重量(g)": [
        "商品重量(g)", "重量", "重量(g)",
        "weight_g", "Вес, г"
    ],

    "月销量": [
        "月销量", "monthly_sales", "sales_30d"
    ],

    "评论数": [
        "评论数", "评价数", "reviews"
    ],

    "类目": [
        "类目", "分类", "category", "Категория"
    ],

    "自有货号": [
        "自有货号", "seller_sku", "本店货号"
    ],

    "自有标题": [
        "自有标题", "中文标题", "own_title"
    ],

    "中文卖点": [
        "中文卖点", "卖点", "own_description"
    ],

    "主图链接": [
        "主图链接", "own_image_url"
    ],

    "库存": [
        "库存", "真实库存", "stock"
    ],

    "品牌": [
        "品牌", "brand"
    ],

    "长度(mm)": [
        "长度(mm)", "包装长度(mm)", "length_mm"
    ],

    "宽度(mm)": [
        "宽度(mm)", "包装宽度(mm)", "width_mm"
    ],

    "高度(mm)": [
        "高度(mm)", "包装高度(mm)", "height_mm"
    ],

    "已核实上架资料": [
        "已核实上架资料", "verified"
    ]
}

LOOKUP = {
    header_key(alias): field
    for field, aliases in ALIASES.items()
    for alias in aliases
}


def read_product_matrix():

    path = PRODUCT_FILE

    # Excel不存在时兼容同目录CSV
    if not path.exists():

        alternative = BASE_DIR / "ozon_auto_data.csv"

        if alternative.exists():
            path = alternative
        else:
            return pd.DataFrame(), path

    content = stable_read(path)

    if path.suffix.lower() == ".xlsx":

        raw = pd.read_excel(
            io.BytesIO(content),
            header=None,
            dtype=object,
            engine="openpyxl",
            keep_default_na=False
        )

    else:

        text = None

        for encoding in [
            "utf-8-sig",
            "gb18030",
            "cp1251"
        ]:

            try:

                text = content.decode(encoding)
                break

            except UnicodeError:

                continue

        if text is None:
            raise ValueError("CSV编码无法识别。")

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
            return pd.DataFrame(), path

        width = max(map(len, rows))

        raw = pd.DataFrame([
            row + [""] * (width - len(row))
            for row in rows
        ])

    if raw.empty:
        return raw, path

    raw = raw.loc[
        raw.apply(
            lambda row: any(txt(v) for v in row),
            axis=1
        )
    ].reset_index(drop=True)

    return raw, path


def infer_products(raw):

    if raw.empty:
        return pd.DataFrame()

    first = raw.iloc[0].tolist()

    recognized = {
        LOOKUP[header_key(value)]
        for value in first
        if header_key(value) in LOOKUP
    }

    first_is_data = any(
        get_url(v) or math.isfinite(price_number(v))
        for v in first
    )

    generic_header = bool(first) and all(
        not txt(v)
        or re.fullmatch(
            r"(column|col|field|列|字段)\s*\d+",
            txt(v),
            flags=re.I
        )
        for v in first
    )

    has_header = (
        (len(recognized) >= 2 and not first_is_data)
        or generic_header
    )

    mapping = {}

    if has_header:

        data = raw.iloc[1:].reset_index(drop=True)

        for col, value in zip(raw.columns, first):

            field = LOOKUP.get(header_key(value))

            if field and field not in mapping:
                mapping[field] = col

    else:

        data = raw.copy().reset_index(drop=True)

    if data.empty:
        return pd.DataFrame()

    stats = {}

    for col in data.columns:

        values = [
            txt(x)
            for x in data[col].head(200)
            if txt(x)
        ]

        total = max(len(values), 1)

        prices = [
            price_number(x)
            for x in values
        ]

        nums = [
            n for n in prices
            if math.isfinite(n)
        ]

        urls = [
            get_url(x)
            for x in values
        ]

        words = [
            x for x in values
            if re.search(
                r"[А-Яа-яЁё\u4e00-\u9fff]",
                x
            )
            and not get_url(x)
            and not math.isfinite(price_number(x))
        ]

        stats[col] = {
            "ruble": sum(
                bool(re.search(
                    r"₽|RUB|руб\.?",
                    x,
                    flags=re.I
                ))
                for x in values
            ) / total,

            "numeric": len(nums) / total,

            "median": (
                float(pd.Series(nums).median())
                if nums else 0
            ),

            "url": sum(bool(x) for x in urls) / total,

            "product_url": sum(
                "/product/" in x.lower()
                for x in urls
            ) / total,

            "text": len(words) / total,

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
            col for col in available()
            if stats[col]["url"] > 0
        ]

        if candidates:

            mapping["商品链接"] = max(
                candidates,
                key=lambda c:
                stats[c]["product_url"] * 5
                + stats[c]["url"]
            )

    # 自动识别售价，重复价格优先第一列
    if "卢布售价(RUB)" not in mapping:

        ruble_cols = [
            col for col in available()
            if stats[col]["ruble"] > 0
        ]

        if ruble_cols:

            best = ruble_cols[0]

            # 如果前方纯数字列与卢布价格列相同，
            # 则使用更靠左的纯数字列
            reference = data[best].map(price_number)

            for col in available():

                if col >= best:
                    break

                other = data[col].map(price_number)

                mask = reference.notna() & other.notna()

                if (
                    mask.sum() >= max(1, len(data) * 0.6)
                    and (
                        reference[mask] - other[mask]
                    ).abs().le(0.01).all()
                ):

                    best = col
                    break

            mapping["卢布售价(RUB)"] = best

        else:

            numeric_cols = [
                col for col in available()
                if stats[col]["numeric"] >= 0.6
                and 10 <= stats[col]["median"] <= 1000000
            ]

            if numeric_cols:

                mapping["卢布售价(RUB)"] = numeric_cols[0]

    # 自动识别中文、俄语商品标题
    if "商品名称" not in mapping:

        candidates = [
            col for col in available()
            if stats[col]["text"] > 0
        ]

        if candidates:

            mapping["商品名称"] = max(
                candidates,
                key=lambda c:
                stats[c]["text"] * 5
                + min(stats[c]["length"], 150) / 20
            )

    result = pd.DataFrame(
        index=range(len(data))
    )

    for field in ALIASES:

        col = mapping.get(field)

        result[field] = (
            data[col].tolist()
            if col is not None
            else ""
        )

    # 保留官方类目模板需要的其他原始属性
    if has_header:

        for col, name in zip(raw.columns, first):

            name = txt(name)

            if name and name not in result.columns:
                result[name] = data[col].tolist()

    return result


# ============================================================
# 06. 自动利润核算
# ============================================================

def shipping(weight, cfg):

    return (
        cfg["first_fee"]
        + weight / 100 * cfg["extra_fee"]
    )


def profit_calc(price, cost, weight, cfg):

    if not all(
        math.isfinite(x)
        for x in [price, cost, weight]
    ):

        return math.nan, math.nan

    if price <= 0 or cost < 0 or weight <= 0:
        return math.nan, math.nan

    revenue = price / cfg["exchange_rate"]

    fees = revenue * (
        cfg["commission"] + cfg["withdrawal"]
    ) / 100

    profit = (
        revenue
        - cost
        - fees
        - shipping(weight, cfg)
        - cfg["other_fee"]
    )

    return profit, profit / revenue * 100


def target_price(cost, weight, cfg):

    denominator = (
        1
        - cfg["commission"] / 100
        - cfg["withdrawal"] / 100
        - cfg["target_margin"] / 100
    )

    if denominator <= 0:
        return None

    fixed = (
        cost
        + shipping(weight, cfg)
        + cfg["other_fee"]
    )

    return max(
        1,
        math.ceil(
            fixed / denominator
            * cfg["exchange_rate"]
        )
    )


def analyze_products(raw, cfg):

    if raw.empty:
        return pd.DataFrame()

    result = []

    for _, row in raw.iterrows():

        item = row.to_dict()

        name = txt(row.get("商品名称"))
        price = price_number(row.get("卢布售价(RUB)"))
        link = get_url(row.get("商品链接"))

        cost = number(row.get("采购成本(CNY)"))
        weight = number(row.get("商品重量(g)"))

        sales = number(row.get("月销量"))
        reviews = number(row.get("评论数"))

        actual_cost = math.isfinite(cost) and cost >= 0

        actual_weight = (
            math.isfinite(weight)
            and weight > 0
        )

        estimates = []

        if not actual_cost:

            cost = (
                round(
                    price / cfg["exchange_rate"]
                    * cfg["cost_ratio"] / 100,
                    2
                )
                if math.isfinite(price)
                else math.nan
            )

            estimates.append("采购成本")

        if not actual_weight:

            weight = cfg["default_weight"]
            estimates.append("重量")

        if not math.isfinite(sales) or sales < 0:

            sales = cfg["default_sales"]
            estimates.append("月销量")

        if not math.isfinite(reviews) or reviews < 0:

            reviews = cfg["default_reviews"]
            estimates.append("评论数")

        profit, margin = profit_calc(
            price,
            cost,
            weight,
            cfg
        )

        qualified = (
            bool(name)
            and math.isfinite(profit)
            and profit >= cfg["min_profit"]
            and margin >= cfg["min_margin"]
        )

        sku = txt(row.get("自有货号"))

        # 商品链接仅作为选品来源，不直接作为主图
        identity = (
            sku
            or (
                urlsplit(link).netloc
                + urlsplit(link).path
                if valid_url(link)
                else name
            )
        )

        item.update({
            "商品ID": digest(identity)[:20],
            "商品名称": name,
            "商品链接": link,
            "卢布售价(RUB)": price,
            "采购成本(CNY)": cost,
            "商品重量(g)": weight,
            "月销量": sales,
            "评论数": reviews,
            "跨境运费(CNY)": shipping(weight, cfg),
            "预估净利润(CNY)": round(profit, 2),
            "净利率(%)": round(margin, 2),
            "建议售价(RUB)": (
                target_price(cost, weight, cfg)
                if math.isfinite(cost)
                else None
            ),
            "利润达标": qualified,
            "成本重量已核实": (
                actual_cost
                and actual_weight
                and confirmed(
                    row.get("已核实上架资料")
                )
            ),
            "估算字段": "、".join(estimates),
            "数据说明": (
                "包含默认估算"
                if estimates
                else "原表数据"
            )
        })

        result.append(item)

    df = pd.DataFrame(result)

    return df.drop_duplicates(
        "商品ID"
    ).sort_values(
        "预估净利润(CNY)",
        ascending=False,
        na_position="last"
    ).reset_index(drop=True)


# ============================================================
# 07. 自动俄语翻译与本地缓存
#
# 独立子进程执行翻译，设置超时，
# 防止网络故障导致ERP一直卡住。
# ============================================================

def translate_subprocess():

    from deep_translator import GoogleTranslator

    request = json.loads(
        sys.stdin.read()
    )

    result = GoogleTranslator(
        source=request["source"],
        target=request["target"]
    ).translate(
        text=request["text"]
    )

    print(json.dumps(
        {"result": result},
        ensure_ascii=False
    ))


def cached_translation(text, execute=False):

    text = txt(text)

    if not text:
        return ""

    # 原文已经是俄语时直接返回
    if (
        re.search(r"[А-Яа-яЁё]", text)
        and not re.search(r"[\u4e00-\u9fff]", text)
    ):

        return text

    if len(text) > 4500:
        return ""

    key = digest("zh-CN|ru|" + text)

    with db() as conn:

        conn.execute("BEGIN IMMEDIATE")

        row = conn.execute("""
            SELECT result, status, updated_at
            FROM v7_translations
            WHERE cache_key = ?
        """, (key,)).fetchone()

        if row and row[1] == "success":

            return row[0]

        if not execute:
            return ""

        # 正在翻译：120秒内不重复执行
        if (
            row
            and row[1] == "running"
            and time.time() - row[2] < 120
        ):

            return ""

        # 网络失败后等待10分钟再重试
        if (
            row
            and row[1] == "failed"
            and time.time() - row[2] < 600
        ):

            return ""

        conn.execute("""
            INSERT INTO v7_translations
            (cache_key, result, status, updated_at)
            VALUES (?, '', 'running', ?)

            ON CONFLICT(cache_key)
            DO UPDATE SET
                status = 'running',
                updated_at = excluded.updated_at
        """, (
            key,
            time.time()
        ))

    try:

        request = json.dumps({
            "source": "zh-CN",
            "target": "ru",
            "text": text
        }, ensure_ascii=False)

        env = os.environ.copy()
        env["PYTHONIOENCODING"] = "utf-8"

        process = subprocess.run(
            [
                sys.executable,
                str(Path(__file__).resolve()),
                "--translate"
            ],
            input=request,
            capture_output=True,
            encoding="utf-8",
            env=env,
            timeout=20,
            check=True
        )

        result = txt(
            json.loads(process.stdout)["result"]
        )

        if not result:
            raise ValueError("翻译为空")

        if re.search(r"[\u4e00-\u9fff]", result):
            raise ValueError("翻译结果含未处理中文")

        status = "success"

    except Exception:

        result = ""
        status = "failed"

    with db() as conn:

        conn.execute("""
            UPDATE v7_translations
            SET result = ?,
                status = ?,
                updated_at = ?
            WHERE cache_key = ?
        """, (
            result,
            status,
            time.time(),
            key
        ))

    return result


def translate_qualified(products, cfg):

    if products.empty:
        return

    if not cfg["translation_enabled"]:
        return

    candidates = products[
        products["利润达标"]
    ]

    completed = 0

    for _, row in candidates.iterrows():

        title = (
            txt(row.get("自有标题"))
            or txt(row.get("商品名称"))
        )

        features = txt(row.get("中文卖点"))

        for text in [title, features]:

            if not text:
                continue

            if cached_translation(text):
                continue

            cached_translation(
                text,
                execute=True
            )

            completed += 1

            if completed >= cfg["translations_per_cycle"]:
                return


def attach_translations(products):

    if products.empty:
        return products

    result = products.copy()

    result["俄语标题"] = result.apply(
        lambda row: cached_translation(
            txt(row.get("自有标题"))
            or txt(row.get("商品名称"))
        ),
        axis=1
    )

    result["俄语描述"] = result[
        "中文卖点"
    ].map(cached_translation)

    result["翻译状态"] = result.apply(
        lambda row:
        "已完成"
        if row["俄语标题"] and row["俄语描述"]
        else "标题已完成，卖点待补"
        if row["俄语标题"]
        else "待翻译或网络重试",
        axis=1
    )

    return result


# ============================================================
# 08. 店铺监控JSON兼容读取
# ============================================================

def load_monitor():

    data = read_json(
        MONITOR_FILE,
        {}
    )

    if not isinstance(data, dict):

        raise ValueError(
            "store_monitor.json 根节点必须为JSON对象。"
        )

    return data


def get_list(data, *keys):

    for key in keys:

        value = data.get(key)

        if isinstance(value, list):

            return [
                item for item in value
                if isinstance(item, dict)
            ]

    return []


def pick(item, *keys, default=None):

    for key in keys:

        if key in item:

            value = item[key]

            if value is not None and txt(value):
                return value

    return default


# ============================================================
# 09. 店铺问题自动诊断
# ============================================================

def diagnose_store(monitor, cfg):

    products = get_list(
        monitor,
        "products",
        "商品",
        "商品表现"
    )

    issues = []

    for item in products:

        name = txt(pick(
            item,
            "name",
            "title",
            "商品名称",
            default="未命名商品"
        ))

        sku = txt(pick(
            item,
            "sku",
            "offer_id",
            "货号"
        ))

        exposure = number(pick(
            item,
            "impressions",
            "曝光量",
            "exposure"
        ))

        clicks = number(pick(
            item,
            "clicks",
            "点击量"
        ))

        orders = number(pick(
            item,
            "orders",
            "订单量"
        ))

        stock = number(pick(
            item,
            "stock",
            "库存"
        ))

        price = price_number(pick(
            item,
            "price_rub",
            "售价",
            "卢布售价(RUB)"
        ))

        cost = number(pick(
            item,
            "cost_cny",
            "采购成本(CNY)"
        ))

        weight = number(pick(
            item,
            "weight_g",
            "商品重量(g)"
        ))

        verified_cost = confirmed(pick(
            item,
            "cost_verified",
            "成本重量已核实",
            default=False
        ))

        def add(level, issue, advice, new_price=None):

            issues.append({
                "优先级": level,
                "货号": sku,
                "商品名称": name,
                "当前问题": issue,
                "曝光量": exposure,
                "库存": stock,
                "当前售价(RUB)": price,
                "建议测试价(RUB)": new_price,
                "处理建议": advice
            })

        # 缺货检查
        if math.isfinite(stock) and stock == 0:

            add(
                "P0",
                "商品缺货",
                "核实实际库存和仓库后补充可售库存。"
            )

            # 缺货时优先恢复可售，不生成降价建议
            continue

        # 零曝光优先排查物流与商品状态
        if exposure == 0:

            add(
                "P0",
                "零曝光",
                "优先检查审核、库存、物流配送区域、"
                "商品可售状态及搜索收录。"
            )

            continue

        # 曝光低于50：候选10%降价测试
        if math.isfinite(exposure) and 0 < exposure < 50:

            proposed = None

            advice = (
                "先检查标题、物流时效及可售状态；"
                "若商品可正常购买且统计周期足够，"
                "可测试10%降价。"
            )

            if (
                verified_cost
                and math.isfinite(price)
                and math.isfinite(cost)
                and math.isfinite(weight)
                and cost >= 0
                and weight > 0
            ):

                floor = target_price(
                    cost,
                    weight,
                    cfg
                )

                if floor is not None:

                    candidate = max(
                        floor,
                        math.ceil(price * 0.9)
                    )

                    if candidate < price:

                        proposed = candidate

                        advice += (
                            f" 利润保护后建议售价"
                            f"{candidate}卢布。"
                        )

                    else:

                        advice += (
                            " 当前无目标利润降价空间。"
                        )

            else:

                advice += (
                    " 缺少已核实成本，"
                    "暂不生成实际改价金额。"
                )

            add(
                "P1",
                "曝光低于50",
                advice,
                proposed
            )

        # 高曝光低点击
        if (
            math.isfinite(exposure)
            and exposure >= 1000
            and math.isfinite(clicks)
            and 0 <= clicks <= exposure
            and clicks / exposure < 0.015
        ):

            add(
                "P1",
                "高曝光低点击",
                "优化主图、核心标题及同规格商品价格。"
            )

        # 高点击低转化
        if (
            math.isfinite(clicks)
            and clicks >= 30
            and math.isfinite(orders)
            and 0 <= orders <= clicks
            and orders / clicks < 0.02
        ):

            add(
                "P1",
                "高点击低转化",
                "检查详情页、商品尺寸、物流时效和优惠策略。"
            )

    result = pd.DataFrame(issues)

    if not result.empty:

        result = result.sort_values(
            "优先级"
        ).reset_index(drop=True)

    return result


# ============================================================
# 10. 自动生成俄语客服回复
# 不需要将买家隐私发送给外部翻译服务
# ============================================================

SERVICE_RULES = [

    (
        "退款进度",
        ["когда вернут деньги", "деньги не вернули"],
        "Здравствуйте! Актуальный статус возврата средств "
        "можно проверить в заказе Ozon. "
        "Спасибо за Ваше терпение."
    ),

    (
        "退款申请",
        ["вернуть деньги", "возврат денег", "退款"],
        "Здравствуйте! Пожалуйста, оформите обращение "
        "по возврату средств через Ваш заказ на Ozon."
    ),

    (
        "退货申请",
        ["вернуть товар", "возврат товара", "退货"],
        "Здравствуйте! Для оформления возврата откройте "
        "соответствующий заказ и следуйте инструкциям Ozon."
    ),

    (
        "物流催促",
        ["где мой заказ", "когда придет", "срок доставки",
         "задержка", "долго", "物流"],
        "Здравствуйте! Нам жаль, что Вам приходится ждать. "
        "Актуальный статус доставки можно проверить "
        "в разделе заказов Ozon. "
        "Спасибо за Ваше терпение."
    ),

    (
        "催促发货",
        ["когда отправите", "не отправили", "催发货"],
        "Здравствуйте! Понимаем Ваше ожидание. "
        "Постараемся уточнить доступную информацию "
        "об отправке заказа."
    ),

    (
        "质量问题",
        ["брак", "дефект", "сломался", "качество", "瑕疵"],
        "Здравствуйте! Нам очень жаль, что возникла "
        "проблема с товаром. Пожалуйста, опишите дефект, "
        "чтобы мы могли помочь в рамках правил Ozon."
    ),

    (
        "差评挽回",
        ["не понравилось", "не рекомендую",
         "ужасно", "плохо", "差评"],
        "Здравствуйте! Спасибо за Ваш отзыв. "
        "Нам жаль, что товар не оправдал Ваших ожиданий. "
        "Уточните, пожалуйста, что именно Вас не устроило."
    ),

    (
        "好评感谢",
        ["спасибо", "отлично", "понравилось", "好评"],
        "Большое спасибо за Ваш отзыв! "
        "Благодарим Вас за доверие."
    ),

    (
        "商品材质",
        ["состав", "материал", "шерсть", "材质"],
        "Здравствуйте! Информация о составе указана "
        "в характеристиках товара. "
        "Уточните, пожалуйста, что именно Вас интересует."
    ),

    (
        "商品尺寸",
        ["размер", "длина", "ширина", "尺寸"],
        "Здравствуйте! Размеры указаны в карточке товара. "
        "Если нужны дополнительные измерения, "
        "пожалуйста, уточните их."
    ),

    (
        "商品库存",
        ["наличие", "наличии", "остаток", "库存"],
        "Здравствуйте! Актуальное наличие товара "
        "отображается на странице Ozon."
    ),

    (
        "商品价格",
        ["цена", "стоимость", "скидка", "价格"],
        "Здравствуйте! Актуальная цена и доступные скидки "
        "отображаются на странице товара Ozon."
    )
]


def generate_reply(message):

    text = txt(message).casefold().replace("ё", "е")

    best_score = 0

    result = (
        "人工核对",
        "Здравствуйте! Спасибо за Ваше обращение. "
        "Уточните, пожалуйста, Ваш вопрос, "
        "чтобы мы могли помочь Вам."
    )

    for scene, keywords, reply in SERVICE_RULES:

        score = sum(
            len(word) ** 2
            for word in keywords
            if word.replace("ё", "е") in text
        )

        if scene == "好评感谢" and any(
            word in text for word in [
                "не понравилось",
                "не рекомендую",
                "неплохо",
                "差评"
            ]
        ):

            score = 0

        if score > best_score:

            best_score = score
            result = (scene, reply)

    return result


def customer_queue(monitor):

    messages = get_list(
        monitor,
        "messages",
        "unanswered_messages",
        "未回复消息"
    )

    sent_or_queued = queued_keys("reply")

    rows = []

    for item in messages:

        if confirmed(pick(
            item,
            "answered",
            "replied",
            "已回复",
            default=False
        )):

            continue

        message = txt(pick(
            item,
            "message",
            "text",
            "消息"
        ))

        if not message:
            continue

        message_id = txt(pick(
            item,
            "message_id",
            "id",
            "消息ID"
        ))

        chat_id = txt(pick(
            item,
            "chat_id",
            "conversation_id",
            "会话ID"
        ))

        key = (
            digest(chat_id + "|" + message_id)
            if message_id and chat_id
            else digest(message)
        )

        scene, reply = generate_reply(message)

        rows.append({
            "任务ID": key,
            "消息ID": message_id,
            "会话ID": chat_id,
            "买家消息": message,
            "自动识别场景": scene,
            "建议俄语回复": reply,
            "状态": (
                "已经入队"
                if key in sent_or_queued
                else "待审核"
            )
        })

    return pd.DataFrame(rows)


# ============================================================
# 11. Ozon上架资料校验
# 避免将估算成本和竞争对手图片直接用于上架
# ============================================================

def listing_issues(row, cfg):

    issues = []

    if not txt(row.get("自有货号")):
        issues.append("缺少本店货号")

    if not txt(row.get("自有标题")):
        issues.append("缺少自有商品标题")

    if not txt(row.get("俄语标题")):
        issues.append("俄语标题待完成")

    if not txt(row.get("俄语描述")):
        issues.append("俄语卖点待完成")

    if not txt(row.get("类目")):
        issues.append("类目待补全")

    if not valid_url(row.get("主图链接")):
        issues.append("自有主图待补全")

    if not row.get("成本重量已核实"):
        issues.append("成本重量尚未核实")

    stock = number(row.get("库存"))

    if (
        not math.isfinite(stock)
        or stock <= 0
        or stock % 1 != 0
    ):

        issues.append("真实库存待核实")

    for field in [
        "长度(mm)",
        "宽度(mm)",
        "高度(mm)"
    ]:

        value = number(row.get(field))

        if not math.isfinite(value) or value <= 0:
            issues.append(field + "待补全")

    if not confirmed(row.get("已核实上架资料")):

        issues.append(
            "尚未确认商品合规、图片权利及类目资料"
        )

    price = number(row.get("建议售价(RUB)"))

    profit, margin = profit_calc(
        price,
        number(row.get("采购成本(CNY)")),
        number(row.get("商品重量(g)")),
        cfg
    )

    if (
        not math.isfinite(profit)
        or profit < cfg["min_profit"]
        or margin < cfg["target_margin"] - 0.000001
    ):

        issues.append("建议售价未满足利润要求")

    return "；".join(issues)


# ============================================================
# 12. 生成俄语上架字段
# ============================================================

OZON_FIELDS = {
    "Артикул": "自有货号",
    "Название": "俄语标题",
    "Цена, руб.": "建议售价(RUB)",
    "Вес, г": "商品重量(g)",
    "Ссылка на главное фото": "主图链接",
    "Описание": "俄语描述",
    "Бренд": "品牌",
    "Длина, мм": "长度(mm)",
    "Ширина, мм": "宽度(mm)",
    "Высота, мм": "高度(mm)"
}


def make_draft(products):

    rows = []

    for _, row in products.iterrows():

        item = {
            target: row.get(source, "")
            for target, source in OZON_FIELDS.items()
        }

        rows.append(item)

    return pd.DataFrame(rows)


def excel_bytes(df):

    output = io.BytesIO()

    with pd.ExcelWriter(
        output,
        engine="openpyxl"
    ) as writer:

        df.to_excel(
            writer,
            index=False,
            sheet_name="商品数据"
        )

        ws = writer.book["商品数据"]

        ws.freeze_panes = "A2"

        # 防止导入文本作为Excel公式执行
        for row in ws.iter_rows():

            for cell in row:

                if cell.data_type == "f":
                    cell.data_type = "s"

    return output.getvalue()


# ============================================================
# 13. 官方模板自动填充
# 使用一次配置，后续自动生成
# ============================================================

def build_official_upload(products):

    if not TEMPLATE_FILE.exists():

        raise ValueError(
            "尚未配置ozon_official_template.xlsx。"
        )

    config = read_json(
        TEMPLATE_CONFIG,
        {}
    )

    if not config:

        raise ValueError(
            "尚未配置template_config.json。"
        )

    category = txt(config.get("category"))

    if not category:
        raise ValueError("官方模板类目未配置。")

    if not products["类目"].map(txt).eq(category).all():

        raise ValueError(
            "本批商品类目与官方模板不一致。"
        )

    mapping = config.get("columns", {})

    if not isinstance(mapping, dict):
        raise ValueError("模板列映射配置错误。")

    required = [
        "Артикул",
        "Название",
        "Цена, руб.",
        "Вес, г",
        "Ссылка на главное фото",
        "Описание",
        "Длина, мм",
        "Ширина, мм",
        "Высота, мм"
    ]

    required.extend(
        config.get("required_fields", [])
    )

    missing_mapping = [
        field for field in required
        if field not in mapping
    ]

    if missing_mapping:

        raise ValueError(
            "官方模板尚未映射："
            + "、".join(missing_mapping)
        )

    workbook = load_workbook(
        io.BytesIO(stable_read(TEMPLATE_FILE))
    )

    try:

        sheet = config.get("sheet")

        if sheet not in workbook.sheetnames:

            raise ValueError("官方工作表名称不正确。")

        ws = workbook[sheet]

        header_row = int(
            config.get("header_row", 1)
        )

        start_row = int(
            config.get("start_row", 2)
        )

        if start_row <= header_row:

            raise ValueError(
                "商品起始行必须位于表头之后。"
            )

        indexes = {}

        for field, letter in mapping.items():

            index = column_index_from_string(
                str(letter).upper()
            )

            if index > ws.max_column:

                raise ValueError(
                    f"{letter}列超出官方模板范围。"
                )

            if not txt(ws.cell(
                header_row,
                index
            ).value):

                raise ValueError(
                    f"{letter}列表头为空，请重新核对。"
                )

            indexes[field] = index

        if len(indexes.values()) != len(
            set(indexes.values())
        ):

            raise ValueError("模板列映射重复。")

        for offset, (_, row) in enumerate(
            products.iterrows()
        ):

            for field, col in indexes.items():

                source = OZON_FIELDS.get(
                    field,
                    field
                )

                value = row.get(source)

                if pd.isna(value) or not txt(value):

                    if field in required:

                        raise ValueError(
                            f"商品{row['自有货号']}"
                            f"缺少必填属性：{field}"
                        )

                    continue

                cell = ws.cell(
                    row=start_row + offset,
                    column=col
                )

                if cell.value not in (None, ""):

                    raise ValueError(
                        f"官方模板{cell.coordinate}已有内容。"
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
# 14. 影刀任务队列发布
# 固定文件名 + 唯一批次号 + 防重复
# ============================================================

QUEUE_CONFIG = {

    "upload": (
        UPLOAD_FILE,
        UPLOAD_MANIFEST,
        UPLOAD_RECEIPT
    ),

    "reply": (
        REPLY_FILE,
        REPLY_MANIFEST,
        REPLY_RECEIPT
    )
}


def publish_queue(kind, payload, keys):

    task_file, manifest_file, receipt_file = (
        QUEUE_CONFIG[kind]
    )

    keys = list(dict.fromkeys(keys))

    if not keys:
        raise ValueError("没有可发布的任务。")

    batch_id = (
        datetime.now().strftime("%Y%m%d%H%M%S")
        + "-"
        + uuid.uuid4().hex[:8]
    )

    with db() as conn:

        conn.execute("BEGIN IMMEDIATE")

        if (
            task_file.exists()
            or manifest_file.exists()
            or receipt_file.exists()
        ):

            raise ValueError(
                "上一批任务尚未完成确认，"
                "为防止重复执行，暂不覆盖。"
            )

        existing = {
            row[0]
            for row in conn.execute("""
                SELECT item_key
                FROM v7_queued
                WHERE kind = ?
            """, (kind,))
        }

        if existing.intersection(keys):

            raise ValueError(
                "存在已经批准过的任务，"
                "请勿重复提交。"
            )

        # 先写执行文件
        atomic_write(
            task_file,
            payload
        )

        # 最后写manifest，表示文件已完整生成
        manifest = {
            "batch_id": batch_id,
            "kind": kind,
            "created_at": now_text(),
            "filename": task_file.name,
            "sha256": hashlib.sha256(
                payload
            ).hexdigest(),
            "count": len(keys),
            "item_keys": keys,
            "status": "ready"
        }

        write_json(
            manifest_file,
            manifest
        )

        conn.executemany("""
            INSERT INTO v7_queued
            (kind, item_key, batch_id, created_at)
            VALUES (?, ?, ?, ?)
        """, [
            (
                kind,
                key,
                batch_id,
                now_text()
            )
            for key in keys
        ])

    log_event(
        f"已批准{kind}任务，"
        f"批次{batch_id}，共{len(keys)}条"
    )

    return batch_id


# ============================================================
# 15. 处理影刀执行回执
# ============================================================

def reconcile_receipt(kind):

    task_file, manifest_file, receipt_file = (
        QUEUE_CONFIG[kind]
    )

    if not receipt_file.exists():
        return

    if not manifest_file.exists():
        return

    with db() as conn:

        conn.execute("BEGIN IMMEDIATE")

        if (
            not receipt_file.exists()
            or not manifest_file.exists()
        ):

            return

        receipt = read_json(receipt_file, {})
        manifest = read_json(manifest_file, {})

        if (
            receipt.get("batch_id")
            != manifest.get("batch_id")
        ):

            return

        status = receipt.get("status")

        if status not in ("success", "failed"):

            return

        # 恢复可能因异常退出而尚未写入的去重记录
        conn.executemany("""
            INSERT OR IGNORE INTO v7_queued
            (kind, item_key, batch_id, created_at)
            VALUES (?, ?, ?, ?)
        """, [
            (
                kind,
                key,
                manifest["batch_id"],
                now_text()
            )
            for key in manifest.get("item_keys", [])
        ])

        # 失败任务保留原文件，防止自动重复上传
        if status == "failed":

            return

        batch = manifest["batch_id"]

        # 先归档，确认归档成功后再清除活动队列
        for path in [
            task_file,
            manifest_file,
            receipt_file
        ]:

            if path.exists():

                atomic_write(
                    ARCHIVE_DIR / (
                        batch + "_" + path.name
                    ),
                    path.read_bytes()
                )

        # 保存成功的任务回执
        conn.execute("""
            INSERT INTO v7_events
            (event_time, message)
            VALUES (?, ?)
        """, (
            now_text(),
            f"{kind}批次{batch}执行成功"
        ))

        # 去重记录先持久化，再清理任务文件
        conn.commit()

        # 先移除就绪标记，避免影刀再次拾取
        for path in [
            manifest_file,
            task_file,
            receipt_file
        ]:

            if path.exists():
                path.unlink()


# ============================================================
# 16. 自动分析统一入口
# ============================================================

def run_cycle(do_translate=True):

    cfg = load_settings()

    errors = []

    products = pd.DataFrame()
    monitor = {}

    source = PRODUCT_FILE

    try:

        raw, source = read_product_matrix()

        products = analyze_products(
            infer_products(raw),
            cfg
        )

        if (
            do_translate
            and file_is_fresh(source, cfg)
        ):

            translate_qualified(
                products,
                cfg
            )

        products = attach_translations(products)

        if not products.empty:

            products["上架校验"] = products.apply(
                lambda row: listing_issues(
                    row,
                    cfg
                ),
                axis=1
            )

            already_queued = queued_keys("upload")

            products["队列状态"] = products[
                "自有货号"
            ].map(
                lambda sku:
                "已批准"
                if txt(sku) in already_queued
                else "未批准"
            )

    except Exception as error:

        errors.append(
            f"选品文件读取提示：{error}"
        )

    try:

        monitor = load_monitor()

    except Exception as error:

        errors.append(
            f"店铺监控读取提示：{error}"
        )

    for kind in ["upload", "reply"]:

        try:

            reconcile_receipt(kind)

        except Exception as error:

            errors.append(
                f"{kind}回执处理提示：{error}"
            )

    return {
        "settings": cfg,
        "products": products,
        "monitor": monitor,
        "issues": diagnose_store(monitor, cfg),
        "messages": customer_queue(monitor),
        "product_source": source,
        "errors": errors
    }


# ============================================================
# 17. 独立无人值守Worker
# 关闭网页后仍可继续读取、分析及翻译
# ============================================================

def worker():

    init_db()

    print("Ozon ERP V7.0 Worker 已启动")
    print("监控目录：", BASE_DIR)
    print("刷新间隔：", REFRESH_SECONDS, "秒")
    print("按 Ctrl+C 停止程序")

    while True:

        try:

            result = run_cycle(
                do_translate=True
            )

            products = result["products"]

            qualified = (
                int(products["利润达标"].sum())
                if not products.empty
                else 0
            )

            print(
                now_text(),
                "| 商品：", len(products),
                "| 高潜：", qualified,
                "| 店铺问题：", len(result["issues"]),
                "| 待回复：", len(result["messages"]),
                flush=True
            )

            for error in result["errors"]:

                print(error, flush=True)

        except Exception as error:

            print(
                now_text(),
                "运行提示：",
                error,
                flush=True
            )

        time.sleep(REFRESH_SECONDS)


# 独立模式入口，避免启动Streamlit界面
if __name__ == "__main__":

    if "--translate" in sys.argv:

        translate_subprocess()
        sys.exit(0)

    if "--worker" in sys.argv:

        worker()
        sys.exit(0)


# ============================================================
# 18. Streamlit实战运营界面
# ============================================================

import streamlit as st

st.set_page_config(
    page_title="Ozon ERP V7.0 实战运营",
    page_icon="📦",
    layout="wide"
)

init_db()

st.markdown("""
<style>

.stApp {
    background: #F4F6F9;
}

[data-testid="stDecoration"] {
    display: none;
}

#MainMenu, footer {
    visibility: hidden;
}

.block-container {
    max-width: 100%;
    padding: 1.5rem 2rem;
}

[data-testid="stSidebar"] {
    background: #FFFFFF;
}

[data-testid="stMetric"] {
    background: #FFFFFF;
    border-radius: 10px;
    padding: 15px;
}

[data-testid="stVerticalBlockBorderWrapper"] {
    background: #FFFFFF;
    border-radius: 10px;
}

.stButton > button,
.stDownloadButton > button {
    border-radius: 7px;
    min-height: 40px;
    font-weight: 600;
}

</style>
""", unsafe_allow_html=True)


# ============================================================
# 19. 左侧运营参数
# 修改后保存，Worker自动读取最新配置
# ============================================================

settings = load_settings()

with st.sidebar:

    st.header("Ozon ERP V7.0")

    st.caption("无人值守运营工作台")

    with st.form("financial_settings"):

        exchange_rate = st.number_input(
            "人民币兑卢布汇率",
            min_value=0.01,
            value=float(settings["exchange_rate"])
        )

        commission = st.slider(
            "平台佣金率（%）",
            0.0,
            90.0,
            float(settings["commission"])
        )

        withdrawal = st.slider(
            "提现汇损（%）",
            0.0,
            30.0,
            float(settings["withdrawal"])
        )

        first_fee = st.number_input(
            "物流基础费用（元）",
            min_value=0.0,
            value=float(settings["first_fee"])
        )

        extra_fee = st.number_input(
            "每100克续重（元）",
            min_value=0.0,
            value=float(settings["extra_fee"])
        )

        other_fee = st.number_input(
            "其他单件成本（元）",
            min_value=0.0,
            value=float(settings["other_fee"])
        )

        min_profit = st.number_input(
            "最低单件利润（元）",
            min_value=0.0,
            value=float(settings["min_profit"])
        )

        min_margin = st.number_input(
            "最低净利率（%）",
            min_value=0.0,
            max_value=95.0,
            value=float(settings["min_margin"])
        )

        target_margin = st.number_input(
            "目标净利率（%）",
            min_value=0.0,
            max_value=95.0,
            value=float(settings["target_margin"])
        )

        with st.expander("默认商品估算设置"):

            cost_ratio = st.slider(
                "采购成本估算比例（%）",
                0.0,
                100.0,
                float(settings["cost_ratio"])
            )

            default_weight = st.number_input(
                "默认商品重量(g)",
                min_value=1,
                value=int(settings["default_weight"])
            )

            default_sales = st.number_input(
                "默认月销量",
                min_value=0,
                value=int(settings["default_sales"])
            )

            default_reviews = st.number_input(
                "默认评论数",
                min_value=0,
                value=int(settings["default_reviews"])
            )

        translation_enabled = st.checkbox(
            "自动联网翻译商品文案",
            value=settings["translation_enabled"]
        )

        if st.form_submit_button(
            "保存并应用运营参数",
            use_container_width=True
        ):

            if (
                commission
                + withdrawal
                + target_margin >= 100
            ):

                st.warning(
                    "佣金、汇损及目标净利率之和必须小于100%。"
                )

            else:

                settings.update({
                    "exchange_rate": exchange_rate,
                    "commission": commission,
                    "withdrawal": withdrawal,
                    "first_fee": first_fee,
                    "extra_fee": extra_fee,
                    "other_fee": other_fee,
                    "min_profit": min_profit,
                    "min_margin": min_margin,
                    "target_margin": target_margin,
                    "cost_ratio": cost_ratio,
                    "default_weight": default_weight,
                    "default_sales": default_sales,
                    "default_reviews": default_reviews,
                    "translation_enabled": translation_enabled
                })

                write_json(
                    SETTINGS_FILE,
                    settings
                )

                st.success("运营参数已保存。")

    st.success("● 本地免Seller API模式")

    st.caption(
        "网页每30秒检查同步文件。"
        "翻译可能延长实际刷新周期。"
    )

    st.caption(
        "如需关闭网页继续运行，"
        "请同时启动独立Worker。"
    )


# ============================================================
# 20. 主运营工作台
# ============================================================

st.title("Ozon 全自动运营工作台")

page = st.radio(
    "工作区域",
    [
        "自动选品与上架队列",
        "店铺异常诊断",
        "俄语客服待办",
        "影刀任务状态"
    ],
    horizontal=True,
    label_visibility="collapsed"
)

# 建议启动独立Worker承担联网翻译；
# 网页模式也可单独执行有限批次翻译。
browser_translate = st.checkbox(
    "在网页刷新时自动翻译",
    value=True,
    help="独立Worker已经运行时，可以关闭此项。"
)


@st.fragment(run_every="30s")
def operation_center():

    try:

        data = run_cycle(
            do_translate=browser_translate
        )

    except Exception as error:

        st.warning(f"自动读取提示：{error}")
        return

    cfg = data["settings"]

    products = data["products"]
    issues = data["issues"]
    messages = data["messages"]
    monitor = data["monitor"]

    source = data["product_source"]

    source_fresh = file_is_fresh(
        source,
        cfg
    )

    monitor_fresh = file_is_fresh(
        MONITOR_FILE,
        cfg
    )

    # --------------------------------------------------------
    # 顶部自动抓取更新时间
    # --------------------------------------------------------

    st.info(
        "上次自动抓取更新于："
        + file_time(source)
    )

    st.caption(
        "选品文件："
        + source.name
        + " ｜ 店铺监控文件更新："
        + file_time(MONITOR_FILE)
    )

    if monitor.get("updated_at"):

        st.caption(
            "影刀记录的后台采集时间："
            + str(monitor["updated_at"])
        )

    if not source_fresh:

        st.warning(
            "选品文件尚未生成或更新时间过旧，"
            "暂不批准新的上架任务。"
        )

    if not monitor_fresh:

        st.warning(
            "后台监控文件尚未生成或数据过旧，"
            "请检查影刀同步任务。"
        )

    for error in data["errors"]:

        st.warning(error)

    high = (
        products[products["利润达标"]]
        if not products.empty
        else pd.DataFrame()
    )

    waiting_messages = (
        messages[
            messages["状态"] == "待审核"
        ]
        if not messages.empty
        else pd.DataFrame()
    )

    cols = st.columns(4)

    cols[0].metric(
        "监控商品",
        len(products)
    )

    cols[1].metric(
        "利润达标",
        len(high)
    )

    cols[2].metric(
        "待处理店铺问题",
        len(issues)
    )

    cols[3].metric(
        "待回复俄语咨询",
        len(waiting_messages)
    )

    # ========================================================
    # 工作区1：自动选品与上架
    # ========================================================

    if page == "自动选品与上架队列":

        st.subheader("自动筛选高潜商品")

        if products.empty:

            st.info(
                "等待影刀生成ozon_auto_data.xlsx。"
            )

            return

        visible = [
            "商品名称",
            "卢布售价(RUB)",
            "采购成本(CNY)",
            "商品重量(g)",
            "跨境运费(CNY)",
            "预估净利润(CNY)",
            "净利率(%)",
            "建议售价(RUB)",
            "数据说明",
            "翻译状态",
            "队列状态"
        ]

        st.dataframe(
            products[visible],
            hide_index=True,
            use_container_width=True,
            height=320
        )

        st.caption(
            "采购成本、重量、销量及评论缺失时自动估算。"
            "估算值仅用于筛选，不可直接作为正式上架资料。"
        )

        st.subheader("批准自动上架")

        if high.empty:

            st.info(
                "当前没有符合利润筛选条件的商品。"
            )

            return

        candidates = high[
            high["队列状态"] == "未批准"
        ].copy()

        if candidates.empty:

            st.success(
                "当前利润达标商品均已进入过上架队列。"
            )

            return

        candidates["可正式上架"] = (
            candidates["上架校验"].eq("")
        )

        draft = candidates[[
            "商品ID",
            "自有货号",
            "商品名称",
            "俄语标题",
            "俄语描述",
            "建议售价(RUB)",
            "预估净利润(CNY)",
            "上架校验",
            "可正式上架"
        ]].copy()

        draft.insert(
            0,
            "批准",
            draft["可正式上架"]
        )

        table_key = digest(
            draft.to_json(
                orient="records",
                force_ascii=False
            )
        )[:16]

        with st.form(
            "approve_upload_" + table_key
        ):

            edited = st.data_editor(
                draft,
                hide_index=True,
                use_container_width=True,
                height=350,
                key="upload_editor_" + table_key,
                disabled=[
                    col for col in draft.columns
                    if col != "批准"
                ],
                column_config={
                    "商品ID": None,
                    "批准":
                        st.column_config.CheckboxColumn()
                }
            )

            confirm_upload = st.checkbox(
                "确认所选商品资料、价格、库存、图片权利"
                "和官方类目模板均已核实"
            )

            approve = st.form_submit_button(
                "批准自动上架",
                type="primary",
                use_container_width=True
            )

            if approve:

                if not source_fresh:

                    st.warning("源数据已过期，暂不发布任务。")

                elif not confirm_upload:

                    st.info("请先确认正式上架资料。")

                else:

                    selected_ids = edited.loc[
                        edited["批准"],
                        "商品ID"
                    ]

                    ready = candidates[
                        candidates["商品ID"].isin(
                            selected_ids
                        )
                    ].copy()

                    if ready.empty:

                        st.info("没有选择商品。")

                    elif ready["上架校验"].ne("").any():

                        st.warning(
                            "所选商品存在未核实资料，"
                            "请根据校验结果补全。"
                        )

                    elif ready["自有货号"].duplicated().any():

                        st.warning("本店货号存在重复。")

                    else:

                        try:

                            payload = build_official_upload(
                                ready
                            )

                            batch = publish_queue(
                                "upload",
                                payload,
                                ready[
                                    "自有货号"
                                ].map(txt).tolist()
                            )

                            st.success(
                                "上架文件已生成："
                                "ozon_upload_ready.xlsx"
                            )

                            st.caption(
                                "批次编号：" + batch
                            )

                        except Exception as error:

                            st.warning(str(error))

        st.download_button(
            "下载全部高潜商品俄语上架草稿",
            data=excel_bytes(
                make_draft(candidates)
            ),
            file_name="ozon_upload_draft.xlsx",
            mime=(
                "application/vnd.openxmlformats-officedocument."
                "spreadsheetml.sheet"
            ),
            use_container_width=True
        )

        st.caption(
            "草稿仅供审核，不是影刀正式上传任务。"
        )

    # ========================================================
    # 工作区2：店铺异常诊断
    # ========================================================

    elif page == "店铺异常诊断":

        st.subheader("当前店铺问题")

        if not monitor:

            st.info(
                "等待影刀生成store_monitor.json。"
            )

            return

        if issues.empty:

            st.info(
                "当前已读取的数据中未识别到指定问题。"
                "请确认后台指标是否采集完整。"
            )

        else:

            st.dataframe(
                issues,
                hide_index=True,
                use_container_width=True,
                height=420
            )

            st.download_button(
                "导出店铺问题及改价建议",
                data=excel_bytes(issues),
                file_name="ozon_store_diagnosis.xlsx",
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet"
                ),
                use_container_width=True
            )

        st.caption(
            "曝光低于50不一定属于滞销。"
            "10%降价仅为候选测试方案，"
            "缺货、零曝光及低于利润底线的商品优先排查。"
        )

    # ========================================================
    # 工作区3：俄语客服
    # ========================================================

    elif page == "俄语客服待办":

        st.subheader("自动生成俄语客服回复")

        if waiting_messages.empty:

            st.info("暂无新的待审核俄语消息。")

            return

        options = {
            row["任务ID"]:
            txt(row["买家消息"])[:70]
            for _, row in waiting_messages.iterrows()
        }

        selected_id = st.selectbox(
            "选择买家消息",
            list(options.keys()),
            format_func=lambda x: options[x]
        )

        item = waiting_messages[
            waiting_messages["任务ID"] == selected_id
        ].iloc[0]

        left, right = st.columns(2)

        with left:

            st.markdown("**买家原始消息**")

            st.write(
                item["买家消息"]
            )

            st.caption(
                "识别场景："
                + item["自动识别场景"]
            )

        with right:

            st.markdown("**建议俄语回复**")

            reply = st.text_area(
                "可直接编辑",
                value=item["建议俄语回复"],
                height=180,
                key="reply_" + selected_id
            )

            st.code(
                reply,
                language=None
            )

            st.caption(
                "点击代码框右上角即可复制。"
            )

        approved = st.checkbox(
            "已核对买家诉求及实际订单情况",
            key="reply_confirm_" + selected_id
        )

        if st.button(
            "批准并推入影刀发送队列",
            type="primary",
            use_container_width=True
        ):

            if not monitor_fresh:

                st.warning(
                    "后台数据过期，请先更新店铺状态。"
                )

            elif not approved:

                st.info("请先核对客服回复。")

            elif not txt(reply):

                st.info("回复内容不能为空。")

            elif (
                not item["消息ID"]
                or not item["会话ID"]
            ):

                st.warning(
                    "缺少消息ID或会话ID，"
                    "无法安全定位买家，请手动复制回复。"
                )

            else:

                payload = json.dumps(
                    {
                        "tasks": [{
                            "task_id": selected_id,
                            "message_id": item["消息ID"],
                            "chat_id": item["会话ID"],
                            "reply": reply
                        }]
                    },
                    ensure_ascii=False,
                    indent=2
                ).encode("utf-8")

                try:

                    batch = publish_queue(
                        "reply",
                        payload,
                        [selected_id]
                    )

                    st.success(
                        "已生成影刀客服发送队列。"
                    )

                    st.caption(
                        "批次：" + batch
                    )

                except Exception as error:

                    st.warning(str(error))

        st.caption(
            "俄语回复采用本地场景词库。"
            "未联网翻译买家隐私，不保证理解复杂语义，"
            "批准前需人工核对。"
        )

    # ========================================================
    # 工作区4：影刀任务执行状态
    # ========================================================

    else:

        st.subheader("影刀任务执行状态")

        for kind, label in [
            ("upload", "自动上架"),
            ("reply", "客服发送")
        ]:

            task, manifest, receipt = QUEUE_CONFIG[kind]

            with st.container(border=True):

                st.markdown("**" + label + "**")

                if manifest.exists():

                    info = read_json(manifest, {})

                    st.write(info)

                    if receipt.exists():

                        response = read_json(
                            receipt,
                            {}
                        )

                        st.write(response)

                        if response.get("status") == "failed":

                            st.warning(
                                "影刀执行失败。任务已冻结，"
                                "请人工核实平台状态后处理，"
                                "系统不会自动重复提交。"
                            )

                elif task.exists():

                    st.warning(
                        "发现未完整发布的任务文件，"
                        "请先核实执行状态。"
                    )

                else:

                    st.info("当前没有等待执行的任务。")

        st.subheader("最近运行记录")

        st.dataframe(
            load_events(),
            hide_index=True,
            use_container_width=True
        )


operation_center()

st.caption(
    "Ozon ERP V7.0 ｜ 本地文件同步模式"
    " ｜ 无Seller API Key"
    " ｜ 非Ozon官方软件"
)
