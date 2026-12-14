"""跨境电商选品分析工具：streamlit run app.py"""
from __future__ import annotations

import io
import math
import re
from pathlib import Path
from urllib.parse import urlsplit

import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


REQUIRED_COLUMNS = ["商品名称", "售价", "采购成本", "月销量", "评论数", "商品链接"]
NUMERIC_COLUMNS = ["售价", "采购成本", "月销量", "评论数"]
RESULT_COLUMNS = REQUIRED_COLUMNS + ["预估毛利", "毛利率（%）", "选品推荐指数"]


def read_uploaded_file(content: bytes, filename: str) -> pd.DataFrame:
    """读取 CSV（UTF-8 / GB18030 等）或 Excel 的第一个工作表。"""
    suffix = Path(filename).suffix.lower()
    if suffix == ".csv":
        last_error = None
        encodings = ["utf-16", "utf-8-sig", "gb18030"] if content.startswith(
            (b"\xff\xfe", b"\xfe\xff")
        ) else ["utf-8-sig", "gb18030"]
        for encoding in encodings:
            try:
                return pd.read_csv(
                    io.BytesIO(content), encoding=encoding, sep=None,
                    engine="python", dtype=object, keep_default_na=False,
                )
            except UnicodeError as exc:
                last_error = exc
        raise ValueError("无法识别 CSV 编码，请另存为 UTF-8 CSV 后重试。") from last_error
    if suffix in {".xlsx", ".xls"}:
        engine = "openpyxl" if suffix == ".xlsx" else "xlrd"
        return pd.read_excel(io.BytesIO(content), engine=engine, sheet_name=0,
                             dtype=object, keep_default_na=False)
    raise ValueError("仅支持 CSV、XLSX 和 XLS 文件。")


def parse_number(value: object) -> float:
    """支持普通数字、千位分隔符及常见俄式小数格式；不做汇率转换。"""
    if isinstance(value, bool) or pd.isna(value):
        return math.nan
    if isinstance(value, (int, float)):
        return float(value)
    s = str(value).strip().replace("，", ",").replace("．", ".")
    s = s.replace("\u00a0", " ").replace("\u202f", " ")
    # 1 234,56 / 1 234.56 / 1 234
    if re.fullmatch(r"[+-]?\d{1,3}(?: \d{3})+(?:[.,]\d+)?", s):
        s = s.replace(" ", "").replace(",", ".")
    # 1,234.56 / 1,234：英文千位分隔符优先
    elif re.fullmatch(r"[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?", s):
        s = s.replace(",", "")
    # 1.234,56：欧洲千位分隔符 + 小数逗号
    elif re.fullmatch(r"[+-]?\d{1,3}(?:\.\d{3})+,\d+", s):
        s = s.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"[+-]?\d+,\d{1,2}", s):
        s = s.replace(",", ".")
    if not re.fullmatch(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?", s):
        return math.nan
    try:
        return float(s)
    except (ValueError, OverflowError):
        return math.nan


def is_web_url(value: str) -> bool:
    """仅允许普通 HTTP(S) 商品链接作为可点击链接。"""
    if not value or any(c.isspace() or ord(c) < 32 for c in value):
        return False
    try:
        parts = urlsplit(value)
        return parts.scheme.lower() in {"http", "https"} and bool(parts.hostname)
    except ValueError:
        return False


def clean_products(raw: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """检查必填列及数值；返回有效商品和带原因的异常行。"""
    raw = raw.copy()
    raw.columns = [str(c).strip().lstrip("\ufeff").strip() for c in raw.columns]
    missing = [c for c in REQUIRED_COLUMNS if c not in raw.columns]
    if missing:
        raise ValueError("缺少必填列：" + "、".join(missing))
    if any(list(raw.columns).count(c) > 1 for c in REQUIRED_COLUMNS):
        raise ValueError("必填列存在重复表头，请删除重复列后重新上传。")
    data = raw[REQUIRED_COLUMNS].copy().reset_index(drop=True)
    # 完全空白的记录不计入异常行。
    nonblank = data.apply(lambda col: col.map(lambda v: pd.notna(v) and bool(str(v).strip())))
    data = data.loc[nonblank.any(axis=1)].copy()
    source_rows = pd.Series(data.index + 2, index=data.index)
    for c in ["商品名称", "商品链接"]:
        data[c] = data[c].map(lambda v: "" if pd.isna(v) else str(v).strip())
    original = data.copy()
    for c in NUMERIC_COLUMNS:
        data[c] = data[c].map(parse_number).astype(float)
    reasons = pd.Series("", index=data.index, dtype=object)

    def mark(mask: pd.Series, message: str) -> None:
        reasons.loc[mask] = reasons.loc[mask].map(lambda old: f"{old}；{message}" if old else message)

    mark(data["商品名称"].eq(""), "商品名称为空")
    for c in NUMERIC_COLUMNS:
        finite = data[c].map(math.isfinite)
        mark(~finite, f"{c}不是有效数字")
        if c == "售价":
            mark(finite & data[c].le(0), "售价必须大于0")
        else:
            mark(finite & data[c].lt(0), f"{c}不能为负数")
        if c in ["月销量", "评论数"]:
            # 限制在 Excel 可可靠表示的整数范围内。
            mark(finite & data[c].map(lambda x: math.isfinite(x) and not x.is_integer()),
                 f"{c}必须为整数")
            mark(finite & data[c].gt(999_999_999_999_999), f"{c}数值过大")
    # 避免极端数值造成毛利率计算溢出。
    basic_ok = reasons.eq("")
    ratio = data.loc[basic_ok, "采购成本"] / data.loc[basic_ok, "售价"]
    ratio_ok = (ratio * 100).map(math.isfinite)
    mark(basic_ok & ~ratio_ok.reindex(data.index, fill_value=False), "售价与成本比例过大")
    invalid = original.loc[reasons.ne("")].copy()
    invalid.insert(0, "原始数据行号", source_rows.loc[invalid.index])
    invalid["异常原因"] = reasons.loc[invalid.index]
    valid = data.loc[reasons.eq("")].copy().reset_index(drop=True)
    for c in ["月销量", "评论数"]:
        valid[c] = valid[c].astype("int64")
    return valid, invalid.reset_index(drop=True)


def calculate_metrics(products: pd.DataFrame) -> pd.DataFrame:
    """毛利和 0–100 推荐指数；先对全量有效数据评分，再执行筛选。"""
    result = products.copy()
    result["预估毛利"] = result["售价"] - result["采购成本"]
    result["毛利率（%）"] = result["预估毛利"] / result["售价"] * 100
    max_sales = int(result["月销量"].max()) if not result.empty else 0
    sales_score = (result["月销量"].map(math.log1p) / math.log1p(max_sales)
                   if max_sales > 0 else result["月销量"].astype(float) * 0)
    review_score = 100 / (100 + result["评论数"].astype(float))
    margin_score = result["毛利率（%）"].clip(0, 100) / 100
    result["选品推荐指数"] = (40 * sales_score + 25 * review_score + 35 * margin_score).clip(0, 100)
    return result[RESULT_COLUMNS]


def filter_products(data: pd.DataFrame, min_sales: int, max_reviews: int,
                    min_price: float, max_price: float, target_margin: float) -> pd.DataFrame:
    if min_price > max_price:
        raise ValueError("最低价格不能高于最高价格。")
    mask = (data["月销量"].ge(min_sales) & data["评论数"].le(max_reviews)
            & data["售价"].between(min_price, max_price, inclusive="both")
            & data["毛利率（%）"].ge(target_margin))
    return data.loc[mask].sort_values(
        ["选品推荐指数", "月销量", "毛利率（%）", "评论数"],
        ascending=[False, False, False, True], kind="stable",
    ).reset_index(drop=True)


def export_excel(data: pd.DataFrame, settings: dict, currency: str) -> bytes:
    """导出推荐商品与筛选口径；所有原始字符串按文本写入，防止公式注入。"""
    buffer = io.BytesIO()
    export_data = data[RESULT_COLUMNS].copy()
    # Excel 中使用真实百分比数值，而不是带百分号的文本。
    export_data["毛利率（%）"] = export_data["毛利率（%）"] / 100
    export_data = export_data.rename(columns={"毛利率（%）": "毛利率"})
    info = pd.DataFrame([
        ("金额币种", currency),
        *settings.items(),
        ("预估毛利", "售价 - 采购成本（未扣运费、平台佣金、税费、广告等）"),
        ("毛利率", "预估毛利 / 售价"),
        ("推荐指数", "销量40分 + 低评论25分 + 毛利率35分；销量以本次上传有效数据为基准"),
        ("说明", "推荐指数为启发式评分，不代表实际出单概率；不同上传批次得分不宜直接比较。"),
    ], columns=["项目", "数值或说明"])
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        export_data.to_excel(writer, sheet_name="选品推荐", index=False)
        info.to_excel(writer, sheet_name="筛选条件与说明", index=False)
        for ws in writer.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for cell in ws[1]:
                cell.fill = PatternFill("solid", fgColor="17365D")
                cell.font = Font(color="FFFFFF", bold=True)
                cell.alignment = Alignment(vertical="center")
            ws.row_dimensions[1].height = 24
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    if isinstance(cell.value, str):
                        cell.data_type = "s"
        ws = writer.book["选品推荐"]
        widths = [38, 15, 15, 14, 14, 48, 15, 15, 19]
        for idx, width in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(idx)].width = width
        for row in ws.iter_rows(min_row=2):
            for idx in [1, 2, 6, 8]:
                row[idx].number_format = '#,##0.00;[Red]-#,##0.00'
            for idx in [3, 4]:
                row[idx].number_format = '#,##0'
            row[7].number_format = '0.00%'
            link = row[5]
            if isinstance(link.value, str) and is_web_url(link.value):
                link.hyperlink = link.value
                link.font = Font(color="0563C1", underline="single")
        info_ws = writer.book["筛选条件与说明"]
        info_ws.column_dimensions["A"].width = 24
        info_ws.column_dimensions["B"].width = 90
    return buffer.getvalue()


def template_csv() -> bytes:
    example = pd.DataFrame([
        ["示例：冬季保暖围巾", 1990, 950, 680, 58, "https://example.com/product-1"],
        ["示例：家居棉拖鞋", 1290, 520, 420, 32, "https://example.com/product-2"],
        ["示例：保暖毯子", 2490, 1500, 150, 120, "https://example.com/product-3"],
    ], columns=REQUIRED_COLUMNS)
    return example.to_csv(index=False).encode("utf-8-sig")


def main() -> None:
    st.set_page_config(page_title="跨境电商选品分析", page_icon="📊", layout="wide")
    st.title("跨境电商选品分析工具")
    st.caption("导入商品数据 · 评估需求、竞争与毛利 · 筛选潜力商品 · 导出 Excel")

    with st.sidebar:
        st.header("筛选条件")
        currency = st.selectbox("金额币种（仅标记，不换算）", ["RUB 卢布", "CNY 人民币", "USD 美元", "EUR 欧元", "其他 / 同一币种"])
        min_sales = st.number_input("最低月销量", min_value=0, value=100, step=10)
        max_reviews = st.number_input("最高评论数", min_value=0, value=300, step=10)
        min_price = st.number_input("最低价格", min_value=0.0, value=0.0, step=100.0, format="%.2f")
        max_price = st.number_input("最高价格", min_value=0.0, value=10000.0, step=100.0, format="%.2f")
        target_margin = st.slider("目标毛利率（%）", min_value=0, max_value=100, value=30, step=1)
        st.caption("五项筛选条件同时满足才会进入推荐表；调整后自动刷新。")
        st.divider()
        st.caption("本地运行无需 API Key、付费接口或数据库。")

    st.info("售价和采购成本必须先统一为同一种币种。预估毛利仅扣除采购成本，不包含物流、平台佣金、税费、广告和退货等费用。")
    with st.expander("上传格式、示例模板与推荐指数规则", expanded=False):
        st.write("必填表头：" + "、".join(REQUIRED_COLUMNS))
        st.write("CSV 支持 UTF-8、GB18030 等编码；Excel 读取第一个工作表。第一行为表头。售价、成本、销量、评论数请使用纯数字，不要附加币种符号、万、K、+ 等文字。")
        st.write("推荐指数满分 100：销量 40 分、低评论 25 分、毛利率 35 分。销量采用 log(1+月销量) 相对本次有效数据最高销量归一化；低评论得分 = 25 × 100 / (100 + 评论数)；毛利率得分 = 35 × 限制在 0–100% 的毛利率（小数形式）。最高销量为 0 时销量得分为 0。")
        st.caption("同一次上传中调整筛选条件不会改变原有评分；不同批次评分可能不同。评论数只是竞争代理指标，推荐指数不是出单概率。")
        st.download_button("下载 CSV 示例模板（虚构数据）", template_csv(),
                           file_name="选品数据模板.csv", mime="text/csv", key="template")

    uploaded = st.file_uploader("上传商品数据表", type=["csv", "xlsx", "xls"],
                                help="支持 CSV、Excel（.xlsx / .xls）")
    if uploaded is None:
        st.write("上传商品数据后，即可查看推荐结果。没有数据表时，可先下载上方示例模板测试。")
        return
    if min_price > max_price:
        st.error("最低价格不能高于最高价格，请调整左侧筛选条件。")
        return
    try:
        raw = read_uploaded_file(uploaded.getvalue(), uploaded.name)
        valid, invalid = clean_products(raw)
        data = calculate_metrics(valid)
        selected = filter_products(data, min_sales, max_reviews, min_price, max_price, target_margin)
    except (ValueError, ImportError, OSError, pd.errors.ParserError) as exc:
        st.error(f"无法分析文件：{exc}")
        return
    except Exception as exc:
        st.error(f"文件读取或处理失败，请检查文件是否损坏、加密或格式不正确。详情：{exc}")
        return

    if not invalid.empty:
        st.warning(f"已排除 {len(invalid):,} 条异常记录，其余有效数据正常参与分析。")
        with st.expander("查看异常记录及原因"):
            st.dataframe(invalid, hide_index=True, use_container_width=True)
    if data.empty:
        st.warning("没有可分析的有效商品，请检查表头及数字格式。")
        return
    invalid_links = ~data["商品链接"].map(is_web_url)
    if invalid_links.any():
        st.caption(f"有 {int(invalid_links.sum())} 条商品链接为空或不是有效 HTTP(S) 地址；商品仍参与评分，导出保留原始链接文本。")

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("有效商品", f"{len(data):,}")
    c2.metric("符合筛选", f"{len(selected):,}")
    c3.metric("入选平均毛利率", f"{selected['毛利率（%）'].mean():.2f}%" if not selected.empty else "—")
    c4.metric("最高推荐指数", f"{selected['选品推荐指数'].max():.2f}" if not selected.empty else "—")

    st.subheader("高质量选品推荐表")
    st.caption(f"金额单位：{currency}；按推荐指数从高到低排列。毛利为单件预估毛利。")
    if selected.empty:
        st.warning("没有商品同时满足当前条件，可适当降低最低销量或目标毛利率，或放宽评论数和价格区间。")
    display = selected.copy()
    # 网页中只渲染有效 HTTP(S) 链接，Excel 中保留原始文本。
    display["商品链接"] = display["商品链接"].where(display["商品链接"].map(is_web_url), None)
    st.dataframe(
        display, hide_index=True, use_container_width=True,
        column_order=["选品推荐指数", "商品名称", "售价", "采购成本", "预估毛利", "毛利率（%）", "月销量", "评论数", "商品链接"],
        column_config={
            "选品推荐指数": st.column_config.ProgressColumn("选品推荐指数", min_value=0, max_value=100, format="%.2f"),
            "售价": st.column_config.NumberColumn(format="%.2f"),
            "采购成本": st.column_config.NumberColumn(format="%.2f"),
            "预估毛利": st.column_config.NumberColumn(format="%.2f"),
            "毛利率（%）": st.column_config.NumberColumn(format="%.2f"),
            "月销量": st.column_config.NumberColumn(format="%d"),
            "评论数": st.column_config.NumberColumn(format="%d"),
            "商品链接": st.column_config.LinkColumn("商品链接", display_text="打开商品"),
        },
    )
    settings = {"最低月销量": min_sales, "最高评论数": max_reviews,
                "最低价格": min_price, "最高价格": max_price,
                "目标毛利率（%）": target_margin, "入选商品数": len(selected)}
    if not selected.empty:
        try:
            excel = export_excel(selected, settings, currency)
            st.download_button("一键导出 Excel 结果", data=excel,
                               file_name="跨境电商选品推荐结果.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               type="primary")
        except Exception as exc:
            st.error(f"Excel 导出失败：{exc}")
    else:
        st.button("一键导出 Excel 结果", disabled=True, help="有入选商品后即可导出。")

    with st.expander("查看全部有效商品（未筛选）"):
        all_display = data.sort_values("选品推荐指数", ascending=False).copy()
        all_display["商品链接"] = all_display["商品链接"].where(all_display["商品链接"].map(is_web_url), None)
        st.dataframe(all_display, hide_index=True, use_container_width=True,
                     column_config={
                         "商品链接": st.column_config.LinkColumn("商品链接", display_text="打开商品"),
                         **{c: st.column_config.NumberColumn(format="%.2f") for c in ["售价", "采购成本", "预估毛利", "毛利率（%）", "选品推荐指数"]},
                     })


if __name__ == "__main__":
    main()
