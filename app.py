# -*- coding: utf-8 -*-
# Ozon 跨境电商智能选品分析系统 V2.0
# 适用：中国卖家自发货模式
# 启动命令：streamlit run app.py

import io
import math
import re
from pathlib import Path
from urllib.parse import urlsplit

import pandas as pd
import streamlit as st

from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


# ==========================================
# 1. 网页基础设置
# ==========================================

st.set_page_config(
    page_title="Ozon 跨境电商智能选品系统",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""
<style>
    .stApp {
        background-color: #F5F7FB;
    }

    [data-testid="stSidebar"] {
        background-color: #EEF3FA;
    }

    [data-testid="stMetric"] {
        background-color: #FFFFFF;
        padding: 18px;
        border-radius: 12px;
        border: 1px solid #DFE5EE;
    }

    .stDownloadButton button {
        background-color: #005BFF;
        color: white;
        border-radius: 8px;
        font-weight: bold;
    }

    h1, h2, h3, label {
        color: #172B4D;
    }

    [data-testid="stMetricValue"] {
        color: #172B4D;
    }
</style>
""", unsafe_allow_html=True)


# ==========================================
# 2. 定义数据表格字段
# ==========================================

REQUIRED_COLUMNS = [
    "商品名称",
    "卢布售价(RUB)",
    "采购成本(CNY)",
    "商品重量(g)",
    "月销量",
    "评论数",
    "商品链接"
]

NUMERIC_COLUMNS = [
    "卢布售价(RUB)",
    "采购成本(CNY)",
    "商品重量(g)",
    "月销量",
    "评论数"
]

RESULT_COLUMNS = [
    "商品名称",
    "卢布售价(RUB)",
    "人民币售价(CNY)",
    "采购成本(CNY)",
    "商品重量(g)",
    "Ozon平台佣金(CNY)",
    "提现及汇损(CNY)",
    "平台佣金与提现费(CNY)",
    "跨境总运费(CNY)",
    "单件真实净利润(CNY)",
    "真实净利率(%)",
    "月销量",
    "评论数",
    "预估月净利润(CNY)",
    "综合推荐指数",
    "推荐等级",
    "商品链接"
]


# ==========================================
# 3. 左侧栏：Ozon 财务参数
# ==========================================

st.sidebar.title("⚙️ Ozon 参数设置")

st.sidebar.header("一、汇率与平台费用")

exchange_rate = st.sidebar.number_input(
    "人民币兑卢布汇率（1 CNY = ? RUB）",
    min_value=0.01,
    value=13.50,
    step=0.10,
    format="%.2f"
)

commission_rate = st.sidebar.number_input(
    "Ozon 类目销售佣金率（%）",
    min_value=0.0,
    max_value=100.0,
    value=15.0,
    step=0.5
)

withdrawal_rate = st.sidebar.number_input(
    "银行提现及汇损率（%）",
    min_value=0.0,
    max_value=100.0,
    value=2.0,
    step=0.1
)

if commission_rate + withdrawal_rate >= 100:
    st.sidebar.warning("佣金率与汇损率合计已达到或超过100%。")

st.sidebar.divider()

st.sidebar.header("二、跨境物流费用")

first_weight_fee = st.sidebar.number_input(
    "首重基础费用（人民币）",
    min_value=0.0,
    value=15.0,
    step=1.0
)

additional_weight_fee = st.sidebar.number_input(
    "每100克续重费用（人民币）",
    min_value=0.0,
    value=3.0,
    step=0.5
)

st.sidebar.caption(
    "运费 = 首重基础费用 + 商品重量 ÷ 100 × 续重费用"
)

st.sidebar.divider()


# ==========================================
# 4. 左侧栏：选品筛选条件
# ==========================================

st.sidebar.header("三、智能选品筛选")

min_profit = st.sidebar.number_input(
    "最低单件净利润（人民币）",
    value=10.0,
    step=5.0
)

min_profit_rate = st.sidebar.number_input(
    "最低净利率（%）",
    max_value=100.0,
    value=20.0,
    step=5.0
)

min_sales = st.sidebar.number_input(
    "最低月销量",
    min_value=0,
    value=100,
    step=50
)

max_reviews = st.sidebar.number_input(
    "最高评论数",
    min_value=0,
    value=500,
    step=50
)

st.sidebar.divider()


# ==========================================
# 5. 推荐指数评分权重
# ==========================================

st.sidebar.header("四、选品评分规则")

st.sidebar.markdown("""
- 市场月销量：**40%**
- 低评论优势：**25%**
- 商品净利率：**35%**
- 综合推荐指数：满分100分
""")

st.sidebar.info(
    "销量越高、评论越少、净利率越高，"
    "综合推荐指数越高。"
)

st.sidebar.caption(
    "评论数量仅作为竞争程度的参考指标。"
)

st.sidebar.divider()

st.sidebar.caption(
    "Ozon 智能选品分析系统 V2.0"
)


# ==========================================
# 6. 数字清洗函数
# ==========================================

def parse_number(value):
    """
    支持普通数字、千位分隔符、
    俄式空格分隔符及小数逗号。
    无法识别的内容返回 NaN。
    """

    if pd.isna(value) or isinstance(value, bool):
        return math.nan

    text = str(value).strip()

    text = (
        text.replace("\u00a0", " ")
        .replace("\u202f", " ")
        .replace("，", ",")
        .replace("．", ".")
    )

    # 处理货币符号
    text = re.sub(
        r"(?i)(RUB|CNY|₽|¥|￥|元)",
        "",
        text
    ).strip()

    # 处理俄式数字：1 299,50
    if re.fullmatch(
        r"[+-]?\d{1,3}(?: \d{3})+(?:[.,]\d+)?",
        text
    ):
        text = text.replace(" ", "").replace(",", ".")

    # 处理英文数字：1,299.50
    elif re.fullmatch(
        r"[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?",
        text
    ):
        text = text.replace(",", "")

    # 处理欧洲数字：1.299,50
    elif re.fullmatch(
        r"[+-]?\d{1,3}(?:\.\d{3})+,\d+",
        text
    ):
        text = text.replace(".", "").replace(",", ".")

    # 处理小数逗号：1299,50
    elif re.fullmatch(
        r"[+-]?\d+,\d{1,2}",
        text
    ):
        text = text.replace(",", ".")

    try:
        number = float(text)

        if math.isfinite(number):
            return number

        return math.nan

    except (ValueError, TypeError):
        return math.nan


# ==========================================
# 7. 读取 CSV 和 Excel 文件
# ==========================================

def read_uploaded_file(content, filename):

    suffix = Path(filename).suffix.lower()

    if suffix == ".csv":

        if content.startswith(
            (b"\xff\xfe", b"\xfe\xff")
        ):
            encodings = ["utf-16", "utf-8-sig", "gb18030"]
        else:
            encodings = ["utf-8-sig", "gb18030"]

        for encoding in encodings:

            try:
                return pd.read_csv(
                    io.BytesIO(content),
                    encoding=encoding,
                    sep=None,
                    engine="python",
                    dtype=object,
                    keep_default_na=False
                )

            except UnicodeError:
                continue

        raise ValueError(
            "CSV 文件编码无法识别，请另存为 UTF-8 格式。"
        )

    elif suffix == ".xlsx":

        return pd.read_excel(
            io.BytesIO(content),
            engine="openpyxl",
            sheet_name=0,
            dtype=object,
            keep_default_na=False
        )

    elif suffix == ".xls":

        return pd.read_excel(
            io.BytesIO(content),
            engine="xlrd",
            sheet_name=0,
            dtype=object,
            keep_default_na=False
        )

    else:
        raise ValueError(
            "暂不支持该文件格式，请上传 CSV 或 Excel。"
        )


# ==========================================
# 8. 检查商品链接
# ==========================================

def is_valid_url(value):

    try:
        url = urlsplit(str(value).strip())

        return (
            url.scheme.lower() in ("http", "https")
            and bool(url.hostname)
        )

    except ValueError:
        return False


# ==========================================
# 9. 商品数据清洗与异常检查
# ==========================================

def clean_data(raw_df):

    df = raw_df.copy()

    # 自动清理表头空格及全角括号
    df.columns = [
        str(col)
        .strip()
        .replace("\ufeff", "")
        .replace("（", "(")
        .replace("）", ")")
        .replace(" ", "")
        for col in df.columns
    ]

    if df.columns.duplicated().any():
        raise ValueError("表格存在重复字段，请检查表头。")

    # 检查必填字段
    missing_columns = [
        col for col in REQUIRED_COLUMNS
        if col not in df.columns
    ]

    if missing_columns:
        raise ValueError(
            "上传表格缺少字段："
            + "、".join(missing_columns)
        )

    df = df[REQUIRED_COLUMNS].copy()

    # 记录原始表格行号
    df["原始行号"] = range(2, len(df) + 2)

    df["商品名称"] = (
        df["商品名称"]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    df["商品链接"] = (
        df["商品链接"]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    # 转换数字字段
    for column in NUMERIC_COLUMNS:
        df[column] = df[column].apply(parse_number)

    # 检查异常数据
    invalid_mask = (
        (df["商品名称"] == "")
        | df[NUMERIC_COLUMNS].isna().any(axis=1)
        | (df["卢布售价(RUB)"] <= 0)
        | (df["采购成本(CNY)"] < 0)
        | (df["商品重量(g)"] <= 0)
        | (df["月销量"] < 0)
        | (df["评论数"] < 0)
        | (df["月销量"] % 1 != 0)
        | (df["评论数"] % 1 != 0)
    )

    invalid_data = df[invalid_mask].copy()

    valid_data = df[~invalid_mask].copy()

    # 销量及评论数转换为整数
    valid_data["月销量"] = (
        valid_data["月销量"].astype("int64")
    )

    valid_data["评论数"] = (
        valid_data["评论数"].astype("int64")
    )

    # 无效商品链接清空，不影响利润计算
    invalid_links = (
        (valid_data["商品链接"] != "")
        & ~valid_data["商品链接"].apply(is_valid_url)
    )

    invalid_link_count = int(invalid_links.sum())

    valid_data.loc[
        invalid_links, "商品链接"
    ] = ""

    valid_data = valid_data.drop(
        columns=["原始行号"]
    )

    return valid_data, invalid_data, invalid_link_count


# ==========================================
# 10. Ozon 真实净利润计算
# ==========================================

def calculate_profit(
    df,
    exchange_rate,
    commission_rate,
    withdrawal_rate,
    first_weight_fee,
    additional_weight_fee
):

    result = df.copy()

    # 卢布售价转换为人民币
    result["人民币售价(CNY)"] = (
        result["卢布售价(RUB)"] / exchange_rate
    )

    # Ozon 平台销售佣金
    result["Ozon平台佣金(CNY)"] = (
        result["人民币售价(CNY)"]
        * commission_rate / 100
    )

    # 银行提现与汇损费用
    result["提现及汇损(CNY)"] = (
        result["人民币售价(CNY)"]
        * withdrawal_rate / 100
    )

    # 平台佣金与提现费合计
    result["平台佣金与提现费(CNY)"] = (
        result["Ozon平台佣金(CNY)"]
        + result["提现及汇损(CNY)"]
    )

    # 跨境物流总费用
    result["跨境总运费(CNY)"] = (
        first_weight_fee
        + (
            result["商品重量(g)"] / 100
        ) * additional_weight_fee
    )

    # 单件真实净利润
    result["单件真实净利润(CNY)"] = (
        result["人民币售价(CNY)"]
        - result["采购成本(CNY)"]
        - result["平台佣金与提现费(CNY)"]
        - result["跨境总运费(CNY)"]
    )

    # 商品真实净利率
    result["真实净利率(%)"] = (
        result["单件真实净利润(CNY)"]
        / result["人民币售价(CNY)"]
        * 100
    )

    # 按上传的参考月销量估算月净利润
    result["预估月净利润(CNY)"] = (
        result["单件真实净利润(CNY)"]
        * result["月销量"]
    )

    return result


# ==========================================
# 11. 综合推荐指数算法
# ==========================================

def calculate_score(df):

    result = df.copy()

    max_sales = result["月销量"].max()

    # 销量得分：满分40分
    # 使用对数计算，减少极端高销量商品的影响
    if max_sales > 0:

        result["销量得分"] = (
            result["月销量"].apply(math.log1p)
            / math.log1p(max_sales)
            * 40
        )

    else:
        result["销量得分"] = 0.0

    # 评论得分：满分25分
    # 评论数越少，评分越高
    result["评论得分"] = (
        100 / (100 + result["评论数"])
        * 25
    )

    # 净利率得分：满分35分
    result["利润得分"] = (
        result["真实净利率(%)"]
        .clip(lower=0, upper=100)
        / 100
        * 35
    )

    # 综合推荐指数
    result["综合推荐指数"] = (
        result["销量得分"]
        + result["评论得分"]
        + result["利润得分"]
    ).clip(lower=0, upper=100)

    # 推荐等级
    def recommend_level(row):

        profit = row["单件真实净利润(CNY)"]
        score = row["综合推荐指数"]

        if profit <= 0:
            return "D级：无正利润"

        elif score >= 80:
            return "S级：优先测试"

        elif score >= 65:
            return "A级：重点关注"

        elif score >= 50:
            return "B级：建议观察"

        else:
            return "C级：低优先级"

    result["推荐等级"] = result.apply(
        recommend_level,
        axis=1
    )

    return result


# ==========================================
# 12. 智能筛选函数
# ==========================================

def filter_products(df):

    filtered = df[
        (
            df["单件真实净利润(CNY)"]
            >= min_profit
        )
        & (
            df["真实净利率(%)"]
            >= min_profit_rate
        )
        & (
            df["月销量"]
            >= min_sales
        )
        & (
            df["评论数"]
            <= max_reviews
        )
    ].copy()

    # 优先按综合推荐指数排序
    # 分数相同时按净利润排序
    filtered = filtered.sort_values(
        by=[
            "综合推荐指数",
            "单件真实净利润(CNY)",
            "月销量"
        ],
        ascending=[False, False, False]
    )

    filtered = filtered.reset_index(drop=True)

    return filtered


# ==========================================
# 13. Excel 导出函数
# ==========================================

def export_excel(sheets):

    output = io.BytesIO()

    with pd.ExcelWriter(
        output,
        engine="openpyxl"
    ) as writer:

        for sheet_name, dataframe in sheets.items():

            dataframe.to_excel(
                writer,
                index=False,
                sheet_name=sheet_name
            )

        for worksheet in writer.book.worksheets:

            # 冻结首行
            worksheet.freeze_panes = "A2"

            # 自动筛选
            worksheet.auto_filter.ref = worksheet.dimensions

            # 设置表头样式
            for cell in worksheet[1]:

                cell.font = Font(
                    bold=True,
                    color="FFFFFF"
                )

                cell.fill = PatternFill(
                    fill_type="solid",
                    fgColor="005BFF"
                )

                cell.alignment = Alignment(
                    horizontal="center",
                    vertical="center"
                )

            worksheet.row_dimensions[1].height = 28

            # 自动调整列宽及数字格式
            for index, column_cells in enumerate(
                worksheet.columns,
                start=1
            ):

                header = str(column_cells[0].value)

                max_length = 0

                for cell in column_cells:

                    # 导出的文本不作为 Excel 公式执行
                    if cell.data_type == "f":
                        cell.data_type = "s"

                    if cell.value is not None:

                        max_length = max(
                            max_length,
                            len(str(cell.value))
                        )

                    if cell.row > 1 and isinstance(
                        cell.value, (int, float)
                    ):

                        if header in [
                            "月销量",
                            "评论数",
                            "原始行号"
                        ]:
                            cell.number_format = "#,##0"

                        else:
                            cell.number_format = "#,##0.00"

                column_letter = get_column_letter(index)

                worksheet.column_dimensions[
                    column_letter
                ].width = min(
                    max(max_length + 5, 18),
                    55
                )

            # 净利润颜色显示
            headers = {
                cell.value: cell.column
                for cell in worksheet[1]
            }

            profit_col = headers.get(
                "单件真实净利润(CNY)"
            )

            if profit_col:

                for row in range(
                    2,
                    worksheet.max_row + 1
                ):

                    cell = worksheet.cell(
                        row=row,
                        column=profit_col
                    )

                    if isinstance(
                        cell.value, (int, float)
                    ):

                        if cell.value > 0:

                            cell.fill = PatternFill(
                                fill_type="solid",
                                fgColor="DCFCE7"
                            )

                            cell.font = Font(
                                color="166534"
                            )

                        else:

                            cell.fill = PatternFill(
                                fill_type="solid",
                                fgColor="FEE2E2"
                            )

                            cell.font = Font(
                                color="B91C1C"
                            )

    output.seek(0)

    return output.getvalue()


# ==========================================
# 14. 创建最新版选品数据模板
# ==========================================

def create_template():

    template = pd.DataFrame({

        "商品名称": [
            "冬季保暖棉拖鞋",
            "加厚保暖毛毯",
            "纯羊毛围巾",
            "香薰蜡烛",
            "冬季保暖手套",
            "新年装饰挂件"
        ],

        "卢布售价(RUB)": [
            1299,
            2499,
            1999,
            1599,
            1199,
            1099
        ],

        "采购成本(CNY)": [
            25,
            55,
            28,
            18,
            15,
            10
        ],

        "商品重量(g)": [
            300,
            800,
            250,
            350,
            150,
            100
        ],

        "月销量": [
            1200,
            850,
            650,
            1500,
            950,
            1800
        ],

        "评论数": [
            85,
            120,
            60,
            150,
            45,
            90
        ],

        "商品链接": [
            "https://example.com/product/1",
            "https://example.com/product/2",
            "https://example.com/product/3",
            "https://example.com/product/4",
            "https://example.com/product/5",
            "https://example.com/product/6"
        ]

    })

    return template


# ==========================================
# 15. 网页主界面
# ==========================================

st.title("📊 Ozon 跨境电商智能选品分析系统")

st.markdown(
    "**中国跨境卖家自发货版 V2.0**"
)

st.caption(
    "汇率换算 | 平台佣金 | 跨境物流 | "
    "净利润测算 | 智能选品 | Excel导出"
)

st.divider()

st.subheader("📥 第一步：下载商品数据模板")

st.write(
    "首次使用请下载模板，填写采集到的 Ozon "
    "商品数据以及国内采购成本和实际商品重量。"
)

template_df = create_template()

template_excel = export_excel({
    "Ozon选品数据模板": template_df
})

template_csv = template_df.to_csv(
    index=False
).encode("utf-8-sig")

template_col1, template_col2 = st.columns(2)

with template_col1:

    st.download_button(
        label="📥 下载 Excel 示例模板",
        data=template_excel,
        file_name="Ozon选品数据模板.xlsx",
        mime=(
            "application/vnd.openxmlformats-"
            "officedocument.spreadsheetml.sheet"
        ),
        use_container_width=True
    )

with template_col2:

    st.download_button(
        label="📥 下载 CSV 示例模板",
        data=template_csv,
        file_name="Ozon选品数据模板.csv",
        mime="text/csv",
        use_container_width=True
    )

st.caption(
    "注意：模板内的售价、销量、评论及链接均为虚构示例，"
    "请替换为实际采集数据。"
)

with st.expander("查看示例模板内容"):

    st.dataframe(
        template_df,
        use_container_width=True,
        hide_index=True
    )

st.divider()


# ==========================================
# 16. 上传商品数据
# ==========================================

st.subheader("📤 第二步：上传 Ozon 商品数据")

uploaded_file = st.file_uploader(
    "请选择 CSV 或 Excel 商品数据文件",
    type=["csv", "xlsx", "xls"]
)

# 允许用户直接体验示例数据
use_demo = st.checkbox(
    "使用内置示例数据体验系统",
    value=False
)

if uploaded_file is None and not use_demo:

    st.info(
        "请上传商品数据文件，或勾选示例数据体验系统。"
    )

    st.stop()


# ==========================================
# 17. 数据读取与清洗
# ==========================================

try:

    if uploaded_file is not None:

        raw_df = read_uploaded_file(
            uploaded_file.getvalue(),
            uploaded_file.name
        )

    else:

        raw_df = template_df.copy()

        st.warning(
            "当前正在使用虚构示例数据，"
            "不代表 Ozon 实际市场情况。"
        )

    df, invalid_data, invalid_link_count = (
        clean_data(raw_df)
    )

    if not invalid_data.empty:

        st.warning(
            f"发现 {len(invalid_data)} 条异常商品数据，"
            "已自动排除。"
        )

        with st.expander("查看异常数据"):

            st.dataframe(
                invalid_data,
                use_container_width=True,
                hide_index=True
            )

    if invalid_link_count > 0:

        st.warning(
            f"发现 {invalid_link_count} 条无效商品链接，"
            "已清空链接，但保留商品进行分析。"
        )

    if df.empty:

        st.error(
            "没有有效商品数据，请检查上传文件。"
        )

        st.stop()

    st.success(
        f"数据读取成功，共有 {len(df)} 件有效商品。"
    )

except Exception as error:

    st.error(
        f"文件读取失败：{error}"
    )

    st.stop()


# ==========================================
# 18. 自动计算净利润及推荐指数
# ==========================================

analysis_df = calculate_profit(
    df=df,
    exchange_rate=exchange_rate,
    commission_rate=commission_rate,
    withdrawal_rate=withdrawal_rate,
    first_weight_fee=first_weight_fee,
    additional_weight_fee=additional_weight_fee
)

analysis_df = calculate_score(
    analysis_df
)

filtered_df = filter_products(
    analysis_df
)

all_products = analysis_df.sort_values(
    by=[
        "综合推荐指数",
        "单件真实净利润(CNY)"
    ],
    ascending=[False, False]
).reset_index(drop=True)


# ==========================================
# 19. 数据统计看板
# ==========================================

st.divider()

st.subheader("📈 第三步：选品分析数据看板")

total_products = len(analysis_df)

qualified_products = len(filtered_df)

profitable_products = len(
    analysis_df[
        analysis_df["单件真实净利润(CNY)"] > 0
    ]
)

average_profit = (
    filtered_df["单件真实净利润(CNY)"].mean()
    if not filtered_df.empty
    else 0
)

average_profit_rate = (
    filtered_df["真实净利率(%)"].mean()
    if not filtered_df.empty
    else 0
)

highest_score = (
    filtered_df["综合推荐指数"].max()
    if not filtered_df.empty
    else 0
)

col1, col2, col3 = st.columns(3)

with col1:

    st.metric(
        "有效分析商品",
        f"{total_products} 件"
    )

with col2:

    st.metric(
        "符合选品条件",
        f"{qualified_products} 件"
    )

with col3:

    st.metric(
        "测算盈利商品",
        f"{profitable_products} 件"
    )

col4, col5, col6 = st.columns(3)

with col4:

    st.metric(
        "入选商品平均净利润",
        f"¥{average_profit:.2f}"
    )

with col5:

    st.metric(
        "入选商品平均净利率",
        f"{average_profit_rate:.2f}%"
    )

with col6:

    st.metric(
        "入选商品最高推荐指数",
        f"{highest_score:.2f} 分"
    )


# ==========================================
# 20. 当前财务参数展示
# ==========================================

with st.expander("查看当前 Ozon 财务计算参数"):

    settings_df = pd.DataFrame({

        "财务参数": [
            "人民币兑卢布汇率",
            "Ozon销售佣金率",
            "提现及汇损率",
            "首重基础费用",
            "每100克续重费用"
        ],

        "当前设置": [
            f"1 CNY = {exchange_rate} RUB",
            f"{commission_rate}%",
            f"{withdrawal_rate}%",
            f"¥{first_weight_fee}",
            f"¥{additional_weight_fee}"
        ]

    })

    st.dataframe(
        settings_df,
        use_container_width=True,
        hide_index=True
    )


# ==========================================
# 21. 商品推荐指数排行榜
# ==========================================

st.divider()

st.subheader("🏆 第四步：高质量商品推荐排行榜")

if filtered_df.empty:

    st.warning(
        "暂时没有商品满足当前选品条件，"
        "请在左侧调整最低净利润、净利率、"
        "月销量或最高评论数。"
    )

else:

    top_products = filtered_df.head(10).copy()

    # 添加排名，避免同名商品在图表中合并
    top_products["图表商品"] = [
        f"{i + 1}. {name}"
        for i, name in enumerate(
            top_products["商品名称"]
        )
    ]

    chart_df = top_products[
        [
            "图表商品",
            "综合推荐指数"
        ]
    ].set_index("图表商品")

    st.bar_chart(
        chart_df,
        horizontal=True,
        color="#005BFF",
        height=400
    )

    best = filtered_df.iloc[0]

    st.success(
        f"当前排名第一商品：{best['商品名称']}  |  "
        f"单件净利润：¥"
        f"{best['单件真实净利润(CNY)']:.2f}  |  "
        f"净利率：{best['真实净利率(%)']:.2f}%  |  "
        f"推荐指数：{best['综合推荐指数']:.2f}分"
    )


# ==========================================
# 22. 表格显示格式
# ==========================================

column_config = {

    "商品名称": st.column_config.TextColumn(
        "商品名称",
        width="medium"
    ),

    "卢布售价(RUB)": st.column_config.NumberColumn(
        "卢布售价",
        format="%.2f ₽"
    ),

    "人民币售价(CNY)": st.column_config.NumberColumn(
        "人民币售价",
        format="¥%.2f"
    ),

    "采购成本(CNY)": st.column_config.NumberColumn(
        "采购成本",
        format="¥%.2f"
    ),

    "商品重量(g)": st.column_config.NumberColumn(
        "商品重量",
        format="%.0f g"
    ),

    "Ozon平台佣金(CNY)": st.column_config.NumberColumn(
        "Ozon平台佣金",
        format="¥%.2f"
    ),

    "提现及汇损(CNY)": st.column_config.NumberColumn(
        "提现及汇损",
        format="¥%.2f"
    ),

    "平台佣金与提现费(CNY)": (
        st.column_config.NumberColumn(
            "佣金与提现费合计",
            format="¥%.2f"
        )
    ),

    "跨境总运费(CNY)": st.column_config.NumberColumn(
        "跨境总运费",
        format="¥%.2f"
    ),

    "单件真实净利润(CNY)": (
        st.column_config.NumberColumn(
            "单件净利润",
            format="¥%.2f"
        )
    ),

    "真实净利率(%)": st.column_config.NumberColumn(
        "真实净利率",
        format="%.2f%%"
    ),

    "月销量": st.column_config.NumberColumn(
        "月销量",
        format="%d"
    ),

    "评论数": st.column_config.NumberColumn(
        "评论数",
        format="%d"
    ),

    "预估月净利润(CNY)": (
        st.column_config.NumberColumn(
            "参考月净利润",
            format="¥%.2f"
        )
    ),

    "综合推荐指数": st.column_config.ProgressColumn(
        "综合推荐指数",
        min_value=0,
        max_value=100,
        format="%.2f"
    ),

    "推荐等级": st.column_config.TextColumn(
        "推荐等级",
        width="medium"
    ),

    "商品链接": st.column_config.LinkColumn(
        "Ozon商品链接",
        display_text="查看商品"
    )

}


# ==========================================
# 23. 净利润颜色设置
# ==========================================

def profit_color(value):

    if value > 0:

        return (
            "background-color: #DCFCE7;"
            "color: #166534;"
        )

    elif value < 0:

        return (
            "background-color: #FEE2E2;"
            "color: #B91C1C;"
        )

    else:

        return (
            "background-color: #F3F4F6;"
            "color: #4B5563;"
        )


def style_dataframe(dataframe):

    styled = dataframe.style.map(
        profit_color,
        subset=["单件真实净利润(CNY)"]
    )

    return styled


# ==========================================
# 24. 商品分析结果表
# ==========================================

st.divider()

st.subheader("📋 第五步：商品净利润分析明细")

tab1, tab2, tab3 = st.tabs([
    "🏆 高质量选品",
    "📦 全部商品分析",
    "⚠️ 无正利润商品"
])

with tab1:

    st.write(
        f"符合当前筛选条件的商品："
        f"**{len(filtered_df)} 件**"
    )

    if not filtered_df.empty:

        st.dataframe(
            style_dataframe(
                filtered_df[RESULT_COLUMNS]
            ),
            column_config=column_config,
            use_container_width=True,
            hide_index=True,
            height=500
        )

    else:

        st.info("暂无符合条件的商品。")

with tab2:

    st.write(
        f"全部有效商品：**{len(all_products)} 件**"
    )

    st.dataframe(
        style_dataframe(
            all_products[RESULT_COLUMNS]
        ),
        column_config=column_config,
        use_container_width=True,
        hide_index=True,
        height=500
    )

with tab3:

    loss_products = all_products[
        all_products["单件真实净利润(CNY)"] <= 0
    ].copy()

    st.write(
        f"无正利润商品：**{len(loss_products)} 件**"
    )

    if loss_products.empty:

        st.success(
            "按照当前财务参数，没有发现无正利润商品。"
        )

    else:

        st.dataframe(
            style_dataframe(
                loss_products[RESULT_COLUMNS]
            ),
            column_config=column_config,
            use_container_width=True,
            hide_index=True,
            height=500
        )


# ==========================================
# 25. 一键导出 Excel 分析报告
# ==========================================

st.divider()

st.subheader("📥 第六步：导出 Ozon 选品分析报告")

export_settings = pd.DataFrame({

    "参数名称": [

        "人民币兑卢布汇率",
        "Ozon销售佣金率(%)",
        "提现及汇损率(%)",
        "首重基础费用(CNY)",
        "每100克续重费用(CNY)",
        "最低单件净利润(CNY)",
        "最低净利率(%)",
        "最低月销量",
        "最高评论数",
        "有效商品数量",
        "符合条件商品数量",
        "数据来源",
        "计算说明",
        "月利润说明"

    ],

    "参数数值": [

        exchange_rate,
        commission_rate,
        withdrawal_rate,
        first_weight_fee,
        additional_weight_fee,
        min_profit,
        min_profit_rate,
        min_sales,
        max_reviews,
        total_products,
        qualified_products,
        (
            uploaded_file.name
            if uploaded_file is not None
            else "虚构示例数据"
        ),
        "未扣除广告、退货、税费及其他额外费用",
        "按上传的参考月销量计算，不代表本店实际销量"

    ]

})

excel_data = export_excel({

    "高质量选品": filtered_df[RESULT_COLUMNS],

    "全部商品分析": all_products[RESULT_COLUMNS],

    "无正利润商品": loss_products[RESULT_COLUMNS],

    "财务与筛选参数": export_settings,

    "异常数据": invalid_data

})

st.download_button(

    label="📥 一键导出 Ozon 选品 Excel 报告",

    data=excel_data,

    file_name="Ozon跨境电商智能选品分析报告.xlsx",

    mime=(
        "application/vnd.openxmlformats-"
        "officedocument.spreadsheetml.sheet"
    ),

    use_container_width=True

)

st.caption(
    "Excel 报告包含高质量选品、全部商品分析、"
    "无正利润商品、财务与筛选参数、异常数据五个工作表。"
)


# ==========================================
# 26. 计算说明与风险提示
# ==========================================

st.divider()

with st.expander("📖 查看选品算法及利润计算说明"):

    st.markdown("""
    ### 一、人民币售价

    人民币售价 = 卢布售价 ÷ 人民币兑卢布汇率

    ### 二、平台佣金及提现费用

    平台佣金 = 人民币售价 × 平台佣金率

    提现汇损 = 人民币售价 × 提现及汇损率

    ### 三、跨境物流费用

    跨境总运费 = 首重基础费用
    + 商品重量 ÷ 100 × 每100克续重费用

    ### 四、单件净利润

    单件净利润 = 人民币售价 - 商品采购成本
    - 平台佣金 - 提现及汇损 - 跨境物流费用

    ### 五、真实净利率

    真实净利率 = 单件净利润 ÷ 人民币售价 × 100%

    ### 六、综合推荐指数

    - 月销量得分：40分
    - 低评论优势：25分
    - 商品净利率：35分
    - 综合满分：100分

    ### 七、推荐等级

    - S级：80分及以上，优先测试
    - A级：65分至80分以下，重点关注
    - B级：50分至65分以下，建议观察
    - C级：50分以下，低优先级
    - D级：净利润小于或等于0

    推荐指数是辅助筛选指标，
    不代表商品实际出单概率。
    """)

st.warning(
    "利润测算说明：当前版本按照用户设置的汇率、"
    "佣金、物流费用及提现汇损进行计算。"
    "暂未包含广告费、退货损失、包装费、"
    "税费及其他平台额外收费。"
    "默认财务参数并非 Ozon 官方实时费率，"
    "请根据实际类目及物流渠道调整。"
)

st.markdown(
    """
    <div style="
        text-align:center;
        color:#64748B;
        padding:20px;
    ">
        Ozon 跨境电商智能选品分析系统 V2.0
        <br>
        Python + Streamlit 免费本地分析工具
    </div>
    """,
    unsafe_allow_html=True
)
