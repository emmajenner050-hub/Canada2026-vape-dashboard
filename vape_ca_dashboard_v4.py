import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from collections import Counter
import re
import os

st.set_page_config(
    page_title="加拿大电子烟市场调研数据看板",
    page_icon="🇨🇦",
    layout="wide",
    initial_sidebar_state="expanded"
)

# 汇率常量：1 加拿大元 ≈ 4.8 人民币（2026年7月中下旬中间价，仅供参考）
EXCHANGE_RATE = 4.8

st.markdown("""
<style>
    .metric-card {
        background: linear-gradient(135deg, #C8102E 0%, #7a0a1c 100%);
        padding: 16px 20px; border-radius: 12px; color: white;
        text-align: center; box-shadow: 0 4px 15px rgba(200,16,46,0.25);
    }
    .metric-card .value { font-size: 2rem; font-weight: 700; line-height: 1; }
    .metric-card .label { font-size: 0.8rem; opacity: 0.9; margin-top: 6px; }
    .metric-card-alt {
        background: linear-gradient(135deg, #1f2937 0%, #0f172a 100%);
        padding: 16px 20px; border-radius: 12px; color: white;
        text-align: center; box-shadow: 0 4px 15px rgba(31,41,55,0.25);
    }
    .metric-card-alt .value { font-size: 2rem; font-weight: 700; line-height: 1; }
    .metric-card-alt .label { font-size: 0.8rem; opacity: 0.9; margin-top: 6px; }
    .section-title {
        font-size: 1.05rem; font-weight: 600; color: #3f0d15;
        margin: 18px 0 10px 0; padding-left: 10px;
        border-left: 4px solid #C8102E;
    }
    .insight-box {
        background: #fdecef; border-left: 4px solid #C8102E;
        padding: 12px 16px; border-radius: 0 8px 8px 0;
        margin: 8px 0; font-size: 0.92rem; line-height: 1.7;
    }
    .warning-box {
        background: #fef3c7; border-left: 4px solid #d97706;
        padding: 12px 16px; border-radius: 0 8px 8px 0;
        margin: 8px 0; font-size: 0.92rem; line-height: 1.7;
    }
    .danger-box {
        background: #fef2f2; border-left: 4px solid #ef4444;
        padding: 12px 16px; border-radius: 0 8px 8px 0;
        margin: 8px 0; font-size: 0.92rem; line-height: 1.7;
    }
    .action-box {
        background: #f0fdf4; border-left: 4px solid #10b981;
        padding: 12px 16px; border-radius: 0 8px 8px 0;
        margin: 8px 0; font-size: 0.92rem; line-height: 1.7;
    }
    .tag-chip {
        display: inline-block; background: #fbdde3; color: #7a0a1c;
        padding: 2px 10px; border-radius: 999px;
        font-size: 0.78rem; margin: 2px;
    }
    .flavor-row {
        margin: 3px 0 6px 0; padding: 6px 10px;
        background: #f8fafc; border-radius: 6px;
        font-size: 0.85rem; color: #374151;
    }
    .summary-card {
        background: #fdecef; border-radius: 12px; padding: 16px;
        margin: 12px 0; border-left: 6px solid #C8102E;
    }
    .warning-card {
        background: #fff7ed; border-radius: 12px; padding: 16px;
        margin: 12px 0; border-left: 6px solid #f97316;
    }
    .danger-card {
        background: #fef2f2; border-radius: 12px; padding: 16px;
        margin: 12px 0; border-left: 6px solid #ef4444;
    }
    .reg-card {
        background: #f8fafc; border-radius: 10px; padding: 12px 16px;
        margin: 6px 0; border-left: 4px solid #94a3b8;
        font-size: 0.88rem; line-height: 1.6;
    }
    .reg-card-ban {
        border-left: 4px solid #ef4444;
    }
    .reg-card-restrict {
        border-left: 4px solid #d97706;
    }
    .reg-card-open {
        border-left: 4px solid #10b981;
    }
</style>
""", unsafe_allow_html=True)

COLORS = {
    "primary":   "#C8102E",
    "secondary": "#7a0a1c",
    "gold":      "#b45309",
    "china":     "#f59e0b",
    "us":        "#3b82f6",
    "uk":        "#8b5cf6",
    "canada":    "#C8102E",
    "ice":       "#38bdf8",
    "tobacco":   "#92400e",
    "fruit":     "#22c55e",
    "sweet":     "#ec4899",
    "drink":     "#06b6d4",
    "candy":     "#8b5cf6",
    "menthol":   "#34d399",
    "dessert":   "#f97316",
    "other":     "#94a3b8",
    "stlth":     "#111827",
    "flavourbeast": "#C8102E",
    "geekbar":   "#f59e0b",
    "vuse":      "#3b82f6",
    "elfbar":    "#10b981",
}
CAT_COLOR_MAP = {
    "水果": COLORS["fruit"],
    "烟草": COLORS["tobacco"],
    "甜点": COLORS["dessert"],
    "饮料": COLORS["drink"],
    "糖果": COLORS["candy"],
    "薄荷": COLORS["menthol"],
    "其他": COLORS["other"],
}
COUNTRY_COLOR_MAP = {
    "加拿大": COLORS["canada"],
    "中国":   COLORS["china"],
    "美国":   COLORS["us"],
    "英国":   COLORS["uk"],
}
BRAND_TREND_COLOR_MAP = {
    "STLTH":         COLORS["stlth"],
    "Flavour Beast": COLORS["flavourbeast"],
    "GEEK BAR":      COLORS["geekbar"],
    "VUSE":          COLORS["vuse"],
    "Elf Bar":       COLORS["elfbar"],
}
T = "plotly_white"

_DIR = os.path.dirname(os.path.abspath(__file__))
# ⚠️ 请根据实际文件名修改下面的文件名，需与本脚本放在同一目录下
EXCEL_FILE = os.path.join(_DIR, "加拿大数据梳理_Erin_202607.xlsx")

BRAND_NORM_MAP = {
    "elf bar": "Elf Bar",
    "elfbar": "Elf Bar",
    "flavour beast": "Flavour Beast",
    "geek bar": "Geek Bar",
    "kapow": "Kapow",
    "kraze": "Kraze",
}

SITE_NORM_MAP = {
    "vape360.c": "vape360.ca",
}


def split_tags(tag_str):
    if pd.isna(tag_str):
        return []
    return [p.strip().lower() for p in str(tag_str).split(",") if p.strip()]


def flavor_complexity(n):
    if n <= 1:
        return "单一口味"
    elif n == 2:
        return "双重复合"
    else:
        return "三重以上复合"


def nic_list(v):
    if pd.isna(v):
        return []
    # "Bold 35"/"Bold 50" 是部分品牌（如 Lemon Drop、Suavae、KAPOW烟油有BOLD 50）对烟油"口感浓烈度"的
    # 命名分级，并非实际尼古丁浓度——Bold 35 与 Bold 50 实测均为 20mg/mL（2%），它们是独特的混合尼古丁产品 ——由尼古丁盐和游离碱尼古丁制成 ——经过特殊配制，可提供更刺激、更辛辣的击喉感，类似于高尼古丁含量的烟油，同时仍保持在联邦规定的 20mg/ml 尼古丁上限之内。
    # 因此解析时已剔除 "bold 数字" 片段，避免把营销命名误判为更高的尼古丁档位。
    s = re.sub(r"bold\s*\d+", "", str(v), flags=re.IGNORECASE)
    nums = re.findall(r"\d+", s)
    return [int(x) for x in nums]


def parse_puffs(v):
    if pd.isna(v):
        return None
    s = str(v).strip().lower().replace(" ", "")
    m = re.match(r"^(\d+)k(\d+)$", s)
    if m:
        return int(m.group(1)) * 1000 + int(m.group(2)) * 100
    m2 = re.match(r"^(\d+(\.\d+)?)k$", s)
    if m2:
        return int(float(m2.group(1)) * 1000)
    try:
        return float(s)
    except (TypeError, ValueError):
        return None


@st.cache_data
def load_data():
    xl = pd.ExcelFile(EXCEL_FILE)

    # ---- popular sell（主数据库） ----
    ps = pd.read_excel(xl, sheet_name="popular sell")
    ps.columns = ps.columns.str.strip()
    ps = ps.loc[:, [c for c in ps.columns if c is not None and "Unnamed" not in str(c)]]

    ps["网站名称"] = ps["网站名称"].replace(SITE_NORM_MAP)
    ps["产品类型"] = ps["产品类型"].astype(str).str.strip()
    ps["品牌_原始"] = ps["品牌"].astype(str).str.strip()
    ps["品牌"] = ps["品牌_原始"].apply(lambda x: BRAND_NORM_MAP.get(x.lower(), x))
    ps["含冰/薄荷"] = ps["含冰/薄荷"].fillna("不确定")
    ps["含烟草"] = ps["含烟草"].fillna("否")
    ps["分类"] = ps["分类"].fillna("其他")
    ps["品牌来源国"] = ps["品牌来源国"].fillna("未知")

    ps["口味标签列表"] = ps["口味标签"].apply(split_tags)
    ps["口味标签数"] = ps["口味标签列表"].apply(len)
    ps["口味复杂度"] = ps["口味标签数"].apply(flavor_complexity)

    ps["价格_数值"] = pd.to_numeric(ps["价格"], errors="coerce")

    ps["尼古丁档位列表"] = ps["尼古丁浓度mg"].apply(nic_list)
    ps["尼古丁最高浓度"] = ps["尼古丁档位列表"].apply(lambda l: max(l) if l else None)

    ps["puffs_数值"] = ps["puffs口数"].apply(parse_puffs)

    def dev_norm(v):
        s = str(v)
        return "一次性" if "一次性" in s else "烟油"
    ps["设备大类"] = ps["设备类别"].apply(dev_norm)
    ps["产品类型_显示"] = ps["产品类型"].map({"eliquid": "烟油 (E-liquid)", "Disposable": "一次性 (Disposable)"}).fillna(ps["产品类型"])

    # ---- 5大热销一次性品牌 Google Trends 周度趋势 ----
    trends = pd.read_excel(xl, sheet_name="dis_googletrend_5hotbrand-2026")
    trends.columns = trends.columns.str.strip()
    # 原表末尾存在一行 Time 为空、数值异常偏高的脏数据（疑似合计行），需剔除，
    # 否则会严重拉高各品牌"年均搜索热度"的计算结果。
    trends = trends.dropna(subset=["Time"]).sort_values("Time").reset_index(drop=True)

    # ---- 各品牌关联搜索词 ----
    rel_sheet_map = {
        "STLTH": "stlth-google trend",
        "Flavour Beast": "flavour beast-google trend",
        "GEEK BAR": "geekbar-google trend",
        "VUSE": "vuse-google trend",
        "Elf Bar": "elfbar-google trend",
    }
    rel_data = {}
    for brand, sheet in rel_sheet_map.items():
        rdf = pd.read_excel(xl, sheet_name=sheet)
        rdf.columns = ["搜索词", "搜索热度", "增长率_原始"]
        # "增长率"列中偶有 "Breakout"（Google Trends对全新爆发词的标记，无可比基数）
        rdf["是否突破词"] = rdf["增长率_原始"].apply(lambda x: isinstance(x, str))
        rdf["增长率"] = pd.to_numeric(rdf["增长率_原始"], errors="coerce")
        rel_data[brand] = rdf

    return ps, trends, rel_data


ps, trends, rel_data = load_data()

# ---- Sidebar ----
with st.sidebar:
    st.markdown("## 🔍 筛选（主数据库）")
    st.markdown("---")
    all_types = sorted(ps["产品类型_显示"].unique().tolist())
    sel_types = st.multiselect("产品类型", all_types, default=all_types)
    all_countries = sorted(ps["品牌来源国"].dropna().unique().tolist())
    sel_countries = st.multiselect("品牌来源国", all_countries, default=all_countries)
    all_cats = sorted(ps["分类"].dropna().unique().tolist())
    sel_cats = st.multiselect("口味分类", all_cats, default=all_cats)
    all_sites = sorted(ps["网站名称"].dropna().unique().tolist())
    sel_sites = st.multiselect("数据来源网站", all_sites, default=all_sites)
    st.markdown("---")
    st.caption("📅 数据采集：2026-07")
    st.caption("数据看板制作人：Erin")
    st.caption(f"主数据库：{ps['网站名称'].nunique()} 个网站 · {len(ps)} 条记录")

fdf = ps[
    ps["产品类型_显示"].isin(sel_types) &
    ps["品牌来源国"].isin(sel_countries) &
    ps["分类"].isin(sel_cats) &
    ps["网站名称"].isin(sel_sites)
].copy()

if fdf.empty:
    st.error("⚠️ 当前筛选条件下无数据，请放宽筛选范围。")
    st.stop()

st.markdown("# 🇨🇦 加拿大电子烟市场调研数据看板")
st.caption(
    f"筛选后：{len(fdf)} 条零售网站记录 ｜ 品牌 {fdf['品牌'].nunique()} 个 ｜"
    f" 网站 {fdf['网站名称'].nunique()} 个 ｜ 独立口味 {fdf['口味名称'].nunique()} 个"
)
st.markdown("---")

tabs = st.tabs([
    "📊 总览",
    "🍭 口味热榜",
    "🔖 口味元素",
    "🏷️ 品牌分析",
    "📈 品牌搜索热度",
    "💉 产品规格",
    "💰 价格分析",
    "⚖️ 省级法规",
    "📝 总结洞察",
])

# ============================================================
# TAB 0  总览
# ============================================================
with tabs[0]:
    c1, c2, c3, c4, c5, c6 = st.columns(6)
    kpis = [
        ("总零售记录数",      len(fdf),                                              False),
        ("品牌数",            fdf["品牌"].nunique(),                                False),
        ("独立口味数",        fdf["口味名称"].nunique(),                            False),
        ("本土/本地代理占比", f"{(fdf['是否本地代理/本土品牌']=='是').sum()/len(fdf):.0%}", True),
        ("含冰/薄荷占比",     f"{(fdf['含冰/薄荷']=='是').sum()/len(fdf):.0%}",       True),
        ("覆盖网站数",        fdf["网站名称"].nunique(),                            False),
    ]
    for col, (label, val, alt) in zip([c1, c2, c3, c4, c5, c6], kpis):
        cls = "metric-card-alt" if alt else "metric-card"
        col.markdown(
            f'<div class="{cls}"><div class="value">{val}</div>'
            f'<div class="label">{label}</div></div>',
            unsafe_allow_html=True
        )
    st.markdown("<br>", unsafe_allow_html=True)

    st.markdown('<p class="section-title">🇨🇦 市场背景速览</p>', unsafe_allow_html=True)
    col_bg1, col_bg2, col_bg3 = st.columns(3)
    with col_bg1:
        st.markdown("""
        <div class="insight-box">
        <b>📐 合法市场，重税负</b><br>
        电子烟销售、使用及线上购买在联邦层面合法，允许健康宣传，一般零售店均可销售，但需缴纳<b>超50%的消费税</b>，税负与传统卷烟相当。
        </div>
        """, unsafe_allow_html=True)
    with col_bg2:
        st.markdown("""
        <div class="insight-box">
        <b>💰 市场规模约14亿美元</b><br>
        2026年预估成年活跃用户<b>超过200万人</b>，市场规模约<b>14亿美元</b>，在现有用户群支撑下保持约<b>10%</b>的相对稳定增长，市场已进入相对成熟阶段。
        </div>
        """, unsafe_allow_html=True)
    with col_bg3:
        st.markdown("""
        <div class="warning-box">
        <b>⚖️ 省级法规差异巨大</b><br>
        联邦层面尚无全国统一口味禁令（仍处拟议阶段），但<b>魁北克、新斯科舍等多个省份已全面禁售风味产品</b>，省际合规复杂度高，详见「省级法规」标签页。
        </div>
        """, unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)
    col_l, col_r = st.columns(2)
    with col_l:
        st.markdown('<p class="section-title">口味分类分布</p>', unsafe_allow_html=True)
        cc = fdf["分类"].value_counts().reset_index()
        cc.columns = ["分类", "数量"]
        fig = px.bar(cc, x="分类", y="数量", color="分类",
                     color_discrete_map=CAT_COLOR_MAP, text="数量", template=T)
        fig.update_traces(textposition="outside")
        fig.update_layout(showlegend=False, margin=dict(t=10, b=10),
                          xaxis_title="", yaxis_title="数量")
        st.plotly_chart(fig, use_container_width=True)
        top_cat = fdf["分类"].value_counts().idxmax()
        top_pct = fdf["分类"].value_counts().iloc[0] / len(fdf)
        st.caption(f"{top_cat}口味占绝对主导（{top_pct:.0%}），与初步调研判断中「fruit + ice（水果+冰感）」的热销趋势判断一致。")

    with col_r:
        st.markdown('<p class="section-title">产品类型 × 口味分类</p>', unsafe_allow_html=True)
        cross = fdf.groupby(["产品类型_显示", "分类"]).size().reset_index(name="数量")
        fig = px.bar(cross, x="产品类型_显示", y="数量", color="分类",
                     barmode="stack", color_discrete_map=CAT_COLOR_MAP, template=T)
        fig.update_layout(xaxis_title="", yaxis_title="数量",
                          legend_title_text="分类", margin=dict(t=10, b=10))
        st.plotly_chart(fig, use_container_width=True)
        st.caption("一次性与烟油品类均以水果口味为主，烟草口味在烟油品类中占比相对更高。")

    st.markdown("---")
    st.markdown('<p class="section-title">品牌来源国分布</p>', unsafe_allow_html=True)
    col_o1, col_o2 = st.columns([1, 1])
    with col_o1:
        oc = fdf["品牌来源国"].value_counts().reset_index()
        oc.columns = ["来源国", "数量"]
        fig_oc = px.pie(oc, values="数量", names="来源国",
                        color="来源国", color_discrete_map=COUNTRY_COLOR_MAP,
                        hole=0.45, template=T)
        fig_oc.update_traces(textinfo="percent+label")
        fig_oc.update_layout(margin=dict(t=20, b=20))
        st.plotly_chart(fig_oc, use_container_width=True)
    with col_o2:
        top_country = fdf["品牌来源国"].value_counts().idxmax()
        top_country_pct = fdf["品牌来源国"].value_counts().iloc[0] / len(fdf)
        china_pct = fdf["品牌来源国"].value_counts().get("中国", 0) / len(fdf)
        china_in_disp = fdf[(fdf["品牌来源国"] == "中国")]["产品类型_显示"].str.contains("一次性").mean() if china_pct > 0 else 0
        st.markdown(f"""
        <div class="insight-box">
        <b>🍁 与其他调研市场的显著差异：线上热销数据中本土品牌是占比更高</b><br>
        <b>{top_country}品牌占比高达 {top_country_pct:.0%}</b>，覆盖水果、烟草、薄荷、甜点、饮料全品类，
        且在烟油（E-liquid）品类中占比超过97%，接近垄断。<br>
        中国品牌（占比约{china_pct:.0%}，以 Geek Bar 为绝对代表）则<b>{china_in_disp:.0%}集中在一次性（Disposable）品类</b>，
        口味高度集中于「水果+冰」组合，尚未渗透进烟油品类。
        这与东南亚、欧洲等此前调研市场中「中国品牌主导全品类货架」的格局明显不同，
        说明加拿大零售商更倾向把中国供应商定位为补充选项，而非全面替代本土供应链。
        </div>
        """, unsafe_allow_html=True)

    st.markdown("---")
    st.markdown('<p class="section-title">📈 五大热销一次性品牌 Google 搜索热度趋势（加拿大，近12个月）</p>',
                unsafe_allow_html=True)
    trends_sorted = trends.sort_values("Time")
    fig_tr = go.Figure()
    for brand, col_name in [("STLTH", "STLTH"), ("Flavour Beast", "Flavour Beast"),
                             ("GEEK BAR", "GEEK BAR"), ("VUSE", "VUSE"), ("Elf Bar", "Elf Bar")]:
        if col_name in trends_sorted.columns:
            fig_tr.add_trace(go.Scatter(
                x=trends_sorted["Time"], y=trends_sorted[col_name],
                name=brand, mode="lines",
                line=dict(color=BRAND_TREND_COLOR_MAP.get(brand, "#94a3b8"), width=2.4),
                hovertemplate="%{x|%Y-%m-%d}　" + brand + "：%{y}<extra></extra>",
            ))
    fig_tr.update_xaxes(
        type="date", dtick="M1", tickformat="%Y-%m",
        tickangle=-45, showgrid=True, gridcolor="#f1f5f9",
    )
    fig_tr.update_layout(
        template=T, height=340,
        margin=dict(t=10, b=10),
        xaxis_title="日期（按月刻度）", yaxis_title="搜索热度（相对值，0-100）",
        legend=dict(orientation="h", y=1.14),
        hovermode="x unified",
    )
    st.plotly_chart(fig_tr, use_container_width=True)
    trend_avgs = {b: trends[b].mean() for b in ["STLTH", "Flavour Beast", "GEEK BAR", "VUSE", "Elf Bar"] if b in trends.columns}
    rank_str = " > ".join([f"{b}（{v:.1f}）" for b, v in sorted(trend_avgs.items(), key=lambda x: -x[1])])
    date_min = trends_sorted["Time"].min().strftime("%Y-%m-%d")
    date_max = trends_sorted["Time"].max().strftime("%Y-%m-%d")
    st.caption(f"数据区间：{date_min} 至 {date_max}（周度采样）。区间内平均搜索热度排序：{rank_str}。")

    st.markdown("---")
    st.markdown('<p class="section-title">📋 数据来源与调研范围说明</p>', unsafe_allow_html=True)
    col_d1, col_d2, col_d3 = st.columns(3)
    with col_d1:
        st.markdown("""
        <div class="insight-box">
        <b>🏆 零售网站热销榜单</b><br>
        收集 <b>6个网站</b>（canvape.com / jeancloudvape.com / vape360.ca / can.vapeluv / bayvape.ca / vapeluv.com），
        两种产品类型（Eliquid、Disposable）热销榜单前 <b>25名</b>产品及对应口味，共 <b>200条</b>记录。
        </div>
        """, unsafe_allow_html=True)
    with col_d2:
        st.markdown("""
        <div class="insight-box">
        <b>📊 Google Trends 品牌热度</b><br>
        基于EC此前数据结合AI判断，通过 Google Trends 确认加拿大一次性热销品牌热度，
        初步排序为 <b>STLTH → GEEK BAR → VUSE → Flavour Beast → Elf Bar</b>。
        烟油品牌因搜索量较少且关键词不纯，排名不准，未纳入展示。
        </div>
        """, unsafe_allow_html=True)
    with col_d3:
        st.markdown("""
        <div class="insight-box">
        <b>⚖️ 法规信息来源</b><br>
        基于《烟草与电子烟产品法》（TVPA）及配套法规，以及截至2026年6月各省/属地口味限制现状整理，
        详见「省级法规」标签页。
        </div>
        """, unsafe_allow_html=True)

    st.markdown('<p class="section-title">⚠️ 调研瓶颈与数据局限性</p>', unsafe_allow_html=True)
    st.markdown("""
    <div class="warning-box">
    <ul style="margin:0; padding-left:20px;">
        <li><b>样本覆盖局限：</b>仅覆盖6个零售网站的热销榜单前25名，未涵盖线下便利店/烟草店渠道及社交媒体分销，可能遗漏非线上主流口味与品牌。</li>
        <li><b>省际差异未体现在零售数据中：</b>热销榜单数据未按省份拆分，而各省口味限制差异巨大（如魁北克全省禁售风味产品），实际各省货架结构可能与全国汇总数据存在显著差异。</li>
        <li><b>时效性：</b>零售数据采集于2026年7月，联邦层面全国性口味禁令仍处拟议阶段，若后续正式实施将对当前品类结构产生较大冲击。</li>
        <li><b>品牌搜索热度局限：</b>烟油品牌因搜索词泛化（与"vape"等通用词混杂）未能可靠排名，Google Trends 结果仅反映一次性热销品牌。</li>
    </ul>
    </div>
    """, unsafe_allow_html=True)


# ============================================================
# TAB 1  口味热榜
# ============================================================
with tabs[1]:
    col_l, col_r = st.columns(2)
    with col_l:
        st.markdown('<p class="section-title">全榜热门口味 Top 15</p>', unsafe_allow_html=True)
        fl_counts = fdf["口味名称"].value_counts()
        fl = fl_counts.head(15).reset_index()
        fl.columns = ["口味名称", "出现次数"]
        fl = fl.sort_values("出现次数", ascending=True)
        fig = px.bar(fl, x="出现次数", y="口味名称", orientation="h",
                     text="出现次数",
                     color="出现次数",
                     color_continuous_scale=[[0, "#fbdde3"], [1, COLORS["primary"]]],
                     template=T)
        fig.update_traces(textposition="outside")
        fig.update_layout(height=500, margin=dict(t=10, b=10),
                          xaxis_title="", yaxis_title="",
                          coloraxis_showscale=False,
                          yaxis={"categoryorder": "total ascending"})
        st.plotly_chart(fig, use_container_width=True)
        if not fl_counts.empty:
            top1, top1_cnt = fl_counts.index[0], fl_counts.iloc[0]
            st.caption(f"全市场最热门口味：{top1}（{top1_cnt}次）。")

    with col_r:
        st.markdown('<p class="section-title">按产品类型查看 Top 15</p>', unsafe_allow_html=True)
        ptype = st.selectbox("选择产品类型", fdf["产品类型_显示"].unique(), key="tab1_type")
        sub_fl = fdf[fdf["产品类型_显示"] == ptype]["口味名称"].value_counts().head(15).reset_index()
        sub_fl.columns = ["口味名称", "出现次数"]
        sub_fl = sub_fl.sort_values("出现次数", ascending=True)
        ptype_color = COLORS["primary"] if "一次性" in ptype else COLORS["gold"]
        fig = px.bar(sub_fl, x="出现次数", y="口味名称", orientation="h",
                     text="出现次数",
                     color_discrete_sequence=[ptype_color], template=T)
        fig.update_traces(textposition="outside")
        fig.update_layout(height=500, margin=dict(t=10, b=10),
                          xaxis_title="", yaxis_title="",
                          yaxis={"categoryorder": "total ascending"})
        st.plotly_chart(fig, use_container_width=True)

    st.markdown("---")
    col_a, col_b = st.columns(2)
    with col_a:
        st.markdown('<p class="section-title">含冰/薄荷分布</p>', unsafe_allow_html=True)
        ice_cnt = fdf["含冰/薄荷"].value_counts().reset_index()
        ice_cnt.columns = ["状态", "数量"]
        fig_ice = px.pie(ice_cnt, values="数量", names="状态",
                         color="状态",
                         color_discrete_map={"是": COLORS["ice"], "否": "#94a3b8", "不确定": "#e2e8f0"},
                         hole=0.45, template=T)
        fig_ice.update_traces(textinfo="percent+label")
        fig_ice.update_layout(margin=dict(t=20, b=20))
        st.plotly_chart(fig_ice, use_container_width=True)
        ice_yes = (fdf["含冰/薄荷"] == "是").sum()
        st.caption(f"明确含冰/薄荷产品 {ice_yes} 款（{ice_yes/len(fdf):.0%}），加上「不确定」项，冰感产品实际占比可能更高。")

    with col_b:
        st.markdown('<p class="section-title">口味复杂度分布</p>', unsafe_allow_html=True)
        comp = fdf["口味复杂度"].value_counts().reset_index()
        comp.columns = ["复杂度", "数量"]
        fig_comp = px.pie(comp, values="数量", names="复杂度",
                          color="复杂度",
                          color_discrete_map={
                              "单一口味":     "#94a3b8",
                              "双重复合":     COLORS["primary"],
                              "三重以上复合": COLORS["secondary"],
                          },
                          hole=0.45, template=T)
        fig_comp.update_traces(textinfo="percent+label")
        fig_comp.update_layout(margin=dict(t=20, b=20))
        st.plotly_chart(fig_comp, use_container_width=True)
        multi_pct = fdf["口味复杂度"].isin(["双重复合", "三重以上复合"]).sum() / len(fdf)
        st.caption(f"复合口味占比 {multi_pct:.0%}，加拿大消费者对多元素复合口味接受度较高。")

    st.markdown('<p class="section-title">🔥 口味分类 × 含冰/薄荷热力图</p>', unsafe_allow_html=True)
    cross_ice = pd.crosstab(fdf["分类"], fdf["含冰/薄荷"])
    fig_hi = px.imshow(cross_ice, text_auto=True, aspect="auto",
                       color_continuous_scale=[[0, "#fdecef"], [1, COLORS["primary"]]],
                       template=T)
    fig_hi.update_layout(xaxis_title="", yaxis_title="",
                         coloraxis_showscale=False, height=260, margin=dict(t=10, b=10))
    st.plotly_chart(fig_hi, use_container_width=True)
    st.caption("水果类中冰感产品数量最多，「水果+冰」是加拿大市场的核心口味组合；烟草口味基本不搭配冰感。")

    st.markdown('<p class="section-title">Top 15 口味详细成分标签</p>', unsafe_allow_html=True)
    fl_list = fl_counts.head(15).reset_index()
    fl_list.columns = ["口味名称", "出现次数"]
    cols2 = st.columns(2)
    for i, (_, row) in enumerate(fl_list.iterrows()):
        fname = row["口味名称"]
        tag_freq = Counter([t for tl in fdf[fdf["口味名称"] == fname]["口味标签列表"] for t in tl])
        tags_html = " ".join([f'<span class="tag-chip">{t}</span>' for t, _ in tag_freq.most_common()]) \
                    or '<span style="color:#9ca3af">无标签</span>'
        with cols2[i % 2]:
            st.markdown(
                f'<div class="flavor-row"><b>#{i+1} {fname}</b>（{row["出现次数"]}次）<br>{tags_html}</div>',
                unsafe_allow_html=True
            )


# ============================================================
# TAB 2  口味元素
# ============================================================
with tabs[2]:
    all_tags = [t for tl in fdf["口味标签列表"] for t in tl]
    tag_counts = Counter(all_tags)

    col_l, col_r = st.columns(2)
    with col_l:
        st.markdown('<p class="section-title">高频口味元素 Top 20</p>', unsafe_allow_html=True)
        top_tags_df = pd.DataFrame(tag_counts.most_common(20), columns=["口味元素", "出现次数"])
        top_tags_df = top_tags_df.sort_values("出现次数", ascending=True)
        fig = px.bar(top_tags_df, x="出现次数", y="口味元素", orientation="h",
                     text="出现次数",
                     color="出现次数",
                     color_continuous_scale=[[0, "#fbdde3"], [1, COLORS["primary"]]],
                     template=T)
        fig.update_traces(textposition="outside")
        fig.update_layout(coloraxis_showscale=False, height=560,
                          margin=dict(t=10, b=10), xaxis_title="", yaxis_title="",
                          yaxis={"categoryorder": "total ascending"})
        st.plotly_chart(fig, use_container_width=True)
        if tag_counts:
            top3 = [f"{t}（{c}）" for t, c in tag_counts.most_common(3)]
            st.caption(f"出现最高频的元素：{' / '.join(top3)}。")

    with col_r:
        st.markdown('<p class="section-title">各口味分类的高频元素</p>', unsafe_allow_html=True)
        cats_list = fdf["分类"].value_counts().index.tolist()
        for cat in cats_list:
            cdf = fdf[fdf["分类"] == cat]
            cat_tags_list = [t for tl in cdf["口味标签列表"] for t in tl]
            top6 = Counter(cat_tags_list).most_common(6)
            tags_html = " ".join([f'<span class="tag-chip">{t}（{c}）</span>' for t, c in top6]) \
                        or '<span style="color:#9ca3af">无标签</span>'
            st.markdown(
                f'<div class="flavor-row"><b>{cat}</b>（{len(cdf)}款）&nbsp;&nbsp;{tags_html}</div>',
                unsafe_allow_html=True
            )

    st.markdown("---")
    st.markdown('<p class="section-title">🔗 双元素组合频率（Top 12）</p>', unsafe_allow_html=True)
    combos = Counter()
    for tl in fdf["口味标签列表"]:
        uniq = list(set(tl))
        for ii in range(len(uniq)):
            for jj in range(ii + 1, len(uniq)):
                pair = tuple(sorted([uniq[ii], uniq[jj]]))
                combos[pair] += 1

    top_combos = combos.most_common(12)
    if top_combos:
        combo_df = pd.DataFrame(
            [(f"{a} + {b}", c) for (a, b), c in top_combos],
            columns=["组合", "出现次数"]
        ).sort_values("出现次数", ascending=True)
        fig_cb = px.bar(combo_df, x="出现次数", y="组合", orientation="h",
                        text="出现次数",
                        color="出现次数",
                        color_continuous_scale=[[0, "#fbdde3"], [1, COLORS["secondary"]]],
                        template=T)
        fig_cb.update_traces(textposition="outside")
        fig_cb.update_layout(coloraxis_showscale=False, height=420,
                             margin=dict(t=10, b=10),
                             yaxis={"categoryorder": "total ascending"})
        st.plotly_chart(fig_cb, use_container_width=True)
        top_combo_name = f"{top_combos[0][0][0]} + {top_combos[0][0][1]}"
        st.caption(f"最高频双元素组合：{top_combo_name}（{top_combos[0][1]}次）。")
    else:
        st.info("暂无足够数据生成双元素组合。")


# ============================================================
# TAB 3  品牌分析
# ============================================================
with tabs[3]:
    st.markdown("## 🏷️ 品牌维度分析")

    col_l, col_r = st.columns(2)
    with col_l:
        st.markdown('<p class="section-title">品牌出现频次 Top 12</p>', unsafe_allow_html=True)
        brand_cnt = fdf["品牌"].value_counts().head(12).reset_index()
        brand_cnt.columns = ["品牌", "出现次数"]
        brand_cnt = brand_cnt.sort_values("出现次数", ascending=True)
        fig_bc = px.bar(brand_cnt, x="出现次数", y="品牌", orientation="h",
                        text="出现次数",
                        color="出现次数",
                        color_continuous_scale=[[0, "#fbdde3"], [1, COLORS["primary"]]],
                        template=T)
        fig_bc.update_traces(textposition="outside")
        fig_bc.update_layout(coloraxis_showscale=False, height=480,
                              margin=dict(t=10, b=10), xaxis_title="", yaxis_title="",
                              yaxis={"categoryorder": "total ascending"})
        st.plotly_chart(fig_bc, use_container_width=True)
        top_brand = fdf["品牌"].value_counts().idxmax()
        top_brand_cnt = fdf["品牌"].value_counts().iloc[0]
        st.caption(f"{top_brand} 以 {top_brand_cnt} 次居首，是加拿大零售热销榜单中最常出现的品牌。")

    with col_r:
        st.markdown('<p class="section-title">本土代理/本土品牌占比</p>', unsafe_allow_html=True)
        local_cnt = fdf["是否本地代理/本土品牌"].value_counts().reset_index()
        local_cnt.columns = ["是否本地", "数量"]
        fig_local = px.pie(local_cnt, values="数量", names="是否本地",
                        color="是否本地",
                        color_discrete_map={"是": COLORS["primary"], "否": "#94a3b8"},
                        hole=0.45, template=T)
        fig_local.update_traces(textinfo="percent+label")
        fig_local.update_layout(margin=dict(t=20, b=20))
        st.plotly_chart(fig_local, use_container_width=True)
        local_pct = (fdf["是否本地代理/本土品牌"] == "是").sum() / len(fdf)
        st.caption(f"本土品牌/本地代理产品占比 {local_pct:.0%}，反映本土化程度极高。")

    st.markdown('<p class="section-title">网站 × 品牌出现频次矩阵</p>', unsafe_allow_html=True)
    top_brands_list = fdf["品牌"].value_counts().head(10).index.tolist()
    site_brand = pd.crosstab(fdf["网站名称"], fdf["品牌"])
    site_brand_top = site_brand[[c for c in top_brands_list if c in site_brand.columns]]
    fig_sb = px.imshow(site_brand_top, text_auto=True, aspect="auto",
                       color_continuous_scale=[[0, "#fdecef"], [1, COLORS["primary"]]],
                       template=T)
    fig_sb.update_layout(xaxis_title="品牌", yaxis_title="网站",
                          coloraxis_showscale=False, height=280, margin=dict(t=10, b=10))
    st.plotly_chart(fig_sb, use_container_width=True)
    st.caption("STLTH（本土）、Flavour Beast（本土）、Geek Bar（中国）三大头部品牌均在2个以上零售网站有布局，其中 Flavour Beast 铺货广度最高。")

    st.markdown('<p class="section-title">品牌代表性口味（可选择）</p>', unsafe_allow_html=True)
    brand_sel = st.selectbox("选择品牌", sorted(fdf["品牌"].unique()), key="brand_flavor_sel")
    bf = fdf[fdf["品牌"] == brand_sel]["口味名称"].value_counts().head(10).reset_index()
    bf.columns = ["口味名称", "出现次数"]
    if not bf.empty:
        bf = bf.sort_values("出现次数", ascending=True)
        fig_bf = px.bar(bf, x="出现次数", y="口味名称", orientation="h",
                        text="出现次数",
                        color_discrete_sequence=[COLORS["primary"]], template=T)
        fig_bf.update_traces(textposition="outside")
        fig_bf.update_layout(height=380, margin=dict(t=10, b=10),
                              yaxis={"categoryorder": "total ascending"})
        st.plotly_chart(fig_bf, use_container_width=True)

    col_cc1, col_cc2 = st.columns(2)
    with col_cc1:
        st.markdown('<p class="section-title">品牌来源国 × 产品类型</p>', unsafe_allow_html=True)
        country_type = fdf.groupby(["品牌来源国", "产品类型_显示"]).size().reset_index(name="数量")
        fig_ct = px.bar(country_type, x="品牌来源国", y="数量", color="产品类型_显示",
                        barmode="stack", template=T)
        fig_ct.update_layout(xaxis_title="", yaxis_title="产品数",
                              legend_title_text="", margin=dict(t=10, b=10))
        st.plotly_chart(fig_ct, use_container_width=True)
        cn_disp_share = fdf[fdf["品牌来源国"] == "中国"]["产品类型_显示"].str.contains("一次性").mean() if (fdf["品牌来源国"] == "中国").any() else 0
        ca_liquid_share = fdf[fdf["品牌来源国"] == "加拿大"]["产品类型_显示"].str.contains("烟油").mean() if (fdf["品牌来源国"] == "加拿大").any() else 0
        st.caption(f"热销调研榜单中：中国品牌 {cn_disp_share:.0%} 主要集中在一次性品类；加拿大本土品牌 {ca_liquid_share:.0%} 分布在烟油品类，两者呈明显的品类分工而非正面竞争。")

    with col_cc2:
        st.markdown('<p class="section-title">品牌来源国 × 口味分类偏好</p>', unsafe_allow_html=True)
        country_cat = fdf.groupby(["品牌来源国", "分类"]).size().reset_index(name="数量")
        fig_cc = px.bar(country_cat, x="品牌来源国", y="数量", color="分类",
                        barmode="stack", color_discrete_map=CAT_COLOR_MAP, template=T)
        fig_cc.update_layout(xaxis_title="", yaxis_title="产品数",
                              legend_title_text="分类", margin=dict(t=10, b=10))
        st.plotly_chart(fig_cc, use_container_width=True)
        st.caption("加拿大本土品牌覆盖水果、烟草、薄荷、甜点、饮料全品类；中国品牌口味结构高度集中于水果，尚无烟草/甜点产品。")

    st.markdown("---")
    st.markdown('<p class="section-title">🆚 一次性品类正面交锋：本土 vs 中国品牌</p>', unsafe_allow_html=True)
    st.markdown(
        '<div class="insight-box">中国品牌（以 Geek Bar 为主）与本土品牌在本次热销调研中唯一正面交叠的是<b>一次性电子烟</b>品类，'
        '以下仅对比一次性产品的价格、puffs口数与含冰占比。</div>',
        unsafe_allow_html=True
    )
    disp_only = fdf[fdf["产品类型_显示"].str.contains("一次性")]
    disp_cn_ca = disp_only[disp_only["品牌来源国"].isin(["中国", "加拿大"])]
    if not disp_cn_ca.empty:
        cmp_rows = []
        for origin in ["中国", "加拿大"]:
            sub = disp_cn_ca[disp_cn_ca["品牌来源国"] == origin]
            if sub.empty:
                continue
            cmp_rows.append({
                "来源国": origin,
                "SKU数": len(sub),
                "均价（CAD $）": sub["价格_数值"].mean(),
                "均价（≈CNY ¥）": sub["价格_数值"].mean() * EXCHANGE_RATE,
                "平均puffs口数": sub["puffs_数值"].mean(),
                "含冰占比": (sub["含冰/薄荷"] == "是").mean(),
                "水果口味占比": (sub["分类"] == "水果").mean(),
            })
        cmp_df = pd.DataFrame(cmp_rows)
        cols_cmp = st.columns(len(cmp_df))
        for col, (_, row) in zip(cols_cmp, cmp_df.iterrows()):
            col.markdown(
                f'<div class="metric-card" style="background:linear-gradient(135deg,{COUNTRY_COLOR_MAP.get(row["来源国"],"#94a3b8")},#1f2937);">'
                f'<div class="value" style="font-size:1.3rem">{row["来源国"]}</div>'
                f'<div class="label">一次性均价 ${row["均价（CAD $）"]:,.2f}（≈¥{row["均价（≈CNY ¥）"]:,.1f}）<br>'
                f'均puffs {row["平均puffs口数"]:,.0f}｜含冰 {row["含冰占比"]:.0%}｜水果口味 {row["水果口味占比"]:.0%}｜{int(row["SKU数"])}款</div></div>',
                unsafe_allow_html=True
            )
        st.markdown("<br>", unsafe_allow_html=True)
        cn_row = cmp_df[cmp_df["来源国"] == "中国"]
        ca_row = cmp_df[cmp_df["来源国"] == "加拿大"]
        if not cn_row.empty and not ca_row.empty:
            price_gap = (1 - cn_row["均价（CAD $）"].iloc[0] / ca_row["均价（CAD $）"].iloc[0])
            puffs_gap = (1 - cn_row["平均puffs口数"].iloc[0] / ca_row["平均puffs口数"].iloc[0])
            st.markdown(f"""
            <div class="insight-box">
            <b>📌 关键发现：</b>中国一次性产品均价比本土低约 <b>{price_gap:.0%}</b>，平均puffs口数也低约 <b>{puffs_gap:.0%}</b>，
            走的是「小容量、低价格、聚焦水果+冰」的打法；本土品牌则以更大容量（puffs）支撑更高定价，
            并覆盖烟草、薄荷、甜点等全口味谱系。两者本质是错位竞争，而非同维度对抗。
            </div>
            """, unsafe_allow_html=True)


# ============================================================
# TAB 4  品牌搜索热度（Google Trends）
# ============================================================
with tabs[4]:
    st.markdown("## 📈 五大热销一次性品牌 Google 搜索热度")
    st.markdown(
        '<div class="insight-box">本板块数据来源：Google Trends，聚焦加拿大市场，此前通过EC数据结合AI判断确认的五大热销一次性品牌——'
        '<b>STLTH、GEEK BAR、VUSE、Flavour Beast、Elf Bar</b>（初步热度排序如此）。'
        '烟油品牌因搜索量较少且关键词不纯，排名不准，未纳入本板块。</div>',
        unsafe_allow_html=True
    )

    brand_order = [b for b in ["STLTH", "GEEK BAR", "VUSE", "Flavour Beast", "Elf Bar"] if b in trends.columns]
    avg_row = st.columns(len(brand_order))
    for col, b in zip(avg_row, brand_order):
        avg_v = trends[b].mean()
        max_v = trends[b].max()
        col.markdown(
            f'<div class="metric-card" style="background:linear-gradient(135deg,{BRAND_TREND_COLOR_MAP.get(b,"#94a3b8")},#1f2937);">'
            f'<div class="value" style="font-size:1.3rem">{b}</div>'
            f'<div class="label">年均热度 {avg_v:.1f}｜峰值 {max_v:.0f}</div></div>',
            unsafe_allow_html=True
        )
    st.markdown("<br>", unsafe_allow_html=True)

    st.markdown('<p class="section-title">各品牌关联搜索词 Top 8</p>', unsafe_allow_html=True)
    sel_brand_rel = st.selectbox("选择品牌查看关联搜索词", brand_order, key="rel_brand_sel")
    rdf = rel_data[sel_brand_rel].sort_values("搜索热度", ascending=False).head(8)
    rdf_plot = rdf.sort_values("搜索热度", ascending=True)
    fig_rel = px.bar(rdf_plot, x="搜索热度", y="搜索词", orientation="h",
                    text="搜索热度", color_discrete_sequence=[BRAND_TREND_COLOR_MAP.get(sel_brand_rel, COLORS["primary"])],
                    template=T)
    fig_rel.update_traces(textposition="outside")
    fig_rel.update_layout(height=340, margin=dict(t=10, b=10),
                         xaxis_title="", yaxis_title="",
                         yaxis={"categoryorder": "total ascending"})
    st.plotly_chart(fig_rel, use_container_width=True)
    st.caption(f"「{sel_brand_rel}」的最热关联搜索词多为品牌名+品类通用词组合，反映消费者搜索路径以品牌认知驱动为主。")

    st.markdown("---")
    st.markdown('<p class="section-title">五品牌关联搜索词增长率对比（Top 5，按热度）</p>', unsafe_allow_html=True)
    growth_rows = []
    for b in brand_order:
        top5 = rel_data[b].sort_values("搜索热度", ascending=False).head(5)
        for _, r in top5.iterrows():
            growth_rows.append({"品牌": b, "搜索词": r["搜索词"], "增长率": r["增长率"]})
    growth_df = pd.DataFrame(growth_rows)
    if not growth_df.empty:
        fig_gr = px.box(growth_df, x="品牌", y="增长率", color="品牌",
                        color_discrete_map=BRAND_TREND_COLOR_MAP, points="all", template=T)
        fig_gr.update_layout(showlegend=False, xaxis_title="", yaxis_title="搜索词增长率",
                             margin=dict(t=10, b=10))
        st.plotly_chart(fig_gr, use_container_width=True)
        st.caption("正值代表该搜索词热度仍在上升，负值代表热度回落；可用于判断品牌当前搜索声量的动能方向。")


# ============================================================
# TAB 5  产品规格
# ============================================================
with tabs[5]:
    st.markdown("## 💉 产品规格分析")

    col_a, col_b = st.columns(2)
    with col_a:
        st.markdown('<p class="section-title">尼古丁浓度分布（mg）</p>', unsafe_allow_html=True)
        nic_flat = [n for nl in fdf["尼古丁档位列表"] for n in nl]
        if nic_flat:
            nic_df = pd.DataFrame(Counter(nic_flat).items(), columns=["浓度(mg)", "出现次数"])
            nic_df = nic_df.sort_values("浓度(mg)")
            fig_nic = px.bar(nic_df, x="浓度(mg)", y="出现次数",
                             text="出现次数",
                             color="出现次数",
                             color_continuous_scale=[[0, "#fbdde3"], [1, COLORS["primary"]]],
                             template=T)
            fig_nic.update_traces(textposition="outside")
            fig_nic.update_layout(coloraxis_showscale=False,
                                   margin=dict(t=10, b=10),
                                   xaxis_title="尼古丁浓度(mg)", yaxis_title="出现次数")
            st.plotly_chart(fig_nic, use_container_width=True)
            top_nic = Counter(nic_flat).most_common(1)[0]
            st.caption(f"{top_nic[0]}mg 出现次数最多（{top_nic[1]}次）；加拿大联邦法规规定尼古丁浓度上限为20mg/mL，市场产品普遍在合规范围内提供多档浓度选择。")

        bold_cnt = fdf["尼古丁浓度mg"].astype(str).str.contains("bold", case=False, na=False).sum()
        if bold_cnt:
            st.markdown(f"""
            <div class="insight-box">
            <b>💡 命名提示：「Bold 35 / Bold 50」≠ 更高尼古丁浓度</b><br>
            数据中有 <b>{bold_cnt}</b> 款烟油（Lemon Drop、Suavae、KAPOW 等品牌）在浓度档位中标注了"Bold 50" 字样。
            这是品牌对<b>口感浓烈度</b>的营销分级命名，并非实际尼古丁浓度——Bold 35 与 Bold 50 实测均为
            <b>20mg/mL（2%）</b>，与该产品线的常规最高档位一致。Bold 35 / Bold 50它们是独特的混合尼古丁产品 ——由尼古丁盐和游离碱尼古丁制成 ——经过特殊配制，可提供更刺激、更辛辣的击喉感，类似于高尼古丁含量的烟油，同时仍保持在联邦规定的 20mg/ml 尼古丁上限之内。上方图表已按实际浓度（12mg/20mg等）统计，
            未将 "Bold" 后的数字计入尼古丁浓度分布，避免高估市场浓度水平或误判超出联邦20mg/mL上限。
            </div>
            """, unsafe_allow_html=True)

    with col_b:
        st.markdown('<p class="section-title">尼古丁浓度 × 产品类型分布</p>', unsafe_allow_html=True)
        nic_type_cross = []
        for _, row in fdf.iterrows():
            for n in row["尼古丁档位列表"]:
                nic_type_cross.append({"产品类型": row["产品类型_显示"], "尼古丁浓度(mg)": n})
        ntc_df = pd.DataFrame(nic_type_cross)
        if not ntc_df.empty:
            ntc_agg = ntc_df.groupby(["产品类型", "尼古丁浓度(mg)"]).size().reset_index(name="出现次数")
            fig_ntc = px.bar(ntc_agg, x="尼古丁浓度(mg)", y="出现次数", color="产品类型",
                             barmode="group",
                             template=T)
            fig_ntc.update_layout(xaxis_title="尼古丁浓度(mg)", yaxis_title="出现次数",
                                   legend_title_text="", margin=dict(t=10, b=10))
            st.plotly_chart(fig_ntc, use_container_width=True)
            st.caption("烟油品类提供从0mg（无尼古丁）到20mg的多档选择，一次性设备则多集中在较高浓度档位。")

    st.markdown('<p class="section-title">一次性电子烟 Puffs 口数分布</p>', unsafe_allow_html=True)
    disp_df = fdf[fdf["puffs_数值"].notna()].copy()
    if not disp_df.empty:
        puffs_cnt = disp_df["puffs_数值"].value_counts().reset_index()
        puffs_cnt.columns = ["puffs口数", "产品数"]
        puffs_cnt = puffs_cnt.sort_values("puffs口数")
        puffs_cnt["puffs口数_标签"] = puffs_cnt["puffs口数"].apply(lambda x: f"{int(x):,}")
        fig_pf = px.bar(puffs_cnt, x="puffs口数_标签", y="产品数",
                        text="产品数",
                        color="产品数",
                        color_continuous_scale=[[0, "#fbdde3"], [1, COLORS["primary"]]],
                        template=T)
        fig_pf.update_traces(textposition="outside")
        fig_pf.update_layout(coloraxis_showscale=False,
                              margin=dict(t=10, b=10),
                              xaxis_title="puffs 口数", yaxis_title="产品数")
        st.plotly_chart(fig_pf, use_container_width=True)
        top_puffs = puffs_cnt.sort_values("产品数", ascending=False).iloc[0]
        st.caption(f"{int(top_puffs['puffs口数']):,} puffs 是市场最主流规格之一（{int(top_puffs['产品数'])}款）。")
    else:
        st.info("暂无puffs口数数据。")

    st.markdown('<p class="section-title">含冰/薄荷 × 含烟草交叉分布</p>', unsafe_allow_html=True)
    cross_tab = pd.crosstab(fdf["含冰/薄荷"], fdf["含烟草"])
    fig_dn = px.imshow(cross_tab, text_auto=True, aspect="auto",
                       color_continuous_scale=[[0, "#fdecef"], [1, COLORS["primary"]]],
                       template=T)
    fig_dn.update_layout(xaxis_title="含烟草", yaxis_title="含冰/薄荷",
                          coloraxis_showscale=False, height=260, margin=dict(t=10, b=10))
    st.plotly_chart(fig_dn, use_container_width=True)
    st.caption("含烟草产品基本不搭配冰感，符合传统烟草口感偏好；非烟草产品中冰感占比明显更高。")


# ============================================================
# TAB 6  价格分析
# ============================================================
with tabs[6]:
    st.markdown("## 💰 价格分析（加元 CAD，约1 CAD ≈ 4.8 CNY，仅供参考）")

    price_df = fdf.dropna(subset=["价格_数值"])

    if price_df.empty:
        st.info("暂无价格数据。")
    else:
        dev_types = price_df["产品类型_显示"].unique()
        price_cols = st.columns(len(dev_types))
        for col, dev in zip(price_cols, dev_types):
            sub = price_df[price_df["产品类型_显示"] == dev]["价格_数值"]
            if not sub.empty:
                mean_val = sub.mean()
                min_val = sub.min()
                max_val = sub.max()
                cny_mean = mean_val * EXCHANGE_RATE
                col.markdown(
                    f'<div class="metric-card"><div class="value">${mean_val:,.2f}</div>'
                    f'<div class="label">{dev} 均价<br>（${min_val:,.2f}—${max_val:,.2f}）<br>≈¥{cny_mean:,.1f}</div></div>',
                    unsafe_allow_html=True
                )
        st.markdown("<br>", unsafe_allow_html=True)

        col_l, col_r = st.columns(2)
        with col_l:
            st.markdown('<p class="section-title">各产品类型价格分布</p>', unsafe_allow_html=True)
            fig_pb = px.box(price_df, x="产品类型_显示", y="价格_数值",
                            color="产品类型_显示",
                            points="all", template=T)
            fig_pb.update_layout(showlegend=False, xaxis_title="",
                                  yaxis_title="价格（CAD $）", margin=dict(t=10, b=10))
            st.plotly_chart(fig_pb, use_container_width=True)
            disp_avg = price_df[price_df["产品类型_显示"].str.contains("一次性")]["价格_数值"].mean()
            liq_avg = price_df[price_df["产品类型_显示"].str.contains("烟油")]["价格_数值"].mean()
            st.caption(f"一次性均价 ${disp_avg:,.2f}（≈¥{disp_avg*EXCHANGE_RATE:,.1f}），烟油均价 ${liq_avg:,.2f}（≈¥{liq_avg*EXCHANGE_RATE:,.1f}）。")

        with col_r:
            st.markdown('<p class="section-title">各品牌来源国均价对比</p>', unsafe_allow_html=True)
            cp = price_df.groupby("品牌来源国")["价格_数值"].mean().reset_index()
            cp = cp.sort_values("价格_数值", ascending=False)
            cp["display"] = cp["价格_数值"].apply(lambda x: f"${x:,.2f} (¥{x*EXCHANGE_RATE:,.1f})")
            fig_cp = px.bar(cp, x="品牌来源国", y="价格_数值",
                            text="display",
                            color="品牌来源国",
                            color_discrete_map=COUNTRY_COLOR_MAP,
                            template=T)
            fig_cp.update_traces(texttemplate="%{text}", textposition="outside")
            fig_cp.update_layout(xaxis_title="", yaxis_title="均价（CAD $）",
                                  showlegend=False, margin=dict(t=10, b=10))
            st.plotly_chart(fig_cp, use_container_width=True)
            top_cp = cp.iloc[0]
            st.caption(f"{top_cp['品牌来源国']}品牌均价最高（${top_cp['价格_数值']:,.2f}）。")

        st.markdown('<p class="section-title">各网站均价对比</p>', unsafe_allow_html=True)
        site_price = price_df.groupby("网站名称")["价格_数值"].mean().reset_index()
        site_price = site_price.sort_values("价格_数值", ascending=True)
        site_price["display"] = site_price["价格_数值"].apply(lambda x: f"${x:,.2f} (¥{x*EXCHANGE_RATE:,.1f})")
        fig_sp = px.bar(site_price, x="价格_数值", y="网站名称", orientation="h",
                        text="display",
                        color="价格_数值",
                        color_continuous_scale=[[0, "#fbdde3"], [1, COLORS["primary"]]],
                        template=T)
        fig_sp.update_traces(texttemplate="%{text}", textposition="outside")
        fig_sp.update_layout(coloraxis_showscale=False,
                              xaxis_title="均价（CAD $）", yaxis_title="",
                              margin=dict(t=10, b=10),
                              yaxis={"categoryorder": "total ascending"})
        st.plotly_chart(fig_sp, use_container_width=True)
        st.caption("不同渠道定价存在差异，可结合各网站定位（折扣型 vs 精品型）综合判断。")


# ============================================================
# TAB 7  省级法规
# ============================================================
with tabs[7]:
    st.markdown("## ⚖️ 联邦与省级监管框架")

    st.markdown('<p class="section-title">联邦监管框架（《烟草与电子烟产品法》TVPA 及配套法规）</p>', unsafe_allow_html=True)
    federal_regs = [
        ("尼古丁浓度上限", "最高为20mg/mL，该限制自2021年实施，目前仍然有效，没有放宽。"),
        ("标签与包装", "须标注健康警示语、儿童安全包装、尼古丁浓度（mg/mL）及完整成分披露；口味成分仅可标注为\u201cflavour／arôme\u201d，不得标明具体口味名称。"),
        ("广告与促销", "禁止面向青少年的生活方式营销、赞助式推广、社交媒体等。"),
        ("销售报告义务", "制造商/进口商须按规定格式向加拿大卫生部提交销售及成分信息报告（Vaping Products Reporting Regulations）。"),
        ("违规处罚（2026年1月30日起生效）", "向未成年人销售：罚款由500加元提升至2,000加元；含违禁添加剂：2,000加元；标签/报告违规：1,000–3,000加元不等。"),
        ("全国性口味禁令", "截至2026年7月，联邦层面尚未正式实施全国统一的口味限制（拟限定为烟草/薄荷/薄荷醇），相关法规仍处于拟议阶段，预计2026年冬季/春季就此启动《加拿大公报》第一部分公众意见征询。"),
    ]
    for topic, detail in federal_regs:
        st.markdown(f'<div class="reg-card"><b>{topic}</b><br>{detail}</div>', unsafe_allow_html=True)

    st.markdown("---")
    st.markdown('<p class="section-title">各省/属地口味限制现状分类（截至2026年6月）</p>', unsafe_allow_html=True)

    province_tiers = {
        "全面口味禁令（仅烟草/无香型）": {
            "cls": "reg-card-ban", "icon": "🚫",
            "items": [
                ("魁北克 Quebec", "全省禁止销售除烟草及无香型外的所有口味（含尼古丁及非尼古丁产品），且禁止线上销售电子烟。"),
                ("新斯科舍 Nova Scotia", "全省口味禁令，仅可销售无香型及烟草口味烟油；2026年4月起加入全国统一消费税征收体系。"),
                ("新不伦瑞克 New Brunswick", "仅允许烟草口味或无香型产品销售。"),
                ("纽芬兰与拉布拉多", "仅允许烟草口味。"),
                ("西北属地", "口味限制，仅允许烟草口味。"),
                ("努纳武特 Nunavut", "口味限制，仅允许烟草口味。"),
            ],
        },
        "风味产品限专卖店/持牌渠道销售": {
            "cls": "reg-card-restrict", "icon": "🏪",
            "items": [
                ("安大略 Ontario", "风味产品仅限成人专营电子烟店销售，便利店/加油站等普通零售渠道不可售卖。"),
                ("不列颠哥伦比亚 BC", "允许风味产品，但仅限持牌专营电子烟店销售。"),
                ("萨斯喀彻温 Saskatchewan", "要求便利店不得销售风味电子烟，风味产品仅限专营店销售，遵循联邦统一规则。"),
                ("爱德华王子岛 PEI", "口味限制，最低购买年龄21岁（全国最高）。"),
            ],
        },
        "暂无专门省级口味限制": {
            "cls": "reg-card-open", "icon": "✅",
            "items": [
                ("阿尔伯塔 Alberta", "暂无省级口味限制，零售渠道（含便利店、线上）相对开放。"),
                ("曼尼托巴 Manitoba", "暂无专门口味禁令，按通用电子烟/烟草立法管理。"),
            ],
        },
    }

    tier_counts = {k: len(v["items"]) for k, v in province_tiers.items()}
    tier_df = pd.DataFrame(list(tier_counts.items()), columns=["监管强度", "省/属地数量"])
    fig_tier = px.bar(tier_df, x="监管强度", y="省/属地数量", text="省/属地数量",
                      color="监管强度",
                      color_discrete_map={
                          "全面口味禁令（仅烟草/无香型）": "#ef4444",
                          "风味产品限专卖店/持牌渠道销售": "#d97706",
                          "暂无专门省级口味限制": "#10b981",
                      },
                      template=T)
    fig_tier.update_traces(textposition="outside")
    fig_tier.update_layout(showlegend=False, xaxis_title="", yaxis_title="省/属地数量",
                            margin=dict(t=10, b=10), height=320)
    st.plotly_chart(fig_tier, use_container_width=True)
    st.caption("加拿大13个省/属地中，6个已全面禁售风味产品，4个采取专卖店/年龄等限制性措施，仅2个暂无专门省级口味限制——省际合规差异是加拿大市场进入的核心挑战之一。")

    for tier_name, tier_info in province_tiers.items():
        st.markdown(f'<p class="section-title">{tier_info["icon"]} {tier_name}</p>', unsafe_allow_html=True)
        for prov, detail in tier_info["items"]:
            st.markdown(
                f'<div class="reg-card {tier_info["cls"]}"><b>{prov}</b><br>{detail}</div>',
                unsafe_allow_html=True
            )

    st.markdown("""
    <div class="warning-box">
    <b>💡 合规提示：</b>本零售数据采集自全国性电商/零售网站的热销榜单，未按省份拆分口味结构。
    实际面向魁北克、新斯科舍等全面禁味省份的经销策略，需在SKU层面单独规划烟草/无香型产品线；
    面向安大略、BC等持牌专卖店渠道，则可保留完整风味产品线，但需通过合规渠道分销。
    </div>
    """, unsafe_allow_html=True)


# ============================================================
# TAB 8  总结洞察
# ============================================================
with tabs[8]:
    st.markdown("## 📝 市场总结与关键洞察")

    top_flavors_list = fdf["口味名称"].value_counts().head(3).index.tolist()
    top_tags_3 = [f"{t}（{c}）" for t, c in Counter(all_tags).most_common(3)]
    ice_pct_total = (fdf["含冰/薄荷"] == "是").sum() / len(fdf)
    local_pct_total = (fdf["是否本地代理/本土品牌"] == "是").sum() / len(fdf)
    multi_pct_total = fdf["口味复杂度"].isin(["双重复合", "三重以上复合"]).sum() / len(fdf)
    fruit_pct = (fdf["分类"] == "水果").sum() / len(fdf) if "水果" in fdf["分类"].values else 0

    # ---- 深度交叉指标：本土 vs 中国品牌，一次性品类正面对比 ----
    _disp = fdf[fdf["产品类型_显示"].str.contains("一次性")]
    _cn_disp = _disp[_disp["品牌来源国"] == "中国"]
    _ca_disp = _disp[_disp["品牌来源国"] == "加拿大"]
    cn_disp_share_of_disp = len(_cn_disp) / len(_disp) if len(_disp) else 0
    cn_share_of_china = (fdf[fdf["品牌来源国"] == "中国"]["产品类型_显示"].str.contains("一次性").mean()
                          if (fdf["品牌来源国"] == "中国").any() else 0)
    ca_liquid_share = (fdf[fdf["品牌来源国"] == "加拿大"]["产品类型_显示"].str.contains("烟油").mean()
                       if (fdf["品牌来源国"] == "加拿大").any() else 0)
    cn_price_avg = _cn_disp["价格_数值"].mean() if not _cn_disp.empty else None
    ca_price_avg = _ca_disp["价格_数值"].mean() if not _ca_disp.empty else None
    cn_puffs_avg = _cn_disp["puffs_数值"].mean() if not _cn_disp.empty else None
    ca_puffs_avg = _ca_disp["puffs_数值"].mean() if not _ca_disp.empty else None
    price_gap_pct = (1 - cn_price_avg / ca_price_avg) if (cn_price_avg and ca_price_avg) else None
    puffs_gap_pct = (1 - cn_puffs_avg / ca_puffs_avg) if (cn_puffs_avg and ca_puffs_avg) else None
    cn_ice_pct = (_cn_disp["含冰/薄荷"] == "是").mean() if not _cn_disp.empty else 0

    st.markdown('<div class="danger-card">', unsafe_allow_html=True)
    st.markdown("### ⚖️ 1. 省际合规是加拿大市场进入的核心挑战")
    st.markdown("- 联邦层面尚无全国统一口味禁令，仍处拟议阶段（预计2026年冬/春启动公众意见征询）。")
    st.markdown("- 但**6个省/属地已全面禁售风味产品**（魁北克、新斯科舍、新不伦瑞克、纽芬兰与拉布拉多、西北属地、努纳武特），仅烟草/无香型可售。")
    st.markdown("- 安大略、BC、萨斯喀彻温则要求风味产品**仅限持牌专营电子烟店销售**，便利店/加油站渠道不可售卖。")
    st.markdown("- 建议按省份进行不同的渠道策略，而非全国统一铺货；本零售数据为全国汇总，不代表各省实际货架结构。")
    st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="summary-card">', unsafe_allow_html=True)
    st.markdown("### 🍓 2. 水果+冰是绝对主流")
    st.markdown(f"- 水果口味占比 **{fruit_pct:.0%}**，是市场绝对主流，其次是薄荷与烟草。")
    st.markdown(f"- 全市场最热门口味：**{' / '.join(top_flavors_list)}**。")
    st.markdown(f"- 最高频口味元素：**{' / '.join(top_tags_3)}**。")
    st.markdown(f"- 明确含冰/薄荷产品占比 **{ice_pct_total:.0%}**，「水果+ice」组合是加拿大市场的必备配置。")
    st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="summary-card">', unsafe_allow_html=True)
    st.markdown("### 📈 3. 一次性品牌中：STLTH领跑搜索热度，与货架铺货率基本吻合")
    st.markdown("- Google Trends 初步排序：**STLTH → GEEK BAR → VUSE → Flavour Beast → Elf Bar**。")
    st.markdown("- STLTH（本土一次性）、Flavour Beast（本土烟油为主）、Geek Bar（中国一次性）也是零售热销榜单中出现频次最高的三大品牌，搜索热度与货架铺货率基本吻合。")
    st.markdown("- VUSE 在零售热销榜单中记录很少（仅见 VUSE GO 一次性产品），搜索热度与实际SKU铺货率存在一定错位，可能反映其更多依赖烟店、便利店等本次未覆盖的线下渠道。")
    st.markdown("- 烟油品牌因搜索词与「vape」等通用词混杂，热度排名参考价值有限，故本次未展示烟油品牌热度榜。")
    st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="summary-card">', unsafe_allow_html=True)
    st.markdown("### 💉 4. 复合口味与20mg浓度上限内的多档配置")
    st.markdown(f"- 复合口味（双重+三重以上）占比 **{multi_pct_total:.0%}**，市场对层次丰富的口感组合接受度较高。")
    st.markdown("- 联邦法规规定尼古丁浓度上限为20mg/mL，本土、中国、美国品牌的一次性产品均在该上限内提供高浓度配置，合规执行较为一致；烟油品类则普遍提供0mg（无尼古丁）到18mg的多档可选。")
    st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="warning-card">', unsafe_allow_html=True)
    st.markdown("### 💰 5. 重税负下的成熟市场，增长趋于稳定")
    st.markdown("- 电子烟需缴纳超50%消费税，税负与传统卷烟相当；2026年预估成年活跃用户超200万人，市场规模约14亿美元。")
    st.markdown("- 在现有用户群支撑下保持约10%的相对稳定增长，市场已进入相对成熟阶段，增量空间更多来自品类升级与省级渠道渗透，而非用户基数的爆发式增长。")
    st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="action-box">', unsafe_allow_html=True)
    st.markdown("### 📢 6. 产品与市场进入建议")
    st.markdown("- **口味优先级**：以水果+冰感组合为核心，搭配薄荷/烟草作为合规省份（魁北克等）的必备补充线。")
    st.markdown("- **渠道分层**：全面禁味省份仅铺烟草/无香型产品；持牌专卖店省份（安大略/BC/萨省）保留完整风味产品线；阿尔伯塔/曼尼托巴等开放省份可优先试点新品。")
    st.markdown("- **烟油品类切入路径**：该品类近乎被本土品牌垄断，建议优先考虑与 STLTH、Flavour Beast 等本土头部品牌开展 ODM/OEM 或联名合作，而非直接以自有品牌正面抢占货架。")
    st.markdown("- **政策监测**：联邦全国性口味禁令拟议进程（预计2026年冬/春启动意见征询）需持续跟踪，一旦落地将重塑当前品类结构。")
    st.markdown('</div>', unsafe_allow_html=True)
