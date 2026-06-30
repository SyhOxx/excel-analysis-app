import streamlit as st
import pandas as pd
from datetime import datetime, date
from collections import Counter
from io import BytesIO
from pptx import Presentation
from pptx.util import Inches
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.util import Pt
import warnings
warnings.filterwarnings("ignore")

try:
    import matplotlib
    matplotlib.use('Agg')
    import matplotlib.pyplot as plt
    plt.rcParams["font.family"] = ["SimHei", "WenQuanYi Micro Hei", "Heiti TC", "DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False
    matplotlib_available = True
except ImportError:
    matplotlib_available = False

st.set_page_config(page_title="Excel问题数据分析PPT生成工具", layout="wide")

st.title("📊 问题数据Excel分析 & 自动图文PPT生成器")
st.divider()

# ===================== 侧边栏配置区域 =====================
with st.sidebar:
    st.header("⚙️ 基础配置")
    # 自定义Excel字段名称
    col_date = st.text_input("日期列名称", value="日期")
    col_product = st.text_input("产品名称列", value="产品型号")
    col_issue = st.text_input("问题类型列", value="异常归类")
    col_desc = st.text_input("问题描述列", value="备注")
    st.divider()
    st.info("Excel必填字段：日期、产品型号、异常归类、备注")

# ===================== 1. 上传Excel =====================
upload_file = st.file_uploader("上传问题记录Excel文件(.xlsx)", type=["xlsx"])
df_raw = None
if upload_file:
    try:
        df_raw = pd.read_excel(upload_file)
        st.success("✅ 文件读取成功！")
        st.subheader("原始数据预览")
        st.dataframe(df_raw, use_container_width=True)
    except Exception as e:
        st.error(f"读取文件失败：{str(e)}")

# 无文件直接终止后续逻辑
if df_raw is None:
    st.stop()

# 检查必需字段是否存在
required_cols = [col_date, col_product, col_issue, col_desc]
missing_cols = [col for col in required_cols if col not in df_raw.columns]

if missing_cols:
    st.error(f"❌ Excel文件中缺少以下必需字段：{', '.join(missing_cols)}")
    st.warning("请检查Excel文件列名，或在左侧边栏修改字段名称配置")
    st.subheader("当前Excel文件包含的列：")
    st.write(df_raw.columns.tolist())
    st.stop()

# ===================== 2. 日期筛选模块 =====================
st.subheader("📅 按日期筛选数据")
# 转换日期列
df_raw[col_date] = pd.to_datetime(df_raw[col_date], errors="coerce")
df_valid_date = df_raw.dropna(subset=[col_date])
min_dt = df_valid_date[col_date].min().date()
max_dt = df_valid_date[col_date].max().date()

# 日期选择器
start_date, end_date = st.date_input(
    "选择统计时间范围",
    value=(min_dt, max_dt),
    min_value=min_dt,
    max_value=max_dt
)

# 筛选数据
mask = (df_valid_date[col_date].dt.date >= start_date) & (df_valid_date[col_date].dt.date <= end_date)
df_filter = df_valid_date[mask].copy()
st.info(f"筛选后数据总量：{len(df_filter)} 条问题记录")
st.dataframe(df_filter, use_container_width=True)

if len(df_filter) == 0:
    st.warning("当前时间段无数据，无法生成分析图表与PPT")
    st.stop()

# ===================== 3. 数据统计分析 =====================
st.divider()
st.subheader("📈 筛选区间数据统计分析")

# 基础指标
total_count = len(df_filter)
product_list = df_filter[col_product].unique()
product_cnt = len(product_list)
issue_list = df_filter[col_issue].unique()
issue_type_cnt = len(issue_list)

col1, col2, col3 = st.columns(3)
col1.metric("总问题条数", total_count)
col2.metric("涉及产品数量", product_cnt)
col3.metric("问题类型总数", issue_type_cnt)

# 3.1 同问题重复发生统计
df_filter[col_issue] = df_filter[col_issue].astype(str)
df_filter.loc[df_filter[col_issue] == 'nan', col_issue] = '未知类型'
df_issue_stat = df_filter.groupby(col_issue).size().reset_index(name='发生次数')
df_issue_stat.columns = ['问题类型', '发生次数']
df_issue_stat = df_issue_stat[df_issue_stat['问题类型'] != '未知类型']
df_issue_stat = df_issue_stat.sort_values('发生次数', ascending=False)

# 3.2 各产品问题统计
df_filter[col_product] = df_filter[col_product].astype(str)
df_filter.loc[df_filter[col_product] == 'nan', col_product] = '未知产品'
df_prod_stat = df_filter.groupby(col_product).size().reset_index(name='问题数量')
df_prod_stat.columns = ['产品名称', '问题数量']
df_prod_stat = df_prod_stat[df_prod_stat['产品名称'] != '未知产品']
df_prod_stat = df_prod_stat.sort_values('问题数量', ascending=False)

# 展示统计表
c1, c2 = st.columns(2)
with c1:
    st.subheader("各问题发生频次（重复问题排序）")
    st.dataframe(df_issue_stat, use_container_width=True)
with c2:
    st.subheader("各产品问题数量排名")
    st.dataframe(df_prod_stat, use_container_width=True)

# ===================== 4. 生成分析图表（存入内存） =====================
buf1 = None
buf2 = None

if matplotlib_available:
    buf1 = BytesIO()
    fig1, ax1 = plt.subplots(figsize=(8, 6))
    issue_labels = [str(x) for x in df_issue_stat["问题类型"].values]
    issue_counts = [int(x) for x in df_issue_stat["发生次数"].values]
    wedges, texts, autotexts = ax1.pie(issue_counts, labels=issue_labels, 
                                       autopct="%1.1f%%", startangle=90, textprops={'fontsize': 8})
    ax1.set_title("时间段内各类问题占比分布", fontsize=12)
    plt.tight_layout()
    fig1.savefig(buf1, format="png", dpi=300, bbox_inches="tight")
    buf1.seek(0)
    plt.close(fig1)

    buf2 = BytesIO()
    fig2, ax2 = plt.subplots(figsize=(10, 5))
    colors = ["#2E86AB", "#4CA1AF", "#00BFA5", "#FFC107", "#FF5722", "#E91E63", "#9C27B0", "#3F51B5"]
    prod_names = [str(x) for x in df_prod_stat["产品名称"].values]
    prod_counts = [int(x) for x in df_prod_stat["问题数量"].values]
    bar_colors = [colors[i % len(colors)] for i in range(len(prod_names))]
    ax2.bar(prod_names, prod_counts, color=bar_colors)
    ax2.set_title("各产品问题发生数量排行", fontsize=12)
    ax2.set_xlabel("产品名称", fontsize=10)
    ax2.set_ylabel("问题数量", fontsize=10)
    ax2.tick_params(axis="x", rotation=45, labelsize=8)
    ax2.tick_params(axis="y", labelsize=10)
    for i, v in enumerate(prod_counts):
        ax2.text(i, v, str(v), ha='center', va='bottom', fontsize=8)
    plt.tight_layout()
    fig2.savefig(buf2, format="png", dpi=300, bbox_inches="tight")
    buf2.seek(0)
    plt.close(fig2)

    st.image(buf1, caption="问题类型占比饼图", width=600)
    st.image(buf2, caption="产品问题数量柱状图", width=800)
else:
    st.subheader("问题类型占比")
    st.bar_chart(df_issue_stat.set_index("问题类型")["发生次数"])
    st.subheader("各产品问题数量")
    st.bar_chart(df_prod_stat.set_index("产品名称")["问题数量"])
    st.warning("⚠️ matplotlib未安装，PPT中将无法生成图表。请运行 `pip install matplotlib` 安装")

# ===================== 5. 自动生成图文PPT核心函数 =====================
def add_textbox(slide, left, top, width, height, text, font_size=12, bold=False, color=None):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    p = tf.add_paragraph()
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    if color:
        p.font.color.rgb = RGBColor(*color)
    return tf

def create_ppt(df_filter, df_issue_stat, df_prod_stat, buf1, buf2, s_date, e_date):
    prs = Presentation()
    
    # 幻灯片1：封面
    slide1 = prs.slides.add_slide(prs.slide_layouts[0])
    title = slide1.shapes.title
    subtitle = slide1.placeholders[1]
    title.text = "产品问题数据分析报告"
    subtitle.text = f"统计周期：{s_date} ~ {e_date}\n自动生成Excel数据分析PPT"

    # 幻灯片2：数据总览（扩充内容）
    slide2 = prs.slides.add_slide(prs.slide_layouts[1])
    slide2.shapes.title.text = "数据整体概况"
    content = slide2.placeholders[1]
    total_count = len(df_filter)
    product_cnt = len(df_prod_stat)
    issue_type_cnt = len(df_issue_stat)
    avg_issues_per_product = total_count / product_cnt if product_cnt > 0 else 0
    top_issue = df_issue_stat.iloc[0]['问题类型'] if len(df_issue_stat) > 0 else "无"
    top_issue_count = df_issue_stat.iloc[0]['发生次数'] if len(df_issue_stat) > 0 else 0
    
    content.text = f"""【统计周期】{s_date} 至 {e_date}

【核心指标】
• 总问题记录条数：{total_count} 条
• 涉及产品数量：{product_cnt} 个
• 问题类型总数：{issue_type_cnt} 类
• 平均每产品问题数：{avg_issues_per_product:.1f} 条
• 最高频问题类型：{top_issue}（{top_issue_count}次）"""

    # 幻灯片3：问题类型统计表格
    slide3 = prs.slides.add_slide(prs.slide_layouts[1])
    slide3.shapes.title.text = "各类问题发生频次统计"
    content3 = slide3.placeholders[1]
    text_str = "排名 | 问题类型 | 发生次数 | 占比\n" + "-"*40 + "\n"
    total = df_issue_stat["发生次数"].sum()
    for idx, row in df_issue_stat.iterrows():
        rank = idx + 1
        percentage = (row['发生次数'] / total * 100) if total > 0 else 0
        text_str += f"{rank:2d} | {row['问题类型']} | {row['发生次数']:3d}次 | {percentage:.1f}%\n"
    content3.text = text_str

    # 幻灯片4：问题占比饼图（插入图片）
    if buf1 is not None:
        slide4 = prs.slides.add_slide(prs.slide_layouts[5])
        title4 = slide4.shapes.title
        title4.text = "问题类型占比分布图"
        slide4.shapes.add_picture(buf1, left=Inches(0.5), top=Inches(1.2), width=Inches(9))
    else:
        slide4 = prs.slides.add_slide(prs.slide_layouts[1])
        slide4.shapes.title.text = "问题类型占比分布"
        content4 = slide4.placeholders[1]
        text_str4 = "问题类型 | 发生次数 | 占比\n" + "-"*40 + "\n"
        for idx, row in df_issue_stat.iterrows():
            percentage = (row['发生次数'] / total * 100) if total > 0 else 0
            text_str4 += f"{row['问题类型']} | {row['发生次数']:3d}次 | {percentage:.1f}%\n"
        content4.text = text_str4

    # 幻灯片5：产品问题数量排名表格
    slide5 = prs.slides.add_slide(prs.slide_layouts[1])
    slide5.shapes.title.text = "各产品问题数量排名"
    content5 = slide5.placeholders[1]
    text_str5 = "排名 | 产品名称 | 问题数量 | 占比\n" + "-"*40 + "\n"
    total_prod = df_prod_stat["问题数量"].sum()
    for idx, row in df_prod_stat.iterrows():
        rank = idx + 1
        percentage = (row['问题数量'] / total_prod * 100) if total_prod > 0 else 0
        text_str5 += f"{rank:2d} | {row['产品名称']} | {row['问题数量']:3d}个 | {percentage:.1f}%\n"
    content5.text = text_str5

    # 幻灯片6：产品问题数量柱状图
    if buf2 is not None:
        slide6 = prs.slides.add_slide(prs.slide_layouts[5])
        title6 = slide6.shapes.title
        title6.text = "各产品问题数量排行柱状图"
        slide6.shapes.add_picture(buf2, left=Inches(0.3), top=Inches(1.2), width=Inches(9.5))
    else:
        slide6 = prs.slides.add_slide(prs.slide_layouts[1])
        slide6.shapes.title.text = "各产品问题数量排行"
        content6 = slide6.placeholders[1]
        text_str6 = "排名 | 产品名称 | 问题数量\n" + "-"*30 + "\n"
        for idx, row in df_prod_stat.iterrows():
            text_str6 += f"{idx+1:2d} | {row['产品名称']} | {row['问题数量']:3d}个\n"
        content6.text = text_str6

    # 幻灯片7：高频问题详情TOP5
    slide7 = prs.slides.add_slide(prs.slide_layouts[1])
    slide7.shapes.title.text = "高频重复问题明细（TOP5）"
    cont7 = slide7.placeholders[1]
    top5 = df_issue_stat.head(5)
    txt = ""
    for idx, row in top5.iterrows():
        issue_type = row["问题类型"]
        percentage = (row['发生次数'] / total * 100) if total > 0 else 0
        txt += f"【TOP{idx+1}】{issue_type}\n"
        txt += f"  • 发生次数：{row['发生次数']} 次（占比 {percentage:.1f}%）\n"
        matched_data = df_filter[df_filter[col_issue] == issue_type]
        if len(matched_data) > 0:
            sample_data = str(matched_data[col_desc].iloc[0])
            txt += f"  • 典型描述：{sample_data[:60]}...\n\n"
        else:
            txt += f"  • 典型描述：暂无\n\n"
    cont7.text = txt

    # 幻灯片8：问题时间分布统计
    slide8 = prs.slides.add_slide(prs.slide_layouts[1])
    slide8.shapes.title.text = "问题时间分布统计"
    cont8 = slide8.placeholders[1]
    
    df_filter['月份'] = df_filter[col_date].dt.month
    df_filter['星期'] = df_filter[col_date].dt.dayofweek.map({0:'周一',1:'周二',2:'周三',3:'周四',4:'周五',5:'周六',6:'周日'})
    
    month_counts = df_filter['月份'].value_counts().sort_index()
    week_counts = df_filter['星期'].value_counts()
    
    month_text = "【按月分布】\n"
    for m, cnt in month_counts.items():
        month_text += f"  • {m}月：{cnt}条\n"
    
    week_text = "\n【按周分布】\n"
    for w, cnt in week_counts.items():
        week_text += f"  • {w}：{cnt}条\n"
    
    cont8.text = month_text + week_text

    # 导出PPT到内存
    output_buf = BytesIO()
    prs.save(output_buf)
    output_buf.seek(0)
    return output_buf

# ===================== 6. PPT生成&下载按钮 =====================
st.divider()
st.subheader("🖥️ 一键生成图文PPT")
if st.button("生成完整分析PPT", type="primary"):
    with st.spinner("正在生成PPT，包含图表、统计表格、问题明细..."):
        ppt_buffer = create_ppt(
            df_filter, df_issue_stat, df_prod_stat,
            buf1, buf2, start_date, end_date
        )
    st.success("PPT生成完成！点击下方按钮下载")
    ppt_filename = f"问题数据分析_{start_date}_{end_date}.pptx"
    st.download_button(
        label="下载PPT文件",
        data=ppt_buffer,
        file_name=ppt_filename,
        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
    )