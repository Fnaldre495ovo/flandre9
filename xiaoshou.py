import streamlit as st
import pandas as pd
import matplotlib.pyplot as plt
import numpy as np
import warnings
warnings.filterwarnings('ignore')

# 强制安装依赖（首次运行自动安装）
try:
    import openpyxl
except ImportError:
    import subprocess
    import sys
    subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl>=3.1.2"])
    import openpyxl

# 页面配置
st.set_page_config(
    page_title="商场销售数据仪表板",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ---------------------- 核心：适配「销售日期」列名 ----------------------
@st.cache_data(ttl=3600)
def load_data():
    # 1. 本地文件路径（确认文件在这个位置！）
    local_file_path = "D:\\streamlit_env\\supermarket_sales.xlsx"
    
    try:
        # 2. 读取Excel，明确使用「销售日期」作为日期列
        df = pd.read_excel(local_file_path, engine="openpyxl")
        
        # 3. 列名映射（针对你的Excel调整：销售日期→日期，其他列自动适配）
        # 先打印所有列名，让你确认是否匹配
        st.info(f"✅ 已识别你的Excel列名：\n{df.columns.tolist()}")
        
        # 关键：将「销售日期」重命名为代码需要的「日期」
        if "销售日期" in df.columns:
            df.rename(columns={"销售日期": "日期"}, inplace=True)
        else:
            st.error("❌ 未找到「销售日期」列，请确认Excel列名是否正确")
            st.stop()
        
        # 4. 其他必需列检查（时间、城市、顾客类型等）
        required_cols = ["日期", "时间", "城市", "顾客类型", "性别", "产品类型", "总价", "评分"]
        missing_cols = [col for col in required_cols if col not in df.columns]
        if missing_cols:
            st.error(f"❌ 缺少必需列：{missing_cols}")
            st.info("👉 请确认Excel包含这些列，或告诉我实际列名（如“客户类型”“商品类型”）")
            st.stop()
        
        # 5. 数据预处理（格式化日期、时间、数值）
        df["日期"] = pd.to_datetime(df["日期"], errors="coerce")  # 兼容各种日期格式
        df["小时"] = pd.to_datetime(df["时间"], errors="coerce").dt.hour  # 提取小时
        df["总价"] = pd.to_numeric(df["总价"], errors="coerce")  # 确保总价为数值
        df["评分"] = pd.to_numeric(df["评分"], errors="coerce")  # 确保评分为数值
        
        # 6. 清理无效数据
        df_clean = df.dropna(subset=required_cols)
        st.success(f"✅ 数据加载成功！共 {len(df_clean)} 条有效订单")
        return df_clean
    
    except FileNotFoundError:
        st.error(f"❌ 文件找不到！请将Excel放在：{local_file_path}")
        st.stop()
    except Exception as e:
        st.error(f"❌ 数据读取失败：{str(e)}")
        st.stop()

# 加载数据（已适配「销售日期」列）
df = load_data()

# ---------------------- 侧边栏筛选器（正常使用） ----------------------
st.sidebar.title("🔍 筛选条件")

# 城市筛选
cities = df["城市"].unique().tolist()
selected_cities = st.sidebar.multiselect("选择城市", cities, default=cities, key="city")

# 顾客类型筛选
customer_types = df["顾客类型"].unique().tolist()
selected_customer = st.sidebar.multiselect("选择顾客类型", customer_types, default=customer_types, key="customer")

# 性别筛选
genders = df["性别"].unique().tolist()
selected_gender = st.sidebar.multiselect("选择性别", genders, default=genders, key="gender")

# 产品类型筛选
product_types = df["产品类型"].unique().tolist()
selected_product = st.sidebar.multiselect("选择产品类型", product_types, default=product_types, key="product")

# 应用筛选
filtered_df = df[
    (df["城市"].isin(selected_cities)) &
    (df["顾客类型"].isin(selected_customer)) &
    (df["性别"].isin(selected_gender)) &
    (df["产品类型"].isin(selected_product))
].copy()

# ---------------------- 核心指标卡片 ----------------------
st.title("🏪 商场销售数据仪表板")
st.divider()

# 计算指标
total_sales = filtered_df["总价"].sum()
avg_rating = filtered_df["评分"].mean()
avg_order_sales = filtered_df["总价"].mean()
total_orders = len(filtered_df)

# 指标卡片布局
col1, col2, col3, col4 = st.columns(4, gap="large")
with col1:
    st.metric("总销售额", f"RMB¥{total_sales:,.0f}")
with col2:
    st.metric("平均评分", f"{avg_rating:.1f}★")
with col3:
    st.metric("平均每单金额", f"RMB¥{avg_order_sales:.2f}")
with col4:
    st.metric("总订单数", total_orders)

st.divider()

# ---------------------- 可视化图表 ----------------------
col_chart1, col_chart2 = st.columns(2)

# 图表1：产品类型销售额（柱状图）
with col_chart1:
    st.subheader("📦 产品类型销售额")
    product_sales = filtered_df.groupby("产品类型")["总价"].sum().sort_values(ascending=False)
    
    # 中文字体配置（解决乱码）
    plt.rcParams['font.sans-serif'] = ['Microsoft YaHei', 'SimHei']
    plt.rcParams['axes.unicode_minus'] = False
    
    fig, ax = plt.subplots(figsize=(8, 6))
    bars = ax.bar(
        product_sales.index,
        product_sales.values,
        color=['#1f77b4', '#ff7f0e', '#2ca02c', '#d62728', '#9467bd']
    )
    
    # 图表样式优化
    ax.set_xlabel("产品类型", fontsize=12)
    ax.set_ylabel("销售额（RMB）", fontsize=12)
    ax.tick_params(axis='x', rotation=45, labelsize=10)
    ax.tick_params(axis='y', labelsize=10)
    ax.grid(axis='y', alpha=0.3, linestyle='--')
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)
    
    # 添加数值标签
    for bar in bars:
        height = bar.get_height()
        ax.text(
            bar.get_x() + bar.get_width()/2,
            height + 500,
            f"{height:,.0f}",
            ha='center', va='bottom', fontsize=9
        )
    
    st.pyplot(fig)

# 图表2：小时销售额（折线图）
with col_chart2:
    st.subheader("⏰ 小时销售额分布")
    hour_sales = filtered_df.groupby("小时")["总价"].sum().reindex(range(0, 24)).fillna(0)
    
    fig, ax = plt.subplots(figsize=(8, 6))
    ax.plot(
        hour_sales.index,
        hour_sales.values,
        marker='o',
        linewidth=2.5,
        markersize=4,
        color='#ff7f0e'
    )
    
    # 图表样式优化
    ax.set_xlabel("小时数", fontsize=12)
    ax.set_ylabel("销售额（RMB）", fontsize=12)
    ax.set_xticks(range(0, 24, 2))
    ax.tick_params(labelsize=10)
    ax.grid(alpha=0.3, linestyle='--')
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)
    
    st.pyplot(fig)

# ---------------------- 数据明细表格 ----------------------
st.divider()
st.subheader("📋 销售数据明细")

# 表格筛选扩展面板
with st.expander("🔧 筛选订单（可选）", expanded=False):
    col_filter1, col_filter2 = st.columns(2)
    with col_filter1:
        price_range = st.slider(
            "订单金额范围（RMB）",
            min_value=float(filtered_df["总价"].min()),
            max_value=float(filtered_df["总价"].max()),
            value=(float(filtered_df["总价"].min()), float(filtered_df["总价"].max())),
            key="price_slider"
        )
    with col_filter2:
        rating_range = st.slider(
            "顾客评分范围",
            min_value=1.0,
            max_value=10.0,
            value=(1.0, 10.0),
            step=0.1,
            key="rating_slider"
        )

# 应用筛选
final_df = filtered_df[
    (filtered_df["总价"] >= price_range[0]) &
    (filtered_df["总价"] <= price_range[1]) &
    (filtered_df["评分"] >= rating_range[0]) &
    (filtered_df["评分"] <= rating_range[1])
][["订单号", "城市", "分店", "顾客类型", "性别", "产品类型", "单价", "数量", "总价", "日期", "时间", "评分"]].copy()

# 显示表格（支持排序、搜索）
st.dataframe(
    final_df,
    use_container_width=True,
    hide_index=True,
    column_config={
        "总价": st.column_config.NumberColumn("总价（RMB）", format="%.2f"),
        "单价": st.column_config.NumberColumn("单价（RMB）", format="%.2f"),
        "评分": st.column_config.NumberColumn("评分", format="%.1f"),
        "日期": st.column_config.DateColumn("日期（原销售日期）", format="YYYY-MM-DD"),
        "时间": st.column_config.TextColumn("时间")
    }
)