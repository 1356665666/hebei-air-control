import streamlit as st
from io import StringIO
import sys

# 导入你的全部业务函数、全局变量
from business import (
    load_and_calc_data,
    query_data,
    add_new_row,
    modify_data,
    save_to_csv,
    do_stat_print,
    export_stat_excel,
    draw_and_insert_excel,
    do_all_in_one,
    city_compare,
    hebei_city_list,
    city_file_map
)

# 网页基础配置
st.set_page_config(page_title="河北空气质量数据分析系统", layout="wide")
st.title("🌤️ 河北省空气质量数据分析系统【网页GUI拓展版】")

# session_state 模拟原来全局变量 city_data、current_city
if "city_data" not in st.session_state:
    st.session_state.city_data = dict()
if "current_city" not in st.session_state:
    st.session_state.current_city = None

city_data = st.session_state.city_data
current_city = st.session_state.current_city

# 捕获print控制台输出，展示到网页
def capture_print(func, *args, **kwargs):
    old_stdout = sys.stdout
    buf = StringIO()
    sys.stdout = buf
    try:
        ret = func(*args, **kwargs)
    finally:
        sys.stdout = old_stdout
    output_text = buf.getvalue()
    return ret, output_text

# ==========1 导入城市数据 ==========
st.subheader("1. 导入城市数据")
st.markdown(f"支持城市列表：`{hebei_city_list}`")
sel_city = st.selectbox("选择城市", options=hebei_city_list)

if st.button("📂 导入城市数据"):
    try:
        df, out_txt = capture_print(load_and_calc_data, sel_city)
        city_data[sel_city] = df
        st.session_state.current_city = sel_city
        st.success(f"✅ {sel_city} 导入成功，已设为当前操作城市")
        st.code(out_txt)
        st.dataframe(df.head(12), use_container_width=True)
    except FileNotFoundError:
        st.error(f"❌ 找不到 {city_file_map[sel_city]}，确认csv文件放在程序同级目录！")

st.divider()

# ==========2 查询数据 ==========
st.subheader("2. 查询数据")
if current_city is not None:
    df_now = city_data[current_city]
    tab1, tab2, tab3 = st.tabs(["预览全部数据", "按年份查询", "按月份查询"])
    with tab1:
        st.dataframe(df_now, use_container_width=True)
    with tab2:
        y = st.number_input("输入年份", min_value=2010, max_value=2030, value=2015)
        if st.button("按年份筛选"):
            res_df = df_now[df_now["year"] == y]
            st.write(f"共 {len(res_df)} 条记录")
            st.dataframe(res_df)
    with tab3:
        m = st.number_input("输入月份1‑12", min_value=1, max_value=12, value=6)
        if st.button("按月份筛选"):
            res_df = df_now[df_now["month"] == m]
            st.write(f"共 {len(res_df)} 条记录")
            st.dataframe(res_df)
else:
    st.info("💡 请先导入一座城市的数据")

st.divider()

# ==========3 新增一条数据 ==========
st.subheader("3. 新增单条监测记录")
if current_city is not None:
    df_now = city_data[current_city]
    col_a, col_b, col_c = st.columns(3)
    with col_a:
        new_date = st.text_input("日期 YYYY‑MM‑DD", value="2015-05-01")
        pm25 = st.number_input("pm25", value=60.0)
        pm10 = st.number_input("pm10", value=85.0)
    with col_b:
        o3 = st.number_input("o3", value=70.0)
        no2 = st.number_input("no2", value=32.0)
        so2 = st.number_input("so2", value=15.0)
    with col_c:
        co_raw = st.number_input("co原始值", value=8.0)

    if st.button("➕新增记录"):
        # 组装临时字典调用原有函数逻辑
        import pandas as pd
        from main import compute_aqi_row
        new_dt = pd.to_datetime(new_date, errors="coerce")
        if pd.isna(new_dt):
            st.error("日期格式错误")
        else:
            temp_series = pd.Series({
                "pm25":pm25,"pm10":pm10,"o3":o3,"no2":no2,"so2":so2,"co":co_raw/10
            })
            calc_s = compute_aqi_row(temp_series)
            new_rec = {
                "date":new_dt,"pm25":pm25,"pm10":pm10,"o3":o3,"no2":no2,"so2":so2,"co":co_raw/10,
                "iaqi_pm25":calc_s[0],"iaqi_pm10":calc_s[1],"iaqi_so2":calc_s[2],"iaqi_no2":calc_s[3],
                "iaqi_o3":calc_s[4],"iaqi_co":calc_s[5],"AQI":calc_s[6],"首要污染物":calc_s[7],"空气质量等级":calc_s[8],
                "year":new_dt.year,"month":new_dt.month
            }
            df_now = pd.concat([df_now, pd.DataFrame([new_rec])], ignore_index=True)
            city_data[current_city] = df_now
            st.session_state.city_data = city_data
            st.success("✅新增记录完成！")
            st.dataframe(df_now.tail(3))
else:
    st.info("💡 需要先导入城市")

st.divider()

# ==========4 统计、导出Excel、绘图 ==========
st.subheader("4. 统计分析 & 报表导出")
if current_city is not None:
    df_now = city_data[current_city]
    c1, c2, c3 = st.columns(3)
    with c1:
        if st.button("📊执行统计分析"):
            ret_stats, out_text = capture_print(do_stat_print, df_now)
            st.code(out_text)
    with c2:
        if st.button("💾导出统计Excel"):
            _, out_text = capture_print(export_stat_excel, df_now, current_city)
            st.success(f"✅ {current_city}_aqi_result.xlsx 已生成到程序目录")
            st.code(out_text)
    with c3:
        if st.button("📈生成全部图表写入Excel"):
            _, out_text = capture_print(draw_and_insert_excel, df_now, current_city)
            st.success("✅图表已插入Excel【可视化图表】工作表")
            st.code(out_text)

    if st.button("🚀一键执行：统计+导出+绘图"):
        _, out_text = capture_print(do_all_in_one, df_now, current_city)
        st.success("✅一键全部任务完成！")
        st.code(out_text)
else:
    st.info("💡 需要先导入城市数据")

st.divider()

# ==========5 城市对比功能 ==========
st.subheader("5. 两城市空气质量对比")
cmp_c1 = st.selectbox("城市A", hebei_city_list, index=0)
cmp_c2 = st.selectbox("城市B", hebei_city_list, index=1)
if st.button("🔍执行城市对比"):
    if cmp_c1 == cmp_c2:
        st.warning("两个城市不能相同！")
    else:
        _, out_txt = capture_print(city_compare)
        st.success("✅对比完成，生成 city_compare_result.xlsx")
        st.code(out_txt)

st.divider()

# ==========6 已导入城市状态 ==========
st.subheader("已导入城市列表")
if len(city_data) == 0:
    st.write("暂无导入任何城市")
else:
    st.write(list(city_data.keys()))
    switch_sel = st.selectbox("切换当前操作城市", list(city_data.keys()))
    if st.button("切换城市"):
        st.session_state.current_city = switch_sel
        st.success(f"已切换至 {switch_sel}")
