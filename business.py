import pandas as pd
import matplotlib.pyplot as plt
import numpy as np
import matplotlib.dates as mdates
import random
from openpyxl.drawing.image import Image
from openpyxl import load_workbook
from io import BytesIO
import os

# ===================== 全局变量 =====================
city_data = dict()   # key：城市名，value：DataFrame
current_city = None     

aqi_param = {
    "pm25": [
        (0, 35, 0, 50),
        (35, 75, 50, 100),
        (75, 115, 100, 150),
        (115, 150, 150, 200),
        (150, 250, 200, 300),
        (250, 350, 300, 400),
        (350, 500, 400, 500)
    ],
    "pm10": [
        (0, 50, 0, 50),
        (50, 150, 50, 100),
        (150, 250, 100, 150),
        (250, 350, 150, 200),
        (350, 420, 200, 300),
        (420, 500, 300, 400),
        (500, 600, 400, 500)
    ],
    "so2": [
        (0, 50, 0, 50),
        (50, 150, 50, 100),
        (150, 475, 100, 150),
        (475, 800, 150, 200),
        (800, 1600, 200, 300),
        (1600, 2100, 300, 400),
        (2100, 2620, 400, 500)
    ],
    "no2": [
        (0, 40, 0, 50),
        (40, 80, 50, 100),
        (80, 180, 100, 150),
        (180, 280, 150, 200),
        (280, 565, 200, 300),
        (565, 750, 300, 400),
        (750, 940, 400, 500)
    ],
    "co": [
        (0, 2, 0, 50),
        (2, 4, 50, 100),
        (4, 14, 100, 150),
        (14, 24, 150, 200),
        (24, 36, 200, 300),
        (36, 48, 300, 400),
        (48, 60, 400, 500)
    ],
    "o3": [
        (0, 100, 0, 50),
        (100, 160, 50, 100),
        (160, 215, 100, 150),
        (215, 265, 150, 200),
        (265, 800, 200, 300)
    ]
}
#罗列所有河北省城市为对比做准备
hebei_city_list = ["廊坊","石家庄","唐山","保定","沧州","衡水","邢台","张家口","承德","秦皇岛"]
city_file_map = {
    "廊坊":"langfang-air-quality.csv",
    "石家庄":"shijiazhuang-air-quality.csv",
    "唐山":"tangshan-air-quality.csv",
    "保定":"baoding-air-quality.csv",
    "沧州":"cangzhou-air-quality.csv",
    "衡水":"hengshui-air-quality.csv",
    "邢台":"xingtai-air-quality.csv",
    "张家口":"zhangjiakou-air-quality.csv",
    "承德":"chengde-air-quality.csv",
    "秦皇岛":"qinhuangdao-air-quality.csv"
}

def get_iaqi(cp, pollutant_key):
    table = aqi_param[pollutant_key]
    max_conc = table[-1][1]
    if cp >= max_conc:
        return 500.0
    for bp_lo, bp_hi, iaqi_lo, iaqi_hi in table:
        if bp_lo <= cp <= bp_hi:
            iaqi_val = iaqi_lo + (iaqi_hi - iaqi_lo)/(bp_hi - bp_lo)*(cp - bp_lo)
            return round(iaqi_val,1)
    return 0.0

def compute_aqi_row(row):
    pm25 = row["pm25"]
    pm10 = row["pm10"]
    so2 = row["so2"]
    no2 = row["no2"]
    o3 = row["o3"]
    co = row["co"]
    i_pm25 = get_iaqi(pm25, "pm25")
    i_pm10 = get_iaqi(pm10, "pm10")
    i_so2 = get_iaqi(so2, "so2")
    i_no2 = get_iaqi(no2, "no2")
    i_o3 = get_iaqi(o3, "o3")
    i_co = get_iaqi(co, "co")
    iaqi_all = {
        "pm25":i_pm25,
        "pm10":i_pm10,
        "so2":i_so2,
        "no2":i_no2,
        "o3":i_o3,
        "co":i_co
    }
    aqi=max(iaqi_all.values())
    primary_poll = [k for k,v in iaqi_all.items() if v == aqi]
    primary_str = ",".join(primary_poll)
    if 0<= aqi <=50:
        level="优"
    elif 50 < aqi <=100:
        level="良"
    elif 100 < aqi <=150:
        level="轻度污染"
    elif 150 < aqi <=200:
        level="中度污染"
    elif 200 < aqi <=300:
        level="重度污染"
    elif 300 < aqi <= 500:
        level = "严重污染"
    else:
        level="严重污染"
    return pd.Series([i_pm25,i_pm10,i_so2,i_no2,i_o3,i_co,round(aqi,2),primary_str,level])

# ========= 1.数据导入函数：读取csv、清洗、计算IAQI/AQI =========
def load_and_calc_data(city_name):
    csv_name = city_file_map[city_name]
    df_local= pd.read_csv(csv_name)
    df_local.columns=df_local.columns.str.strip()
    df_local["date"]=pd.to_datetime(df_local["date"],errors="coerce")
    pollute_cols=["pm25","pm10","o3","no2","so2","co"]
    for col in pollute_cols:
        df_local[col]=pd.to_numeric(df_local[col],errors="coerce")
    for col in pollute_cols:
        med=df_local[col].median()
        df_local[col]=df_local[col].fillna(med)
    df_local["co"]=df_local["co"]/10
    df_local=df_local.sort_values("date").reset_index(drop=True)
    new_cols = ["iaqi_pm25","iaqi_pm10","iaqi_so2","iaqi_no2","iaqi_o3","iaqi_co","AQI","首要污染物","空气质量等级"]
    df_local[new_cols] = df_local.apply(compute_aqi_row,axis=1)
    df_local["year"] = df_local["date"].dt.year
    df_local["month"] = df_local["date"].dt.month
    print(f"{city_name} 列名：",df_local.columns.tolist())
    print(f"{city_name} 数据导入、清洗、IAQI/AQI计算完成！")
    return df_local

# ========= 2.数据查询 =========
def query_data(df_local):
    print("\n=====【数据查询】 =====")
    print("1 - 按精确日期查询(例:2015-01-01)")
    print("2 - 按年份查询")
    print("3 - 按月份查询(所有年份该月)")
    sel = input("请输入选择(1/2/3): ").strip()
    res = pd.DataFrame()
    if sel == "1":
        input_date_str = input("输入查询日期YYYY-MM-DD：").strip()
        q_date = pd.to_datetime(input_date_str, errors="coerce")
        res = df_local[df_local["date"] == q_date]
    elif sel == "2":
        try:
            q_year = int(input("输入查询年份：").strip())
            res = df_local[df_local["year"] == q_year]
        except ValueError:
            print("年份输入数字错误")
            return
    elif sel == "3":
        try:
            q_month = int(input("输入查询月份(1‑12)：").strip())
            res = df_local[df_local["month"] == q_month]
        except ValueError:
            print("月份输入数字错误")
            return
    else:
        print("无效选择")
        return
    if len(res) == 0:
        print("没有匹配到任何记录")
    else:
        print(f"\n查询到 {len(res)} 条记录：")
        print(res)

# =========3.新增数据 =========
def add_new_row(df_local):
    print("\n=====【新增一条数据】 =====")
    date_str = input("输入新记录日期 YYYY‑MM‑DD：").strip()
    new_date = pd.to_datetime(date_str, errors="coerce")
    if pd.isna(new_date):
        print("日期格式错误！")
        return df_local
    try:
        pm25 = float(input("pm25浓度：").strip())
        pm10 = float(input("pm10浓度：").strip())
        o3 = float(input("o3浓度：").strip())
        no2 = float(input("no2浓度：").strip())
        so2 = float(input("so2浓度：").strip())
        co_raw = float(input("co原始值(程序内部会除以10)：").strip())
        co = co_raw / 10
    except ValueError:
        print("污染物必须输入数字！")
        return df_local
    temp_row = pd.Series({
        "pm25":pm25,
        "pm10":pm10,
        "o3":o3,
        "no2":no2,
        "so2":so2,
        "co":co
    })
    calc_series = compute_aqi_row(temp_row)
    new_record = {
        "date": new_date,
        "pm25":pm25,
        "pm10":pm10,
        "o3":o3,
        "no2":no2,
        "so2":so2,
        "co":co,
        "iaqi_pm25": calc_series[0],
        "iaqi_pm10": calc_series[1],
        "iaqi_so2": calc_series[2],
        "iaqi_no2": calc_series[3],
        "iaqi_o3": calc_series[4],
        "iaqi_co": calc_series[5],
        "AQI": calc_series[6],
        "首要污染物": calc_series[7],
        "空气质量等级": calc_series[8],
        "year":new_date.year,
        "month":new_date.month
    }
    df_new = pd.DataFrame([new_record])
    df_local = pd.concat([df_local, df_new], ignore_index=True)
    print("新增记录完成！")
    print(df_new)
    return df_local

# =========4.修改数据 =========
def modify_data(df_local):
    print("\n=====【修改数据】 =====")
    mod_date_str = input("输入要修改的日期 YYYY‑MM‑DD：").strip()
    mod_date = pd.to_datetime(mod_date_str, errors="coerce")
    mask = df_local["date"] == mod_date
    if df_local[mask].shape[0] == 0:
        print("该日期找不到记录！")
        return df_local
    print("\n可修改字段：pm25,pm10,so2,no2,o3,co")
    col_mod = input("请输入要修改的污染物列名：").strip()
    valid_cols = ["pm25","pm10","so2","no2","o3","co"]
    if col_mod not in valid_cols:
        print("输入字段不合法！")
        return df_local
    try:
        new_val = float(input(f"输入 {col_mod} 的新数值：").strip())
    except ValueError:
        print("必须输入数字！")
        return df_local
    df_local.loc[mask, col_mod] = new_val
    idx = df_local[mask].index[0]
    one_row = df_local.loc[idx, ["pm25","pm10","so2","no2","o3","co"]]
    res_calc = compute_aqi_row(one_row)
    df_local.loc[idx, ["iaqi_pm25","iaqi_pm10","iaqi_so2","iaqi_no2","iaqi_o3","iaqi_co","AQI","首要污染物","空气质量等级"]] = res_calc.values
    print("修改完成，已自动重新计算AQI与污染等级！")
    print(df_local.loc[idx])
    return df_local

# =========5.保存CSV =========
def save_to_csv(df_local, city_name):
    out_file = f"{city_name}_aqi_result.csv"
    df_local.to_csv(out_file, index=False, encoding="utf-8-sig")
    print(f"数据已保存到 {out_file}")

# =========6.控制台打印统计结果 =========
def do_stat_print(df_local):
    stat_cols = ["pm25","pm10","so2","no2","co","o3","AQI"]
    df_year_stats = df_local.groupby("year")[stat_cols].agg(["mean","max","min"]).round(1)
    df_year_stats.columns = [f"{col}_{agg}" for col, agg in df_year_stats.columns]
    df_year_stats.index.name = "年份"
    print("\n=====(1)按年份统计结果=====")
    print(df_year_stats)

    df_month_stats = df_local.groupby("month")[stat_cols].agg(["mean","max","min"]).round(2)
    df_month_stats.columns = [f"{col}_{agg}" for col, agg in df_month_stats.columns]
    df_month_stats.index.name = "月份"
    print("\n=====(2)按月份汇总统计结果=====")
    print(df_month_stats)

    df_filter = df_local[ ~df_local["year"].isin([2013, 2026]) ]
    level_order = ["优","良","轻度污染","中度污染","重度污染","严重污染"]
    df_year_level = pd.crosstab(index=df_filter["year"],columns=df_filter["空气质量等级"])
    for lv in level_order:
        if lv not in df_year_level.columns:
            df_year_level[lv] = 0
    df_year_level = df_year_level[level_order]
    df_year_level.index.name = "年份"
    print("\n=====(3)各年度AQI等级天数=====")
    print(df_year_level)

    df_pri = df_local[ df_local["首要污染物"] != "" ]
    pri_count = df_pri["首要污染物"].value_counts()
    total_valid = len(df_pri)
    df_primary_stats = pd.DataFrame({
        "出现天数": pri_count,
        "占比": (pri_count / total_valid).round(5)
    })
    df_primary_stats.index.name = "首要污染物"
    print("\n=====(4)首要污染物统计=====")
    print(df_primary_stats)
    return df_year_stats,df_month_stats,df_year_level,df_primary_stats

# =========7.导出统计到Excel多工作表 =========
def export_stat_excel(df_local,city_name):
    df_year_stats,df_month_stats,df_year_level,df_primary_stats = do_stat_print(df_local)
    output_excel = f"{city_name}_aqi_result.xlsx"
    with pd.ExcelWriter(output_excel, engine="openpyxl") as writer:
        df_local.to_excel(writer, sheet_name="空气质量数据", index=False)
        df_year_stats.to_excel(writer, sheet_name="污染物年度统计")
        df_month_stats.to_excel(writer, sheet_name="污染物月度统计")
        df_year_level.to_excel(writer, sheet_name="AQI等级年度分布")
        df_primary_stats.to_excel(writer, sheet_name="首要污染物统计")
    print(f"统计结果已导出至 {output_excel}")

# ========= 绘图工具函数 =========
plt.rcParams["font.sans-serif"]=["SimHei","Microsoft YaHei"]
plt.rcParams["axes.unicode_minus"]=False
level_color_map = {
    "优": "#00b33c",
    "良": "#ffd300",
    "轻度污染": "#ff7800",
    "中度污染": "#e60000",
    "重度污染": "#990099",
    "严重污染": "#800020"
}

def fig_to_xlsx_image(fig):
    buf = BytesIO()
    fig.savefig(buf, format="png", dpi=110, bbox_inches="tight")
    buf.seek(0)
    return Image(buf)

# =========8：绘图并插入Excel =========
def draw_and_insert_excel(df_local, city_name):
    df_year_stats,df_month_stats,df_year_level,df_primary_stats = do_stat_print(df_local)
    level_order = ["优","良","轻度污染","中度污染","重度污染","严重污染"]
    ref_lines = [50,100,150,200,300,500]

    fig1, ax1 = plt.subplots(figsize=(14, 6))
    ax1.plot(df_local["date"], df_local["AQI"], color="#e60000", linewidth=1, label="每日AQI")
    for val in ref_lines:
        ax1.axhline(y=val, linestyle="--", alpha=0.4, color="gray")
        ax1.text(df_local["date"].max(), val, f"AQI={val}", va="center", ha="right", fontsize=9)
    ax1.set_title(f"{city_name} AQI年度变化趋势")
    ax1.set_xlabel("年份")
    ax1.set_ylabel("AQI")
    ax1.legend()
    ax1.grid(alpha=0.3)
    ax1.xaxis.set_major_locator(mdates.YearLocator())
    ax1.xaxis.set_major_formatter(mdates.DateFormatter("%Y"))
    img1 = fig_to_xlsx_image(fig1)
    plt.close(fig1)

    fig2, ax2 = plt.subplots(figsize=(12, 6))
    pollutants = ["pm25", "pm10", "so2", "no2", "o3", "co"]
    year_index = df_year_stats.index
    for p in pollutants:
        ax2.plot(year_index, df_year_stats[f"{p}_mean"], marker="o", label=f"{p}年均")
        ax2.fill_between(year_index, df_year_stats[f"{p}_min"], df_year_stats[f"{p}_max"], alpha=0.15)
    ax2.set_title(f"{city_name} 各污染物年度变化趋势")
    ax2.set_xlabel("年份")
    ax2.set_ylabel("污染物浓度")
    ax2.legend(bbox_to_anchor=(1.02,1), loc="upper left")
    ax2.grid(alpha=0.3)
    img2 = fig_to_xlsx_image(fig2)
    plt.close(fig2)

    fig3, ax3 = plt.subplots(figsize=(10, 5))
    pm25_m = df_month_stats["pm25_mean"]
    bar_colors = []
    for v in pm25_m:
        if v <=35:
            bar_colors.append(level_color_map["优"])
        elif v <=75:
            bar_colors.append(level_color_map["良"])
        elif v <=115:
            bar_colors.append(level_color_map["轻度污染"])
        elif v <=150:
            bar_colors.append(level_color_map["中度污染"])
        else:
            bar_colors.append(level_color_map["重度污染"])
    ax3.bar(df_month_stats.index, pm25_m, color=bar_colors)
    ax3.set_title(f"{city_name} PM2.5月度平均浓度分布")
    ax3.set_xlabel("月份")
    ax3.set_ylabel("PM2.5浓度")
    ax3.set_xticks(range(1,13))
    ax3.grid(axis="y", alpha=0.3)
    img3 = fig_to_xlsx_image(fig3)
    plt.close(fig3)

    fig4, ax4 = plt.subplots(figsize=(7,7))
    level_cnt = df_local["空气质量等级"].value_counts()
    pie_colors = [level_color_map[k] for k in level_cnt.index]
    ax4.pie(level_cnt.values, labels=level_cnt.index, autopct="%1.1f%%", colors=pie_colors)
    ax4.set_title(f"{city_name} 空气质量等级占比")
    img4 = fig_to_xlsx_image(fig4)
    plt.close(fig4)

    fig5, ax5 = plt.subplots(figsize=(9,5))
    y_pos = np.arange(len(df_primary_stats))
    ax5.barh(y_pos, df_primary_stats["出现天数"])
    ax5.set_yticks(y_pos)
    ax5.set_yticklabels(df_primary_stats.index)
    ax5.set_xlabel("出现天数")
    ax5.set_title(f"{city_name} 首要污染物统计")
    ax5.grid(axis="x", alpha=0.3)
    img5 = fig_to_xlsx_image(fig5)
    plt.close(fig5)

    fig6, ax6 = plt.subplots(figsize=(12,6))
    df_year_level.plot(kind="bar", stacked=True, ax=ax6, color=[level_color_map[l] for l in level_order])
    ax6.set_title(f"{city_name} 各年份空气质量等级天数")
    ax6.set_xlabel("年份")
    ax6.set_ylabel("天数")
    ax6.legend(title="等级", bbox_to_anchor=(1.02,1), loc="upper left")
    img6 = fig_to_xlsx_image(fig6)
    plt.close(fig6)

    fig7, ax7 = plt.subplots(figsize=(11,6))
    plot_cols = ["pm25_mean","pm10_mean","so2_mean","no2_mean","o3_mean"]
    for col in plot_cols:
        lab = col.replace("_mean","")
        ax7.plot(df_year_stats.index, df_year_stats[col], marker="o", label=lab)
    ax7.set_title(f"{city_name} 主要污染物年度对比")
    ax7.set_xlabel("年份")
    ax7.set_ylabel("平均浓度")
    ax7.legend()
    ax7.grid(alpha=0.3)
    img7 = fig_to_xlsx_image(fig7)
    plt.close(fig7)

    excel_path = f"{city_name}_aqi_result.xlsx"
    wb = load_workbook(excel_path)
    if "可视化图表" in wb.sheetnames:
        del wb["可视化图表"]
    ws_img = wb.create_sheet("可视化图表")
    img_list = [img1,img2,img3,img4,img5,img6,img7]
    row_pos = 1
    for im in img_list:
        ws_img.add_image(im, f"A{row_pos}")
        row_pos += 26
    wb.save(excel_path)
    wb.close()
    print(f"图表全部写入 {excel_path} 的【可视化图表】工作表")

# =========9：一键全部执行 =========
def do_all_in_one(df_local, city_name):
    export_stat_excel(df_local, city_name)
    draw_and_insert_excel(df_local, city_name)
    print(f"\n====={city_name}一键执行完成：统计导出+绘图全部完成=====")
#=========11：对比系统=========
def city_compare():
    """
    菜单11：河北省任意两个城市空气质量对比
    生成：对比数据表 + 日度折线图 + 月度分组柱状图 + 年度分组柱状图
    全部写入 city_compare_result.xlsx
    """
    print("\n" + "="*55)
    print("           河北省两城市空气质量对比")
    print("="*55)
    print("支持城市：" + "｜".join(hebei_city_list))

    city1 = input("请输入第一个城市名称：").strip()
    city2 = input("请输入第二个城市名称：").strip()

    if city1 not in hebei_city_list or city2 not in hebei_city_list:
        print("输入城市不在支持列表！")
        return
    if city1 == city2:
        print("两个城市不能相同！")
        return

    file1 = city_file_map[city1]
    file2 = city_file_map[city2]

    # 内部工具：读取+清洗+计算AQI
    def load_and_calc_city(city_name, csv_path):
        try:
            df = pd.read_csv(csv_path)
        except FileNotFoundError:
            print(f"找不到文件：{csv_path}")
            return None

        df.columns = df.columns.str.strip()
        df["date"] = pd.to_datetime(df["date"], errors="coerce")
        pollute_cols = ["pm25","pm10","so2","no2","co","o3"]

        for col in pollute_cols:
            df[col] = pd.to_numeric(df[col], errors="coerce")
            med_val = df[col].median()
            df[col] = df[col].fillna(med_val)

        df["co"] = df["co"] / 10   # CO单位换算

        df["iaqi_pm25"] = df.apply(lambda row: get_iaqi(row["pm25"], "pm25"), axis=1)
        df["iaqi_pm10"] = df.apply(lambda row: get_iaqi(row["pm10"], "pm10"), axis=1)
        df["iaqi_so2"] = df.apply(lambda row: get_iaqi(row["so2"], "so2"), axis=1)
        df["iaqi_no2"] = df.apply(lambda row: get_iaqi(row["no2"], "no2"), axis=1)
        df["iaqi_co"] = df.apply(lambda row: get_iaqi(row["co"], "co"), axis=1)
        df["iaqi_o3"] = df.apply(lambda row: get_iaqi(row["o3"], "o3"), axis=1)

        iaqi_cols = ["iaqi_pm25","iaqi_pm10","iaqi_so2","iaqi_no2","iaqi_co","iaqi_o3"]
        df["AQI"] = df[iaqi_cols].max(axis=1)
        return df[["date","AQI"]].rename(columns={"AQI":f"AQI_{city_name}"})

    df_c1 = load_and_calc_city(city1, file1)
    df_c2 = load_and_calc_city(city2, file2)
    if df_c1 is None or df_c2 is None:
        return

    # 按日期合并，只保留共同日期
    df_merge = pd.merge(df_c1, df_c2, on="date", how="inner")
    if len(df_merge) == 0:
        print("两个城市没有重叠日期，无法对比！")
        return

    # 增加年、月列，方便聚合
    df_merge["year"] = df_merge["date"].dt.year
    df_merge["month"] = df_merge["date"].dt.month

    col1 = f"AQI_{city1}"
    col2 = f"AQI_{city2}"
    avg1 = df_merge[col1].mean()
    avg2 = df_merge[col2].mean()

    print(f"\n===== {city1} VS {city2} ｜共同日期记录数：{len(df_merge)} =====")
    print(df_merge.head(12))
    print(f"\n{city1} 平均AQI：{avg1:.2f}")
    print(f"{city2} 平均AQI：{avg2:.2f}")

    # ========== 1. 对比数据表写入Excel ==========
    save_name = "city_compare_result.xlsx"
    df_merge.to_excel(save_name, index=False)

    # ========== 2. 图1：日度AQI对比折线图 ==========
    fig1, ax1 = plt.subplots(figsize=(14, 6))
    ax1.plot(df_merge["date"], df_merge[col1],
             color="#e60000", linewidth=1, label=f"{city1} AQI")
    ax1.plot(df_merge["date"], df_merge[col2],
             color="#1f77b4", linewidth=1, label=f"{city2} AQI")
    ax1.axhline(y=avg1, color="#e60000", linestyle="--", alpha=0.6,
                label=f"{city1}均值={avg1:.1f}")
    ax1.axhline(y=avg2, color="#1f77b4", linestyle="--", alpha=0.6,
                label=f"{city2}均值={avg2:.1f}")
    for lv in [50,100,150,200,300]:
        ax1.axhline(y=lv, linestyle=":", alpha=0.25, color="gray")
    ax1.set_title(f"{city1} 与 {city2} 日度AQI对比", fontsize=14)
    ax1.set_xlabel("日期")
    ax1.set_ylabel("AQI")
    ax1.legend(loc="upper left")
    ax1.grid(alpha=0.3)
    ax1.xaxis.set_major_locator(mdates.YearLocator())
    ax1.xaxis.set_major_formatter(mdates.DateFormatter("%Y"))

    buf1 = BytesIO()
    fig1.savefig(buf1, format="png", dpi=120, bbox_inches="tight")
    buf1.seek(0)
    plt.close(fig1)

    # ========== 3. 图2：月度分组柱状图 ==========
    df_month = df_merge.groupby("month")[[col1, col2]].mean()
    fig2, ax2 = plt.subplots(figsize=(12, 6))
    x = np.arange(len(df_month.index))
    width = 0.38
    ax2.bar(x - width/2, df_month[col1], width, label=f"{city1}", color="#e60000", alpha=0.85)
    ax2.bar(x + width/2, df_month[col2], width, label=f"{city2}", color="#1f77b4", alpha=0.85)
    ax2.set_xticks(x)
    ax2.set_xticklabels([f"{m}月" for m in df_month.index])
    ax2.set_title(f"{city1} 与 {city2} 月度平均AQI对比", fontsize=14)
    ax2.set_xlabel("月份")
    ax2.set_ylabel("月平均AQI")
    ax2.legend()
    ax2.grid(axis="y", alpha=0.3)
    # 在柱子上方标数值
    for i, v in enumerate(df_month[col1]):
        ax2.text(i - width/2, v + 1, f"{v:.0f}", ha="center", fontsize=8)
    for i, v in enumerate(df_month[col2]):
        ax2.text(i + width/2, v + 1, f"{v:.0f}", ha="center", fontsize=8)

    buf2 = BytesIO()
    fig2.savefig(buf2, format="png", dpi=120, bbox_inches="tight")
    buf2.seek(0)
    plt.close(fig2)

    # ========== 4. 图3：年度分组柱状图 ==========
    df_year = df_merge.groupby("year")[[col1, col2]].mean()
    fig3, ax3 = plt.subplots(figsize=(12, 6))
    x = np.arange(len(df_year.index))
    width = 0.38
    ax3.bar(x - width/2, df_year[col1], width, label=f"{city1}", color="#e60000", alpha=0.85)
    ax3.bar(x + width/2, df_year[col2], width, label=f"{city2}", color="#1f77b4", alpha=0.85)
    ax3.set_xticks(x)
    ax3.set_xticklabels([str(y) for y in df_year.index])
    ax3.set_title(f"{city1} 与 {city2} 年度平均AQI对比", fontsize=14)
    ax3.set_xlabel("年份")
    ax3.set_ylabel("年平均AQI")
    ax3.legend()
    ax3.grid(axis="y", alpha=0.3)
    for i, v in enumerate(df_year[col1]):
        ax3.text(i - width/2, v + 1, f"{v:.0f}", ha="center", fontsize=9)
    for i, v in enumerate(df_year[col2]):
        ax3.text(i + width/2, v + 1, f"{v:.0f}", ha="center", fontsize=9)

    buf3 = BytesIO()
    fig3.savefig(buf3, format="png", dpi=120, bbox_inches="tight")
    buf3.seek(0)
    plt.close(fig3)

    # ========== 5. 三张图全部插入Excel ==========
    wb = load_workbook(save_name)
    ws_data = wb.active
    ws_data.title = "对比数据"

    # 图1 sheet
    if "日度对比折线图" in wb.sheetnames:
        del wb["日度对比折线图"]
    ws1 = wb.create_sheet("日度对比折线图")
    ws1.add_image(Image(buf1), "A1")

    # 图2 sheet
    if "月度对比柱状图" in wb.sheetnames:
        del wb["月度对比柱状图"]
    ws2 = wb.create_sheet("月度对比柱状图")
    ws2.add_image(Image(buf2), "A1")

    # 图3 sheet
    if "年度对比柱状图" in wb.sheetnames:
        del wb["年度对比柱状图"]
    ws3 = wb.create_sheet("年度对比柱状图")
    ws3.add_image(Image(buf3), "A1")

    wb.save(save_name)
    wb.close()

    print(f"\n对比结果已保存至：{save_name}")
    print("  工作表1：对比数据（日期、年、月、两城市AQI）")
    print("  工作表2：日度对比折线图")
    print("  工作表3：月度对比柱状图（看季节差异）")
    print("  工作表4：年度对比柱状图（看逐年治理成效）")
# ===================== 主菜单系统 =====================
def main_menu():
    global current_city
    while True:
        print("\n========河北省空气质量分析系统========")
        if current_city is not None:
            print(f"👉当前操作城市：【{current_city}】")
        else:
            print(f"***！尚未选择城市，请先导入城市数据***")
        print("1  导入城市数据（读取csv、清洗、计算IAQI/AQI）")
        print("2  数据查询")
        print("3  增加新数据")
        print("4  修改指定日期数据")
        print("5  保存数据到CSV")
        print("6  统计分析（控制台打印统计结果）")
        print("7  导出统计结果到Excel多工作表")
        print("8  生成可视化图表并写入Excel")
        print("9  一键执行：统计+导出Excel+图表")
        print("10 切换已经导入的城市")
        print("11  河北其他城市空气质量对比")
        print("0  退出系统")
        opt = input("请输入功能编号：").strip()

        if opt == "0":
            print("***感谢使用河北省空气质量分析系统，再见！***")
            break

        # 1以外功能，必须选好城市
        if opt not in ["1","11"]:
            if current_city is None or current_city not in city_data:
                print("!请先执行【1 导入城市数据】，或者【10切换城市】！")
                input("按回车键返回主菜单...")
                continue

        # 获取当前城市的dataframe
        if current_city is not None:
            df = city_data[current_city]

        if opt == "1":
            print("\n可导入城市列表：")
            for idx,c in enumerate(hebei_city_list):
                print(f"{idx+1}.{c}")
            sel = input("输入城市名称：").strip()
            if sel not in hebei_city_list:
                print("城市名称无效！")
                input("回车返回")
                continue
            try:
                df_load = load_and_calc_data(sel)
                city_data[sel] = df_load
                current_city = sel
                print(f"{sel}导入完成，已自动切换为当前操作城市")
            except FileNotFoundError:
                print(f"找不到 {city_file_map[sel]} 文件，请确认csv放在程序同目录！")

        elif opt == "2":
            query_data(df)
        elif opt == "3":
            df = add_new_row(df)
            city_data[current_city] = df
        elif opt == "4":
            df = modify_data(df)
            city_data[current_city] = df
        elif opt == "5":
            save_to_csv(df, current_city)
        elif opt == "6":
            do_stat_print(df)
        elif opt == "7":
            export_stat_excel(df, current_city)
        elif opt == "8":
            draw_and_insert_excel(df, current_city)
        elif opt == "9":
            do_all_in_one(df, current_city)
        elif opt == "10":
            print("\n已导入城市：",list(city_data.keys()))
            if len(city_data) ==0:
                print("还没有导入任何城市数据！")
                input()
                continue
            new_city = input("输入要切换到的城市名：").strip()
            if new_city in city_data:
                current_city = new_city
                print(f"成功切换到：{current_city}")
            else:
                print("该城市尚未导入！")
        elif opt == "11":
            city_compare()
        else:
            print("！无效输入！")
        input("\n按回车键返回主菜单...")

#登陆系统
USER_FILE = "user.txt"

def init_user_file():
    """如果用户文件不存在，自动创建空文件"""
    if not os.path.exists(USER_FILE):
        with open(USER_FILE, "w", encoding="utf-8") as f:
            pass

def register():
    """新用户注册"""
    init_user_file()
    print("\n======= 用户注册 =======")
    username = input("请设置用户名：").strip()
    password = input("请设置密码：").strip()

    if len(username) == 0 or len(password) == 0:
        print("！用户名和密码不能为空！注册失败")
        return False

    #读取已有全部用户
    with open(USER_FILE, "r", encoding="utf-8") as f:
        lines = f.readlines()
    exist_users = [line.split(":")[0] for line in lines if line.strip()]

    if username in exist_users:
        print(f"！用户名【{username}】已经存在，请勿重复注册！")
        return False

    #写入新用户
    with open(USER_FILE, "a", encoding="utf-8") as f:
        f.write(f"{username}:{password}\n")
    print(f"！注册成功！用户名:{username}，请返回登录")
    return True


def user_login():
    """登录：用户名+密码+4位验证码，密码最多3次机会，验证码错误不消耗次数"""
    init_user_file()
    max_pwd_try = 3
    pwd_used = 0

    while pwd_used < max_pwd_try:
        print("\n======= 用户登录 =======")
        verify_code = random.randint(1000,9999)
        print(f"（为确保您是人类）本次验证码：{verify_code}")
        username = input("请输入用户名：").strip()
        password = input("请输入密码（最多输入三次否则强制退出）：").strip()
        input_vc = input("请输入验证码：").strip()

        #验证码校验
        if input_vc != str(verify_code):
            print("！验证码错误，请重新输入，验证码已刷新\n")
            continue

        #读取全部账号比对
        with open(USER_FILE,"r",encoding="utf-8") as f:
            user_lines = f.readlines()
        login_ok = False
        for line in user_lines:
            line = line.strip()
            if not line:
                continue
            un, pw = line.split(":")
            if un == username and pw == password:
                login_ok = True
                break

        if login_ok:
            print("！登录成功！欢迎进入河北省空气质量分析系统")
            return True
        else:
            pwd_used +=1
            remain = max_pwd_try - pwd_used
            print(f"*用户名或密码错误！剩余密码尝试次数：{remain}\n")

    print("***密码连续3次错误，您无权使用本程序如有疑问请联系管理员：13111630000，系统强制退出！")
    return False


def auth_entry():
    """身份入口：选择登录或者注册"""
    while True:
        print("\n======== 河北省空气质量分析系统 ========")
        print("1  用户登录")
        print("2  新用户注册")
        print("0  退出程序")
        select = input("请选择操作：").strip()
        if select == "1":
            res = user_login()
            return res
        elif select == "2":
            register()
        elif select == "0":
            print("程序退出")
            return False
        else:
            print("无效输入，请输入0/1/2")
if __name__ == "__main__":
    status = auth_entry()
    if status:
        main_menu()
    else:
        exit(0)
