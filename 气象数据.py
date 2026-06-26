import pandas as pd
from pathlib import Path

# 文件路径
input_file = Path(r"E:\桌面\粮食产能\2010年至2025年数据气象数据.xlsx")
output_file = input_file.parent / "2010-2025各省逐年气象平均值.xlsx"

province_list = [
    "安徽", "北京", "福建", "甘肃", "广东", "广西", "贵州", "海南",
    "河北", "河南", "黑龙江", "湖北", "湖南", "吉林", "江苏", "江西",
    "辽宁", "内蒙古", "宁夏", "青海", "山东", "山西", "陕西", "上海",
    "四川", "天津", "西藏", "新疆", "云南", "浙江", "重庆"
]

value_columns = [
    "平均气温（℃）-平均",
    "日最高气温（℃）-平均",
    "日最低气温（℃）-平均",
    "20-20时累计降水量（MM）-平均"
]

# 检查文件是否存在
if not input_file.exists():
    raise FileNotFoundError(f"没有找到文件：{input_file}")

# 读取xlsx文件
df = pd.read_excel(input_file, engine="openpyxl")

# 清理列名
df.columns = (
    df.columns.astype(str)
    .str.strip()
    .str.replace("\n", "", regex=False)
    .str.replace("\r", "", regex=False)
)

print("实际列名：")
print(df.columns.tolist())

# 清理省份和年份
df["省"] = df["省"].astype(str).str.strip()
df["年"] = pd.to_numeric(df["年"], errors="coerce")

# 将指标列转换为数值
for column in value_columns:
    if column not in df.columns:
        raise KeyError(
            f"未找到列：{column}\n"
            f"文件实际列名：{df.columns.tolist()}"
        )

    df[column] = pd.to_numeric(df[column], errors="coerce")

# 筛选省份及2010—2025年
df_filtered = df[
    df["省"].isin(province_list)
    & df["年"].between(2010, 2025)
].copy()

df_filtered["年"] = df_filtered["年"].astype(int)

# 按省份、年份计算全部站点平均值
result_mean = (
    df_filtered
    .groupby(["省", "年"], as_index=False)
    .agg(
        站点数=("站号", "nunique"),
        **{
            column: (column, "mean")
            for column in value_columns
        }
    )
)

# 建立31个省份×16年的完整组合
full_data = pd.MultiIndex.from_product(
    [province_list, range(2010, 2026)],
    names=["省", "年"]
).to_frame(index=False)

# 合并结果
result = full_data.merge(
    result_mean,
    on=["省", "年"],
    how="left"
)

result["站点数"] = result["站点数"].fillna(0).astype(int)
result[value_columns] = result[value_columns].round(2)

# 保存结果
result.to_excel(
    output_file,
    index=False,
    sheet_name="省级年度平均",
    engine="openpyxl"
)

print("\n计算完成！")
print(f"结果文件保存在：{output_file}")
print(result.head(20))