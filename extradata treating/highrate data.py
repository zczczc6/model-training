# -*- coding: utf-8 -*-
"""
功能：
把“学生_学期主表_高覆盖正式建模版.xlsx”处理成可直接用于 K-Prototypes 的训练输入。



输出：
1. 高覆盖正式建模版_自动分型结果.xlsx
2. 高覆盖正式建模版_KPrototypes训练输入.xlsx
3. 高覆盖正式建模版_KPrototypes训练输入.csv
4. 高覆盖正式建模版_字段角色清单.xlsx
5. 高覆盖正式建模版_categorical_columns.txt
"""

from pathlib import Path
import pandas as pd
import numpy as np

# =========================
# 路径配置
# =========================
BASE_DIR = Path(r"C:\Users\张超\Desktop\原始输出数据")

INPUT_PATH = BASE_DIR / "学生_学期主表_高覆盖正式建模版.xlsx"

OUT_TYPED = BASE_DIR / "高覆盖正式建模版_自动分型结果.xlsx"
OUT_TRAIN_XLSX = BASE_DIR / "高覆盖正式建模版_KPrototypes训练输入.xlsx"
OUT_TRAIN_CSV = BASE_DIR / "高覆盖正式建模版_KPrototypes训练输入.csv"
OUT_FIELD_ROLE = BASE_DIR / "高覆盖正式建模版_字段角色清单.xlsx"
OUT_CAT_TXT = BASE_DIR / "高覆盖正式建模版_categorical_columns.txt"


# =========================
# 配置项
# =========================
ID_COLS = ["学号"]
META_COLS = ["学年", "学期"]

# 这些字段不进入主聚类训练，只保留在 typed 结果里
EXCLUDE_COLS = [
    "cluster_main",
    "cluster_main_name",
    "cluster_subtype",
    "cluster_final_name"
]

# 强制类别字段（即使看起来是数字）
FORCE_CATEGORICAL = [
    "学年",
    "学期"
]

# 强制排除字段
FORCE_EXCLUDE_KEYWORDS = [
    "姓名", "证件", "手机号", "电话", "邮箱", "住址"
]

# 数值列缩尾比例
WINSOR_LOW = 0.01
WINSOR_HIGH = 0.99


# =========================
# 工具函数
# =========================
def norm_col(c):
    return str(c).strip().replace("\n", "").replace("\r", "")


def safe_read_excel(path):
    df = pd.read_excel(path, dtype=object)
    df.columns = [norm_col(c) for c in df.columns]
    return df


def clean_object_series(s: pd.Series):
    s = s.astype(str).str.strip()
    s = s.replace({
        "nan": np.nan,
        "None": np.nan,
        "null": np.nan,
        "NaN": np.nan,
        "": np.nan
    })
    return s


def try_numeric_ratio(s: pd.Series):
    x = pd.to_numeric(s, errors="coerce")
    return x.notna().mean(), x


def winsorize_series(s: pd.Series, low_q=0.01, high_q=0.99):
    s = pd.to_numeric(s, errors="coerce")
    valid = s.dropna()
    if valid.empty:
        return s
    low = valid.quantile(low_q)
    high = valid.quantile(high_q)
    return s.clip(lower=low, upper=high)


def zscore_series(s: pd.Series):
    s = pd.to_numeric(s, errors="coerce")
    mean = s.mean()
    std = s.std()
    if pd.isna(std) or std == 0:
        return s.fillna(mean if pd.notna(mean) else 0)
    return (s.fillna(mean) - mean) / std


def classify_column(col_name: str, s: pd.Series):
    """
    自动分成：
    - id
    - meta
    - categorical
    - numeric
    - exclude
    """
    if col_name in ID_COLS:
        return "id"

    if col_name in META_COLS:
        return "meta"

    if col_name in EXCLUDE_COLS:
        return "exclude"

    if any(k in col_name for k in FORCE_EXCLUDE_KEYWORDS):
        return "exclude"

    if col_name in FORCE_CATEGORICAL:
        return "categorical"

    s_clean = clean_object_series(s)

    # 如果唯一值太少，优先看成类别
    nunique = s_clean.nunique(dropna=True)
    total = len(s_clean)

    numeric_ratio, numeric_conv = try_numeric_ratio(s_clean)

    # 规则1：明显数值列
    if numeric_ratio >= 0.9:
        # 但如果唯一值特别少，也可能是类别编码
        if nunique <= 8 and nunique / max(total, 1) < 0.05:
            return "categorical"
        return "numeric"

    # 规则2：低基数类别
    if nunique <= 20:
        return "categorical"

    # 规则3：其余对象列默认类别
    return "categorical"


# =========================
# 1. 读取数据
# =========================
df = safe_read_excel(INPUT_PATH)

# 全部先清一遍 object
for c in df.columns:
    if df[c].dtype == object:
        df[c] = clean_object_series(df[c])

# =========================
# 2. 自动分型
# =========================
field_rows = []
role_map = {}

for c in df.columns:
    role = classify_column(c, df[c])
    role_map[c] = role

    s = df[c]
    non_null = s.notna().sum()
    nunique = s.nunique(dropna=True)

    field_rows.append({
        "字段名": c,
        "字段角色": role,
        "非空数": int(non_null),
        "缺失率": round(1 - non_null / len(df), 6) if len(df) else 0,
        "唯一值数": int(nunique)
    })

field_df = pd.DataFrame(field_rows)

# =========================
# 3. 生成 typed 结果（带角色信息）
# =========================
typed_df = df.copy()

# =========================
# 4. 构造训练输入
# =========================
train_cols = [c for c in df.columns if role_map[c] in ["numeric", "categorical", "meta"]]
train_df = df[train_cols].copy()

numeric_cols = [c for c in train_df.columns if role_map[c] == "numeric"]
categorical_cols = [c for c in train_df.columns if role_map[c] in ["categorical", "meta"]]

# ---- 数值列处理：转数值、缺失填补、缩尾、标准化
for c in numeric_cols:
    train_df[c] = pd.to_numeric(train_df[c], errors="coerce")
    train_df[c] = winsorize_series(train_df[c], WINSOR_LOW, WINSOR_HIGH)
    train_df[c] = zscore_series(train_df[c])

# ---- 类别列处理：缺失填补 + 字符串化
for c in categorical_cols:
    train_df[c] = train_df[c].astype("object")
    train_df[c] = train_df[c].fillna("缺失").astype(str)

# =========================
# 5. 输出字段角色清单
# =========================
with pd.ExcelWriter(OUT_FIELD_ROLE, engine="openpyxl") as writer:
    field_df.to_excel(writer, index=False, sheet_name="字段角色")
    pd.DataFrame({"numeric_cols": numeric_cols}).to_excel(writer, index=False, sheet_name="数值字段")
    pd.DataFrame({"categorical_cols": categorical_cols}).to_excel(writer, index=False, sheet_name="类别字段")
    pd.DataFrame({"train_cols": train_cols}).to_excel(writer, index=False, sheet_name="建模字段")

# 输出类别列名索引（供 kmodes / K-Prototypes 使用）
cat_indices = [train_df.columns.get_loc(c) for c in categorical_cols]

with open(OUT_CAT_TXT, "w", encoding="utf-8-sig") as f:
    f.write("categorical_columns_names:\n")
    for c in categorical_cols:
        f.write(f"{c}\n")
    f.write("\n")
    f.write("categorical_columns_indices:\n")
    f.write(",".join(map(str, cat_indices)))

# =========================
# 6. 导出结果
# =========================
typed_df.to_excel(OUT_TYPED, index=False)
train_df.to_excel(OUT_TRAIN_XLSX, index=False)
train_df.to_csv(OUT_TRAIN_CSV, index=False, encoding="utf-8-sig")

print("处理完成。")
print(f"自动分型结果：{OUT_TYPED}")
print(f"K-Prototypes训练输入xlsx：{OUT_TRAIN_XLSX}")
print(f"K-Prototypes训练输入csv：{OUT_TRAIN_CSV}")
print(f"字段角色清单：{OUT_FIELD_ROLE}")
print(f"类别字段索引：{OUT_CAT_TXT}")
print(f"数值字段数：{len(numeric_cols)}")
print(f"类别字段数：{len(categorical_cols)}")
print(f"训练字段总数：{len(train_cols)}")