# -*- coding: utf-8 -*-
"""
功能：
把“学生_学期主表_低覆盖修正规则版.xlsx”处理成后续 cluster_subtype / cluster_final_name 可直接使用的规则输入表。


输出：
1. 低覆盖修正规则版_规则输入表.xlsx
2. 低覆盖修正规则版_规则字段清单.xlsx
"""

from pathlib import Path
import pandas as pd
import numpy as np

# =========================
# 路径配置
# =========================
BASE_DIR = Path(r"C:\Users\张超\Desktop\原始输出数据")

INPUT_PATH = BASE_DIR / "学生_学期主表_低覆盖修正规则版.xlsx"
OUT_RULE_XLSX = BASE_DIR / "低覆盖修正规则版_规则输入表.xlsx"
OUT_RULE_FIELD = BASE_DIR / "低覆盖修正规则版_规则字段清单.xlsx"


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


def to_numeric(s):
    return pd.to_numeric(s, errors="coerce")


def qcut_label(s, q=3, labels=None):
    """
    更稳的分位分箱：
    - 自动适配实际可分箱数
    - 避免 labels 数量和箱数不匹配
    - 避免 np.where 字符串/NaN 混型报错
    """
    s = to_numeric(s)
    out = pd.Series(pd.NA, index=s.index, dtype="object")

    valid = s.dropna()
    if valid.empty:
        return out

    # 不同值太少时，直接给“中”
    if valid.nunique() < 2:
        out.loc[s.notna()] = "中"
        return out

    try:
        # 先不传 labels，避免 duplicates='drop' 后标签数量不匹配
        cat = pd.qcut(valid, q=q, duplicates="drop")
        n_bins = len(cat.cat.categories)

        if n_bins <= 1:
            mapped = pd.Series("中", index=valid.index, dtype="object")
        else:
            if labels is not None:
                use_labels = labels[:n_bins]
            else:
                default_label_map = {
                    2: ["低", "高"],
                    3: ["低", "中", "高"],
                    4: ["低", "中低", "中高", "高"]
                }
                use_labels = default_label_map.get(
                    n_bins,
                    [f"第{i+1}档" for i in range(n_bins)]
                )

            # 用 codes 映射标签，最稳
            codes = cat.cat.codes
            mapped = pd.Series(
                [use_labels[i] if i >= 0 else pd.NA for i in codes],
                index=valid.index,
                dtype="object"
            )

        out.loc[valid.index] = mapped
        return out

    except Exception:
        # 回退：所有非空都记为“中”
        out.loc[s.notna()] = "中"
        return out


# =========================
# 1. 读取数据
# =========================
df = safe_read_excel(INPUT_PATH)

for c in df.columns:
    if df[c].dtype == object:
        df[c] = clean_object_series(df[c])

# =========================
# 2. 保留基础规则字段
# =========================
base_cols = [c for c in ["学号", "学年", "学期"] if c in df.columns]
library_cols = [c for c in df.columns if c.startswith("图书馆_")]
gate_cols = [c for c in df.columns if c.startswith("门禁_")]

keep_cols = base_cols + library_cols + gate_cols
rule_df = df[keep_cols].copy()

# 数值化
for c in library_cols + gate_cols:
    rule_df[c] = to_numeric(rule_df[c])

# =========================
# 3. 自动构造规则辅助字段
# =========================

# 是否有图书馆记录
if "图书馆_总刷卡次数" in rule_df.columns:
    rule_df["规则_是否有图书馆记录"] = np.where(
        rule_df["图书馆_总刷卡次数"].fillna(0) > 0, 1, 0
    )
    rule_df["规则_图书馆活跃强度"] = qcut_label(
        rule_df["图书馆_总刷卡次数"],
        q=3,
        labels=["低活跃", "中活跃", "高活跃"]
    )

if "图书馆_活跃天数" in rule_df.columns:
    rule_df["规则_图书馆活跃天数等级"] = qcut_label(
        rule_df["图书馆_活跃天数"],
        q=3,
        labels=["低活跃天数", "中活跃天数", "高活跃天数"]
    )

if "图书馆_晚间刷卡次数" in rule_df.columns:
    rule_df["规则_图书馆晚间活跃等级"] = qcut_label(
        rule_df["图书馆_晚间刷卡次数"],
        q=3,
        labels=["低晚间活跃", "中晚间活跃", "高晚间活跃"]
    )

if "图书馆_周末刷卡次数" in rule_df.columns:
    rule_df["规则_图书馆周末活跃等级"] = qcut_label(
        rule_df["图书馆_周末刷卡次数"],
        q=3,
        labels=["低周末活跃", "中周末活跃", "高周末活跃"]
    )

# 是否有门禁记录
if "门禁_总刷卡次数" in rule_df.columns:
    rule_df["规则_是否有门禁记录"] = np.where(
        rule_df["门禁_总刷卡次数"].fillna(0) > 0, 1, 0
    )
    rule_df["规则_门禁活跃强度"] = qcut_label(
        rule_df["门禁_总刷卡次数"],
        q=3,
        labels=["低门禁活跃", "中门禁活跃", "高门禁活跃"]
    )

if "门禁_凌晨刷卡次数" in rule_df.columns:
    rule_df["规则_凌晨门禁等级"] = qcut_label(
        rule_df["门禁_凌晨刷卡次数"],
        q=3,
        labels=["低凌晨门禁", "中凌晨门禁", "高凌晨门禁"]
    )

if "门禁_晚间刷卡次数" in rule_df.columns:
    rule_df["规则_晚间门禁等级"] = qcut_label(
        rule_df["门禁_晚间刷卡次数"],
        q=3,
        labels=["低晚间门禁", "中晚间门禁", "高晚间门禁"]
    )

if "门禁_活跃天数" in rule_df.columns:
    rule_df["规则_门禁活跃天数等级"] = qcut_label(
        rule_df["门禁_活跃天数"],
        q=3,
        labels=["低活跃天数", "中活跃天数", "高活跃天数"]
    )

if "门禁_周末刷卡次数" in rule_df.columns:
    rule_df["规则_门禁周末活跃等级"] = qcut_label(
        rule_df["门禁_周末刷卡次数"],
        q=3,
        labels=["低周末门禁", "中周末门禁", "高周末门禁"]
    )

# =========================
# 4. 字段清单
# =========================
field_rows = []
for c in rule_df.columns:
    if c in ["学号", "学年", "学期"]:
        role = "主键字段"
    elif c.startswith("图书馆_"):
        role = "原始修正规则字段-图书馆"
    elif c.startswith("门禁_"):
        role = "原始修正规则字段-门禁"
    elif c.startswith("规则_"):
        role = "派生修正规则字段"
    else:
        role = "其他"

    field_rows.append({
        "字段名": c,
        "字段角色": role
    })

field_df = pd.DataFrame(field_rows)

# =========================
# 5. 导出
# =========================
rule_df.to_excel(OUT_RULE_XLSX, index=False)

with pd.ExcelWriter(OUT_RULE_FIELD, engine="openpyxl") as writer:
    field_df.to_excel(writer, index=False, sheet_name="字段清单")
    pd.DataFrame({"规则字段": list(rule_df.columns)}).to_excel(
        writer, index=False, sheet_name="最终保留字段"
    )

print("处理完成。")
print(f"规则输入表：{OUT_RULE_XLSX}")
print(f"规则字段清单：{OUT_RULE_FIELD}")
print(f"规则表字段数：{len(rule_df.columns)}")