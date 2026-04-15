# -*- coding: utf-8 -*-
"""
最终调整高/低覆盖表：

规则：
1. 从高覆盖表中移除图书馆特征
2. 把图书馆特征加入低覆盖表
3. 低覆盖表中删除覆盖率为 0 的新增特征
4. 重新输出调整后的高/低覆盖表
5. 重新输出调整后的覆盖率检查结果
"""

from pathlib import Path
import pandas as pd
import numpy as np

# =========================
# 路径配置
# =========================
BASE_DIR = Path(r"C:\Users\张超\Desktop\原始输出数据")

HIGH_TABLE_PATH = BASE_DIR / "学生_学期主表_高覆盖质量清洗版_并入散表后.xlsx"
HIGH_COVER_PATH = BASE_DIR / "学生_学期主表_高覆盖质量清洗版_覆盖率检查.xlsx"

LOW_TABLE_PATH = BASE_DIR / "学生_学期主表_低覆盖修正表_并入散表后.xlsx"
LOW_COVER_PATH = BASE_DIR / "学生_学期主表_低覆盖修正表_覆盖率检查.xlsx"

OUT_HIGH_TABLE = BASE_DIR / "学生_学期主表_高覆盖质量清洗版_最终版.xlsx"
OUT_LOW_TABLE = BASE_DIR / "学生_学期主表_低覆盖修正表_最终版.xlsx"

OUT_HIGH_COVER = BASE_DIR / "学生_学期主表_高覆盖质量清洗版_最终覆盖率检查.xlsx"
OUT_LOW_COVER = BASE_DIR / "学生_学期主表_低覆盖修正表_最终覆盖率检查.xlsx"


# =========================
# 工具函数
# =========================
def norm_col(c):
    return str(c).strip().replace("\n", "").replace("\r", "")


def safe_read_excel(path):
    df = pd.read_excel(path, dtype=object)
    df.columns = [norm_col(c) for c in df.columns]
    return df


def coverage_report(df, new_cols):
    rows = []
    total_rows = len(df)

    for c in new_cols:
        non_null = df[c].notna().sum()
        rows.append({
            "特征名": c,
            "非空行数": int(non_null),
            "总行数": int(total_rows),
            "覆盖率": round(non_null / total_rows, 6) if total_rows else 0,
            "数据类型": str(df[c].dtype)
        })

    return pd.DataFrame(rows).sort_values(["覆盖率", "特征名"], ascending=[False, True]).reset_index(drop=True)


def coverage_report_by_year_sem(df, new_cols):
    if "学年" not in df.columns or "学期" not in df.columns:
        return pd.DataFrame()

    rows = []
    for (year_val, sem_val), sub in df.groupby(["学年", "学期"], dropna=False):
        total_rows = len(sub)
        for c in new_cols:
            non_null = sub[c].notna().sum()
            rows.append({
                "学年": year_val,
                "学期": sem_val,
                "特征名": c,
                "非空行数": int(non_null),
                "总行数": int(total_rows),
                "覆盖率": round(non_null / total_rows, 6) if total_rows else 0
            })

    return pd.DataFrame(rows)


def build_source_df(cols):
    rows = []
    for c in cols:
        if c.startswith("作业_"):
            src = "学生作业提交记录"
        elif c.startswith("考试_"):
            src = "考试提交记录"
        elif c.startswith("课堂任务_"):
            src = "课堂任务参与"
        elif c.startswith("图书馆_"):
            src = "图书馆打卡记录"
        elif c.startswith("门禁_"):
            src = "门禁数据"
        elif c.startswith("日常锻炼_"):
            src = "日常锻炼"
        else:
            src = "原表字段/其他"
        rows.append({"特征名": c, "来源表": src})
    return pd.DataFrame(rows)


# =========================
# 读取文件
# =========================
high_df = safe_read_excel(HIGH_TABLE_PATH)
low_df = safe_read_excel(LOW_TABLE_PATH)

high_cover_df = safe_read_excel(HIGH_COVER_PATH)
low_cover_df = safe_read_excel(LOW_COVER_PATH)

# 当前表原始字段
high_cols_before = list(high_df.columns)
low_cols_before = list(low_df.columns)

# 图书馆字段
library_cols = [c for c in high_df.columns if str(c).startswith("图书馆_")]

# 低覆盖表里覆盖率为0的新增字段
zero_cover_cols = []
if "特征名" in low_cover_df.columns and "覆盖率" in low_cover_df.columns:
    tmp = low_cover_df.copy()
    tmp["覆盖率"] = pd.to_numeric(tmp["覆盖率"], errors="coerce")
    zero_cover_cols = tmp.loc[tmp["覆盖率"].fillna(-1) == 0, "特征名"].astype(str).tolist()

# =========================
# 1. 从高覆盖表删除图书馆字段
# =========================
high_final = high_df.drop(columns=[c for c in library_cols if c in high_df.columns], errors="ignore").copy()

# =========================
# 2. 把图书馆字段加入低覆盖表
#    按 学号+学年+学期 对齐
# =========================
key_cols = ["学号", "学年", "学期"]

library_feat_df = pd.DataFrame()
if library_cols:
    needed_cols = [c for c in key_cols if c in high_df.columns] + library_cols
    library_feat_df = high_df[needed_cols].copy()

    # 去重，避免 merge 扩行
    library_feat_df = library_feat_df.drop_duplicates(subset=[c for c in key_cols if c in library_feat_df.columns])

    if all(c in low_df.columns for c in key_cols) and all(c in library_feat_df.columns for c in key_cols):
        # 先删低覆盖表里可能已有的同名图书馆字段，再合并
        low_tmp = low_df.drop(columns=[c for c in library_cols if c in low_df.columns], errors="ignore").copy()
        low_final = low_tmp.merge(library_feat_df, on=key_cols, how="left")
    else:
        low_final = low_df.copy()
else:
    low_final = low_df.copy()

# =========================
# 3. 低覆盖表中删除覆盖率为0的字段
# =========================
drop_zero_cols = [c for c in zero_cover_cols if c in low_final.columns]
low_final = low_final.drop(columns=drop_zero_cols, errors="ignore").copy()

# =========================
# 4. 重新计算覆盖率
#    这里把“新增字段”定义为带这些前缀的字段
# =========================
prefixes = ("作业_", "考试_", "课堂任务_", "图书馆_", "门禁_", "日常锻炼_")

high_new_cols = [c for c in high_final.columns if str(c).startswith(prefixes)]
low_new_cols = [c for c in low_final.columns if str(c).startswith(prefixes)]

high_cover_final = coverage_report(high_final, high_new_cols)
low_cover_final = coverage_report(low_final, low_new_cols)

high_cover_by = coverage_report_by_year_sem(high_final, high_new_cols)
low_cover_by = coverage_report_by_year_sem(low_final, low_new_cols)

high_source_df = build_source_df(high_new_cols)
low_source_df = build_source_df(low_new_cols)

if not high_cover_final.empty:
    high_cover_final = high_cover_final.merge(high_source_df, on="特征名", how="left")

if not low_cover_final.empty:
    low_cover_final = low_cover_final.merge(low_source_df, on="特征名", how="left")

# =========================
# 5. 导出
# =========================
high_final.to_excel(OUT_HIGH_TABLE, index=False)
low_final.to_excel(OUT_LOW_TABLE, index=False)

with pd.ExcelWriter(OUT_HIGH_COVER, engine="openpyxl") as writer:
    high_cover_final.to_excel(writer, index=False, sheet_name="总体覆盖率")
    if not high_cover_by.empty:
        high_cover_by.to_excel(writer, index=False, sheet_name="分学年学期覆盖率")
    high_source_df.to_excel(writer, index=False, sheet_name="新增特征来源表")

with pd.ExcelWriter(OUT_LOW_COVER, engine="openpyxl") as writer:
    low_cover_final.to_excel(writer, index=False, sheet_name="总体覆盖率")
    if not low_cover_by.empty:
        low_cover_by.to_excel(writer, index=False, sheet_name="分学年学期覆盖率")
    low_source_df.to_excel(writer, index=False, sheet_name="新增特征来源表")

print("调整完成。")
print(f"高覆盖最终表：{OUT_HIGH_TABLE}")
print(f"低覆盖最终表：{OUT_LOW_TABLE}")
print(f"高覆盖最终覆盖率检查：{OUT_HIGH_COVER}")
print(f"低覆盖最终覆盖率检查：{OUT_LOW_COVER}")
print(f"从高覆盖表移出的图书馆字段数：{len(library_cols)}")
print(f"从低覆盖表删除的零覆盖字段数：{len(drop_zero_cols)}")