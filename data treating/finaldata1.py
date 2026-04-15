# -*- coding: utf-8 -*-
from pathlib import Path
import pandas as pd
import numpy as np

# ========= 路径 =========
DATA_DIR = Path(r"C:\Users\张超\Desktop\服务外包\数据集及类型")

INPUT_FILE = DATA_DIR / "学生_学期主表_高覆盖原始拼接版_v2.xlsx"
OUTPUT_FILE = DATA_DIR / "学生_学期主表_高覆盖质量清洗版.xlsx"


# ========= 工具函数 =========
def clip_non_negative(x):
    if pd.isna(x):
        return np.nan
    try:
        v = float(x)
    except Exception:
        return np.nan
    if v < 0:
        return np.nan
    return v


def clip_score_0_100(x):
    if pd.isna(x):
        return np.nan
    try:
        v = float(x)
    except Exception:
        return np.nan
    if v < 0 or v > 100:
        return np.nan
    return v


def clip_rate_0_1(x):
    if pd.isna(x):
        return np.nan
    try:
        v = float(x)
    except Exception:
        return np.nan
    if v < 0 or v > 1:
        return np.nan
    return v


def print_nonzero_ratio(df, cols, title):
    print(f"\n===== {title} =====")
    for c in cols:
        if c in df.columns:
            non_zero = (df[c].fillna(0) != 0).sum()
            print(f"{c} 非0比例：{non_zero}/{len(df)} = {non_zero/len(df):.2%}")


def print_missing_ratio(df, cols, title):
    print(f"\n===== {title} =====")
    for c in cols:
        if c in df.columns:
            miss = df[c].isna().sum()
            print(f"{c} 缺失比例：{miss}/{len(df)} = {miss/len(df):.2%}")


# ========= 主流程 =========
def main():
    print("开始生成高覆盖主表质量清洗版...")

    if not INPUT_FILE.exists():
        raise FileNotFoundError(f"找不到输入文件：{INPUT_FILE}")

    df = pd.read_excel(INPUT_FILE, engine="openpyxl")
    print(f"输入主表行数：{len(df)}")
    print(f"输入主表列数：{len(df.columns)}")

    # =========================
    # 1. 基础字段检查
    # =========================
    key_cols = ["学号", "学年", "学期"]
    for c in key_cols:
        if c not in df.columns:
            raise ValueError(f"缺少关键字段：{c}")

    # =========================
    # 2. 类别缺失填充
    # =========================
    cat_cols = ["性别", "民族名称", "政治面貌名称", "出生日期", "籍贯", "学院", "专业"]
    for c in cat_cols:
        if c in df.columns:
            df[c] = df[c].fillna("未知").astype(str).str.strip()
            df[c] = df[c].replace({
                "": "未知",
                "nan": "未知",
                "None": "未知",
            })

    # =========================
    # 3. 数值字段清洗
    # =========================
    # 3.1 成绩类
    score_cols = ["平均课程成绩", "平均绩点成绩"]
    if "平均课程成绩" in df.columns:
        df["平均课程成绩"] = df["平均课程成绩"].apply(clip_score_0_100)

    if "平均绩点成绩" in df.columns:
        # 绩点不设上限 100，但至少不能为负
        df["平均绩点成绩"] = df["平均绩点成绩"].apply(clip_non_negative)

    # 3.2 非负型字段
    nonneg_cols = [
        "选课门数",
        "重修课程数_按学期",
        "成绩记录数",
        "总学分",
        "挂科门数",
        "重修重考门数",
        "平均每门课学分",
        "跑步打卡记录数",
        "跑步打卡天数",
        "学习活跃度粗指标",
        "学业风险粗指标",
    ]
    for c in nonneg_cols:
        if c in df.columns:
            df[c] = df[c].apply(clip_non_negative)

    # 3.3 比例型字段
    rate_cols = ["挂科率", "重修率"]
    for c in rate_cols:
        if c in df.columns:
            df[c] = df[c].apply(clip_rate_0_1)

    # =========================
    # 4. 处理明显异常逻辑
    # =========================
    # 如果成绩记录数=0，则和成绩相关的聚合值应该视为缺失再统一处理
    if {"成绩记录数", "平均课程成绩", "总学分", "挂科门数", "平均绩点成绩"}.issubset(df.columns):
        zero_score_mask = df["成绩记录数"].fillna(0) == 0
        df.loc[zero_score_mask, "平均课程成绩"] = np.nan
        df.loc[zero_score_mask, "平均绩点成绩"] = np.nan
        df.loc[zero_score_mask, "总学分"] = df.loc[zero_score_mask, "总学分"].fillna(0)
        df.loc[zero_score_mask, "挂科门数"] = df.loc[zero_score_mask, "挂科门数"].fillna(0)

    # 如果跑步记录数=0，则跑步天数应该视为0
    if {"跑步打卡记录数", "跑步打卡天数"}.issubset(df.columns):
        zero_run_mask = df["跑步打卡记录数"].fillna(0) == 0
        df.loc[zero_run_mask, "跑步打卡天数"] = 0

    # =========================
    # 5. 生成建模版字段
    # =========================
    # 保留原始字段缺失语义，同时导出给建模的填充值字段
    model_fill_cols = [
        "平均课程成绩",
        "平均绩点成绩",
        "总学分",
        "挂科门数",
        "重修重考门数",
        "平均每门课学分",
        "挂科率",
        "重修率",
        "跑步打卡记录数",
        "跑步打卡天数",
        "学习活跃度粗指标",
        "学业风险粗指标",
    ]

    for c in model_fill_cols:
        if c in df.columns:
            new_col = f"{c}_建模版"
            df[new_col] = pd.to_numeric(df[c], errors="coerce").fillna(0)

    # =========================
    # 6. 覆盖率复查
    # =========================
    print_missing_ratio(
        df,
        ["平均课程成绩", "平均绩点成绩", "总学分", "挂科门数", "跑步打卡记录数", "跑步打卡天数"],
        "清洗后缺失情况"
    )

    print_nonzero_ratio(
        df,
        [
            "选课门数",
            "重修课程数_按学期",
            "成绩记录数",
            "平均课程成绩_建模版",
            "总学分_建模版",
            "挂科门数_建模版",
            "跑步打卡记录数_建模版",
            "跑步打卡天数_建模版",
            "学习活跃度粗指标_建模版",
            "学业风险粗指标_建模版",
        ],
        "清洗后关键字段非0比例"
    )

    # =========================
    # 7. 预览
    # =========================
    print("\n===== 清洗结果预览 =====")
    preview_cols = [
        "学号", "学年", "学期",
        "性别", "学院", "专业",
        "选课门数",
        "成绩记录数",
        "平均课程成绩",
        "平均课程成绩_建模版",
        "总学分",
        "总学分_建模版",
        "挂科门数",
        "挂科率",
        "跑步打卡记录数",
        "跑步打卡天数",
    ]
    preview_cols = [c for c in preview_cols if c in df.columns]
    print(df[preview_cols].head(10))

    # =========================
    # 8. 输出
    # =========================
    df.to_excel(OUTPUT_FILE, index=False)

    print("\n===== 输出完成 =====")
    print(f"输出文件：{OUTPUT_FILE}")
    print(f"最终行数：{len(df)}")
    print(f"最终列数：{len(df.columns)}")


if __name__ == "__main__":
    main()