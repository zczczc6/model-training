# -*- coding: utf-8 -*-
from pathlib import Path
import pandas as pd
import numpy as np

# ========= 路径 =========
DATA_DIR = Path(r"C:\Users\张超\Desktop\服务外包\数据集及类型")

INPUT_FILE = DATA_DIR / "学生_学期主表_v1.xlsx"
OUTPUT_FILE = DATA_DIR / "学生_学期主表_v1_质量清洗版.xlsx"


# ========= 工具函数 =========
def safe_div(a, b):
    if pd.isna(b) or b == 0:
        return 0.0
    return a / b


def clip_score_0_100(x):
    """
    成绩类字段清洗：
    - 小于0 或 大于100 的视为缺失
    """
    if pd.isna(x):
        return np.nan
    try:
        v = float(x)
    except Exception:
        return np.nan

    if v < 0 or v > 100:
        return np.nan
    return v


def clip_non_negative(x):
    """
    非负数值字段：
    小于0 -> 缺失
    """
    if pd.isna(x):
        return np.nan
    try:
        v = float(x)
    except Exception:
        return np.nan
    if v < 0:
        return np.nan
    return v


def print_nonzero_ratio(df, cols, title):
    print(f"\n===== {title} =====")
    for c in cols:
        if c in df.columns:
            non_zero = ((df[c].fillna(0) != 0)).sum()
            print(f"{c} 非0比例：{non_zero}/{len(df)} = {non_zero/len(df):.2%}")


def print_missing_ratio(df, cols, title):
    print(f"\n===== {title} =====")
    for c in cols:
        if c in df.columns:
            miss = df[c].isna().sum()
            print(f"{c} 缺失比例：{miss}/{len(df)} = {miss/len(df):.2%}")


# ========= 主流程 =========
def main():
    print("开始生成 v1 质量清洗版主表...")

    if not INPUT_FILE.exists():
        raise FileNotFoundError(f"找不到输入文件：{INPUT_FILE}")

    df = pd.read_excel(INPUT_FILE, engine="openpyxl")
    print(f"原始主表行数：{len(df)}")
    print(f"原始主表列数：{len(df.columns)}")

    # =========================
    # 1. 基础字段存在性检查
    # =========================
    required_cols = ["学号", "学年", "学期"]
    for c in required_cols:
        if c not in df.columns:
            raise ValueError(f"主表缺少关键字段：{c}")

    # =========================
    # 2. 统一类别字段缺失
    # =========================
    category_cols = ["性别", "民族名称", "政治面貌名称", "出生日期", "籍贯", "学院", "专业"]
    for c in category_cols:
        if c in df.columns:
            df[c] = df[c].fillna("未知").astype(str).str.strip()
            df[c] = df[c].replace({"": "未知", "nan": "未知", "None": "未知"})

    # =========================
    # 3. 数值字段异常清洗
    # =========================
    # 成绩型字段：限制在 [0,100]
    score_cols = [
        "平均课程成绩",
        "平均绩点成绩",   # 这里先不按100限制，后面单独处理
        "综合测评总成绩",
        "综合测评总分",
    ]

    if "平均课程成绩" in df.columns:
        df["平均课程成绩"] = df["平均课程成绩"].apply(clip_score_0_100)

    if "综合测评总成绩" in df.columns:
        df["综合测评总成绩"] = df["综合测评总成绩"].apply(clip_score_0_100)

    if "综合测评总分" in df.columns:
        df["综合测评总分"] = df["综合测评总分"].apply(clip_score_0_100)

    # 绩点通常不该小于0，也一般不会太大；这里仅保留非负
    if "平均绩点成绩" in df.columns:
        df["平均绩点成绩"] = df["平均绩点成绩"].apply(clip_non_negative)

    # 计数/累计型字段：不能为负
    nonneg_cols = [
        "选课门数",
        "重修课程数_按学期",
        "上网记录条数",
        "学期上网累计时长",
        "学期上网平均时长",
        "成绩记录数",
        "总学分",
        "挂科门数",
        "重修重考门数",
        "班级排名",
        "专业排名",
    ]
    for c in nonneg_cols:
        if c in df.columns:
            df[c] = df[c].apply(clip_non_negative)

    # 班级排名、专业排名应为正整数或缺失
    for c in ["班级排名", "专业排名"]:
        if c in df.columns:
            df.loc[df[c] == 0, c] = np.nan

    print_missing_ratio(
        df,
        ["平均课程成绩", "综合测评总成绩", "综合测评总分", "总学分", "班级排名", "专业排名"],
        "异常值清洗后缺失情况"
    )

    # =========================
    # 4. 区分“有来源数据”还是“只是填0”
    # =========================
    # 上网来源
    if "上网记录条数" in df.columns:
        df["是否有上网记录"] = (df["上网记录条数"].fillna(0) > 0).astype(int)

    # 综合测评来源
    if "综合测评总成绩" in df.columns:
        df["是否有综合测评"] = df["综合测评总成绩"].notna().astype(int)

    # 成绩来源
    if "成绩记录数" in df.columns:
        df["是否有成绩记录"] = (df["成绩记录数"].fillna(0) > 0).astype(int)

    # 重修来源（这个是真实业务0，也可单独标）
    if "重修课程数_按学期" in df.columns:
        df["是否有重修"] = (df["重修课程数_按学期"].fillna(0) > 0).astype(int)

    # =========================
    # 5. 衍生特征
    # =========================
    if {"总学分", "成绩记录数"}.issubset(df.columns):
        df["平均每门课学分"] = df.apply(
            lambda r: safe_div(r["总学分"], r["成绩记录数"]), axis=1
        )

    if {"挂科门数", "成绩记录数"}.issubset(df.columns):
        df["挂科率"] = df.apply(
            lambda r: safe_div(r["挂科门数"], r["成绩记录数"]), axis=1
        )

    if {"重修课程数_按学期", "选课门数"}.issubset(df.columns):
        df["重修率"] = df.apply(
            lambda r: safe_div(r["重修课程数_按学期"], r["选课门数"]), axis=1
        )

    if {"学期上网累计时长", "上网记录条数"}.issubset(df.columns):
        df["平均单次上网时长_重算"] = df.apply(
            lambda r: safe_div(r["学期上网累计时长"], r["上网记录条数"]), axis=1
        )

    # 一个简单的学业投入/学业风险衍生
    if {"选课门数", "成绩记录数", "上网记录条数"}.issubset(df.columns):
        df["学习活跃度粗指标"] = (
            df["选课门数"].fillna(0)
            + df["成绩记录数"].fillna(0)
            + df["上网记录条数"].fillna(0)
        )

    if {"挂科门数", "重修课程数_按学期"}.issubset(df.columns):
        df["学业风险粗指标"] = (
            df["挂科门数"].fillna(0)
            + df["重修课程数_按学期"].fillna(0)
        )

    # =========================
    # 6. 数值缺失填充策略
    # =========================
    # 注意：这里不再一股脑全填0，而是分类型处理
    # 6.1 明确“计数类/累计类”可填0
    zero_fill_cols = [
        "选课门数",
        "重修课程数_按学期",
        "上网记录条数",
        "学期上网累计时长",
        "学期上网平均时长",
        "成绩记录数",
        "总学分",
        "挂科门数",
        "重修重考门数",
        "是否有上网记录",
        "是否有综合测评",
        "是否有成绩记录",
        "是否有重修",
        "平均每门课学分",
        "挂科率",
        "重修率",
        "平均单次上网时长_重算",
        "学习活跃度粗指标",
        "学业风险粗指标",
    ]
    for c in zero_fill_cols:
        if c in df.columns:
            df[c] = df[c].fillna(0)

    # 6.2 成绩/评价主值优先保留缺失含义，再额外给一个模型可用版本
    # 原字段保留，另外复制出“建模填充版”
    model_fill_cols = ["平均课程成绩", "平均绩点成绩", "综合测评总成绩", "综合测评总分", "班级排名", "专业排名"]
    for c in model_fill_cols:
        if c in df.columns:
            new_col = c + "_建模版"
            if c in ["班级排名", "专业排名"]:
                # 排名缺失给一个较大的占位值，但先用0简单占位，后续聚类版脚本再统一处理
                df[new_col] = df[c].fillna(0)
            else:
                df[new_col] = df[c].fillna(0)

    # =========================
    # 7. 类型整理
    # =========================
    for c in df.columns:
        if c.endswith("率") or "平均" in c or "总成绩" in c or "总分" in c:
            try:
                df[c] = pd.to_numeric(df[c], errors="ignore")
            except Exception:
                pass

    # 排序
    df = df.sort_values(by=["学号", "学年", "学期"]).reset_index(drop=True)

    # =========================
    # 8. 最终自查
    # =========================
    print_nonzero_ratio(
        df,
        [
            "选课门数",
            "重修课程数_按学期",
            "上网记录条数",
            "学期上网累计时长",
            "综合测评总成绩",
            "成绩记录数",
            "平均课程成绩_建模版",
            "总学分",
            "挂科门数",
        ],
        "最终关键字段非0比例"
    )

    print_missing_ratio(
        df,
        [
            "平均课程成绩",
            "综合测评总成绩",
            "班级排名",
            "专业排名",
        ],
        "最终原始字段缺失比例（保留缺失语义）"
    )

    print("\n===== 结果预览 =====")
    preview_cols = [
        "学号", "学年", "学期",
        "性别", "学院", "专业",
        "选课门数", "重修课程数_按学期",
        "上网记录条数", "学期上网累计时长",
        "综合测评总成绩", "是否有综合测评",
        "成绩记录数", "平均课程成绩", "平均课程成绩_建模版",
        "总学分", "挂科门数", "挂科率"
    ]
    preview_cols = [c for c in preview_cols if c in df.columns]
    print(df[preview_cols].head(10))

    # 输出
    df.to_excel(OUTPUT_FILE, index=False)

    print("\n===== 输出完成 =====")
    print(f"输出文件：{OUTPUT_FILE}")
    print(f"最终行数：{len(df)}")
    print(f"最终列数：{len(df.columns)}")


if __name__ == "__main__":
    main()