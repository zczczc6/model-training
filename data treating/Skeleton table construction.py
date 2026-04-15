# -*- coding: utf-8 -*-
from pathlib import Path
import pandas as pd
import numpy as np
import re

# ========= 路径 =========
DATA_DIR = Path(r"C:\Users\张超\Desktop\服务外包\数据集及类型")

FILE_BASIC = DATA_DIR / "学生基本信息.xlsx"
FILE_NET = DATA_DIR / "上网统计.xlsx"
FILE_EVAL = DATA_DIR / "本科生综合测评.xlsx"
FILE_COURSE = DATA_DIR / "学生选课信息.xlsx"
FILE_SCORE = DATA_DIR / "学生成绩.xlsx"

OUTPUT_FILE = DATA_DIR / "学生_学期主表_v1.xlsx"


# ========= 通用工具 =========
def norm_text(x):
    if pd.isna(x):
        return None
    s = str(x).strip()
    return s if s != "" else None


def norm_id(x):
    x = norm_text(x)
    if x is None:
        return None
    return str(x).strip()


def norm_year(x):
    x = norm_text(x)
    if x is None:
        return None
    s = str(x).strip()
    s = s.replace("学年", "").replace("—", "-").replace("–", "-").replace("/", "-").replace(" ", "")
    return s


def norm_term(x):
    if pd.isna(x):
        return None
    try:
        f = float(x)
        if f == 1:
            return "1"
        if f == 2:
            return "2"
    except:
        pass

    s = str(x).strip()
    s = s.replace("第", "").replace("学期", "").replace(" ", "")
    if s in ["1", "1.0", "一", "秋", "上"]:
        return "1"
    if s in ["2", "2.0", "二", "春", "下"]:
        return "2"
    return None


def to_datetime_safe(series):
    return pd.to_datetime(series, errors="coerce")


def infer_year_term_from_yyyymmdd(x):
    """
    支持:
    20201221
    2020-12-21
    2020/12/21
    """
    x = norm_text(x)
    if x is None:
        return pd.Series([None, None])

    s = str(x).strip()
    s = s.replace("/", "-").replace(".", "-").replace(" ", "")

    dt = pd.to_datetime(s, errors="coerce")
    if pd.isna(dt):
        # 尝试 8 位纯数字
        m = re.fullmatch(r"(20\d{2})(\d{2})(\d{2})", s)
        if m:
            dt = pd.to_datetime(f"{m.group(1)}-{m.group(2)}-{m.group(3)}", errors="coerce")

    if pd.isna(dt):
        return pd.Series([None, None])

    year = dt.year
    month = dt.month

    if month >= 8:
        return pd.Series([f"{year}-{year+1}", "1"])
    else:
        return pd.Series([f"{year-1}-{year}", "2"])


def infer_year_term_from_stat_month(x):
    """
    支持:
    202309 / 2023-09 / 2023/09 / 2023年09月
    """
    x = norm_text(x)
    if x is None:
        return pd.Series([None, None])

    s = str(x).strip()
    s = s.replace("年", "-").replace("月", "")
    s = s.replace("/", "-").replace(".", "-").replace("_", "-").replace(" ", "")

    year = None
    month = None

    m = re.search(r"(20\d{2})-(\d{1,2})", s)
    if m:
        year = int(m.group(1))
        month = int(m.group(2))
    else:
        m2 = re.search(r"(20\d{2})(\d{2})", s)
        if m2:
            year = int(m2.group(1))
            month = int(m2.group(2))

    if year is None or month is None:
        return pd.Series([None, None])

    if month >= 8:
        return pd.Series([f"{year}-{year+1}", "1"])
    else:
        return pd.Series([f"{year-1}-{year}", "2"])


def safe_read_excel(path):
    if not path.exists():
        raise FileNotFoundError(f"文件不存在：{path}")
    return pd.read_excel(path, engine="openpyxl")


def check_merge(master, feature_df, feature_cols, step_name):
    merged_preview = master.merge(feature_df, on=["学号", "学年", "学期"], how="left")
    first_col = feature_cols[0]
    matched = merged_preview[first_col].notna().sum()

    print(f"\n===== 自查：{step_name} =====")
    print(f"主表行数：{len(master)}")
    print(f"特征表行数：{len(feature_df)}")
    print(f"成功匹配行数：{matched}")
    print(f"未匹配行数：{len(master) - matched}")

    for col in feature_cols[:5]:
        if col in merged_preview.columns:
            non_zero = ((merged_preview[col].fillna(0) != 0)).sum()
            print(f"{col} 非0比例：{non_zero}/{len(master)} = {non_zero/len(master):.2%}")

    show_cols = ["学号", "学年", "学期"] + [c for c in feature_cols if c in merged_preview.columns][:5]
    print(merged_preview[show_cols].head(5))


# ========= 1. 用学生选课信息构建骨架 =========
def build_skeleton_from_course():
    df = safe_read_excel(FILE_COURSE)

    need_cols = ["学号", "开课学年", "开课学期", "课程编号", "是否重修"]
    for c in need_cols:
        if c not in df.columns:
            raise ValueError(f"{FILE_COURSE.name} 缺少字段：{c}")

    raw_rows = len(df)

    df = df[need_cols].copy()
    df["学号"] = df["学号"].apply(norm_id)
    df["学年"] = df["开课学年"].apply(norm_year)
    df["学期"] = df["开课学期"].apply(norm_term)
    df["课程编号"] = df["课程编号"].apply(norm_text)
    df["是否重修"] = df["是否重修"].apply(norm_text)

    df = df.dropna(subset=["学号", "学年", "学期"]).copy()
    valid_rows = len(df)

    df["是否重修标记"] = (df["是否重修"] == "2").astype(int)

    feat = (
        df.groupby(["学号", "学年", "学期"], as_index=False)
        .agg(
            选课门数=("课程编号", "nunique"),
            重修课程数_按学期=("是否重修标记", "sum")
        )
    )

    print("\n===== 自查：骨架构建（学生选课信息） =====")
    print(f"原始行数：{raw_rows}")
    print(f"有效键行数：{valid_rows}")
    print(f"骨架行数：{len(feat)}")
    print(feat.head(5))

    return feat


# ========= 2. 合并学生基本信息 =========
def build_basic_info():
    df = safe_read_excel(FILE_BASIC)

    need_cols = ["学号", "性别", "民族名称", "政治面貌名称", "出生日期", "籍贯", "学院", "专业"]
    for c in need_cols:
        if c not in df.columns:
            raise ValueError(f"{FILE_BASIC.name} 缺少字段：{c}")

    raw_rows = len(df)

    df = df[need_cols].copy()
    df["学号"] = df["学号"].apply(norm_id)
    df = df.dropna(subset=["学号"]).drop_duplicates(subset=["学号"], keep="first")

    print("\n===== 自查：学生基本信息 =====")
    print(f"原始行数：{raw_rows}")
    print(f"按学号去重后：{len(df)}")
    print(df.head(5))

    return df


# ========= 3. 上网统计 =========
def build_net_features():
    df = safe_read_excel(FILE_NET)

    need_cols = ["学号", "统计年月", "上网累计时长"]
    for c in need_cols:
        if c not in df.columns:
            raise ValueError(f"{FILE_NET.name} 缺少字段：{c}")

    raw_rows = len(df)

    df = df[need_cols].copy()
    df["学号"] = df["学号"].apply(norm_id)
    df["上网累计时长"] = pd.to_numeric(df["上网累计时长"], errors="coerce")
    df[["学年", "学期"]] = df["统计年月"].apply(infer_year_term_from_stat_month)

    df = df.dropna(subset=["学号", "学年", "学期"]).copy()
    valid_rows = len(df)

    feat = (
        df.groupby(["学号", "学年", "学期"], as_index=False)
        .agg(
            上网记录条数=("上网累计时长", "size"),
            学期上网累计时长=("上网累计时长", "sum"),
            学期上网平均时长=("上网累计时长", "mean")
        )
    )

    print("\n===== 自查：上网统计 =====")
    print(f"原始行数：{raw_rows}")
    print(f"有效键行数：{valid_rows}")
    print(f"特征行数：{len(feat)}")
    print(feat.head(5))

    return feat


# ========= 4. 本科生综合测评 =========
def build_eval_features():
    df = safe_read_excel(FILE_EVAL)

    need_cols = ["学号", "测评学年", "测评学期", "总成绩", "总分", "班级排名", "专业排名"]
    for c in need_cols:
        if c not in df.columns:
            raise ValueError(f"{FILE_EVAL.name} 缺少字段：{c}")

    raw_rows = len(df)

    df = df[need_cols].copy()
    df["学号"] = df["学号"].apply(norm_id)

    def convert_eval_year(x):
        x = norm_text(x)
        if x is None:
            return None
        s = str(x).strip()
        if "-" in s:
            return norm_year(s)
        if s.isdigit() and len(s) == 4:
            y = int(s)
            return f"{y}-{y+1}"
        return norm_year(s)

    def convert_eval_term(x):
        x = norm_text(x)
        if x is None:
            return None
        try:
            f = float(x)
            if f == 1:
                return "1"
            if f == 2:
                return "2"
            if f == 9:
                return None
        except:
            pass
        s = str(x).strip()
        if s in ["1", "1.0", "一"]:
            return "1"
        if s in ["2", "2.0", "二"]:
            return "2"
        return None

    df["学年"] = df["测评学年"].apply(convert_eval_year)
    df["学期"] = df["测评学期"].apply(convert_eval_term)

    for c in ["总成绩", "总分", "班级排名", "专业排名"]:
        df[c] = pd.to_numeric(df[c], errors="coerce")

    df = df.dropna(subset=["学号", "学年", "学期"]).copy()
    valid_rows = len(df)

    feat = (
        df.groupby(["学号", "学年", "学期"], as_index=False)
        .agg(
            综合测评总成绩=("总成绩", "mean"),
            综合测评总分=("总分", "mean"),
            班级排名=("班级排名", "min"),
            专业排名=("专业排名", "min")
        )
    )

    print("\n===== 自查：本科生综合测评 =====")
    print(f"原始行数：{raw_rows}")
    print(f"有效键行数：{valid_rows}")
    print(f"特征行数：{len(feat)}")
    print(feat.head(5))

    return feat


# ========= 5. 学生成绩 =========
def build_score_features():
    df = safe_read_excel(FILE_SCORE)

    need_cols = ["学号", "考试时间", "课程成绩", "绩点成绩", "学分", "重修补考备注（01初修02重修03复修04重考）"]
    for c in need_cols:
        if c not in df.columns:
            raise ValueError(f"{FILE_SCORE.name} 缺少字段：{c}")

    raw_rows = len(df)

    df = df[need_cols].copy()
    df["学号"] = df["学号"].apply(norm_id)
    df["课程成绩"] = pd.to_numeric(df["课程成绩"], errors="coerce")
    df["绩点成绩"] = pd.to_numeric(df["绩点成绩"], errors="coerce")
    df["学分"] = pd.to_numeric(df["学分"], errors="coerce")
    df["重修补考备注（01初修02重修03复修04重考）"] = df["重修补考备注（01初修02重修03复修04重考）"].apply(norm_text)

    df[["学年", "学期"]] = df["考试时间"].apply(infer_year_term_from_yyyymmdd)

    df = df.dropna(subset=["学号", "学年", "学期"]).copy()
    valid_rows = len(df)

    df["挂科标记"] = (df["课程成绩"] < 60).astype(int)
    df["重修重考标记"] = df["重修补考备注（01初修02重修03复修04重考）"].isin(["02", "03", "04"]).astype(int)

    feat = (
        df.groupby(["学号", "学年", "学期"], as_index=False)
        .agg(
            成绩记录数=("课程成绩", "size"),
            平均课程成绩=("课程成绩", "mean"),
            平均绩点成绩=("绩点成绩", "mean"),
            总学分=("学分", "sum"),
            挂科门数=("挂科标记", "sum"),
            重修重考门数=("重修重考标记", "sum")
        )
    )

    print("\n===== 自查：学生成绩 =====")
    print(f"原始行数：{raw_rows}")
    print(f"有效键行数：{valid_rows}")
    print(f"特征行数：{len(feat)}")
    print(feat.head(5))

    return feat


# ========= 主流程 =========
def main():
    print("开始从头构建新的学生-学期主表 v1 ...")

    # Step 1: 骨架
    master = build_skeleton_from_course()

    # Step 2: 基本信息
    basic = build_basic_info()
    master = master.merge(basic, on="学号", how="left")
    print("\n===== 自查：合并学生基本信息后 =====")
    print(f"主表行数：{len(master)}")
    print(f"基本信息缺失行数：{master['性别'].isna().sum()}")
    print(master[["学号", "学年", "学期", "性别", "学院", "专业"]].head(5))

    # Step 3: 上网
    net_feat = build_net_features()
    check_merge(master, net_feat, ["上网记录条数", "学期上网累计时长", "学期上网平均时长"], "上网统计")
    master = master.merge(net_feat, on=["学号", "学年", "学期"], how="left")

    # Step 4: 综合测评
    eval_feat = build_eval_features()
    check_merge(master, eval_feat, ["综合测评总成绩", "综合测评总分", "班级排名", "专业排名"], "本科生综合测评")
    master = master.merge(eval_feat, on=["学号", "学年", "学期"], how="left")

    # Step 5: 学生成绩
    score_feat = build_score_features()
    check_merge(master, score_feat, ["成绩记录数", "平均课程成绩", "平均绩点成绩", "总学分", "挂科门数"], "学生成绩")
    master = master.merge(score_feat, on=["学号", "学年", "学期"], how="left")

    # 缺失填充
    category_fill = ["性别", "民族名称", "政治面貌名称", "出生日期", "籍贯", "学院", "专业"]
    for c in category_fill:
        if c in master.columns:
            master[c] = master[c].fillna("未知")

    numeric_cols = master.select_dtypes(include=[np.number]).columns.tolist()
    for c in numeric_cols:
        master[c] = master[c].fillna(0)

    # 排序
    master = master.sort_values(by=["学号", "学年", "学期"]).reset_index(drop=True)

    # 输出
    master.to_excel(OUTPUT_FILE, index=False)

    print("\n================ 最终自查 ================")
    print(f"最终主表行数：{len(master)}")
    print(f"最终主表列数：{len(master.columns)}")

    key_check_cols = [
        "选课门数",
        "重修课程数_按学期",
        "上网记录条数",
        "学期上网累计时长",
        "综合测评总成绩",
        "成绩记录数",
        "平均课程成绩",
        "总学分"
    ]

    for c in key_check_cols:
        if c in master.columns:
            non_zero = ((master[c] != 0)).sum()
            print(f"{c} 非0比例：{non_zero}/{len(master)} = {non_zero/len(master):.2%}")

    print("\n结果预览：")
    preview_cols = [
        "学号", "学年", "学期",
        "性别", "学院", "专业",
        "选课门数", "重修课程数_按学期",
        "上网记录条数", "学期上网累计时长",
        "综合测评总成绩",
        "成绩记录数", "平均课程成绩", "总学分"
    ]
    preview_cols = [c for c in preview_cols if c in master.columns]
    print(master[preview_cols].head(10))

    print(f"\n输出完成：{OUTPUT_FILE}")


if __name__ == "__main__":
    main()