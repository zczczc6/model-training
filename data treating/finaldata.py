# -*- coding: utf-8 -*-
from pathlib import Path
import pandas as pd
import numpy as np
import re

# ========= 路径 =========
DATA_DIR = Path(r"C:\Users\张超\Desktop\服务外包\数据集及类型")

FILE_COURSE = DATA_DIR / "学生选课信息.xlsx"
FILE_BASIC = DATA_DIR / "学生基本信息.xlsx"
FILE_SCORE = DATA_DIR / "学生成绩.xlsx"
FILE_RUN = DATA_DIR / "跑步打卡.xlsx"

OUTPUT_FILE = DATA_DIR / "学生_学期主表_高覆盖原始拼接版_v2.xlsx"


# ========= 通用函数 =========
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


def safe_div(a, b):
    if pd.isna(b) or b == 0:
        return 0.0
    return a / b


def infer_year_term_from_date_value(x):
    """
    通用日期推学年学期
    适用于跑步打卡这种真日期字段
    """
    if pd.isna(x):
        return pd.Series([None, None])

    dt = pd.to_datetime(x, errors="coerce")
    if pd.isna(dt):
        s = str(x).strip().replace("/", "-").replace(".", "-")
        m = re.fullmatch(r"(20\d{2})(\d{2})(\d{2})", s)
        if m:
            dt = pd.to_datetime(f"{m.group(1)}-{m.group(2)}-{m.group(3)}", errors="coerce")

    if pd.isna(dt):
        return pd.Series([None, None])

    y = dt.year
    m = dt.month
    if m >= 8:
        return pd.Series([f"{y}-{y+1}", "1"])
    return pd.Series([f"{y-1}-{y}", "2"])


def infer_year_term_from_score_exam_time(x):
    """
    学生成绩.xlsx 的考试时间专用解析
    兼容几种常见情况：
    1. 20201221 / '20201221'
    2. 2020-12-21 / 2020/12/21
    3. Excel 日期序列号（如 44197）
    4. datetime / Timestamp
    """
    if pd.isna(x):
        return pd.Series([None, None])

    dt = pd.NaT

    # 情况0：本身就是时间类型
    if isinstance(x, (pd.Timestamp, )):
        dt = pd.to_datetime(x, errors="coerce")

    s = str(x).strip()

    # 情况1：8位纯数字日期，如 20201221
    if pd.isna(dt) and s.isdigit() and len(s) == 8:
        dt = pd.to_datetime(s, format="%Y%m%d", errors="coerce")

    # 情况2：标准日期字符串
    if pd.isna(dt):
        dt = pd.to_datetime(s, errors="coerce")

    # 情况3：Excel 日期序列号
    if pd.isna(dt):
        try:
            f = float(x)
            # Excel 日期序列常见区间
            if 20000 <= f <= 60000:
                dt = pd.to_datetime("1899-12-30") + pd.to_timedelta(int(f), unit="D")
        except:
            pass

    if pd.isna(dt):
        return pd.Series([None, None])

    y = dt.year
    m = dt.month

    if m >= 8:
        return pd.Series([f"{y}-{y+1}", "1"])
    else:
        return pd.Series([f"{y-1}-{y}", "2"])


def read_excel_safe(path):
    if not path.exists():
        raise FileNotFoundError(f"文件不存在：{path}")
    return pd.read_excel(path, engine="openpyxl")


def merge_check(master, feat_df, feature_cols, step_name):
    preview = master.merge(feat_df, on=["学号", "学年", "学期"], how="left")
    first_col = feature_cols[0]
    matched = preview[first_col].notna().sum()

    print(f"\n===== 并表自查：{step_name} =====")
    print(f"主表行数：{len(master)}")
    print(f"特征表行数：{len(feat_df)}")
    print(f"成功匹配行数：{matched}")
    print(f"未匹配行数：{len(master)-matched}")

    for c in feature_cols[:6]:
        if c in preview.columns:
            non_zero = (preview[c].fillna(0) != 0).sum()
            print(f"{c} 非0比例：{non_zero}/{len(preview)} = {non_zero/len(preview):.2%}")

    show_cols = ["学号", "学年", "学期"] + feature_cols[:4]
    show_cols = [c for c in show_cols if c in preview.columns]
    print(preview[show_cols].head(5))


# ========= 1. 选课信息：构建骨架 =========
def build_skeleton_from_course():
    df = read_excel_safe(FILE_COURSE)

    need_cols = ["学号", "课程编号", "是否重修", "开课学年", "开课学期"]
    for c in need_cols:
        if c not in df.columns:
            raise ValueError(f"{FILE_COURSE.name} 缺少字段：{c}")

    raw_rows = len(df)

    df = df[need_cols].copy()
    df["学号"] = df["学号"].apply(norm_id)
    df["课程编号"] = df["课程编号"].apply(norm_text)
    df["是否重修"] = df["是否重修"].apply(norm_text)
    df["学年"] = df["开课学年"].apply(norm_year)
    df["学期"] = df["开课学期"].apply(norm_term)

    df = df.dropna(subset=["学号", "学年", "学期"]).copy()
    valid_rows = len(df)

    df["重修标记"] = (df["是否重修"] == "2").astype(int)

    feat = (
        df.groupby(["学号", "学年", "学期"], as_index=False)
        .agg(
            选课门数=("课程编号", "nunique"),
            重修课程数_按学期=("重修标记", "sum")
        )
    )

    print("\n===== 骨架自查：学生选课信息.xlsx =====")
    print(f"原始行数：{raw_rows}")
    print(f"有效键行数：{valid_rows}")
    print(f"骨架行数：{len(feat)}")
    print(feat.head(5))

    return feat


# ========= 2. 基本信息 =========
def build_basic_info():
    df = read_excel_safe(FILE_BASIC)

    need_cols = ["学号", "性别", "民族名称", "政治面貌名称", "出生日期", "籍贯", "学院", "专业"]
    for c in need_cols:
        if c not in df.columns:
            raise ValueError(f"{FILE_BASIC.name} 缺少字段：{c}")

    df = df[need_cols].copy()
    df["学号"] = df["学号"].apply(norm_id)
    df = df.dropna(subset=["学号"]).drop_duplicates(subset=["学号"], keep="first")

    print("\n===== 自查：学生基本信息.xlsx =====")
    print(f"去重后记录数：{len(df)}")
    print(df.head(5))

    return df


# ========= 3. 学生成绩 =========
def build_score_features():
    df = read_excel_safe(FILE_SCORE)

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

    # 成绩表专用时间解析
    df[["学年", "学期"]] = df["考试时间"].apply(infer_year_term_from_score_exam_time)

    print("\n===== 学生成绩-考试时间解析样例 =====")
    print(df[["考试时间", "学年", "学期"]].head(10))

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

    feat["平均每门课学分"] = feat.apply(lambda r: safe_div(r["总学分"], r["成绩记录数"]), axis=1)
    feat["挂科率"] = feat.apply(lambda r: safe_div(r["挂科门数"], r["成绩记录数"]), axis=1)

    print("\n===== 自查：学生成绩.xlsx =====")
    print(f"原始行数：{raw_rows}")
    print(f"有效键行数：{valid_rows}")
    print(f"特征行数：{len(feat)}")
    print(feat.head(5))

    return feat


# ========= 4. 跑步打卡 =========
def build_run_features():
    df = read_excel_safe(FILE_RUN)

    need_cols = ["打卡日期", "学号", "状态"]
    for c in need_cols:
        if c not in df.columns:
            raise ValueError(f"{FILE_RUN.name} 缺少字段：{c}")

    raw_rows = len(df)

    use_cols = ["打卡日期", "学号", "状态"]
    df = df[use_cols].copy()
    df["学号"] = df["学号"].apply(norm_id)
    df["状态"] = df["状态"].apply(norm_text)
    df["打卡日期_dt"] = pd.to_datetime(df["打卡日期"], errors="coerce")

    df[["学年", "学期"]] = df["打卡日期_dt"].apply(infer_year_term_from_date_value)
    df = df.dropna(subset=["学号", "学年", "学期"]).copy()
    valid_rows = len(df)

    df["打卡日期_only"] = df["打卡日期_dt"].dt.date

    feat = (
        df.groupby(["学号", "学年", "学期"], as_index=False)
        .agg(
            跑步打卡记录数=("状态", "size"),
            跑步打卡天数=("打卡日期_only", "nunique"),
        )
    )

    print("\n===== 自查：跑步打卡.xlsx =====")
    print(f"原始行数：{raw_rows}")
    print(f"有效键行数：{valid_rows}")
    print(f"特征行数：{len(feat)}")
    print(feat.head(5))

    return feat


def main():
    print("开始从原始散表构建高覆盖主表...")

    # 1. 骨架
    master = build_skeleton_from_course()

    # 2. 基本信息
    basic = build_basic_info()
    master = master.merge(basic, on="学号", how="left")

    # 3. 成绩
    score_feat = build_score_features()
    merge_check(
        master,
        score_feat,
        ["成绩记录数", "平均课程成绩", "总学分", "挂科门数", "重修重考门数"],
        "学生成绩"
    )
    master = master.merge(score_feat, on=["学号", "学年", "学期"], how="left")

    # 4. 跑步
    run_feat = build_run_features()
    merge_check(
        master,
        run_feat,
        ["跑步打卡记录数", "跑步打卡天数"],
        "跑步打卡"
    )
    master = master.merge(run_feat, on=["学号", "学年", "学期"], how="left")

    # 5. 缺失处理
    cat_cols = ["性别", "民族名称", "政治面貌名称", "出生日期", "籍贯", "学院", "专业"]
    for c in cat_cols:
        if c in master.columns:
            master[c] = master[c].fillna("未知")

    num_cols = master.select_dtypes(include=[np.number]).columns.tolist()
    for c in num_cols:
        master[c] = master[c].fillna(0)

    # 6. 粗指标
    if {"选课门数", "成绩记录数", "跑步打卡记录数"}.issubset(master.columns):
        master["学习活跃度粗指标"] = (
            master["选课门数"].fillna(0)
            + master["成绩记录数"].fillna(0)
            + master["跑步打卡记录数"].fillna(0)
        )

    if {"挂科门数", "重修课程数_按学期"}.issubset(master.columns):
        master["学业风险粗指标"] = (
            master["挂科门数"].fillna(0)
            + master["重修课程数_按学期"].fillna(0)
        )

    master = master.sort_values(by=["学号", "学年", "学期"]).reset_index(drop=True)

    print("\n================ 最终覆盖率自查（高覆盖主表） ================")
    key_cols = [
        "选课门数", "重修课程数_按学期",
        "成绩记录数", "平均课程成绩", "总学分", "挂科门数",
        "跑步打卡记录数", "跑步打卡天数",
        "学习活跃度粗指标", "学业风险粗指标"
    ]
    for c in key_cols:
        if c in master.columns:
            non_zero = (master[c].fillna(0) != 0).sum()
            print(f"{c} 非0比例：{non_zero}/{len(master)} = {non_zero/len(master):.2%}")

    print("\n结果预览：")
    preview_cols = [
        "学号", "学年", "学期", "性别", "学院", "专业",
        "选课门数", "成绩记录数", "平均课程成绩", "总学分",
        "跑步打卡记录数", "跑步打卡天数"
    ]
    preview_cols = [c for c in preview_cols if c in master.columns]
    print(master[preview_cols].head(10))

    master.to_excel(OUTPUT_FILE, index=False)
    print(f"\n输出完成：{OUTPUT_FILE}")


if __name__ == "__main__":
    main()