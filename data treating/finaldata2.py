# -*- coding: utf-8 -*-
from pathlib import Path
import pandas as pd
import numpy as np
import re

# ========= 路径 =========
DATA_DIR = Path(r"C:\Users\张超\Desktop\服务外包\数据集及类型")

FILE_COURSE = DATA_DIR / "学生选课信息.xlsx"
FILE_NET = DATA_DIR / "上网统计.xlsx"
FILE_EVAL = DATA_DIR / "本科生综合测评.xlsx"
FILE_ATTEND = DATA_DIR / "考勤汇总.xlsx"

OUTPUT_FILE = DATA_DIR / "学生_学期主表_低覆盖修正表.xlsx"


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


def infer_year_term_from_stat_month(x):
    x = norm_text(x)
    if x is None:
        return pd.Series([None, None])

    s = str(x).strip()
    s = s.replace("年", "-").replace("月", "").replace("/", "-").replace(".", "-").replace("_", "-").replace(" ", "")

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
    return pd.Series([f"{year-1}-{year}", "2"])


def read_excel_safe(path):
    if not path.exists():
        raise FileNotFoundError(f"文件不存在：{path}")
    return pd.read_excel(path, engine="openpyxl")


# ========= 骨架 =========
def build_skeleton_from_course():
    df = read_excel_safe(FILE_COURSE)

    need_cols = ["学号", "开课学年", "开课学期"]
    for c in need_cols:
        if c not in df.columns:
            raise ValueError(f"{FILE_COURSE.name} 缺少字段：{c}")

    df = df[need_cols].copy()
    df["学号"] = df["学号"].apply(norm_id)
    df["学年"] = df["开课学年"].apply(norm_year)
    df["学期"] = df["开课学期"].apply(norm_term)

    skeleton = df.dropna(subset=["学号", "学年", "学期"]).drop_duplicates(subset=["学号", "学年", "学期"]).copy()

    print("\n===== 骨架自查（低覆盖表） =====")
    print(f"骨架行数：{len(skeleton)}")
    print(skeleton.head(5))

    return skeleton


# ========= 上网 =========
def build_net_features():
    df = read_excel_safe(FILE_NET)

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
            学期上网平均时长=("上网累计时长", "mean"),
        )
    )
    feat["是否有上网记录"] = 1

    print("\n===== 自查：上网统计.xlsx =====")
    print(f"原始行数：{raw_rows}")
    print(f"有效键行数：{valid_rows}")
    print(f"特征行数：{len(feat)}")
    print(feat.head(5))

    return feat


# ========= 综合测评 =========
def build_eval_features():
    df = read_excel_safe(FILE_EVAL)

    need_cols = ["学号", "测评学年", "测评学期", "总成绩", "总分", "班级排名", "专业排名"]
    for c in need_cols:
        if c not in df.columns:
            raise ValueError(f"{FILE_EVAL.name} 缺少字段：{c}")

    raw_rows = len(df)

    df = df[need_cols].copy()
    df["学号"] = df["学号"].apply(norm_id)

    def convert_year(x):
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

    def convert_term(x):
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

    df["学年"] = df["测评学年"].apply(convert_year)
    df["学期"] = df["测评学期"].apply(convert_term)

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
            专业排名=("专业排名", "min"),
        )
    )
    feat["是否有综合测评"] = 1

    print("\n===== 自查：本科生综合测评.xlsx =====")
    print(f"原始行数：{raw_rows}")
    print(f"有效键行数：{valid_rows}")
    print(f"特征行数：{len(feat)}")
    print(feat.head(5))

    return feat


# ========= 考勤 =========
def build_attendance_features():
    df = read_excel_safe(FILE_ATTEND)

    need_cols = ["学年", "学期", "学号", "状态"]
    for c in need_cols:
        if c not in df.columns:
            raise ValueError(f"{FILE_ATTEND.name} 缺少字段：{c}")

    raw_rows = len(df)

    use_cols = ["学年", "学期", "学号", "状态"]
    if "状态代码" in df.columns:
        use_cols.append("状态代码")

    df = df[use_cols].copy()
    df["学号"] = df["学号"].apply(norm_id)
    df["学年"] = df["学年"].apply(norm_year)
    df["学期"] = df["学期"].apply(norm_term)
    df["状态"] = df["状态"].apply(norm_text)
    if "状态代码" in df.columns:
        df["状态代码"] = df["状态代码"].apply(norm_text)

    df = df.dropna(subset=["学号", "学年", "学期"]).copy()
    valid_rows = len(df)

    def is_normal(r):
        return int((r.get("状态") == "正常") or (r.get("状态代码") == "2"))

    def is_absent(r):
        return int((r.get("状态") == "缺勤") or (r.get("状态代码") == "4"))

    def is_proxy(r):
        return int((r.get("状态") == "代签") or (r.get("状态代码") == "5"))

    def is_late(r):
        return int(r.get("状态") == "迟到")

    def is_leave(r):
        return int(r.get("状态") in ["请假", "病假", "事假", "公假"])

    def is_early(r):
        return int(r.get("状态") == "早退")

    df["正常标记"] = df.apply(is_normal, axis=1)
    df["缺勤标记"] = df.apply(is_absent, axis=1)
    df["代签标记"] = df.apply(is_proxy, axis=1)
    df["迟到标记"] = df.apply(is_late, axis=1)
    df["请假标记"] = df.apply(is_leave, axis=1)
    df["早退标记"] = df.apply(is_early, axis=1)

    feat = (
        df.groupby(["学号", "学年", "学期"], as_index=False)
        .agg(
            总考勤记录数=("状态", "size"),
            正常次数=("正常标记", "sum"),
            缺勤次数_考勤=("缺勤标记", "sum"),
            代签次数_考勤=("代签标记", "sum"),
            迟到次数_考勤=("迟到标记", "sum"),
            请假次数_考勤=("请假标记", "sum"),
            早退次数_考勤=("早退标记", "sum"),
        )
    )
    feat["考勤出勤率"] = feat.apply(lambda r: safe_div(r["正常次数"], r["总考勤记录数"]), axis=1)
    feat["考勤缺勤率"] = feat.apply(lambda r: safe_div(r["缺勤次数_考勤"], r["总考勤记录数"]), axis=1)

    print("\n===== 自查：考勤汇总.xlsx =====")
    print(f"原始行数：{raw_rows}")
    print(f"有效键行数：{valid_rows}")
    print(f"特征行数：{len(feat)}")
    print(feat.head(5))

    return feat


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


def main():
    print("开始从原始散表构建低覆盖修正表...")

    master = build_skeleton_from_course()

    net_feat = build_net_features()
    merge_check(master, net_feat,
                ["上网记录条数", "学期上网累计时长", "学期上网平均时长", "是否有上网记录"],
                "上网统计")
    master = master.merge(net_feat, on=["学号", "学年", "学期"], how="left")

    eval_feat = build_eval_features()
    merge_check(master, eval_feat,
                ["综合测评总成绩", "综合测评总分", "班级排名", "专业排名", "是否有综合测评"],
                "本科生综合测评")
    master = master.merge(eval_feat, on=["学号", "学年", "学期"], how="left")

    attend_feat = build_attendance_features()
    merge_check(master, attend_feat,
                ["总考勤记录数", "正常次数", "缺勤次数_考勤", "考勤出勤率", "考勤缺勤率"],
                "考勤汇总")
    master = master.merge(attend_feat, on=["学号", "学年", "学期"], how="left")

    # presence 标记
    if "是否有上网记录" in master.columns:
        master["是否有上网记录"] = master["是否有上网记录"].fillna(0)
    if "是否有综合测评" in master.columns:
        master["是否有综合测评"] = master["是否有综合测评"].fillna(0)

    # 其他数值先保留原始缺失语义，但同时做建模版列
    num_cols = master.select_dtypes(include=[np.number]).columns.tolist()
    for c in num_cols:
        if c not in ["是否有上网记录", "是否有综合测评"]:
            model_col = f"{c}_建模版"
            if model_col not in master.columns:
                master[model_col] = master[c].fillna(0)

    master = master.sort_values(by=["学号", "学年", "学期"]).reset_index(drop=True)

    print("\n================ 最终覆盖率自查（低覆盖修正表） ================")
    key_cols = [
        "上网记录条数", "学期上网累计时长", "是否有上网记录",
        "综合测评总成绩", "是否有综合测评",
        "总考勤记录数", "缺勤次数_考勤", "考勤出勤率"
    ]
    for c in key_cols:
        if c in master.columns:
            non_zero = (master[c].fillna(0) != 0).sum()
            print(f"{c} 非0比例：{non_zero}/{len(master)} = {non_zero/len(master):.2%}")

    print("\n结果预览：")
    preview_cols = [
        "学号", "学年", "学期",
        "上网记录条数", "学期上网累计时长", "是否有上网记录",
        "综合测评总成绩", "是否有综合测评",
        "总考勤记录数", "缺勤次数_考勤", "考勤出勤率"
    ]
    preview_cols = [c for c in preview_cols if c in master.columns]
    print(master[preview_cols].head(10))

    master.to_excel(OUTPUT_FILE, index=False)
    print(f"\n输出完成：{OUTPUT_FILE}")


if __name__ == "__main__":
    main()