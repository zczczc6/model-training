# -*- coding: utf-8 -*-
from pathlib import Path
import pandas as pd
import numpy as np
import re

# ========= 路径 =========
DATA_DIR = Path(r"C:\Users\张超\Desktop\服务外包\数据集及类型")

FILE_MASTER = DATA_DIR / "学生_学期主表_v1_质量清洗版.xlsx"
FILE_ATTEND = DATA_DIR / "考勤汇总.xlsx"
FILE_RUN = DATA_DIR / "跑步打卡.xlsx"
FILE_HW = DATA_DIR / "学生作业提交记录.xlsx"
FILE_EXAM = DATA_DIR / "考试提交记录.xlsx"

OUTPUT_FILE = DATA_DIR / "学生_学期主表_v1_质量清洗增强版.xlsx"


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


def infer_year_term_from_date_value(x):
    """
    用日期推导 学年+学期
    规则：
    8~12月 -> 学年=当年-次年, 学期=1
    1~7月  -> 学年=前年-当年, 学期=2
    """
    if pd.isna(x):
        return pd.Series([None, None])

    dt = pd.to_datetime(x, errors="coerce")
    if pd.isna(dt):
        s = str(x).strip().replace("/", "-").replace(".", "-")
        # 兼容 20240101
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


def safe_div(a, b):
    if pd.isna(b) or b == 0:
        return 0.0
    return a / b


def read_excel_safe(path):
    if not path.exists():
        raise FileNotFoundError(f"文件不存在：{path}")
    return pd.read_excel(path, engine="openpyxl")


def self_check(master_before, feat_df, merge_keys, first_feature_col, feature_cols, step_name):
    merged_preview = master_before.merge(feat_df, on=merge_keys, how="left")
    matched = merged_preview[first_feature_col].notna().sum()

    print(f"\n================ 自查：{step_name} ================")
    print(f"主表行数：{len(master_before)}")
    print(f"特征表行数：{len(feat_df)}")
    print(f"成功匹配行数：{matched}")
    print(f"未匹配行数：{len(master_before) - matched}")

    for c in feature_cols[:8]:
        if c in merged_preview.columns:
            non_zero = (merged_preview[c].fillna(0) != 0).sum()
            print(f"{c} 非0比例：{non_zero}/{len(merged_preview)} = {non_zero/len(merged_preview):.2%}")

    show_cols = merge_keys + [c for c in feature_cols[:6] if c in merged_preview.columns]
    print("\n预览：")
    print(merged_preview[show_cols].head(5))


# ========= 读取主表 =========
def load_master():
    df = read_excel_safe(FILE_MASTER)
    for c in ["学号", "学年", "学期"]:
        if c not in df.columns:
            raise ValueError(f"{FILE_MASTER.name} 缺少关键字段：{c}")

    df["学号"] = df["学号"].apply(norm_id)
    df["学年"] = df["学年"].apply(norm_year)
    df["学期"] = df["学期"].apply(norm_term)
    return df


# ========= 1. 考勤汇总 =========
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
    if "打卡时间" in df.columns:
        use_cols.append("打卡时间")

    df = df[use_cols].copy()
    df["学号"] = df["学号"].apply(norm_id)
    df["学年"] = df["学年"].apply(norm_year)
    df["学期"] = df["学期"].apply(norm_term)
    df["状态"] = df["状态"].apply(norm_text)

    if "状态代码" in df.columns:
        df["状态代码"] = df["状态代码"].apply(norm_text)

    df = df.dropna(subset=["学号", "学年", "学期"])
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

    print("\n===== 原始自查：考勤汇总.xlsx =====")
    print(f"原始行数：{raw_rows}")
    print(f"有效键行数：{valid_rows}")
    print(f"特征行数：{len(feat)}")
    print(feat.head(5))

    return feat


# ========= 2. 跑步打卡 =========
def build_run_features():
    df = read_excel_safe(FILE_RUN)

    need_cols = ["打卡日期", "学号", "状态"]
    for c in need_cols:
        if c not in df.columns:
            raise ValueError(f"{FILE_RUN.name} 缺少字段：{c}")

    raw_rows = len(df)

    use_cols = ["打卡日期", "学号", "状态"]
    if "打卡时间" in df.columns:
        use_cols.append("打卡时间")
    if "周次" in df.columns:
        use_cols.append("周次")
    if "学期" in df.columns:
        use_cols.append("学期")

    df = df[use_cols].copy()
    df["学号"] = df["学号"].apply(norm_id)
    df["状态"] = df["状态"].apply(norm_text)
    df["打卡日期_dt"] = to_datetime_safe(df["打卡日期"])

    # 用打卡日期反推学年学期（忽略原学期列，避免像 9 这种异常码）
    df[["学年", "学期推导"]] = df["打卡日期_dt"].apply(infer_year_term_from_date_value)
    df["学年"] = df["学年"].apply(norm_year)
    df["学期"] = df["学期推导"].apply(norm_term)

    df = df.dropna(subset=["学号", "学年", "学期"])
    valid_rows = len(df)

    # 状态含义截图里未给完整说明，不强行解释，保留原状态码计数
    df["打卡日期_only"] = df["打卡日期_dt"].dt.date

    feat = (
        df.groupby(["学号", "学年", "学期"], as_index=False)
        .agg(
            跑步打卡记录数=("状态", "size"),
            跑步打卡天数=("打卡日期_only", "nunique"),
        )
    )

    # 状态分布计数
    for st in sorted(df["状态"].dropna().astype(str).unique()):
        tmp = (
            (df["状态"].astype(str) == str(st))
            .groupby([df["学号"], df["学年"], df["学期"]])
            .sum()
            .reset_index(name=f"跑步状态{st}次数")
        )
        feat = feat.merge(tmp, on=["学号", "学年", "学期"], how="left")

    feat = feat.fillna(0)

    print("\n===== 原始自查：跑步打卡.xlsx =====")
    print(f"原始行数：{raw_rows}")
    print(f"有效键行数：{valid_rows}")
    print(f"特征行数：{len(feat)}")
    print(feat.head(5))

    return feat


# ========= 3. 学生作业提交记录 =========
def build_homework_features():
    df = read_excel_safe(FILE_HW)

    need_cols = ["学号", "分数", "作业创建时间", "回答时间", "批阅时间", "3待批阅,4已批阅,0和1未做"]
    for c in need_cols:
        if c not in df.columns:
            raise ValueError(f"{FILE_HW.name} 缺少字段：{c}")

    raw_rows = len(df)

    use_cols = [
        "学号", "分数", "作业创建时间", "回答时间", "批阅时间",
        "3待批阅,4已批阅,0和1未做"
    ]
    if "课程编号" in df.columns:
        use_cols.append("课程编号")
    if "课程名称" in df.columns:
        use_cols.append("课程名称")
    if "作业标题" in df.columns:
        use_cols.append("作业标题")

    df = df[use_cols].copy()
    df["学号"] = df["学号"].apply(norm_id)
    df["分数"] = pd.to_numeric(df["分数"], errors="coerce")
    df["状态码"] = df["3待批阅,4已批阅,0和1未做"].apply(norm_text)

    t1 = to_datetime_safe(df["回答时间"])
    t2 = to_datetime_safe(df["批阅时间"])
    t3 = to_datetime_safe(df["作业创建时间"])
    df["有效时间"] = t1.fillna(t2).fillna(t3)

    df[["学年", "学期"]] = df["有效时间"].apply(infer_year_term_from_date_value)
    df["学年"] = df["学年"].apply(norm_year)
    df["学期"] = df["学期"].apply(norm_term)

    df = df.dropna(subset=["学号", "学年", "学期"])
    valid_rows = len(df)

    df["已批阅标记"] = (df["状态码"] == "4").astype(int)
    df["待批阅标记"] = (df["状态码"] == "3").astype(int)
    df["提交标记"] = df["状态码"].isin(["3", "4"]).astype(int)

    # 时间型特征
    df["提交耗时分钟"] = (t1 - t3).dt.total_seconds() / 60.0
    df["批阅耗时分钟"] = (t2 - t1).dt.total_seconds() / 60.0
    df.loc[df["提交耗时分钟"] < 0, "提交耗时分钟"] = np.nan
    df.loc[df["批阅耗时分钟"] < 0, "批阅耗时分钟"] = np.nan

    feat = (
        df.groupby(["学号", "学年", "学期"], as_index=False)
        .agg(
            作业记录数=("状态码", "size"),
            作业提交数=("提交标记", "sum"),
            已批阅作业数=("已批阅标记", "sum"),
            待批阅作业数=("待批阅标记", "sum"),
            作业平均分=("分数", "mean"),
            作业最高分=("分数", "max"),
            作业平均提交耗时分钟=("提交耗时分钟", "mean"),
            作业平均批阅耗时分钟=("批阅耗时分钟", "mean"),
        )
    )
    feat["作业提交率"] = feat.apply(lambda r: safe_div(r["作业提交数"], r["作业记录数"]), axis=1)
    feat["作业批阅率"] = feat.apply(lambda r: safe_div(r["已批阅作业数"], r["作业记录数"]), axis=1)

    print("\n===== 原始自查：学生作业提交记录.xlsx =====")
    print(f"原始行数：{raw_rows}")
    print(f"有效键行数：{valid_rows}")
    print(f"特征行数：{len(feat)}")
    print(feat.head(5))

    return feat


# ========= 4. 考试提交记录 =========
def build_exam_features():
    df = read_excel_safe(FILE_EXAM)

    need_cols = ["学号", "分数", "测验创建时间", "回答时间", "批阅时间", "3待批阅,4已批阅,0和1未做"]
    for c in need_cols:
        if c not in df.columns:
            raise ValueError(f"{FILE_EXAM.name} 缺少字段：{c}")

    raw_rows = len(df)

    use_cols = [
        "学号", "分数", "测验创建时间", "回答时间", "批阅时间",
        "3待批阅,4已批阅,0和1未做"
    ]
    if "课程编号" in df.columns:
        use_cols.append("课程编号")
    if "课程名称" in df.columns:
        use_cols.append("课程名称")
    if "测验标题" in df.columns:
        use_cols.append("测验标题")

    df = df[use_cols].copy()
    df["学号"] = df["学号"].apply(norm_id)
    df["分数"] = pd.to_numeric(df["分数"], errors="coerce")
    df["状态码"] = df["3待批阅,4已批阅,0和1未做"].apply(norm_text)

    t1 = to_datetime_safe(df["回答时间"])
    t2 = to_datetime_safe(df["批阅时间"])
    t3 = to_datetime_safe(df["测验创建时间"])
    df["有效时间"] = t1.fillna(t2).fillna(t3)

    df[["学年", "学期"]] = df["有效时间"].apply(infer_year_term_from_date_value)
    df["学年"] = df["学年"].apply(norm_year)
    df["学期"] = df["学期"].apply(norm_term)

    df = df.dropna(subset=["学号", "学年", "学期"])
    valid_rows = len(df)

    df["已批阅标记"] = (df["状态码"] == "4").astype(int)
    df["待批阅标记"] = (df["状态码"] == "3").astype(int)
    df["提交标记"] = df["状态码"].isin(["3", "4"]).astype(int)

    df["测验提交耗时分钟"] = (t1 - t3).dt.total_seconds() / 60.0
    df["测验批阅耗时分钟"] = (t2 - t1).dt.total_seconds() / 60.0
    df.loc[df["测验提交耗时分钟"] < 0, "测验提交耗时分钟"] = np.nan
    df.loc[df["测验批阅耗时分钟"] < 0, "测验批阅耗时分钟"] = np.nan

    feat = (
        df.groupby(["学号", "学年", "学期"], as_index=False)
        .agg(
            测验记录数=("状态码", "size"),
            测验提交数=("提交标记", "sum"),
            已批阅测验数=("已批阅标记", "sum"),
            待批阅测验数=("待批阅标记", "sum"),
            测验平均分=("分数", "mean"),
            测验最高分=("分数", "max"),
            测验平均提交耗时分钟=("测验提交耗时分钟", "mean"),
            测验平均批阅耗时分钟=("测验批阅耗时分钟", "mean"),
        )
    )
    feat["测验提交率"] = feat.apply(lambda r: safe_div(r["测验提交数"], r["测验记录数"]), axis=1)
    feat["测验批阅率"] = feat.apply(lambda r: safe_div(r["已批阅测验数"], r["测验记录数"]), axis=1)

    print("\n===== 原始自查：考试提交记录.xlsx =====")
    print(f"原始行数：{raw_rows}")
    print(f"有效键行数：{valid_rows}")
    print(f"特征行数：{len(feat)}")
    print(feat.head(5))

    return feat


# ========= 主流程 =========
def main():
    print("开始把考勤/跑步/作业/测验合并入质量版主表...")

    master = load_master()
    print(f"当前质量版主表行数：{len(master)}")
    print(f"当前质量版主表列数：{len(master.columns)}")

    # 1. 考勤
    attend_feat = build_attendance_features()
    attend_cols = [
        "总考勤记录数", "正常次数", "缺勤次数_考勤", "代签次数_考勤",
        "迟到次数_考勤", "请假次数_考勤", "早退次数_考勤",
        "考勤出勤率", "考勤缺勤率"
    ]
    self_check(master, attend_feat, ["学号", "学年", "学期"], "总考勤记录数", attend_cols, "考勤汇总")
    master = master.merge(attend_feat, on=["学号", "学年", "学期"], how="left")
    for c in attend_cols:
        if c in master.columns:
            master[c] = master[c].fillna(0)

    # 2. 跑步
    run_feat = build_run_features()
    run_cols = [c for c in run_feat.columns if c not in ["学号", "学年", "学期"]]
    self_check(master, run_feat, ["学号", "学年", "学期"], run_cols[0], run_cols, "跑步打卡")
    master = master.merge(run_feat, on=["学号", "学年", "学期"], how="left")
    for c in run_cols:
        if c in master.columns:
            master[c] = master[c].fillna(0)

    # 3. 作业
    hw_feat = build_homework_features()
    hw_cols = [c for c in hw_feat.columns if c not in ["学号", "学年", "学期"]]
    self_check(master, hw_feat, ["学号", "学年", "学期"], hw_cols[0], hw_cols, "学生作业提交记录")
    master = master.merge(hw_feat, on=["学号", "学年", "学期"], how="left")
    for c in hw_cols:
        if c in master.columns:
            master[c] = master[c].fillna(0)

    # 4. 测验
    exam_feat = build_exam_features()
    exam_cols = [c for c in exam_feat.columns if c not in ["学号", "学年", "学期"]]
    self_check(master, exam_feat, ["学号", "学年", "学期"], exam_cols[0], exam_cols, "考试提交记录")
    master = master.merge(exam_feat, on=["学号", "学年", "学期"], how="left")
    for c in exam_cols:
        if c in master.columns:
            master[c] = master[c].fillna(0)

    # ========= 最终自查 =========
    print("\n================ 最终自查 ================")
    print(f"增强后主表行数：{len(master)}")
    print(f"增强后主表列数：{len(master.columns)}")

    final_key_cols = [
        "总考勤记录数", "缺勤次数_考勤", "考勤出勤率",
        "跑步打卡记录数", "跑步打卡天数",
        "作业记录数", "作业平均分", "作业提交率",
        "测验记录数", "测验平均分", "测验提交率"
    ]
    for c in final_key_cols:
        if c in master.columns:
            non_zero = (master[c].fillna(0) != 0).sum()
            print(f"{c} 非0比例：{non_zero}/{len(master)} = {non_zero/len(master):.2%}")

    preview_cols = [
        "学号", "学年", "学期",
        "总考勤记录数", "缺勤次数_考勤", "考勤出勤率",
        "跑步打卡记录数", "跑步打卡天数",
        "作业记录数", "作业平均分", "作业提交率",
        "测验记录数", "测验平均分", "测验提交率"
    ]
    preview_cols = [c for c in preview_cols if c in master.columns]

    print("\n增强后主表预览：")
    print(master[preview_cols].head(10))

    master.to_excel(OUTPUT_FILE, index=False)
    print(f"\n输出完成：{OUTPUT_FILE}")


if __name__ == "__main__":
    main()