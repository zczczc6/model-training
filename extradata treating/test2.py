# -*- coding: utf-8 -*-
"""
修正版：
把高价值行为特征并入学生学期主表，并统一按“学号 + 学年 + 学期”对齐。

修正点：
1. 图书馆打卡记录：时间 -> 学年 + 学期
2. 门禁数据：时间 -> 学年 + 学期
3. 日常锻炼：按主表的学年学期结构匹配
4. 保留已成功并入的作业、考试、课堂任务特征
5. 重新输出覆盖率报告
"""

from pathlib import Path
import pandas as pd
import numpy as np

# =========================
# 路径配置
# =========================
BASE_DIR = Path(r"C:\Users\张超\Desktop\服务外包\数据集及类型")
MAIN_PATH = Path(r"C:\Users\张超\Desktop\原始输出数据\学生_学期主表_v1_质量清洗版.xlsx")

OUT_MAIN = MAIN_PATH.parent / "学生_学期主表_v3_并入高价值行为特征_学年学期对齐.xlsx"
OUT_COVER = MAIN_PATH.parent / "学生_学期主表_v3_新增特征覆盖率检查.xlsx"


# =========================
# 工具函数
# =========================
def norm_col(c):
    return str(c).strip().replace("\n", "").replace("\r", "")


def safe_read_excel(path):
    df = pd.read_excel(path, dtype=object)
    df.columns = [norm_col(c) for c in df.columns]
    return df


def ensure_stripped(df):
    for c in df.columns:
        if df[c].dtype == object:
            s = df[c].astype(str).str.strip()
            s = s.replace({
                "nan": np.nan,
                "None": np.nan,
                "null": np.nan,
                "NaN": np.nan,
                "": np.nan
            })
            df[c] = s
    return df


def to_datetime(s):
    return pd.to_datetime(s, errors="coerce")


def to_numeric(s):
    return pd.to_numeric(s, errors="coerce")


def academic_year_and_semester_from_dt(dt_series):
    """
    从真实日期映射：
    - 学年: 例如 2023-2024
    - 学期:
        1 = 8月~1月
        2 = 2月~7月
    """
    dt = pd.to_datetime(dt_series, errors="coerce")

    out_year = pd.Series(pd.NA, index=dt.index, dtype="object")
    out_sem = pd.Series(pd.NA, index=dt.index, dtype="object")

    mask = dt.notna()
    if mask.any():
        year = dt.loc[mask].dt.year
        month = dt.loc[mask].dt.month

        start_year = np.where(month >= 8, year, year - 1)
        end_year = start_year + 1
        semester = np.where((month >= 8) | (month == 1), "1", "2")

        out_year.loc[mask] = pd.Series(start_year, index=year.index).astype(str) + "-" + pd.Series(end_year, index=year.index).astype(str)
        out_sem.loc[mask] = pd.Series(semester, index=year.index).astype(str)

    return out_year, out_sem


def hms_to_seconds(series):
    """
    把 00:55:50 / 0 days 00:55:50 / datetime 形式统一转秒
    注意：这里只把它当“时长”而不是日历时间
    """
    s = series.copy()

    td = pd.to_timedelta(s, errors="coerce")
    sec = td.dt.total_seconds()

    need = sec.isna()
    if need.any():
        dt = pd.to_datetime(s[need], errors="coerce")
        sec2 = dt.dt.hour * 3600 + dt.dt.minute * 60 + dt.dt.second + dt.dt.microsecond / 1e6
        sec.loc[need] = sec2

    return sec


def pick_col(df, candidates, required=False):
    for c in candidates:
        if c in df.columns:
            return c
    if required:
        raise KeyError(f"缺少字段，候选为：{candidates}")
    return None


def add_prefix(df, prefix, key_cols):
    rename_map = {}
    for c in df.columns:
        if c not in key_cols:
            rename_map[c] = f"{prefix}{c}"
    return df.rename(columns=rename_map)


def feature_coverage_report(main_df, added_cols):
    rows = []
    total_rows = len(main_df)

    for c in added_cols:
        non_null = main_df[c].notna().sum()
        coverage = non_null / total_rows if total_rows else 0
        rows.append({
            "特征名": c,
            "非空行数": int(non_null),
            "总行数": int(total_rows),
            "覆盖率": round(coverage, 6),
            "数据类型": str(main_df[c].dtype)
        })

    cover_df = pd.DataFrame(rows).sort_values(["覆盖率", "特征名"], ascending=[False, True]).reset_index(drop=True)
    return cover_df


def feature_coverage_by_year_sem(main_df, year_col, sem_col, added_cols):
    if year_col not in main_df.columns or sem_col not in main_df.columns:
        return pd.DataFrame()

    rows = []
    for (year_val, sem_val), sub in main_df.groupby([year_col, sem_col], dropna=False):
        total_rows = len(sub)
        for c in added_cols:
            non_null = sub[c].notna().sum()
            coverage = non_null / total_rows if total_rows else 0
            rows.append({
                "学年": year_val,
                "学期": sem_val,
                "特征名": c,
                "非空行数": int(non_null),
                "总行数": int(total_rows),
                "覆盖率": round(coverage, 6),
            })
    return pd.DataFrame(rows)


# =========================
# 1. 读取主表
# =========================
main_df = safe_read_excel(MAIN_PATH)
main_df = ensure_stripped(main_df)

student_col_main = pick_col(main_df, ["学号"], required=True)
year_col_main = pick_col(main_df, ["学年"], required=True)
semester_col_main = pick_col(main_df, ["学期"], required=True)

main_df[student_col_main] = main_df[student_col_main].astype(str).str.strip()
main_df[year_col_main] = main_df[year_col_main].astype(str).str.strip()
main_df[semester_col_main] = main_df[semester_col_main].astype(str).str.strip()

orig_cols = set(main_df.columns)

if student_col_main != "学号":
    main_df = main_df.rename(columns={student_col_main: "学号"})
if year_col_main != "学年":
    main_df = main_df.rename(columns={year_col_main: "学年"})
if semester_col_main != "学期":
    main_df = main_df.rename(columns={semester_col_main: "学期"})


# =========================
# 2. 图书馆打卡记录 -> 学号+学年+学期
# =========================
library_path = BASE_DIR / "图书馆打卡记录.xlsx"
if library_path.exists():
    lib = safe_read_excel(library_path)
    lib = ensure_stripped(lib)

    sid = pick_col(lib, ["学号"], required=True)
    tcol = pick_col(lib, ["闸机时间"], required=True)
    dir_col = pick_col(lib, ["向（1进，2出）", "向(1进,2出)", "向（1进，2出） ", "向"], required=False)
    gate_col = pick_col(lib, ["闸机编号"], required=False)

    lib[sid] = lib[sid].astype(str).str.strip()
    lib["_dt"] = to_datetime(lib[tcol])
    lib = lib[lib["_dt"].notna()].copy()
    lib["_学年"], lib["_学期"] = academic_year_and_semester_from_dt(lib["_dt"])

    if dir_col:
        lib[dir_col] = to_numeric(lib[dir_col])

    lib["_is_weekend"] = lib["_dt"].dt.dayofweek.isin([5, 6]).astype(int)
    lib["_hour"] = lib["_dt"].dt.hour
    lib["_date"] = lib["_dt"].dt.date.astype(str)

    grp_cols = [sid, "_学年", "_学期"]

    lib_feat = lib.groupby(grp_cols).agg(
        图书馆_总刷卡次数=("_dt", "count"),
        图书馆_周末刷卡次数=("_is_weekend", "sum"),
        图书馆_活跃天数=("_date", pd.Series.nunique),
        图书馆_晚间刷卡次数=("_hour", lambda x: ((x >= 20) & (x < 24)).sum()),
        图书馆_白天刷卡次数=("_hour", lambda x: ((x >= 8) & (x < 20)).sum()),
        图书馆_最早刷卡小时=("_hour", "min"),
        图书馆_最晚刷卡小时=("_hour", "max"),
    ).reset_index().rename(columns={sid: "学号", "_学年": "学年", "_学期": "学期"})

    if dir_col:
        tmp2 = lib.groupby(grp_cols).agg(
            图书馆_进馆次数=(dir_col, lambda x: (pd.to_numeric(x, errors="coerce") == 1).sum()),
            图书馆_出馆次数=(dir_col, lambda x: (pd.to_numeric(x, errors="coerce") == 2).sum()),
        ).reset_index().rename(columns={sid: "学号", "_学年": "学年", "_学期": "学期"})
        lib_feat = lib_feat.merge(tmp2, on=["学号", "学年", "学期"], how="left")

    if gate_col:
        tmp3 = lib.groupby(grp_cols).agg(
            图书馆_闸机编号去重数=(gate_col, pd.Series.nunique)
        ).reset_index().rename(columns={sid: "学号", "_学年": "学年", "_学期": "学期"})
        lib_feat = lib_feat.merge(tmp3, on=["学号", "学年", "学期"], how="left")

    main_df = main_df.merge(lib_feat, on=["学号", "学年", "学期"], how="left")


# =========================
# 3. 门禁数据 -> 学号+学年+学期
# =========================
gate_path = BASE_DIR / "门禁数据.xlsx"
if gate_path.exists():
    gate = safe_read_excel(gate_path)
    gate = ensure_stripped(gate)

    sid = pick_col(gate, ["学号"], required=True)
    tcol = pick_col(gate, ["刷卡时间"], required=True)
    sign_col = pick_col(gate, ["出0进1）", "出0进1", "LOGINSIGN"], required=False)
    place_col = pick_col(gate, ["刷卡地点"], required=False)

    gate[sid] = gate[sid].astype(str).str.strip()
    gate["_dt"] = to_datetime(gate[tcol])

    gate = gate[gate["_dt"].notna()].copy()
    gate = gate[(gate["_dt"].dt.year >= 2019) & (gate["_dt"].dt.year <= 2026)].copy()

    gate["_学年"], gate["_学期"] = academic_year_and_semester_from_dt(gate["_dt"])
    gate["_hour"] = gate["_dt"].dt.hour
    gate["_date"] = gate["_dt"].dt.date.astype(str)
    gate["_is_weekend"] = gate["_dt"].dt.dayofweek.isin([5, 6]).astype(int)

    grp_cols = [sid, "_学年", "_学期"]

    gate_feat = gate.groupby(grp_cols).agg(
        门禁_总刷卡次数=("_dt", "count"),
        门禁_活跃天数=("_date", pd.Series.nunique),
        门禁_周末刷卡次数=("_is_weekend", "sum"),
        门禁_最早刷卡小时=("_hour", "min"),
        门禁_最晚刷卡小时=("_hour", "max"),
        门禁_凌晨刷卡次数=("_hour", lambda x: ((x >= 0) & (x < 6)).sum()),
        门禁_晚间刷卡次数=("_hour", lambda x: ((x >= 22) & (x <= 23)).sum()),
        门禁_白天刷卡次数=("_hour", lambda x: ((x >= 6) & (x < 22)).sum()),
    ).reset_index().rename(columns={sid: "学号", "_学年": "学年", "_学期": "学期"})

    if sign_col:
        gate[sign_col] = to_numeric(gate[sign_col])
        tmp2 = gate.groupby(grp_cols).agg(
            门禁_进门次数=(sign_col, lambda x: (pd.to_numeric(x, errors="coerce") == 1).sum()),
            门禁_出门次数=(sign_col, lambda x: (pd.to_numeric(x, errors="coerce") == 0).sum()),
        ).reset_index().rename(columns={sid: "学号", "_学年": "学年", "_学期": "学期"})
        gate_feat = gate_feat.merge(tmp2, on=["学号", "学年", "学期"], how="left")

    if place_col:
        tmp3 = gate.groupby(grp_cols).agg(
            门禁_地点去重数=(place_col, pd.Series.nunique)
        ).reset_index().rename(columns={sid: "学号", "_学年": "学年", "_学期": "学期"})
        gate_feat = gate_feat.merge(tmp3, on=["学号", "学年", "学期"], how="left")

    main_df = main_df.merge(gate_feat, on=["学号", "学年", "学期"], how="left")


# =========================
# 4. 日常锻炼 -> 学号+学期，并按主表学年学期结构匹配
# 说明：
# 日常锻炼真值里只有“学期、周”，没有明确学年。
# 因此这里采取“学号 + 学期”聚合后，并入主表同学期列。
# 这是当前数据条件下最稳的做法。
# =========================
exercise_path = BASE_DIR / "日常锻炼.xlsx"
if exercise_path.exists():
    ex = safe_read_excel(exercise_path)
    ex = ensure_stripped(ex)

    sid = pick_col(ex, ["学号"], required=True)
    sem = pick_col(ex, ["学期"], required=True)
    week = pick_col(ex, ["周"], required=False)
    cnt = pick_col(ex, ["效打卡次数数", "有效打卡次数", "有效打卡次数数"], required=False)

    ex[sid] = ex[sid].astype(str).str.strip()
    ex[sem] = ex[sem].astype(str).str.strip()

    if week:
        ex[week] = to_numeric(ex[week])
    if cnt:
        ex[cnt] = to_numeric(ex[cnt])

    grp_cols = [sid, sem]

    if cnt:
        ex_feat = ex.groupby(grp_cols).agg(
            日常锻炼_总有效打卡次数=(cnt, "sum"),
            日常锻炼_平均周打卡次数=(cnt, "mean"),
            日常锻炼_最大周打卡次数=(cnt, "max"),
            日常锻炼_最小周打卡次数=(cnt, "min"),
            日常锻炼_打卡周数=(cnt, "count"),
            日常锻炼_打卡次数标准差=(cnt, "std"),
        ).reset_index().rename(columns={sid: "学号", sem: "学期"})
    else:
        ex_feat = ex.groupby(grp_cols).size().reset_index(name="日常锻炼_记录数").rename(columns={sid: "学号", sem: "学期"})

    if week:
        tmp = ex.groupby(grp_cols).agg(
            日常锻炼_周去重数=(week, pd.Series.nunique)
        ).reset_index().rename(columns={sid: "学号", sem: "学期"})
        ex_feat = ex_feat.merge(tmp, on=["学号", "学期"], how="left")

    main_df = main_df.merge(ex_feat, on=["学号", "学期"], how="left")


# =========================
# 5. 学生作业提交记录 -> 学号总体（广播到各学期）
# =========================
hw_path = BASE_DIR / "学生作业提交记录.xlsx"
if hw_path.exists():
    hw = safe_read_excel(hw_path)
    hw = ensure_stripped(hw)

    sid = pick_col(hw, ["学号"], required=True)
    full_col = pick_col(hw, ["满分"], required=False)
    score_col = pick_col(hw, ["分数"], required=False)
    title_col = pick_col(hw, ["作业标题"], required=False)
    course_col = pick_col(hw, ["课程名称"], required=False)
    ans_time_col = pick_col(hw, ["回答时间"], required=False)
    review_time_col = pick_col(hw, ["批阅时间"], required=False)

    hw[sid] = hw[sid].astype(str).str.strip()
    if full_col:
        hw[full_col] = to_numeric(hw[full_col])
    if score_col:
        hw[score_col] = to_numeric(hw[score_col])

    if ans_time_col:
        hw["_回答耗时秒"] = hms_to_seconds(hw[ans_time_col])
    if review_time_col:
        hw["_批阅耗时秒"] = hms_to_seconds(hw[review_time_col])

    hw_feat = hw.groupby(sid).agg(
        作业_总记录数=(sid, "count")
    ).reset_index().rename(columns={sid: "学号"})

    if title_col:
        tmp = hw.groupby(sid).agg(作业_标题去重数=(title_col, pd.Series.nunique)).reset_index().rename(columns={sid: "学号"})
        hw_feat = hw_feat.merge(tmp, on="学号", how="left")
    if course_col:
        tmp = hw.groupby(sid).agg(作业_课程去重数=(course_col, pd.Series.nunique)).reset_index().rename(columns={sid: "学号"})
        hw_feat = hw_feat.merge(tmp, on="学号", how="left")
    if full_col and score_col:
        hw["_得分率"] = np.where((hw[full_col] > 0) & hw[score_col].notna(), hw[score_col] / hw[full_col], np.nan)
        tmp = hw.groupby(sid).agg(
            作业_平均分数=(score_col, "mean"),
            作业_平均得分率=("_得分率", "mean"),
            作业_已评分记录数=(score_col, lambda x: x.notna().sum())
        ).reset_index().rename(columns={sid: "学号"})
        hw_feat = hw_feat.merge(tmp, on="学号", how="left")
    if "_回答耗时秒" in hw.columns:
        tmp = hw.groupby(sid).agg(
            作业_平均回答耗时秒=("_回答耗时秒", "mean"),
            作业_最大回答耗时秒=("_回答耗时秒", "max")
        ).reset_index().rename(columns={sid: "学号"})
        hw_feat = hw_feat.merge(tmp, on="学号", how="left")
    if "_批阅耗时秒" in hw.columns:
        tmp = hw.groupby(sid).agg(
            作业_平均批阅耗时秒=("_批阅耗时秒", "mean")
        ).reset_index().rename(columns={sid: "学号"})
        hw_feat = hw_feat.merge(tmp, on="学号", how="left")

    main_df = main_df.merge(hw_feat, on="学号", how="left")


# =========================
# 6. 考试提交记录 -> 学号总体（广播到各学期）
# =========================
exam_path = BASE_DIR / "考试提交记录.xlsx"
if exam_path.exists():
    exm = safe_read_excel(exam_path)
    exm = ensure_stripped(exm)

    sid = pick_col(exm, ["学号"], required=True)
    full_col = pick_col(exm, ["满分"], required=False)
    score_col = pick_col(exm, ["分数"], required=False)
    title_col = pick_col(exm, ["测验标题", "试验标题", "考试标题"], required=False)
    course_col = pick_col(exm, ["课程名称"], required=False)
    ans_time_col = pick_col(exm, ["回答时间"], required=False)
    review_time_col = pick_col(exm, ["批阅时间"], required=False)

    exm[sid] = exm[sid].astype(str).str.strip()
    if full_col:
        exm[full_col] = to_numeric(exm[full_col])
    if score_col:
        exm[score_col] = to_numeric(exm[score_col])

    if ans_time_col:
        exm["_回答耗时秒"] = hms_to_seconds(exm[ans_time_col])
    if review_time_col:
        exm["_批阅耗时秒"] = hms_to_seconds(exm[review_time_col])

    exm_feat = exm.groupby(sid).agg(
        考试_总记录数=(sid, "count")
    ).reset_index().rename(columns={sid: "学号"})

    if title_col:
        tmp = exm.groupby(sid).agg(考试_标题去重数=(title_col, pd.Series.nunique)).reset_index().rename(columns={sid: "学号"})
        exm_feat = exm_feat.merge(tmp, on="学号", how="left")
    if course_col:
        tmp = exm.groupby(sid).agg(考试_课程去重数=(course_col, pd.Series.nunique)).reset_index().rename(columns={sid: "学号"})
        exm_feat = exm_feat.merge(tmp, on="学号", how="left")
    if full_col and score_col:
        exm["_得分率"] = np.where((exm[full_col] > 0) & exm[score_col].notna(), exm[score_col] / exm[full_col], np.nan)
        tmp = exm.groupby(sid).agg(
            考试_平均分数=(score_col, "mean"),
            考试_平均得分率=("_得分率", "mean"),
            考试_已评分记录数=(score_col, lambda x: x.notna().sum())
        ).reset_index().rename(columns={sid: "学号"})
        exm_feat = exm_feat.merge(tmp, on="学号", how="left")
    if "_回答耗时秒" in exm.columns:
        tmp = exm.groupby(sid).agg(
            考试_平均回答耗时秒=("_回答耗时秒", "mean"),
            考试_最大回答耗时秒=("_回答耗时秒", "max")
        ).reset_index().rename(columns={sid: "学号"})
        exm_feat = exm_feat.merge(tmp, on="学号", how="left")
    if "_批阅耗时秒" in exm.columns:
        tmp = exm.groupby(sid).agg(
            考试_平均批阅耗时秒=("_批阅耗时秒", "mean")
        ).reset_index().rename(columns={sid: "学号"})
        exm_feat = exm_feat.merge(tmp, on="学号", how="left")

    main_df = main_df.merge(exm_feat, on="学号", how="left")


# =========================
# 7. 课堂任务参与 -> 学号总体（广播到各学期）
# 规则：
# - 含“率”“平均分”“均分”的列 -> 均值
# - 其他数值列 -> 求和
# =========================
task_path = BASE_DIR / "课堂任务参与.xlsx"
if task_path.exists():
    task = safe_read_excel(task_path)
    task = ensure_stripped(task)

    sid = pick_col(task, ["学号"], required=True)
    task[sid] = task[sid].astype(str).str.strip()

    num_cols = []
    for c in task.columns:
        if c == sid:
            continue
        conv = to_numeric(task[c])
        ratio = conv.notna().mean()
        if ratio >= 0.7:
            task[c] = conv
            num_cols.append(c)

    bad_keywords = ["id", "ID", "编号", "账号", "姓名", "班级", "学院", "专业", "课程名称", "课程编号", "年级", "学期", "教师"]
    final_num_cols = []
    for c in num_cols:
        if any(k in c for k in bad_keywords):
            continue
        final_num_cols.append(c)

    agg_dict = {}
    for c in final_num_cols:
        if any(k in c for k in ["率", "平均", "均分", "平均分"]):
            agg_dict[c] = "mean"
        else:
            agg_dict[c] = "sum"

    if agg_dict:
        task_feat = task.groupby(sid).agg(agg_dict).reset_index().rename(columns={sid: "学号"})
        task_feat = add_prefix(task_feat, "课堂任务_", ["学号"])
        main_df = main_df.merge(task_feat, on="学号", how="left")


# =========================
# 8. 覆盖率检查
# =========================
new_cols = [c for c in main_df.columns if c not in orig_cols]

cover_df = feature_coverage_report(main_df, new_cols)
cover_year_sem_df = feature_coverage_by_year_sem(main_df, "学年", "学期", new_cols)

feature_source_rows = []
for c in new_cols:
    if c.startswith("图书馆_"):
        src = "图书馆打卡记录"
    elif c.startswith("门禁_"):
        src = "门禁数据"
    elif c.startswith("日常锻炼_"):
        src = "日常锻炼"
    elif c.startswith("作业_"):
        src = "学生作业提交记录"
    elif c.startswith("考试_"):
        src = "考试提交记录"
    elif c.startswith("课堂任务_"):
        src = "课堂任务参与"
    else:
        src = "其他"
    feature_source_rows.append({"特征名": c, "来源表": src})

feature_source_df = pd.DataFrame(feature_source_rows)
cover_df = cover_df.merge(feature_source_df, on="特征名", how="left")


# =========================
# 9. 导出
# =========================
main_df.to_excel(OUT_MAIN, index=False)

with pd.ExcelWriter(OUT_COVER, engine="openpyxl") as writer:
    cover_df.to_excel(writer, index=False, sheet_name="新增特征总体覆盖率")
    if not cover_year_sem_df.empty:
        cover_year_sem_df.to_excel(writer, index=False, sheet_name="新增特征分学年学期覆盖率")
    feature_source_df.to_excel(writer, index=False, sheet_name="新增特征来源表")

print("处理完成。")
print(f"新主表输出：{OUT_MAIN}")
print(f"覆盖率报告输出：{OUT_COVER}")
print(f"新增特征数：{len(new_cols)}")