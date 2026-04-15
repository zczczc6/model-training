# -*- coding: utf-8 -*-

"""

规则：
- 高覆盖：作业、考试、课堂任务参与、图书馆
- 低覆盖：门禁、日常锻炼

并输出：
- 高覆盖表_合并后.xlsx
- 低覆盖表_合并后.xlsx
- 高覆盖表_覆盖率检查.xlsx
- 低覆盖表_覆盖率检查.xlsx
"""

from pathlib import Path
import pandas as pd
import numpy as np

# =========================
# 路径配置
# =========================
BASE_DIR = Path(r"C:\Users\张超\Desktop\服务外包\数据集及类型")

HIGH_MAIN_PATH = Path(r"C:\Users\张超\Desktop\原始输出数据\学生_学期主表_高覆盖质量清洗版.xlsx")
LOW_MAIN_PATH  = Path(r"C:\Users\张超\Desktop\原始输出数据\学生_学期主表_低覆盖修正表.xlsx")

OUT_HIGH_MAIN = HIGH_MAIN_PATH.parent / "学生_学期主表_高覆盖质量清洗版_并入散表后.xlsx"
OUT_LOW_MAIN  = LOW_MAIN_PATH.parent / "学生_学期主表_低覆盖修正表_并入散表后.xlsx"

OUT_HIGH_COVER = HIGH_MAIN_PATH.parent / "学生_学期主表_高覆盖质量清洗版_覆盖率检查.xlsx"
OUT_LOW_COVER  = LOW_MAIN_PATH.parent / "学生_学期主表_低覆盖修正表_覆盖率检查.xlsx"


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
    td = pd.to_timedelta(series, errors="coerce")
    sec = td.dt.total_seconds()

    need = sec.isna()
    if need.any():
        dt = pd.to_datetime(series[need], errors="coerce")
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

    out = pd.DataFrame(rows).sort_values(["覆盖率", "特征名"], ascending=[False, True]).reset_index(drop=True)
    return out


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


def normalize_main_key_cols(df):
    df = ensure_stripped(df)

    sid = pick_col(df, ["学号"], required=True)
    year_col = pick_col(df, ["学年"], required=True)
    sem_col = pick_col(df, ["学期"], required=True)

    df[sid] = df[sid].astype(str).str.strip()
    df[year_col] = df[year_col].astype(str).str.strip()
    df[sem_col] = df[sem_col].astype(str).str.strip()

    if sid != "学号":
        df = df.rename(columns={sid: "学号"})
    if year_col != "学年":
        df = df.rename(columns={year_col: "学年"})
    if sem_col != "学期":
        df = df.rename(columns={sem_col: "学期"})

    return df


# =========================
# 特征构造函数
# =========================
def build_library_features():
    path = BASE_DIR / "图书馆打卡记录.xlsx"
    if not path.exists():
        return pd.DataFrame(columns=["学号", "学年", "学期"])

    df = safe_read_excel(path)
    df = ensure_stripped(df)

    sid = pick_col(df, ["学号"], required=True)
    tcol = pick_col(df, ["闸机时间"], required=True)
    dir_col = pick_col(df, ["向（1进，2出）", "向(1进,2出)", "向"], required=False)
    gate_col = pick_col(df, ["闸机编号"], required=False)

    df[sid] = df[sid].astype(str).str.strip()
    df["_dt"] = to_datetime(df[tcol])
    df = df[df["_dt"].notna()].copy()
    df["学年"], df["学期"] = academic_year_and_semester_from_dt(df["_dt"])

    if dir_col:
        df[dir_col] = to_numeric(df[dir_col])

    df["_is_weekend"] = df["_dt"].dt.dayofweek.isin([5, 6]).astype(int)
    df["_hour"] = df["_dt"].dt.hour
    df["_date"] = df["_dt"].dt.date.astype(str)

    grp = [sid, "学年", "学期"]

    feat = df.groupby(grp).agg(
        图书馆_总刷卡次数=("_dt", "count"),
        图书馆_周末刷卡次数=("_is_weekend", "sum"),
        图书馆_活跃天数=("_date", pd.Series.nunique),
        图书馆_晚间刷卡次数=("_hour", lambda x: ((x >= 20) & (x < 24)).sum()),
        图书馆_白天刷卡次数=("_hour", lambda x: ((x >= 8) & (x < 20)).sum()),
        图书馆_最早刷卡小时=("_hour", "min"),
        图书馆_最晚刷卡小时=("_hour", "max"),
    ).reset_index().rename(columns={sid: "学号"})

    if dir_col:
        tmp = df.groupby(grp).agg(
            图书馆_进馆次数=(dir_col, lambda x: (pd.to_numeric(x, errors="coerce") == 1).sum()),
            图书馆_出馆次数=(dir_col, lambda x: (pd.to_numeric(x, errors="coerce") == 2).sum()),
        ).reset_index().rename(columns={sid: "学号"})
        feat = feat.merge(tmp, on=["学号", "学年", "学期"], how="left")

    if gate_col:
        tmp = df.groupby(grp).agg(
            图书馆_闸机编号去重数=(gate_col, pd.Series.nunique)
        ).reset_index().rename(columns={sid: "学号"})
        feat = feat.merge(tmp, on=["学号", "学年", "学期"], how="left")

    return feat


def build_gate_features():
    path = BASE_DIR / "门禁数据.xlsx"
    if not path.exists():
        return pd.DataFrame(columns=["学号", "学年", "学期"])

    df = safe_read_excel(path)
    df = ensure_stripped(df)

    sid = pick_col(df, ["学号"], required=True)
    tcol = pick_col(df, ["刷卡时间"], required=True)
    sign_col = pick_col(df, ["出0进1）", "出0进1", "LOGINSIGN"], required=False)
    place_col = pick_col(df, ["刷卡地点"], required=False)

    df[sid] = df[sid].astype(str).str.strip()
    df["_dt"] = to_datetime(df[tcol])
    df = df[df["_dt"].notna()].copy()
    df = df[(df["_dt"].dt.year >= 2019) & (df["_dt"].dt.year <= 2026)].copy()

    df["学年"], df["学期"] = academic_year_and_semester_from_dt(df["_dt"])
    df["_hour"] = df["_dt"].dt.hour
    df["_date"] = df["_dt"].dt.date.astype(str)
    df["_is_weekend"] = df["_dt"].dt.dayofweek.isin([5, 6]).astype(int)

    grp = [sid, "学年", "学期"]

    feat = df.groupby(grp).agg(
        门禁_总刷卡次数=("_dt", "count"),
        门禁_活跃天数=("_date", pd.Series.nunique),
        门禁_周末刷卡次数=("_is_weekend", "sum"),
        门禁_最早刷卡小时=("_hour", "min"),
        门禁_最晚刷卡小时=("_hour", "max"),
        门禁_凌晨刷卡次数=("_hour", lambda x: ((x >= 0) & (x < 6)).sum()),
        门禁_晚间刷卡次数=("_hour", lambda x: ((x >= 22) & (x <= 23)).sum()),
        门禁_白天刷卡次数=("_hour", lambda x: ((x >= 6) & (x < 22)).sum()),
    ).reset_index().rename(columns={sid: "学号"})

    if sign_col:
        df[sign_col] = to_numeric(df[sign_col])
        tmp = df.groupby(grp).agg(
            门禁_进门次数=(sign_col, lambda x: (pd.to_numeric(x, errors="coerce") == 1).sum()),
            门禁_出门次数=(sign_col, lambda x: (pd.to_numeric(x, errors="coerce") == 0).sum()),
        ).reset_index().rename(columns={sid: "学号"})
        feat = feat.merge(tmp, on=["学号", "学年", "学期"], how="left")

    if place_col:
        tmp = df.groupby(grp).agg(
            门禁_地点去重数=(place_col, pd.Series.nunique)
        ).reset_index().rename(columns={sid: "学号"})
        feat = feat.merge(tmp, on=["学号", "学年", "学期"], how="left")

    return feat


def build_exercise_features():
    path = BASE_DIR / "日常锻炼.xlsx"
    if not path.exists():
        return pd.DataFrame(columns=["学号", "学期"])

    df = safe_read_excel(path)
    df = ensure_stripped(df)

    sid = pick_col(df, ["学号"], required=True)
    sem = pick_col(df, ["学期"], required=True)
    week = pick_col(df, ["周"], required=False)
    cnt = pick_col(df, ["效打卡次数数", "有效打卡次数", "有效打卡次数数"], required=False)

    df[sid] = df[sid].astype(str).str.strip()
    df[sem] = df[sem].astype(str).str.strip()

    if week:
        df[week] = to_numeric(df[week])
    if cnt:
        df[cnt] = to_numeric(df[cnt])

    grp = [sid, sem]

    if cnt:
        feat = df.groupby(grp).agg(
            日常锻炼_总有效打卡次数=(cnt, "sum"),
            日常锻炼_平均周打卡次数=(cnt, "mean"),
            日常锻炼_最大周打卡次数=(cnt, "max"),
            日常锻炼_最小周打卡次数=(cnt, "min"),
            日常锻炼_打卡周数=(cnt, "count"),
            日常锻炼_打卡次数标准差=(cnt, "std"),
        ).reset_index().rename(columns={sid: "学号", sem: "学期"})
    else:
        feat = df.groupby(grp).size().reset_index(name="日常锻炼_记录数").rename(columns={sid: "学号", sem: "学期"})

    if week:
        tmp = df.groupby(grp).agg(
            日常锻炼_周去重数=(week, pd.Series.nunique)
        ).reset_index().rename(columns={sid: "学号", sem: "学期"})
        feat = feat.merge(tmp, on=["学号", "学期"], how="left")

    return feat


def build_homework_features():
    path = BASE_DIR / "学生作业提交记录.xlsx"
    if not path.exists():
        return pd.DataFrame(columns=["学号"])

    df = safe_read_excel(path)
    df = ensure_stripped(df)

    sid = pick_col(df, ["学号"], required=True)
    full_col = pick_col(df, ["满分"], required=False)
    score_col = pick_col(df, ["分数"], required=False)
    title_col = pick_col(df, ["作业标题"], required=False)
    course_col = pick_col(df, ["课程名称"], required=False)
    ans_time_col = pick_col(df, ["回答时间"], required=False)
    review_time_col = pick_col(df, ["批阅时间"], required=False)

    df[sid] = df[sid].astype(str).str.strip()
    if full_col:
        df[full_col] = to_numeric(df[full_col])
    if score_col:
        df[score_col] = to_numeric(df[score_col])

    if ans_time_col:
        df["_回答耗时秒"] = hms_to_seconds(df[ans_time_col])
    if review_time_col:
        df["_批阅耗时秒"] = hms_to_seconds(df[review_time_col])

    feat = df.groupby(sid).agg(
        作业_总记录数=(sid, "count")
    ).reset_index().rename(columns={sid: "学号"})

    if title_col:
        tmp = df.groupby(sid).agg(作业_标题去重数=(title_col, pd.Series.nunique)).reset_index().rename(columns={sid: "学号"})
        feat = feat.merge(tmp, on="学号", how="left")
    if course_col:
        tmp = df.groupby(sid).agg(作业_课程去重数=(course_col, pd.Series.nunique)).reset_index().rename(columns={sid: "学号"})
        feat = feat.merge(tmp, on="学号", how="left")
    if full_col and score_col:
        df["_得分率"] = np.where((df[full_col] > 0) & df[score_col].notna(), df[score_col] / df[full_col], np.nan)
        tmp = df.groupby(sid).agg(
            作业_平均分数=(score_col, "mean"),
            作业_平均得分率=("_得分率", "mean"),
            作业_已评分记录数=(score_col, lambda x: x.notna().sum())
        ).reset_index().rename(columns={sid: "学号"})
        feat = feat.merge(tmp, on="学号", how="left")
    if "_回答耗时秒" in df.columns:
        tmp = df.groupby(sid).agg(
            作业_平均回答耗时秒=("_回答耗时秒", "mean"),
            作业_最大回答耗时秒=("_回答耗时秒", "max")
        ).reset_index().rename(columns={sid: "学号"})
        feat = feat.merge(tmp, on="学号", how="left")
    if "_批阅耗时秒" in df.columns:
        tmp = df.groupby(sid).agg(
            作业_平均批阅耗时秒=("_批阅耗时秒", "mean")
        ).reset_index().rename(columns={sid: "学号"})
        feat = feat.merge(tmp, on="学号", how="left")

    return feat


def build_exam_features():
    path = BASE_DIR / "考试提交记录.xlsx"
    if not path.exists():
        return pd.DataFrame(columns=["学号"])

    df = safe_read_excel(path)
    df = ensure_stripped(df)

    sid = pick_col(df, ["学号"], required=True)
    full_col = pick_col(df, ["满分"], required=False)
    score_col = pick_col(df, ["分数"], required=False)
    title_col = pick_col(df, ["测验标题", "试验标题", "考试标题"], required=False)
    course_col = pick_col(df, ["课程名称"], required=False)
    ans_time_col = pick_col(df, ["回答时间"], required=False)
    review_time_col = pick_col(df, ["批阅时间"], required=False)

    df[sid] = df[sid].astype(str).str.strip()
    if full_col:
        df[full_col] = to_numeric(df[full_col])
    if score_col:
        df[score_col] = to_numeric(df[score_col])

    if ans_time_col:
        df["_回答耗时秒"] = hms_to_seconds(df[ans_time_col])
    if review_time_col:
        df["_批阅耗时秒"] = hms_to_seconds(df[review_time_col])

    feat = df.groupby(sid).agg(
        考试_总记录数=(sid, "count")
    ).reset_index().rename(columns={sid: "学号"})

    if title_col:
        tmp = df.groupby(sid).agg(考试_标题去重数=(title_col, pd.Series.nunique)).reset_index().rename(columns={sid: "学号"})
        feat = feat.merge(tmp, on="学号", how="left")
    if course_col:
        tmp = df.groupby(sid).agg(考试_课程去重数=(course_col, pd.Series.nunique)).reset_index().rename(columns={sid: "学号"})
        feat = feat.merge(tmp, on="学号", how="left")
    if full_col and score_col:
        df["_得分率"] = np.where((df[full_col] > 0) & df[score_col].notna(), df[score_col] / df[full_col], np.nan)
        tmp = df.groupby(sid).agg(
            考试_平均分数=(score_col, "mean"),
            考试_平均得分率=("_得分率", "mean"),
            考试_已评分记录数=(score_col, lambda x: x.notna().sum())
        ).reset_index().rename(columns={sid: "学号"})
        feat = feat.merge(tmp, on="学号", how="left")
    if "_回答耗时秒" in df.columns:
        tmp = df.groupby(sid).agg(
            考试_平均回答耗时秒=("_回答耗时秒", "mean"),
            考试_最大回答耗时秒=("_回答耗时秒", "max")
        ).reset_index().rename(columns={sid: "学号"})
        feat = feat.merge(tmp, on="学号", how="left")
    if "_批阅耗时秒" in df.columns:
        tmp = df.groupby(sid).agg(
            考试_平均批阅耗时秒=("_批阅耗时秒", "mean")
        ).reset_index().rename(columns={sid: "学号"})
        feat = feat.merge(tmp, on="学号", how="left")

    return feat


def build_task_features():
    path = BASE_DIR / "课堂任务参与.xlsx"
    if not path.exists():
        return pd.DataFrame(columns=["学号"])

    df = safe_read_excel(path)
    df = ensure_stripped(df)

    sid = pick_col(df, ["学号"], required=True)
    df[sid] = df[sid].astype(str).str.strip()

    num_cols = []
    for c in df.columns:
        if c == sid:
            continue
        conv = to_numeric(df[c])
        ratio = conv.notna().mean()
        if ratio >= 0.7:
            df[c] = conv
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

    if not agg_dict:
        return pd.DataFrame(columns=["学号"])

    feat = df.groupby(sid).agg(agg_dict).reset_index().rename(columns={sid: "学号"})
    feat = add_prefix(feat, "课堂任务_", ["学号"])
    return feat


# =========================
# 读取主表
# =========================
high_main = normalize_main_key_cols(safe_read_excel(HIGH_MAIN_PATH))
low_main = normalize_main_key_cols(safe_read_excel(LOW_MAIN_PATH))

orig_high_cols = set(high_main.columns)
orig_low_cols = set(low_main.columns)

# =========================
# 构造散表特征
# =========================
library_feat = build_library_features()
gate_feat = build_gate_features()
exercise_feat = build_exercise_features()
hw_feat = build_homework_features()
exam_feat = build_exam_features()
task_feat = build_task_features()

# =========================
# 合并到高覆盖主表
# =========================
if not library_feat.empty:
    high_main = high_main.merge(library_feat, on=["学号", "学年", "学期"], how="left")

if not hw_feat.empty:
    high_main = high_main.merge(hw_feat, on=["学号"], how="left")

if not exam_feat.empty:
    high_main = high_main.merge(exam_feat, on=["学号"], how="left")

if not task_feat.empty:
    high_main = high_main.merge(task_feat, on=["学号"], how="left")

# =========================
# 合并到低覆盖修正表
# =========================
if not gate_feat.empty:
    low_main = low_main.merge(gate_feat, on=["学号", "学年", "学期"], how="left")

if not exercise_feat.empty:
    low_main = low_main.merge(exercise_feat, on=["学号", "学期"], how="left")

# =========================
# 覆盖率检查
# =========================
new_high_cols = [c for c in high_main.columns if c not in orig_high_cols]
new_low_cols = [c for c in low_main.columns if c not in orig_low_cols]

high_cover = coverage_report(high_main, new_high_cols)
low_cover = coverage_report(low_main, new_low_cols)

high_cover_by = coverage_report_by_year_sem(high_main, new_high_cols)
low_cover_by = coverage_report_by_year_sem(low_main, new_low_cols)

# 来源表映射
high_source_rows = []
for c in new_high_cols:
    if c.startswith("图书馆_"):
        src = "图书馆打卡记录"
    elif c.startswith("作业_"):
        src = "学生作业提交记录"
    elif c.startswith("考试_"):
        src = "考试提交记录"
    elif c.startswith("课堂任务_"):
        src = "课堂任务参与"
    else:
        src = "其他"
    high_source_rows.append({"特征名": c, "来源表": src})
high_source_df = pd.DataFrame(high_source_rows)
if not high_source_df.empty:
    high_cover = high_cover.merge(high_source_df, on="特征名", how="left")

low_source_rows = []
for c in new_low_cols:
    if c.startswith("门禁_"):
        src = "门禁数据"
    elif c.startswith("日常锻炼_"):
        src = "日常锻炼"
    else:
        src = "其他"
    low_source_rows.append({"特征名": c, "来源表": src})
low_source_df = pd.DataFrame(low_source_rows)
if not low_source_df.empty:
    low_cover = low_cover.merge(low_source_df, on="特征名", how="left")

# =========================
# 导出
# =========================
high_main.to_excel(OUT_HIGH_MAIN, index=False)
low_main.to_excel(OUT_LOW_MAIN, index=False)

with pd.ExcelWriter(OUT_HIGH_COVER, engine="openpyxl") as writer:
    high_cover.to_excel(writer, index=False, sheet_name="总体覆盖率")
    if not high_cover_by.empty:
        high_cover_by.to_excel(writer, index=False, sheet_name="分学年学期覆盖率")
    if not high_source_df.empty:
        high_source_df.to_excel(writer, index=False, sheet_name="新增特征来源表")

with pd.ExcelWriter(OUT_LOW_COVER, engine="openpyxl") as writer:
    low_cover.to_excel(writer, index=False, sheet_name="总体覆盖率")
    if not low_cover_by.empty:
        low_cover_by.to_excel(writer, index=False, sheet_name="分学年学期覆盖率")
    if not low_source_df.empty:
        low_source_df.to_excel(writer, index=False, sheet_name="新增特征来源表")

print("处理完成。")
print(f"高覆盖主表输出：{OUT_HIGH_MAIN}")
print(f"低覆盖修正表输出：{OUT_LOW_MAIN}")
print(f"高覆盖覆盖率报告：{OUT_HIGH_COVER}")
print(f"低覆盖覆盖率报告：{OUT_LOW_COVER}")
print(f"高覆盖新增特征数：{len(new_high_cols)}")
print(f"低覆盖新增特征数：{len(new_low_cols)}")