# -*- coding: utf-8 -*-
"""
功能：
对已有聚类结果进行补充解释、外部验证，并汇总输出“聚类结果最终版.xlsx”

输入：
1. 聚类结果主表：
  
2. 原始散表目录：
  

3. 统计表目录：
  

输出：
"""

from pathlib import Path
import pandas as pd
import numpy as np

# =========================
# 路径配置
# =========================
CLUSTER_DIR = Path(r"C:\Users\张超\Desktop\最终聚类")
RAW_DIR = Path(r"C:\Users\张超\Desktop\服务外包\数据集及类型")
STAT_DIR = Path(r"C:\Users\张超\Desktop\统计表")

MAIN_RESULT = CLUSTER_DIR / "学生_学期主表_主聚类+子类最终结果_命名校正版.xlsx"
OUT_XLSX = CLUSTER_DIR / "聚类结果最终版.xlsx"


# =========================
# 工具函数
# =========================
def norm_col(c):
    return str(c).strip().replace("\n", "").replace("\r", "")


def safe_read_excel(path):
    df = pd.read_excel(path, dtype=object, engine="openpyxl")
    df.columns = [norm_col(c) for c in df.columns]
    return df


def clean_obj(s):
    s = s.astype(str).str.strip()
    s = s.replace({
        "nan": np.nan,
        "None": np.nan,
        "null": np.nan,
        "NaN": np.nan,
        "": np.nan
    })
    return s


def to_num(s):
    return pd.to_numeric(s, errors="coerce")


def find_col(df, candidates, required=False):
    for c in candidates:
        if c in df.columns:
            return c
    if required:
        raise KeyError(f"未找到字段，候选：{candidates}")
    return None


def build_main_map(main_df):
    sid = find_col(main_df, ["学号"], required=True)
    cname = find_col(main_df, ["cluster_main_name"], required=True)

    year = find_col(main_df, ["学年"], required=False)
    sem = find_col(main_df, ["学期"], required=False)

    main_df = main_df.copy()
    main_df[sid] = clean_obj(main_df[sid])
    main_df[cname] = clean_obj(main_df[cname])

    keep = [sid, cname]
    if year:
        main_df[year] = clean_obj(main_df[year])
        keep.append(year)
    if sem:
        main_df[sem] = clean_obj(main_df[sem])
        keep.append(sem)

    mp = main_df[keep].drop_duplicates().rename(columns={sid: "学号", cname: "cluster_main_name"})
    if year:
        mp = mp.rename(columns={year: "学年"})
    if sem:
        mp = mp.rename(columns={sem: "学期"})
    return mp


def add_cluster(df, main_map):
    if "学号" not in df.columns:
        return pd.DataFrame()

    df = df.copy()
    df["学号"] = clean_obj(df["学号"])

    if "学年" in df.columns and "学期" in df.columns and "学年" in main_map.columns and "学期" in main_map.columns:
        df["学年"] = clean_obj(df["学年"])
        df["学期"] = clean_obj(df["学期"])
        out = df.merge(main_map, on=["学号", "学年", "学期"], how="left")
    else:
        sid_map = main_map[["学号", "cluster_main_name"]].drop_duplicates(subset=["学号"])
        out = df.merge(sid_map, on="学号", how="left")

    out = out[out["cluster_main_name"].notna()].copy()
    return out


def group_count_stats(df, prefix):
    if df.empty:
        return pd.DataFrame()

    out = (
        df.groupby("cluster_main_name", as_index=False)
        .agg(
            覆盖人数=("学号", lambda x: x.nunique()),
            记录数=("学号", "size")
        )
    )
    out[f"{prefix}_人均记录数"] = out["记录数"] / out["覆盖人数"]
    out = out.rename(columns={
        "覆盖人数": f"{prefix}_覆盖人数",
        "记录数": f"{prefix}_记录数"
    })
    return out


def group_numeric_stats(df, col, prefix):
    if df.empty or col not in df.columns:
        return pd.DataFrame()

    x = df.copy()
    x[col] = to_num(x[col])

    out = (
        x.groupby("cluster_main_name", as_index=False)
        .agg(
            覆盖人数=("学号", lambda s: x.loc[s.index][col].notna().sum() if len(s) > 0 else 0),
            均值=(col, "mean"),
            中位数=(col, "median"),
            最大值=(col, "max")
        )
    )
    out = out.rename(columns={
        "覆盖人数": f"{prefix}_覆盖数",
        "均值": f"{prefix}_均值",
        "中位数": f"{prefix}_中位数",
        "最大值": f"{prefix}_最大值"
    })
    return out


def group_unique_stats(df, col, prefix):
    if df.empty or col not in df.columns:
        return pd.DataFrame()

    out = (
        df.groupby("cluster_main_name", as_index=False)
        .agg(**{f"{prefix}_去重数": (col, pd.Series.nunique)})
    )
    return out


def group_hit_stats(df, col, hit_func, prefix):
    if df.empty or col not in df.columns:
        return pd.DataFrame()

    x = df.copy()
    hit = hit_func(x[col])
    x["_hit_"] = hit.astype(int)

    out = (
        x.groupby("cluster_main_name", as_index=False)
        .agg(
            覆盖人数=("学号", lambda s: s.nunique()),
            命中人数=("学号", lambda s: x.loc[s.index].loc[x.loc[s.index, "_hit_"] == 1, "学号"].nunique())
        )
    )
    out[f"{prefix}_命中比例"] = out["命中人数"] / out["覆盖人数"]
    out = out.rename(columns={
        "覆盖人数": f"{prefix}_覆盖人数",
        "命中人数": f"{prefix}_命中人数"
    })
    return out


def merge_frames(frames):
    frames = [x for x in frames if x is not None and not x.empty]
    if not frames:
        return pd.DataFrame()
    out = frames[0]
    for f in frames[1:]:
        out = out.merge(f, on="cluster_main_name", how="outer")
    return out


def to_long(sheet_name, df):
    if df is None or df.empty:
        return pd.DataFrame()
    cols = [c for c in df.columns if c != "cluster_main_name"]
    out = df.melt(id_vars=["cluster_main_name"], value_vars=cols, var_name="指标", value_name="值")
    out.insert(0, "来源表", sheet_name)
    return out


# =========================
# 处理各表
# =========================
def process_stat_library(main_map):
    path = STAT_DIR / "图书馆打卡记录（统计后）.xlsx"
    if not path.exists():
        return None, None

    df = safe_read_excel(path)
    sid = find_col(df, ["学号"], required=True)
    cnt = find_col(df, ["图书馆次数", "图书馆打卡次数", "图书馆总次数"], required=False)

    df = df.rename(columns={sid: "学号"})
    merged = add_cluster(df, main_map)

    frames = []
    if not merged.empty:
        frames.append(group_count_stats(merged, "图书馆统计表"))
        if cnt and cnt in merged.columns:
            frames.append(group_numeric_stats(merged, cnt, "图书馆次数"))

    return "图书馆打卡记录统计后_主类统计", merge_frames(frames)


def process_stat_homework(main_map):
    path = STAT_DIR / "学生作业提交记录（统计后）.xlsx"
    if not path.exists():
        return None, None

    df = safe_read_excel(path)
    sid = find_col(df, ["学号"], required=True)
    df = df.rename(columns={sid: "学号"})
    merged = add_cluster(df, main_map)

    if merged.empty:
        return "学生作业提交记录统计后_主类统计", pd.DataFrame()

    # 所有分数字段
    score_cols = [c for c in merged.columns if "分数" in c]
    title_cols = [c for c in merged.columns if "作业标题" in c]

    frames = [group_count_stats(merged, "作业统计宽表")]

    if score_cols:
        temp = merged[["cluster_main_name", "学号"] + score_cols].copy()
        for c in score_cols:
            temp[c] = to_num(temp[c])
        temp["_作业均分_"] = temp[score_cols].mean(axis=1, skipna=True)
        frames.append(group_numeric_stats(temp, "_作业均分_", "统计后作业均分"))

    if title_cols:
        # 每行的非空作业标题数量
        temp = merged[["cluster_main_name", "学号"] + title_cols].copy()
        temp["_作业标题数_"] = temp[title_cols].notna().sum(axis=1)
        frames.append(group_numeric_stats(temp, "_作业标题数_", "统计后作业标题数"))

    return "学生作业提交记录统计后_主类统计", merge_frames(frames)


def process_stat_attendance(main_map):
    path = STAT_DIR / "考勤汇总（统计后）.xlsx"
    if not path.exists():
        return None, None

    df = safe_read_excel(path)
    sid = find_col(df, ["学号"], required=True)
    df = df.rename(columns={sid: "学号"})
    merged = add_cluster(df, main_map)

    if merged.empty:
        return "考勤汇总统计后_主类统计", pd.DataFrame()

    lack_cols = [c for c in merged.columns if "缺勤次数" in c]
    leave_cols = [c for c in merged.columns if "请假次数" in c]

    frames = [group_count_stats(merged, "考勤统计宽表")]

    if lack_cols:
        temp = merged[["cluster_main_name", "学号"] + lack_cols].copy()
        for c in lack_cols:
            temp[c] = to_num(temp[c])
        temp["_总缺勤次数_"] = temp[lack_cols].sum(axis=1, skipna=True)
        frames.append(group_numeric_stats(temp, "_总缺勤次数_", "统计后总缺勤次数"))

    if leave_cols:
        temp = merged[["cluster_main_name", "学号"] + leave_cols].copy()
        for c in leave_cols:
            temp[c] = to_num(temp[c])
        temp["_总请假次数_"] = temp[leave_cols].sum(axis=1, skipna=True)
        frames.append(group_numeric_stats(temp, "_总请假次数_", "统计后总请假次数"))

    return "考勤汇总统计后_主类统计", merge_frames(frames)


def process_signin(main_map):
    path = RAW_DIR / "学生签到记录.xlsx"
    if not path.exists():
        return None, None

    df = safe_read_excel(path)
    sid = find_col(df, ["学号"], required=True)
    state = find_col(df, ["状态", "活动状态"], required=False)

    df = df.rename(columns={sid: "学号"})
    merged = add_cluster(df, main_map)

    if merged.empty:
        return "学生签到记录_主类统计", pd.DataFrame()

    frames = [group_count_stats(merged, "签到")]

    if state and state in merged.columns:
        merged[state] = clean_obj(merged[state])

        def hit_keywords(series, kws):
            s = series.fillna("").astype(str)
            return s.apply(lambda x: any(k in x for k in kws))

        frames.append(group_hit_stats(merged, state, lambda s: hit_keywords(s, ["缺勤"]), "签到缺勤"))
        frames.append(group_hit_stats(merged, state, lambda s: hit_keywords(s, ["请假", "病假", "事假"]), "签到请假"))
        frames.append(group_hit_stats(merged, state, lambda s: hit_keywords(s, ["迟到"]), "签到迟到"))

    return "学生签到记录_主类统计", merge_frames(frames)


def process_discussion(main_map):
    path = RAW_DIR / "讨论记录.xlsx"
    if not path.exists():
        return None, None

    df = safe_read_excel(path)
    sid = find_col(df, ["回帖人账号", "学号"], required=True)
    course = find_col(df, ["课程名称"], required=False)

    df = df.rename(columns={sid: "学号"})
    merged = add_cluster(df, main_map)

    if merged.empty:
        return "讨论记录_主类统计", pd.DataFrame()

    frames = [group_count_stats(merged, "讨论")]

    if course and course in merged.columns:
        frames.append(group_unique_stats(merged, course, "讨论课程"))

    return "讨论记录_主类统计", merge_frames(frames)


def process_online(main_map):
    path = RAW_DIR / "线上学习（综合表现）.xlsx"
    if not path.exists():
        return None, None

    df = safe_read_excel(path)
    sid = find_col(df, ["学号"], required=True)
    score = find_col(df, ["综合表现"], required=False)

    df = df.rename(columns={sid: "学号"})
    merged = add_cluster(df, main_map)

    if merged.empty:
        return "线上学习综合表现_主类统计", pd.DataFrame()

    frames = [group_count_stats(merged, "线上学习")]

    if score and score in merged.columns:
        frames.append(group_numeric_stats(merged, score, "线上学习综合表现"))

    return "线上学习综合表现_主类统计", merge_frames(frames)


def process_fitness(main_map):
    path = RAW_DIR / "体测数据.xlsx"
    if not path.exists():
        return None, None

    df = safe_read_excel(path)
    sid = find_col(df, ["学号"], required=True)
    total = find_col(df, ["总分"], required=False)

    df = df.rename(columns={sid: "学号"})
    merged = add_cluster(df, main_map)

    if merged.empty:
        return "体测数据_主类统计", pd.DataFrame()

    frames = [group_count_stats(merged, "体测")]

    if total and total in merged.columns:
        frames.append(group_numeric_stats(merged, total, "体测总分"))

    for c in ["肺活量", "50米", "立定跳远", "坐位体前屈", "800米", "1000米", "仰卧起坐", "引体向上"]:
        if c in merged.columns:
            frames.append(group_numeric_stats(merged, c, c))

    return "体测数据_主类统计", merge_frames(frames)


def process_physical_exam(main_map):
    path = RAW_DIR / "学生体能考核.xlsx"
    if not path.exists():
        return None, None

    df = safe_read_excel(path)
    sid = find_col(df, ["学号"], required=True)
    score = find_col(df, ["实际成绩", "换算成绩"], required=False)

    df = df.rename(columns={sid: "学号"})
    merged = add_cluster(df, main_map)

    if merged.empty:
        return "学生体能考核_主类统计", pd.DataFrame()

    frames = [group_count_stats(merged, "体能考核")]

    if score and score in merged.columns:
        frames.append(group_numeric_stats(merged, score, "体能考核成绩"))

    return "学生体能考核_主类统计", merge_frames(frames)


def process_pe(main_map):
    path = RAW_DIR / "体育课.xlsx"
    if not path.exists():
        return None, None

    df = safe_read_excel(path)
    sid = find_col(df, ["学号"], required=True)
    course = find_col(df, ["课程名称"], required=False)

    df = df.rename(columns={sid: "学号"})
    merged = add_cluster(df, main_map)

    if merged.empty:
        return "体育课_主类统计", pd.DataFrame()

    frames = [group_count_stats(merged, "体育课")]
    if course and course in merged.columns:
        frames.append(group_unique_stats(merged, course, "体育课课程"))

    return "体育课_主类统计", merge_frames(frames)


def process_club(main_map):
    path = RAW_DIR / "社团活动.xlsx"
    if not path.exists():
        return None, None

    df = safe_read_excel(path)
    sid = find_col(df, ["学号"], required=True)

    df = df.rename(columns={sid: "学号"})
    merged = add_cluster(df, main_map)

    if merged.empty:
        return "社团活动_主类统计", pd.DataFrame()

    frames = [group_count_stats(merged, "社团活动")]
    return "社团活动_主类统计", merge_frames(frames)


def process_cet(main_map):
    path = RAW_DIR / "四六级成绩.xlsx"
    if not path.exists():
        return None, None

    df = safe_read_excel(path)
    sid = find_col(df, ["学号"], required=True)
    score = find_col(df, ["成绩", "总分"], required=False)

    df = df.rename(columns={sid: "学号"})
    merged = add_cluster(df, main_map)

    if merged.empty:
        return "四六级成绩_主类统计", pd.DataFrame()

    frames = [group_count_stats(merged, "四六级")]
    if score and score in merged.columns:
        frames.append(group_numeric_stats(merged, score, "四六级成绩"))

    return "四六级成绩_主类统计", merge_frames(frames)


def process_scholarship(main_map):
    path = RAW_DIR / "奖学金获奖.xlsx"
    if not path.exists():
        return None, None

    df = safe_read_excel(path)
    sid = find_col(df, ["学号"], required=True)
    award = find_col(df, ["奖学金名称", "奖项名称"], required=False)

    df = df.rename(columns={sid: "学号"})
    merged = add_cluster(df, main_map)

    if merged.empty:
        return "奖学金获奖_主类统计", pd.DataFrame()

    frames = [group_count_stats(merged, "奖学金")]
    if award and award in merged.columns:
        frames.append(group_unique_stats(merged, award, "奖学金奖项"))

    return "奖学金获奖_主类统计", merge_frames(frames)


def process_competition(main_map):
    path = RAW_DIR / "学科竞赛.xlsx"
    if not path.exists():
        return None, None

    df = safe_read_excel(path)
    sid = find_col(df, ["学号"], required=True)
    contest = find_col(df, ["竞赛名称", "奖项名称"], required=False)

    df = df.rename(columns={sid: "学号"})
    merged = add_cluster(df, main_map)

    if merged.empty:
        return "学科竞赛_主类统计", pd.DataFrame()

    frames = [group_count_stats(merged, "竞赛")]
    if contest and contest in merged.columns:
        frames.append(group_unique_stats(merged, contest, "竞赛项目"))

    return "学科竞赛_主类统计", merge_frames(frames)


def process_destination(main_map):
    path = RAW_DIR / "毕业去向.xlsx"
    if not path.exists():
        return None, None

    df = safe_read_excel(path)
    sid = find_col(df, ["学号"], required=True)
    dest = find_col(df, ["毕业去向名称", "毕业去向", "去向"], required=False)

    df = df.rename(columns={sid: "学号"})
    merged = add_cluster(df, main_map)

    if merged.empty:
        return "毕业去向_主类统计", pd.DataFrame()

    frames = [group_count_stats(merged, "毕业去向")]

    if dest and dest in merged.columns:
        merged[dest] = clean_obj(merged[dest])
        frames.append(group_hit_stats(
            merged, dest,
            lambda s: s.fillna("").astype(str).str.contains("升学|读研|保研", regex=True),
            "毕业去向升学"
        ))
        frames.append(group_hit_stats(
            merged, dest,
            lambda s: s.fillna("").astype(str).str.contains("就业|签约", regex=True),
            "毕业去向就业"
        ))

    return "毕业去向_主类统计", merge_frames(frames)


# =========================
# 主流程
# =========================
def main():
    if not MAIN_RESULT.exists():
        raise FileNotFoundError(f"找不到聚类结果表：{MAIN_RESULT}")

    main_df = safe_read_excel(MAIN_RESULT)
    main_map = build_main_map(main_df)

    main_base = (
        main_map.groupby("cluster_main_name", as_index=False)
        .agg(主类样本量=("学号", "nunique"))
        .sort_values("主类样本量", ascending=False)
    )

    processors = [
        process_stat_library,
        process_stat_homework,
        process_stat_attendance,
        process_signin,
        process_discussion,
        process_online,
        process_fitness,
        process_physical_exam,
        process_pe,
        process_club,
        process_cet,
        process_scholarship,
        process_competition,
        process_destination,
    ]

    sheet_results = [("主类样本量", main_base)]
    long_frames = [to_long("主类样本量", main_base)]

    for func in processors:
        try:
            sheet_name, df = func(main_map)
            if sheet_name is not None:
                if df is None or df.empty:
                    df = pd.DataFrame({"说明": ["无数据、无匹配主类或文件不存在"]})
                sheet_results.append((sheet_name, df))
                if "cluster_main_name" in df.columns:
                    long_frames.append(to_long(sheet_name, df))
                print(f"完成：{sheet_name}")
        except Exception as e:
            err_df = pd.DataFrame({"错误": [str(e)]})
            sheet_results.append((func.__name__[:31], err_df))
            print(f"失败：{func.__name__} -> {e}")

    long_df = pd.concat([x for x in long_frames if x is not None and not x.empty], ignore_index=True) if long_frames else pd.DataFrame()

    with pd.ExcelWriter(OUT_XLSX, engine="openpyxl") as writer:
        for sheet_name, df in sheet_results:
            df.to_excel(writer, index=False, sheet_name=sheet_name[:31])

        if long_df is None or long_df.empty:
            pd.DataFrame({"说明": ["无长表结果"]}).to_excel(writer, index=False, sheet_name="汇总长表")
        else:
            long_df.to_excel(writer, index=False, sheet_name="汇总长表")

    print("输出完成。")
    print(f"聚类结果最终版：{OUT_XLSX}")


if __name__ == "__main__":
    main()