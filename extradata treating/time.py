# -*- coding: utf-8 -*-
"""
检查以下表的时间字段颗粒度：
1. 图书馆打卡记录
2. 门禁数据
3. 学生作业提交记录
4. 考试提交记录
5. 课堂任务参与
6. 日常锻炼

输出：
1) 时间字段颗粒度检查结果.xlsx
2) 时间字段颗粒度检查结果.txt
"""

from pathlib import Path
from collections import Counter
import pandas as pd
import numpy as np

# =========================
# 目录配置
# =========================
BASE_DIR = Path(r"C:\Users\张超\Desktop\服务外包\数据集及类型")
OUTPUT_XLSX = BASE_DIR / "时间字段颗粒度检查结果.xlsx"
OUTPUT_TXT = BASE_DIR / "时间字段颗粒度检查结果.txt"

# =========================
# 文件与候选时间字段配置
# 用“候选字段名”而不是唯一字段名，防止实际列名略有变化
# =========================
TARGET_FILES = {
    "图书馆打卡记录.xlsx": ["闸机时间"],
    "门禁数据.xlsx": ["刷卡时间"],
    "学生作业提交记录.xlsx": ["作业创建时间", "回答时间", "批阅时间", "更新时间", "插入时间"],
    "考试提交记录.xlsx": ["测验创建时间", "试验创建时间", "考试创建时间", "回答时间", "批阅时间", "更新时间", "插入时间"],
    "课堂任务参与.xlsx": ["更新时间", "插入时间"],   # 另外会自动捕捉所有带“时间”的列
    "日常锻炼.xlsx": []  # 没有真正的datetime列，后面单独判断“学期/周”
}


def normalize_col(c):
    return str(c).strip().replace("\n", "").replace("\r", "")


def find_real_file(base_dir: Path, target_name: str):
    """
    允许文件名存在轻微差异，只要包含关键词即可
    """
    if (base_dir / target_name).exists():
        return base_dir / target_name

    stem = Path(target_name).stem
    candidates = []
    for p in base_dir.iterdir():
        if p.is_file() and p.suffix.lower() in [".xlsx", ".xls", ".xlsm"]:
            if stem in p.stem:
                candidates.append(p)

    if candidates:
        return candidates[0]
    return None


def parse_datetime_series(s: pd.Series):
    """
    尽量鲁棒地解析时间列
    """
    s = s.copy()
    s = s.astype(str).str.strip()

    # 常见空值处理
    s = s.replace({
        "": np.nan,
        "nan": np.nan,
        "None": np.nan,
        "null": np.nan,
        "NaT": np.nan
    })

    dt = pd.to_datetime(s, errors="coerce")
    return dt


def detect_precision(dt_series: pd.Series):
    """
    判断时间精度：
    - 天级
    - 小时级
    - 分钟级
    - 秒级
    """
    valid = dt_series.dropna()
    if valid.empty:
        return "无法判断"

    has_second = (valid.dt.second != 0).any()
    has_minute = (valid.dt.minute != 0).any()
    has_hour = (valid.dt.hour != 0).any()

    if has_second:
        return "秒级"
    elif has_minute:
        return "分钟级"
    elif has_hour:
        return "小时级"
    else:
        return "天级"


def top_time_diffs(dt_series: pd.Series, topn=10):
    """
    计算相邻时间差（排序后）
    """
    valid = dt_series.dropna().sort_values().drop_duplicates()
    if len(valid) < 2:
        return []

    diffs = valid.diff().dropna()
    if diffs.empty:
        return []

    diff_seconds = diffs.dt.total_seconds().round(3)
    counter = Counter(diff_seconds)

    top_items = counter.most_common(topn)
    result = []
    for sec, cnt in top_items:
        result.append({
            "时间差_秒": sec,
            "出现次数": cnt,
            "可读形式": seconds_to_human(sec)
        })
    return result


def seconds_to_human(sec):
    sec = float(sec)
    if sec < 60:
        return f"{sec:.3f}秒"
    elif sec < 3600:
        return f"{sec/60:.3f}分钟"
    elif sec < 86400:
        return f"{sec/3600:.3f}小时"
    else:
        return f"{sec/86400:.3f}天"


def summarize_datetime_column(df: pd.DataFrame, col: str, file_name: str):
    s_raw = df[col]
    dt = parse_datetime_series(s_raw)

    total = len(s_raw)
    non_null = s_raw.notna().sum()
    parsed = dt.notna().sum()
    parse_rate = parsed / non_null if non_null > 0 else 0

    valid = dt.dropna()

    if valid.empty:
        min_dt = None
        max_dt = None
        precision = "无法判断"
        unique_days = 0
        unique_hours = 0
        unique_minutes = 0
    else:
        min_dt = valid.min()
        max_dt = valid.max()
        precision = detect_precision(valid)
        unique_days = valid.dt.floor("D").nunique()
        unique_hours = valid.dt.floor("H").nunique()
        unique_minutes = valid.dt.floor("min").nunique()

    diff_info = top_time_diffs(valid, topn=10)
    diff_text = "；".join([f"{x['可读形式']}({x['出现次数']}次)" for x in diff_info]) if diff_info else ""

    return {
        "文件名": file_name,
        "字段名": col,
        "总行数": total,
        "非空数": int(non_null),
        "可解析时间数": int(parsed),
        "可解析比例": round(parse_rate, 4),
        "最小时间": str(min_dt) if min_dt is not None else "",
        "最大时间": str(max_dt) if max_dt is not None else "",
        "判定颗粒度": precision,
        "唯一日期数": int(unique_days),
        "唯一小时数": int(unique_hours),
        "唯一分钟数": int(unique_minutes),
        "最常见相邻时间差": diff_text
    }, diff_info


def auto_find_time_like_columns(df: pd.DataFrame):
    """
    自动识别列名里带“时间”的列
    """
    cols = [normalize_col(c) for c in df.columns]
    time_like = []
    for c in cols:
        if "时间" in c:
            time_like.append(c)
    return time_like


def analyze_week_level(df: pd.DataFrame, file_name: str):
    """
    给日常锻炼这种非datetime表一个单独判断
    """
    cols = [normalize_col(c) for c in df.columns]

    result_rows = []

    if "学期" in cols and "周" in cols:
        tmp = df.copy()
        tmp.columns = cols

        row = {
            "文件名": file_name,
            "字段名": "学期+周",
            "总行数": len(tmp),
            "非空数": int((tmp["学期"].notna() & tmp["周"].notna()).sum()),
            "可解析时间数": "",
            "可解析比例": "",
            "最小时间": "",
            "最大时间": "",
            "判定颗粒度": "周级（非标准datetime）",
            "唯一日期数": "",
            "唯一小时数": "",
            "唯一分钟数": "",
            "最常见相邻时间差": f"学期数={tmp['学期'].nunique()}；周数={tmp['周'].nunique()}"
        }
        result_rows.append(row)

    return result_rows


def main():
    summary_rows = []
    diff_rows = []
    missing_info = []

    for target_file, candidate_cols in TARGET_FILES.items():
        file_path = find_real_file(BASE_DIR, target_file)
        if file_path is None:
            missing_info.append({"文件名": target_file, "问题": "未找到文件"})
            continue

        try:
            df = pd.read_excel(file_path, dtype=object)
            df.columns = [normalize_col(c) for c in df.columns]
        except Exception as e:
            missing_info.append({"文件名": target_file, "问题": f"读取失败：{e}"})
            continue

        real_cols = list(df.columns)

        # 自动识别所有带“时间”的列
        auto_time_cols = auto_find_time_like_columns(df)

        # 合并：手工指定 + 自动识别
        final_cols = []
        for c in candidate_cols + auto_time_cols:
            if c in real_cols and c not in final_cols:
                final_cols.append(c)

        # 特殊处理：日常锻炼这类非datetime时间颗粒度
        if Path(target_file).stem == "日常锻炼":
            extra_rows = analyze_week_level(df, target_file)
            summary_rows.extend(extra_rows)

        if not final_cols:
            missing_info.append({"文件名": target_file, "问题": "未找到可分析的时间字段"})
            continue

        for col in final_cols:
            summary, diffs = summarize_datetime_column(df, col, target_file)
            summary_rows.append(summary)

            for d in diffs:
                diff_rows.append({
                    "文件名": target_file,
                    "字段名": col,
                    **d
                })

    summary_df = pd.DataFrame(summary_rows)
    diff_df = pd.DataFrame(diff_rows)
    missing_df = pd.DataFrame(missing_info)

    # 写 TXT
    with open(OUTPUT_TXT, "w", encoding="utf-8-sig") as f:
        f.write("=== 时间字段颗粒度检查结果 ===\n\n")
        if not summary_df.empty:
            for _, row in summary_df.iterrows():
                f.write(f"文件：{row['文件名']}\n")
                f.write(f"字段：{row['字段名']}\n")
                f.write(f"总行数：{row['总行数']}\n")
                f.write(f"非空数：{row['非空数']}\n")
                f.write(f"可解析时间数：{row['可解析时间数']}\n")
                f.write(f"可解析比例：{row['可解析比例']}\n")
                f.write(f"最小时间：{row['最小时间']}\n")
                f.write(f"最大时间：{row['最大时间']}\n")
                f.write(f"判定颗粒度：{row['判定颗粒度']}\n")
                f.write(f"唯一日期数：{row['唯一日期数']}\n")
                f.write(f"唯一小时数：{row['唯一小时数']}\n")
                f.write(f"唯一分钟数：{row['唯一分钟数']}\n")
                f.write(f"最常见相邻时间差：{row['最常见相邻时间差']}\n")
                f.write("-" * 80 + "\n")

        if not missing_df.empty:
            f.write("\n=== 未找到/异常信息 ===\n")
            for _, row in missing_df.iterrows():
                f.write(f"{row['文件名']} -> {row['问题']}\n")

    # 写 Excel
    with pd.ExcelWriter(OUTPUT_XLSX, engine="openpyxl") as writer:
        summary_df.to_excel(writer, index=False, sheet_name="颗粒度汇总")
        if not diff_df.empty:
            diff_df.to_excel(writer, index=False, sheet_name="时间差明细")
        if not missing_df.empty:
            missing_df.to_excel(writer, index=False, sheet_name="异常信息")

    print("检查完成。")
    print(f"结果文件：{OUTPUT_XLSX}")
    print(f"结果文本：{OUTPUT_TXT}")


if __name__ == "__main__":
    main()