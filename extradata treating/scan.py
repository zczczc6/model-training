# -*- coding: utf-8 -*-
from pathlib import Path
from collections import defaultdict
import pandas as pd
import traceback

BASE_DIR = Path(r"C:\Users\张超\Desktop\服务外包\数据集及类型")
OUT_TXT = BASE_DIR / "所有Excel列名汇总_重新扫描.txt"
OUT_XLSX = BASE_DIR / "Excel文件与表头明细_重新扫描.xlsx"

USED_TABLE_KEYWORDS = [
    "学生选课信息",
    "学生基本信息",
    "学生成绩",
    "跑步打卡",
    "上网统计",
    "本科生综合测评",
    "考勤汇总",
]

EXCEL_SUFFIXES = {".xlsx", ".xls", ".xlsm"}


def is_temp_office_file(path: Path) -> bool:
    return path.name.startswith("~$")


def normalize_text(x) -> str:
    if pd.isna(x):
        return ""
    return str(x).strip()


def try_read_header(file_path: Path, sheet_name):
    df0 = pd.read_excel(
        file_path,
        sheet_name=sheet_name,
        nrows=0,
        dtype=object
    )
    cols = [normalize_text(c) for c in df0.columns]
    cols = [c for c in cols if c != ""]
    return cols


def mark_used_or_unused(file_name: str) -> str:
    for kw in USED_TABLE_KEYWORDS:
        if kw in file_name:
            return "已使用"
    return "未使用/待分析"


def main():
    if not BASE_DIR.exists():
        print(f"目录不存在：{BASE_DIR}")
        return

    excel_files = sorted(
        [
            p for p in BASE_DIR.iterdir()
            if p.is_file()
            and p.suffix.lower() in EXCEL_SUFFIXES
            and not is_temp_office_file(p)
        ]
    )

    if not excel_files:
        print("未找到 Excel 文件。")
        return

    detail_rows = []
    col_sources = defaultdict(list)
    error_rows = []

    for file_path in excel_files:
        file_name = file_path.name
        used_flag = mark_used_or_unused(file_name)

        try:
            excel_obj = pd.ExcelFile(file_path)
            sheet_names = excel_obj.sheet_names

            for sheet_name in sheet_names:
                try:
                    cols = try_read_header(file_path, sheet_name)

                    detail_rows.append({
                        "文件名": file_name,
                        "是否已使用": used_flag,
                        "Sheet名": sheet_name,
                        "列数": len(cols),
                        "列名列表": "、".join(cols)
                    })

                    for col in cols:
                        col_sources[col].append(f"{file_name} | {sheet_name}")

                except Exception as e_sheet:
                    error_rows.append({
                        "文件名": file_name,
                        "Sheet名": sheet_name,
                        "错误信息": str(e_sheet)
                    })

        except Exception as e_file:
            error_rows.append({
                "文件名": file_name,
                "Sheet名": "",
                "错误信息": str(e_file)
            })

    detail_df = pd.DataFrame(detail_rows)

    summary_rows = []
    for col_name, sources in sorted(col_sources.items(), key=lambda x: x[0]):
        summary_rows.append({
            "列名": col_name,
            "出现次数": len(sources),
            "来源文件Sheet": "；".join(sources)
        })
    summary_df = pd.DataFrame(summary_rows)

    error_df = pd.DataFrame(error_rows)

    with open(OUT_TXT, "w", encoding="utf-8-sig") as f:
        f.write("=== 所有Excel列名汇总（重新扫描）===\n\n")
        for _, row in summary_df.iterrows():
            f.write(f"{row['列名']}（{row['来源文件Sheet']}）\n")

    with pd.ExcelWriter(OUT_XLSX, engine="openpyxl") as writer:
        detail_df.to_excel(writer, index=False, sheet_name="文件与表头明细")
        summary_df.to_excel(writer, index=False, sheet_name="列名汇总")
        if not error_df.empty:
            error_df.to_excel(writer, index=False, sheet_name="读取失败记录")

    print("扫描完成。")
    print(f"共发现 Excel 文件数：{len(excel_files)}")
    print(f"表头明细输出：{OUT_XLSX}")
    print(f"列名汇总输出：{OUT_TXT}")

    file_status_rows = []
    for file_path in excel_files:
        file_status_rows.append({
            "文件名": file_path.name,
            "状态": mark_used_or_unused(file_path.name)
        })
    file_status_df = pd.DataFrame(file_status_rows)

    status_xlsx = BASE_DIR / "Excel文件使用状态_重新扫描.xlsx"
    file_status_df.to_excel(status_xlsx, index=False)

    print(f"文件使用状态输出：{status_xlsx}")


if __name__ == "__main__":
    try:
        main()
    except Exception:
        print("脚本运行失败，错误如下：")
        traceback.print_exc()