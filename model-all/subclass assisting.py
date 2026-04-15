# -*- coding: utf-8 -*-
"""
功能：
把当前主聚类+子类结果表中的命名统一校正为正式展示口径：
1. 校正 cluster_main_name
2. 校正 cluster_subtype
3. 重建 cluster_final_name
4. 输出命名校正版结果表
5. 输出命名映射检查表

输入：
C:\Users\张超\Desktop\原始输出数据\学生_学期主表_主聚类+子类最终结果.xlsx

输出：
1. 学生_学期主表_主聚类+子类最终结果_命名校正版.xlsx
2. 命名校正规则检查表.xlsx
"""

from pathlib import Path
import pandas as pd
import numpy as np

# =========================
# 路径配置
# =========================
BASE_DIR = Path(r"C:\Users\张超\Desktop\原始输出数据")

INPUT_PATH = BASE_DIR / "学生_学期主表_主聚类+子类最终结果.xlsx"
OUT_PATH = BASE_DIR / "学生_学期主表_主聚类+子类最终结果_命名校正版.xlsx"
OUT_CHECK = BASE_DIR / "命名校正规则检查表.xlsx"

# =========================
# 主类正式命名
# 若你的 cluster_main 编号和含义后续确认有变化，只改这里
# =========================
CLUSTER_MAIN_NAME_MAP = {
    0: "早期低负荷过渡型",
    1: "高投入高压力风险型",
    2: "高负荷优绩活跃型",
    3: "常规学习稳定型",
    4: "课程驱动稳态型",
    5: "高学业参与分化型（高参与但结果差异明显）",
}

# =========================
# 子类正式保留口径
# =========================
FORMAL_SUBTYPE_MAP = {
    "主类保持": "主类保持型",
    "主类保持型": "主类保持型",

    "综合测评较高": "综合测评较高型",
    "综合测评较高型": "综合测评较高型",

    "综合测评较低": "综合测评较低型",
    "综合测评较低型": "综合测评较低型",

    "高上网活跃": "高上网活跃型",
    "高上网活跃型": "高上网活跃型",

    "低上网活跃": "低上网活跃型",
    "低上网活跃型": "低上网活跃型",

    "图书馆高活跃": "图书馆高活跃型",
    "图书馆高活跃型": "图书馆高活跃型",

    "图书馆低活跃": "图书馆低活跃型",
    "图书馆低活跃型": "图书馆低活跃型",

    "晚间自习活跃": "晚间自习活跃型",
    "晚间自习活跃型": "晚间自习活跃型",

    "轻度缺勤风险": "轻度缺勤风险型",
    "轻度缺勤风险型": "轻度缺勤风险型",

    "中高缺勤风险": "中高缺勤风险型",
    "中高缺勤风险型": "中高缺勤风险型",

    "凌晨出入异常": "凌晨出入异常型",
    "凌晨出入异常型": "凌晨出入异常型",

    "晚间出入波动": "晚间出入波动型",
    "晚间出入波动型": "晚间出入波动型",
}

# 这些只作为数据状态，不作为正式展示子类
NON_FORMAL_SUBTYPE_VALUES = {
    "无上网记录",
    "无综合测评",
    "无考勤记录",
    "无图书馆记录",
    "无门禁记录",
    "无显著行为标签",
    "图书馆一般活跃",
    "门禁一般",
}


def norm_col(c):
    return str(c).strip().replace("\n", "").replace("\r", "")


def clean_text(x):
    if pd.isna(x):
        return ""
    return str(x).strip()


def safe_read_excel(path):
    df = pd.read_excel(path, engine="openpyxl")
    df.columns = [norm_col(c) for c in df.columns]
    return df


def fix_main_name(cluster_main, old_name=""):
    try:
        cid = int(cluster_main)
    except Exception:
        return clean_text(old_name) if clean_text(old_name) else f"主类{cluster_main}"

    return CLUSTER_MAIN_NAME_MAP.get(cid, clean_text(old_name) if clean_text(old_name) else f"主类{cid}")


def extract_subtype_candidate(row):
    """
    优先顺序：
    1. 现有 cluster_subtype
    2. change_reason
    3. behavior_tag
    4. subtype_eval / subtype_attend / subtype_net / subtype_library / subtype_gate
    """
    candidates = [
        clean_text(row.get("cluster_subtype", "")),
        clean_text(row.get("change_reason", "")),
        clean_text(row.get("behavior_tag", "")),
        clean_text(row.get("subtype_eval", "")),
        clean_text(row.get("subtype_attend", "")),
        clean_text(row.get("subtype_net", "")),
        clean_text(row.get("subtype_library", "")),
        clean_text(row.get("subtype_gate", "")),
    ]

    for v in candidates:
        if not v:
            continue

        # 去掉类似“xxx-高上网活跃”这种拼接残留，优先提最后一段
        if "-" in v:
            parts = [p.strip() for p in v.split("-") if p.strip()]
            if parts:
                # 从后往前找更像真正标签的一段
                for p in reversed(parts):
                    if p in FORMAL_SUBTYPE_MAP or p in NON_FORMAL_SUBTYPE_VALUES:
                        return p

        if v in FORMAL_SUBTYPE_MAP or v in NON_FORMAL_SUBTYPE_VALUES:
            return v

        # 对“xxx型”做一次去尾尝试
        if v.endswith("型"):
            base = v[:-1]
            if base in FORMAL_SUBTYPE_MAP:
                return base

    return "主类保持"


def fix_subtype(row):
    raw = extract_subtype_candidate(row)

    # 正式展示标签
    if raw in FORMAL_SUBTYPE_MAP:
        return FORMAL_SUBTYPE_MAP[raw]

    # 非正式/缺失类，统一并回“主类保持型”
    if raw in NON_FORMAL_SUBTYPE_VALUES:
        return "主类保持型"

    # 兜底：若包含关键词，则归到正式标签
    if "综合测评较高" in raw:
        return "综合测评较高型"
    if "综合测评较低" in raw:
        return "综合测评较低型"
    if "高上网活跃" in raw:
        return "高上网活跃型"
    if "低上网活跃" in raw:
        return "低上网活跃型"
    if "图书馆高活跃" in raw:
        return "图书馆高活跃型"
    if "图书馆低活跃" in raw:
        return "图书馆低活跃型"
    if "晚间自习活跃" in raw:
        return "晚间自习活跃型"
    if "轻度缺勤风险" in raw:
        return "轻度缺勤风险型"
    if "中高缺勤风险" in raw:
        return "中高缺勤风险型"
    if "凌晨出入异常" in raw:
        return "凌晨出入异常型"
    if "晚间出入波动" in raw:
        return "晚间出入波动型"

    return "主类保持型"


def build_final_name(main_name, subtype):
    return f"{main_name}-{subtype}"


def main():
    if not INPUT_PATH.exists():
        raise FileNotFoundError(f"找不到文件：{INPUT_PATH}")

    df = safe_read_excel(INPUT_PATH)

    # 保证相关列存在
    for c in [
        "cluster_main", "cluster_main_name", "cluster_subtype", "cluster_final_name",
        "change_reason", "behavior_tag", "subtype_eval", "subtype_attend",
        "subtype_net", "subtype_library", "subtype_gate"
    ]:
        if c not in df.columns:
            df[c] = np.nan

    # 备份旧列
    df["cluster_main_name_old"] = df["cluster_main_name"]
    df["cluster_subtype_old"] = df["cluster_subtype"]
    df["cluster_final_name_old"] = df["cluster_final_name"]

    # 校正主类名
    df["cluster_main_name"] = df.apply(
        lambda r: fix_main_name(r.get("cluster_main", np.nan), r.get("cluster_main_name_old", "")),
        axis=1
    )

    # 校正子类名
    df["cluster_subtype"] = df.apply(fix_subtype, axis=1)

    # 重建最终名称
    df["cluster_final_name"] = df.apply(
        lambda r: build_final_name(
            clean_text(r.get("cluster_main_name", "")),
            clean_text(r.get("cluster_subtype", ""))
        ),
        axis=1
    )

    # 生成检查表
    check_rows = []
    for _, r in df.iterrows():
        check_rows.append({
            "cluster_main": r.get("cluster_main", np.nan),
            "cluster_main_name_old": r.get("cluster_main_name_old", ""),
            "cluster_main_name_new": r.get("cluster_main_name", ""),
            "cluster_subtype_old": r.get("cluster_subtype_old", ""),
            "cluster_subtype_new": r.get("cluster_subtype", ""),
            "cluster_final_name_old": r.get("cluster_final_name_old", ""),
            "cluster_final_name_new": r.get("cluster_final_name", ""),
            "change_reason": r.get("change_reason", ""),
            "behavior_tag": r.get("behavior_tag", ""),
            "subtype_eval": r.get("subtype_eval", ""),
            "subtype_attend": r.get("subtype_attend", ""),
            "subtype_net": r.get("subtype_net", ""),
            "subtype_library": r.get("subtype_library", ""),
            "subtype_gate": r.get("subtype_gate", ""),
        })

    check_df = pd.DataFrame(check_rows)

    # 统计汇总
    main_stats = (
        df.groupby(["cluster_main", "cluster_main_name"], as_index=False)
        .agg(样本量=("cluster_main", "size"))
        .sort_values(["cluster_main"])
    )

    subtype_stats = (
        df.groupby(["cluster_main_name", "cluster_subtype", "cluster_final_name"], as_index=False)
        .agg(样本量=("cluster_main", "size"))
        .sort_values(["cluster_main_name", "样本量"], ascending=[True, False])
    )

    rename_compare = (
        check_df.groupby(
            [
                "cluster_main_name_old", "cluster_main_name_new",
                "cluster_subtype_old", "cluster_subtype_new",
                "cluster_final_name_old", "cluster_final_name_new"
            ],
            as_index=False
        )
        .size()
        .rename(columns={"size": "人数"})
        .sort_values("人数", ascending=False)
    )

    # 导出
    df.to_excel(OUT_PATH, index=False)

    with pd.ExcelWriter(OUT_CHECK, engine="openpyxl") as writer:
        check_df.to_excel(writer, index=False, sheet_name="逐行命名校正检查")
        rename_compare.to_excel(writer, index=False, sheet_name="命名前后对比汇总")
        main_stats.to_excel(writer, index=False, sheet_name="主类统计")
        subtype_stats.to_excel(writer, index=False, sheet_name="子类统计")

    print("命名校正完成。")
    print(f"命名校正版结果表：{OUT_PATH}")
    print(f"命名校正规则检查表：{OUT_CHECK}")


if __name__ == "__main__":
    main()