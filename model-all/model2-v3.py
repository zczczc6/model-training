# -*- coding: utf-8 -*-
from pathlib import Path
import pandas as pd
import numpy as np

# ========= 路径 =========
DATA_DIR = Path(r"C:\Users\张超\Desktop\服务外包\数据集及类型")

INPUT_FILE = DATA_DIR / "学生_学期主表_最终聚类结果.xlsx"
OUTPUT_FILE = DATA_DIR / "学生_学期主表_最终聚类结果_规范化.xlsx"
OUTPUT_STATS = DATA_DIR / "学生_学期主表_cluster_subtype统计.xlsx"


def build_cluster_subtype(change_reason, behavior_tag):
    """
    根据核心修正原因 + 行为标签，生成规范化子类标签
    """
    change_reason = str(change_reason).strip() if pd.notna(change_reason) else "无核心修正"
    behavior_tag = str(behavior_tag).strip() if pd.notna(behavior_tag) else "无显著行为标签"

    # 核心修正
    if change_reason == "无核心修正":
        core = "主类保持"
    elif change_reason == "综合测评较低":
        core = "综合测评较低型"
    elif change_reason == "综合测评较高":
        core = "综合测评较高型"
    elif change_reason == "轻度缺勤风险":
        core = "轻度缺勤风险型"
    elif change_reason == "中高缺勤风险":
        core = "中高缺勤风险型"
    else:
        core = "其他修正型"

    # 行为修正（只附加上网风格）
    if behavior_tag in ["高上网活跃", "低上网活跃"]:
        return f"{core}-{behavior_tag}"
    else:
        return core


def build_cluster_final_name(cluster_main, cluster_subtype):
    return f"主类{cluster_main}-{cluster_subtype}"


def main():
    print("开始进行 cluster_subtype / cluster_final_name 规范化...")

    if not INPUT_FILE.exists():
        raise FileNotFoundError(f"找不到输入文件：{INPUT_FILE}")

    df = pd.read_excel(INPUT_FILE, engine="openpyxl")
    print(f"输入文件行数：{len(df)}")
    print(f"输入文件列数：{len(df.columns)}")

    # ========= 基础检查 =========
    need_cols = ["cluster_main", "cluster_final", "cluster_changed", "change_reason", "behavior_tag"]
    for c in need_cols:
        if c not in df.columns:
            raise ValueError(f"缺少关键字段：{c}")

    # ========= 生成规范化子类 =========
    df["cluster_subtype"] = df.apply(
        lambda r: build_cluster_subtype(r["change_reason"], r["behavior_tag"]),
        axis=1
    )

    df["cluster_final_name"] = df.apply(
        lambda r: build_cluster_final_name(r["cluster_main"], r["cluster_subtype"]),
        axis=1
    )

    # ========= 统计 =========
    # 1. cluster_main -> cluster_subtype 分布
    subtype_stats = (
        df.groupby(["cluster_main", "cluster_subtype", "cluster_final_name"], as_index=False)
        .agg(
            样本量=("学号", "size"),
            变化人数=("cluster_changed", "sum")
        )
        .sort_values(by=["cluster_main", "样本量"], ascending=[True, False])
    )
    subtype_stats["变化比例"] = subtype_stats["变化人数"] / subtype_stats["样本量"]

    # 2. 每个主类总变化情况
    main_stats = (
        df.groupby("cluster_main", as_index=False)
        .agg(
            主类样本量=("学号", "size"),
            主类变化人数=("cluster_changed", "sum")
        )
    )
    main_stats["主类变化比例"] = main_stats["主类变化人数"] / main_stats["主类样本量"]

    # 合并主类总统计，便于查看
    subtype_stats = subtype_stats.merge(main_stats, on="cluster_main", how="left")

    # ========= 输出前预览 =========
    print("\n===== 规范化结果预览 =====")
    preview_cols = [
        "学号", "学年", "学期",
        "cluster_main", "cluster_final", "cluster_changed",
        "change_reason", "behavior_tag",
        "cluster_subtype", "cluster_final_name"
    ]
    preview_cols = [c for c in preview_cols if c in df.columns]
    print(df[preview_cols].head(10))

    print("\n===== cluster_subtype 统计（前20行） =====")
    print(subtype_stats.head(20))

    # ========= 输出 =========
    df.to_excel(OUTPUT_FILE, index=False)
    subtype_stats.to_excel(OUTPUT_STATS, index=False)

    print("\n===== 输出完成 =====")
    print(f"规范化结果：{OUTPUT_FILE}")
    print(f"子类统计：{OUTPUT_STATS}")


if __name__ == "__main__":
    main()