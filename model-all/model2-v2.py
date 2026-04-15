# -*- coding: utf-8 -*-
from pathlib import Path
import pandas as pd
import numpy as np

# ========= 路径 =========
DATA_DIR = Path(r"C:\Users\张超\Desktop\服务外包\数据集及类型")

FILE_MAIN = DATA_DIR / "学生_学期主表_高覆盖主聚类结果.xlsx"
FILE_LOW = DATA_DIR / "学生_学期主表_低覆盖修正表.xlsx"

OUTPUT_RESULT = DATA_DIR / "学生_学期主表_最终聚类结果.xlsx"
OUTPUT_TRANSITION = DATA_DIR / "学生_学期主表_聚类转移统计.xlsx"
OUTPUT_CLUSTER_FINAL_STATS = DATA_DIR / "学生_学期主表_最终聚类统计.xlsx"


# ========= 标签函数 =========
def make_net_tag(row, q1, q2):
    if row.get("是否有上网记录", 0) == 0:
        return "无上网记录"

    v = row.get("学期上网累计时长", np.nan)
    if pd.isna(v):
        return "无上网记录"

    if v <= q1:
        return "低上网活跃"
    elif v <= q2:
        return "中上网活跃"
    else:
        return "高上网活跃"


def make_eval_tag(row, q1, q2):
    if row.get("是否有综合测评", 0) == 0:
        return "无综合测评"

    v = row.get("综合测评总成绩", np.nan)
    if pd.isna(v):
        return "无综合测评"

    if v <= q1:
        return "综合测评较低"
    elif v <= q2:
        return "综合测评中等"
    else:
        return "综合测评较高"


def make_attend_tag(row):
    total = row.get("总考勤记录数", np.nan)
    rate = row.get("考勤缺勤率", np.nan)

    if pd.isna(total) or total == 0:
        return "无考勤记录"

    if pd.isna(rate):
        return "无考勤记录"

    if rate <= 0.05:
        return "考勤稳定"
    elif rate <= 0.15:
        return "轻度缺勤风险"
    else:
        return "中高缺勤风险"


def make_behavior_tag(net_tag):
    if net_tag in ["高上网活跃", "低上网活跃"]:
        return net_tag
    return "无显著行为标签"


def make_cluster_final(cluster_main, eval_tag, attend_tag):
    """
    最终类修正规则：
    1. 中高缺勤风险
    2. 轻度缺勤风险
    3. 综合测评较低
    4. 综合测评较高
    5. 否则保持主聚类不变
    """
    cluster_main = str(cluster_main)

    if attend_tag == "中高缺勤风险":
        return f"{cluster_main}_ATTEND_HIGH", "中高缺勤风险"
    elif attend_tag == "轻度缺勤风险":
        return f"{cluster_main}_ATTEND_MID", "轻度缺勤风险"
    elif eval_tag == "综合测评较低":
        return f"{cluster_main}_EVAL_LOW", "综合测评较低"
    elif eval_tag == "综合测评较高":
        return f"{cluster_main}_EVAL_HIGH", "综合测评较高"
    else:
        return cluster_main, "无核心修正"


def main():
    print("开始生成最终聚类结果...")

    if not FILE_MAIN.exists():
        raise FileNotFoundError(f"找不到文件：{FILE_MAIN}")
    if not FILE_LOW.exists():
        raise FileNotFoundError(f"找不到文件：{FILE_LOW}")

    main_df = pd.read_excel(FILE_MAIN, engine="openpyxl")
    low_df = pd.read_excel(FILE_LOW, engine="openpyxl")

    print(f"主聚类结果行数：{len(main_df)}")
    print(f"低覆盖副表行数：{len(low_df)}")

    # ========= 1. 基础检查 =========
    key_cols = ["学号", "学年", "学期"]
    for c in key_cols:
        if c not in main_df.columns:
            raise ValueError(f"主聚类结果缺少关键字段：{c}")
        if c not in low_df.columns:
            raise ValueError(f"低覆盖副表缺少关键字段：{c}")

    if "cluster_main" not in main_df.columns:
        raise ValueError("主聚类结果缺少 cluster_main 字段。")

    # ========= 2. 合并低覆盖副表 =========
    use_low_cols = [
        "学号", "学年", "学期",
        "上网记录条数", "学期上网累计时长", "学期上网平均时长", "是否有上网记录",
        "综合测评总成绩", "综合测评总分", "班级排名", "专业排名", "是否有综合测评",
        "总考勤记录数", "正常次数", "缺勤次数_考勤", "代签次数_考勤",
        "迟到次数_考勤", "请假次数_考勤", "早退次数_考勤",
        "考勤出勤率", "考勤缺勤率"
    ]
    use_low_cols = [c for c in use_low_cols if c in low_df.columns]

    df = main_df.merge(low_df[use_low_cols], on=key_cols, how="left")

    print("\n===== 合并后自查 =====")
    print(f"合并后行数：{len(df)}")
    print(f"合并后列数：{len(df.columns)}")

    # ========= 3. 数值列处理 =========
    num_cols = [
        "上网记录条数", "学期上网累计时长", "学期上网平均时长", "是否有上网记录",
        "综合测评总成绩", "综合测评总分", "班级排名", "专业排名", "是否有综合测评",
        "总考勤记录数", "正常次数", "缺勤次数_考勤", "代签次数_考勤",
        "迟到次数_考勤", "请假次数_考勤", "早退次数_考勤",
        "考勤出勤率", "考勤缺勤率"
    ]
    num_cols = [c for c in num_cols if c in df.columns]
    for c in num_cols:
        df[c] = pd.to_numeric(df[c], errors="coerce")

    for c in ["是否有上网记录", "是否有综合测评"]:
        if c in df.columns:
            df[c] = df[c].fillna(0)

    # ========= 4. 计算分位点 =========
    net_valid = df[df.get("是否有上网记录", 0) == 1]["学期上网累计时长"].dropna()
    eval_valid = df[df.get("是否有综合测评", 0) == 1]["综合测评总成绩"].dropna()

    if len(net_valid) > 0:
        net_q1 = net_valid.quantile(0.33)
        net_q2 = net_valid.quantile(0.67)
    else:
        net_q1, net_q2 = 0, 0

    if len(eval_valid) > 0:
        eval_q1 = eval_valid.quantile(0.33)
        eval_q2 = eval_valid.quantile(0.67)
    else:
        eval_q1, eval_q2 = 0, 0

    print("\n===== 标签阈值 =====")
    print(f"上网累计时长分位点：q33={net_q1:.4f}, q67={net_q2:.4f}")
    print(f"综合测评总成绩分位点：q33={eval_q1:.4f}, q67={eval_q2:.4f}")

    # ========= 5. 生成二级标签 =========
    df["subtype_net"] = df.apply(lambda r: make_net_tag(r, net_q1, net_q2), axis=1)
    df["subtype_eval"] = df.apply(lambda r: make_eval_tag(r, eval_q1, eval_q2), axis=1)
    df["subtype_attend"] = df.apply(make_attend_tag, axis=1)

    # 行为标签：只保留上网作为补充风格
    df["behavior_tag"] = df["subtype_net"].apply(make_behavior_tag)

    # ========= 6. 生成最终聚类结果 =========
    final_result = df.apply(
        lambda r: make_cluster_final(
            r["cluster_main"],
            r["subtype_eval"],
            r["subtype_attend"]
        ),
        axis=1
    )

    df["cluster_final"] = final_result.apply(lambda x: x[0])
    df["change_reason"] = final_result.apply(lambda x: x[1])

    # 是否发生变化
    df["cluster_main_str"] = df["cluster_main"].astype(str)
    df["cluster_changed"] = (df["cluster_final"] != df["cluster_main_str"]).astype(int)

    # ========= 7. 统计变化量 =========
    total_changed = int(df["cluster_changed"].sum())
    total_ratio = total_changed / len(df)

    print("\n===== 变化量统计 =====")
    print(f"总变化人数：{total_changed}")
    print(f"总变化比例：{total_ratio:.2%}")

    # 每个主簇变化人数
    cluster_change_stats = (
        df.groupby("cluster_main", as_index=False)
        .agg(
            样本量=("学号", "size"),
            变化人数=("cluster_changed", "sum")
        )
    )
    cluster_change_stats["变化比例"] = cluster_change_stats["变化人数"] / cluster_change_stats["样本量"]

    print("\n===== 每个主簇变化情况 =====")
    print(cluster_change_stats)

    # 主类 -> 最终类 转移表
    transition_df = (
        df.groupby(["cluster_main_str", "cluster_final"], as_index=False)
        .size()
        .rename(columns={"size": "人数"})
        .sort_values(by=["cluster_main_str", "人数"], ascending=[True, False])
    )

    print("\n===== 主类到最终类转移表（前20行） =====")
    print(transition_df.head(20))

    # 最终类统计
    final_stats_df = (
        df.groupby("cluster_final", as_index=False)
        .agg(
            样本量=("学号", "size")
        )
        .sort_values(by="样本量", ascending=False)
    )

    # 各最终类的类别众数和部分均值
    add_rows = []
    cat_cols = ["性别", "学院", "专业", "学年", "学期"]
    num_cols_summary = [
        "选课门数",
        "成绩记录数",
        "平均课程成绩_建模版",
        "总学分_建模版",
        "挂科门数_建模版",
        "跑步打卡记录数_建模版",
        "学期上网累计时长",
        "综合测评总成绩",
        "考勤缺勤率",
    ]
    num_cols_summary = [c for c in num_cols_summary if c in df.columns]

    for final_cluster in final_stats_df["cluster_final"]:
        sub = df[df["cluster_final"] == final_cluster].copy()
        row = {"cluster_final": final_cluster}

        for c in cat_cols:
            if c in sub.columns:
                mode_vals = sub[c].mode(dropna=True)
                row[f"{c}_众数"] = mode_vals.iloc[0] if len(mode_vals) > 0 else None

        for c in num_cols_summary:
            row[f"{c}_均值"] = pd.to_numeric(sub[c], errors="coerce").mean()

        add_rows.append(row)

    final_profile_df = pd.DataFrame(add_rows)
    final_stats_df = final_stats_df.merge(final_profile_df, on="cluster_final", how="left")

    # ========= 8. 输出预览 =========
    print("\n===== 最终结果预览 =====")
    preview_cols = [
        "学号", "学年", "学期",
        "cluster_main", "cluster_final", "cluster_changed",
        "change_reason", "behavior_tag"
    ]
    preview_cols = [c for c in preview_cols if c in df.columns]
    print(df[preview_cols].head(10))

    # ========= 9. 输出 =========
    # 去掉中间辅助列再保存
    if "cluster_main_str" in df.columns:
        df = df.drop(columns=["cluster_main_str"])

    df.to_excel(OUTPUT_RESULT, index=False)
    transition_df.to_excel(OUTPUT_TRANSITION, index=False)
    final_stats_df.to_excel(OUTPUT_CLUSTER_FINAL_STATS, index=False)

    print("\n===== 输出完成 =====")
    print(f"最终聚类结果：{OUTPUT_RESULT}")
    print(f"聚类转移统计：{OUTPUT_TRANSITION}")
    print(f"最终聚类统计：{OUTPUT_CLUSTER_FINAL_STATS}")


if __name__ == "__main__":
    main()