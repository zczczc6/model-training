# -*- coding: utf-8 -*-
from pathlib import Path
import pandas as pd
import numpy as np

# ========= 路径 =========
DATA_DIR = Path(r"C:\Users\张超\Desktop\服务外包\数据集及类型")

FILE_MAIN = DATA_DIR / "学生_学期主表_高覆盖主聚类结果.xlsx"
FILE_LOW = DATA_DIR / "学生_学期主表_低覆盖修正表.xlsx"

OUTPUT_RESULT = DATA_DIR / "学生_学期主表_主聚类+二级画像修正版.xlsx"
OUTPUT_STATS = DATA_DIR / "学生_学期主表_二级标签统计.xlsx"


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


def build_refine_tag(row):
    tags = []

    # 上网：只在有记录时纳入
    if row["subtype_net"] not in ["无上网记录", "中上网活跃"]:
        tags.append(row["subtype_net"])

    # 综合测评：只在有记录时纳入
    if row["subtype_eval"] not in ["无综合测评", "综合测评中等"]:
        tags.append(row["subtype_eval"])

    # 考勤：只在有记录时纳入
    if row["subtype_attend"] not in ["无考勤记录", "考勤稳定"]:
        tags.append(row["subtype_attend"])

    if len(tags) == 0:
        return "无显著二级修正"

    return "；".join(tags)


def main():
    print("开始进行主聚类结果 + 低覆盖副表的二级画像修正...")

    if not FILE_MAIN.exists():
        raise FileNotFoundError(f"找不到文件：{FILE_MAIN}")
    if not FILE_LOW.exists():
        raise FileNotFoundError(f"找不到文件：{FILE_LOW}")

    main_df = pd.read_excel(FILE_MAIN, engine="openpyxl")
    low_df = pd.read_excel(FILE_LOW, engine="openpyxl")

    print(f"主聚类结果行数：{len(main_df)}")
    print(f"低覆盖副表行数：{len(low_df)}")

    # ========= 1. 基础键检查 =========
    key_cols = ["学号", "学年", "学期"]
    for c in key_cols:
        if c not in main_df.columns:
            raise ValueError(f"主聚类结果缺少关键字段：{c}")
        if c not in low_df.columns:
            raise ValueError(f"低覆盖副表缺少关键字段：{c}")

    if "cluster_main" not in main_df.columns:
        raise ValueError("主聚类结果缺少 cluster_main 字段。")

    # ========= 2. 合并 =========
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

    # presence 列补 0
    for c in ["是否有上网记录", "是否有综合测评"]:
        if c in df.columns:
            df[c] = df[c].fillna(0)

    # ========= 4. 计算分位点（只在有记录样本中算） =========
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

    print("\n===== 二级标签阈值 =====")
    print(f"上网累计时长分位点：q33={net_q1:.4f}, q67={net_q2:.4f}")
    print(f"综合测评总成绩分位点：q33={eval_q1:.4f}, q67={eval_q2:.4f}")

    # ========= 5. 生成二级标签 =========
    df["subtype_net"] = df.apply(lambda r: make_net_tag(r, net_q1, net_q2), axis=1)
    df["subtype_eval"] = df.apply(lambda r: make_eval_tag(r, eval_q1, eval_q2), axis=1)
    df["subtype_attend"] = df.apply(make_attend_tag, axis=1)

    df["refine_tag"] = df.apply(build_refine_tag, axis=1)

    # ========= 6. 生成统计表 =========
    stats_rows = []

    # 每个主簇里的二级标签分布
    for cluster_id in sorted(df["cluster_main"].unique()):
        sub = df[df["cluster_main"] == cluster_id].copy()

        row = {
            "cluster_main": cluster_id,
            "样本量": len(sub),
            "subtype_net_无上网记录": (sub["subtype_net"] == "无上网记录").sum(),
            "subtype_net_低上网活跃": (sub["subtype_net"] == "低上网活跃").sum(),
            "subtype_net_中上网活跃": (sub["subtype_net"] == "中上网活跃").sum(),
            "subtype_net_高上网活跃": (sub["subtype_net"] == "高上网活跃").sum(),

            "subtype_eval_无综合测评": (sub["subtype_eval"] == "无综合测评").sum(),
            "subtype_eval_综合测评较低": (sub["subtype_eval"] == "综合测评较低").sum(),
            "subtype_eval_综合测评中等": (sub["subtype_eval"] == "综合测评中等").sum(),
            "subtype_eval_综合测评较高": (sub["subtype_eval"] == "综合测评较高").sum(),

            "subtype_attend_无考勤记录": (sub["subtype_attend"] == "无考勤记录").sum(),
            "subtype_attend_考勤稳定": (sub["subtype_attend"] == "考勤稳定").sum(),
            "subtype_attend_轻度缺勤风险": (sub["subtype_attend"] == "轻度缺勤风险").sum(),
            "subtype_attend_中高缺勤风险": (sub["subtype_attend"] == "中高缺勤风险").sum(),

            "有显著二级修正人数": (sub["refine_tag"] != "无显著二级修正").sum(),
        }
        stats_rows.append(row)

    stats_df = pd.DataFrame(stats_rows)

    # ========= 7. 输出前预览 =========
    print("\n===== 修正后预览 =====")
    preview_cols = [
        "学号", "学年", "学期", "cluster_main",
        "subtype_net", "subtype_eval", "subtype_attend", "refine_tag"
    ]
    preview_cols = [c for c in preview_cols if c in df.columns]
    print(df[preview_cols].head(10))

    print("\n===== 每簇显著修正人数 =====")
    print(stats_df[["cluster_main", "样本量", "有显著二级修正人数"]])

    # ========= 8. 输出 =========
    df.to_excel(OUTPUT_RESULT, index=False)
    stats_df.to_excel(OUTPUT_STATS, index=False)

    print("\n===== 输出完成 =====")
    print(f"主聚类+二级画像修正版：{OUTPUT_RESULT}")
    print(f"二级标签统计表：{OUTPUT_STATS}")


if __name__ == "__main__":
    main()