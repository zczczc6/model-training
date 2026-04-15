# -*- coding: utf-8 -*-
from pathlib import Path
import pandas as pd
import numpy as np

# 需要先安装：
# pip install kmodes
from kmodes.kprototypes import KPrototypes


# ========= 路径 =========
DATA_DIR = Path(r"C:\Users\张超\Desktop\服务外包\数据集及类型")

INPUT_FILE = DATA_DIR / "学生_学期主表_v1_kprototypes训练版.xlsx"
OUTPUT_RESULT = DATA_DIR / "学生_学期主表_v1_kprototypes聚类结果.xlsx"
OUTPUT_STATS = DATA_DIR / "学生_学期主表_v1_kprototypes簇统计.xlsx"
OUTPUT_INFO = DATA_DIR / "学生_学期主表_v1_kprototypes运行说明.txt"


def main():
    print("开始进行 k-prototypes 聚类训练...")

    if not INPUT_FILE.exists():
        raise FileNotFoundError(f"找不到输入文件：{INPUT_FILE}")

    df = pd.read_excel(INPUT_FILE, engine="openpyxl")
    print(f"输入数据行数：{len(df)}")
    print(f"输入数据列数：{len(df.columns)}")

    # =========================
    # 1. 明确列
    # =========================
    id_cols = ["学号"]

    cat_cols = [
        "性别",
        "学院",
        "专业",
        "学年",
        "学期",
    ]

    num_cols = [
        "选课门数",
        "重修课程数_按学期",
        "上网记录条数",
        "学期上网累计时长",
        "综合测评总成绩_建模版",
        "成绩记录数",
        "平均课程成绩_建模版",
        "总学分",
        "挂科门数",
        "是否有上网记录",
        "是否有综合测评",
        "是否有成绩记录",
        "平均每门课学分",
        "挂科率",
        "重修率",
        "学习活跃度粗指标",
        "学业风险粗指标",
    ]

    # 只保留实际存在列
    id_cols = [c for c in id_cols if c in df.columns]
    cat_cols = [c for c in cat_cols if c in df.columns]
    num_cols = [c for c in num_cols if c in df.columns]

    if len(cat_cols) == 0:
        raise ValueError("未找到类别列。")
    if len(num_cols) == 0:
        raise ValueError("未找到数值列。")

    print("\n===== 列配置 =====")
    print("回查列：", id_cols)
    print("类别列：", cat_cols)
    print("数值列：", num_cols)

    # =========================
    # 2. 构造训练矩阵
    # =========================
    train_cols = cat_cols + num_cols
    model_df = df[train_cols].copy()

    # 类别列：确保全是字符串
    for c in cat_cols:
        model_df[c] = model_df[c].fillna("未知").astype(str)

    # 数值列：确保全是 float
    for c in num_cols:
        model_df[c] = pd.to_numeric(model_df[c], errors="coerce").fillna(0.0)

    # KPrototypes 常用 object 矩阵输入
    X = model_df.to_numpy(dtype=object)

    # 类别列索引：排在最前面
    categorical_idx = list(range(len(cat_cols)))

    # 再检查一遍
    missing_total = model_df.isna().sum().sum()
    print(f"\n训练矩阵总缺失数：{missing_total}")
    print(f"categorical_idx = {categorical_idx}")

    # =========================
    # 3. 尝试多个 k
    # =========================
    candidate_k = [4, 5, 6]
    results = []

    print("\n===== 开始尝试不同 k =====")
    for k in candidate_k:
        print(f"\n--- 训练 k = {k} ---")

        model = KPrototypes(
            n_clusters=k,
            init="Cao",      # README 里有示例与说明
            n_init=5,
            max_iter=50,
            verbose=1,
            random_state=42,
        )

        clusters = model.fit_predict(X, categorical=categorical_idx)

        cost = model.cost_
        print(f"k = {k} 的 cost = {cost}")

        results.append({
            "k": k,
            "model": model,
            "clusters": clusters,
            "cost": cost,
        })

    # 选 cost 最小
    best = min(results, key=lambda x: x["cost"])
    best_k = best["k"]
    best_model = best["model"]
    best_clusters = best["clusters"]
    best_cost = best["cost"]

    print("\n===== 最优结果 =====")
    print(f"最佳 k = {best_k}")
    print(f"最佳 cost = {best_cost}")

    # =========================
    # 4. 写回聚类结果
    # =========================
    result_df = df.copy()
    result_df["cluster"] = best_clusters

    # 每簇样本量
    cluster_counts = (
        result_df["cluster"]
        .value_counts()
        .sort_index()
        .reset_index()
    )
    cluster_counts.columns = ["cluster", "样本量"]

    print("\n===== 每簇样本量 =====")
    print(cluster_counts)

    # =========================
    # 5. 做簇统计摘要
    # =========================
    stats_rows = []

    for cluster_id in sorted(result_df["cluster"].unique()):
        sub = result_df[result_df["cluster"] == cluster_id].copy()

        row = {
            "cluster": cluster_id,
            "样本量": len(sub),
        }

        # 类别列取众数
        for c in cat_cols:
            if c in sub.columns:
                mode_vals = sub[c].mode(dropna=True)
                row[f"{c}_众数"] = mode_vals.iloc[0] if len(mode_vals) > 0 else None

        # 数值列取均值
        for c in num_cols:
            if c in sub.columns:
                row[f"{c}_均值"] = pd.to_numeric(sub[c], errors="coerce").mean()

        stats_rows.append(row)

    stats_df = pd.DataFrame(stats_rows)

    # =========================
    # 6. 输出
    # =========================
    result_df.to_excel(OUTPUT_RESULT, index=False)
    stats_df.to_excel(OUTPUT_STATS, index=False)

    with open(OUTPUT_INFO, "w", encoding="utf-8") as f:
        f.write("k-prototypes 聚类运行说明\n")
        f.write("=" * 60 + "\n")
        f.write(f"输入文件：{INPUT_FILE}\n")
        f.write(f"结果文件：{OUTPUT_RESULT}\n")
        f.write(f"统计文件：{OUTPUT_STATS}\n\n")

        f.write("类别列：\n")
        for i, c in enumerate(cat_cols):
            f.write(f"- {c} (训练列索引 {i})\n")

        f.write("\n数值列：\n")
        for i, c in enumerate(num_cols, start=len(cat_cols)):
            f.write(f"- {c} (训练列索引 {i})\n")

        f.write(f"\ncategorical_idx = {categorical_idx}\n\n")

        f.write("尝试的 k 值与 cost：\n")
        for r in results:
            f.write(f"- k={r['k']}, cost={r['cost']}\n")

        f.write(f"\n最终选择：k={best_k}, cost={best_cost}\n")

    print("\n===== 输出完成 =====")
    print(f"聚类结果：{OUTPUT_RESULT}")
    print(f"簇统计：{OUTPUT_STATS}")
    print(f"运行说明：{OUTPUT_INFO}")


if __name__ == "__main__":
    main()