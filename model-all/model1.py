# -*- coding: utf-8 -*-
from pathlib import Path
import pandas as pd
import numpy as np

# 需要先安装：
# d:\anaconda\python.exe -m pip install kmodes
from kmodes.kprototypes import KPrototypes
from sklearn.preprocessing import StandardScaler

# ========= 路径 =========
DATA_DIR = Path(r"C:\Users\张超\Desktop\服务外包\数据集及类型")

INPUT_FILE = DATA_DIR / "学生_学期主表_高覆盖质量清洗版.xlsx"
OUTPUT_RESULT = DATA_DIR / "学生_学期主表_高覆盖主聚类结果.xlsx"
OUTPUT_STATS = DATA_DIR / "学生_学期主表_高覆盖簇统计.xlsx"
OUTPUT_INFO = DATA_DIR / "学生_学期主表_高覆盖主聚类说明.txt"


def main():
    print("开始进行高覆盖主表第一轮主聚类...")

    if not INPUT_FILE.exists():
        raise FileNotFoundError(f"找不到输入文件：{INPUT_FILE}")

    df = pd.read_excel(INPUT_FILE, engine="openpyxl")
    print(f"输入数据行数：{len(df)}")
    print(f"输入数据列数：{len(df.columns)}")

    # =========================
    # 1. 列配置
    # =========================
    id_cols = ["学号"]

    # 类别列：第一轮主聚类主体结构
    cat_cols = [
        "性别",
        "学院",
        "专业",
        "学年",
        "学期",
    ]

    # 数值列：只用高覆盖主表中的核心字段
    num_cols = [
        "选课门数",
        "重修课程数_按学期",
        "成绩记录数",
        "平均课程成绩_建模版",
        "总学分_建模版",
        "挂科门数_建模版",
        "平均每门课学分_建模版",
        "挂科率_建模版",
        "学习活跃度粗指标_建模版",
        "学业风险粗指标_建模版",
        "跑步打卡记录数_建模版",
        "跑步打卡天数_建模版",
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
    # 2. 构造训练数据
    # =========================
    train_cols = cat_cols + num_cols
    model_df = df[train_cols].copy()

    # 类别列：转字符串并填未知
    for c in cat_cols:
        model_df[c] = model_df[c].fillna("未知").astype(str).str.strip()
        model_df[c] = model_df[c].replace({
            "": "未知",
            "nan": "未知",
            "None": "未知",
        })

    # 数值列：转 float 并填 0
    for c in num_cols:
        model_df[c] = pd.to_numeric(model_df[c], errors="coerce").fillna(0.0)

    # 标准化数值列
    scaler = StandardScaler()
    model_df[num_cols] = scaler.fit_transform(model_df[num_cols])

    # KPrototypes 输入 object 数组
    X = model_df.to_numpy(dtype=object)

    # 前面的 cat_cols 对应类别列索引
    categorical_idx = list(range(len(cat_cols)))

    print("\n===== 训练矩阵自查 =====")
    print(f"训练列数：{len(train_cols)}")
    print(f"类别列数量：{len(cat_cols)}")
    print(f"数值列数量：{len(num_cols)}")
    print(f"categorical_idx = {categorical_idx}")
    print(f"训练矩阵缺失总数：{model_df.isna().sum().sum()}")

    # =========================
    # 3. 尝试多个 k
    # =========================
    candidate_k = [4, 5, 6]
    results = []

    print("\n===== 开始尝试不同 k =====")
    for k in candidate_k:
        print(f"\n--- 训练 k = {k} ---")

        # 注意：
        # 这里不能再用 n_jobs=-1，因为你的系统路径有中文，会触发 joblib 并行编码报错
        # 而且 init='Cao' 时本身就是确定性初始化，库也会把 n_init 视作 1
        model = KPrototypes(
            n_clusters=k,
            init="Cao",
            n_init=1,
            max_iter=50,
            verbose=1,
            random_state=42,
            n_jobs=1,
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
    # 4. 写回主表
    # =========================
    result_df = df.copy()
    result_df["cluster_main"] = best_clusters

    cluster_counts = (
        result_df["cluster_main"]
        .value_counts()
        .sort_index()
        .reset_index()
    )
    cluster_counts.columns = ["cluster_main", "样本量"]

    print("\n===== 每簇样本量 =====")
    print(cluster_counts)

    # =========================
    # 5. 生成簇统计摘要
    # =========================
    stats_rows = []

    for cluster_id in sorted(result_df["cluster_main"].unique()):
        sub = result_df[result_df["cluster_main"] == cluster_id].copy()

        row = {
            "cluster_main": cluster_id,
            "样本量": len(sub),
        }

        # 类别列众数
        for c in cat_cols:
            mode_vals = sub[c].mode(dropna=True)
            row[f"{c}_众数"] = mode_vals.iloc[0] if len(mode_vals) > 0 else None

        # 数值列均值（这里用原始表中的建模版字段，不用标准化后的）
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
        f.write("高覆盖主表第一轮主聚类说明\n")
        f.write("=" * 60 + "\n")
        f.write(f"输入文件：{INPUT_FILE}\n")
        f.write(f"输出结果：{OUTPUT_RESULT}\n")
        f.write(f"输出统计：{OUTPUT_STATS}\n\n")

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
    print(f"主聚类结果：{OUTPUT_RESULT}")
    print(f"簇统计表：{OUTPUT_STATS}")
    print(f"说明文件：{OUTPUT_INFO}")


if __name__ == "__main__":
    main()