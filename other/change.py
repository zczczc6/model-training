# -*- coding: utf-8 -*-
from pathlib import Path
import pandas as pd
import numpy as np
from sklearn.preprocessing import StandardScaler

# ========= 路径 =========
DATA_DIR = Path(r"C:\Users\张超\Desktop\服务外包\数据集及类型")

INPUT_FILE = DATA_DIR / "学生_学期主表_v1_质量清洗版.xlsx"
OUTPUT_XLSX = DATA_DIR / "学生_学期主表_v1_kprototypes训练版.xlsx"
OUTPUT_CSV = DATA_DIR / "学生_学期主表_v1_kprototypes训练版.csv"
OUTPUT_INFO = DATA_DIR / "学生_学期主表_v1_kprototypes训练配置.txt"


def main():
    print("开始导出 k-prototypes 训练版...")

    if not INPUT_FILE.exists():
        raise FileNotFoundError(f"找不到输入文件：{INPUT_FILE}")

    df = pd.read_excel(INPUT_FILE, engine="openpyxl")
    print(f"输入主表行数：{len(df)}")
    print(f"输入主表列数：{len(df.columns)}")

    # =========================
    # 1. 定义列
    # =========================
    # 仅用于回查，不进模型
    id_cols = ["学号"]

    # 类别列
    cat_cols = [
        "性别",
        "学院",
        "专业",
        "学年",
        "学期",
    ]

    # 数值列（第一版）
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

    # 只保留实际存在的列
    id_cols = [c for c in id_cols if c in df.columns]
    cat_cols = [c for c in cat_cols if c in df.columns]
    num_cols = [c for c in num_cols if c in df.columns]

    print("\n===== 实际使用列 =====")
    print("回查列：", id_cols)
    print("类别列：", cat_cols)
    print("数值列：", num_cols)

    # 至少要有类别列和数值列
    if len(cat_cols) == 0:
        raise ValueError("没有找到类别列，无法导出训练版。")
    if len(num_cols) == 0:
        raise ValueError("没有找到数值列，无法导出训练版。")

    # =========================
    # 2. 复制并筛列
    # =========================
    use_cols = id_cols + cat_cols + num_cols
    model_df = df[use_cols].copy()

    # =========================
    # 3. 处理类别列
    # =========================
    for c in cat_cols:
        model_df[c] = model_df[c].fillna("未知").astype(str).str.strip()
        model_df[c] = model_df[c].replace({
            "": "未知",
            "nan": "未知",
            "None": "未知",
        })

    # =========================
    # 4. 处理数值列
    # =========================
    for c in num_cols:
        model_df[c] = pd.to_numeric(model_df[c], errors="coerce").fillna(0)

    print("\n===== 数值列基础统计（标准化前） =====")
    for c in num_cols[:10]:
        print(
            f"{c}: 最小值={model_df[c].min():.4f}, "
            f"最大值={model_df[c].max():.4f}, "
            f"均值={model_df[c].mean():.4f}"
        )

    # =========================
    # 5. 数值列标准化
    # =========================
    scaler = StandardScaler()
    model_df[num_cols] = scaler.fit_transform(model_df[num_cols])

    print("\n===== 数值列基础统计（标准化后） =====")
    for c in num_cols[:10]:
        print(
            f"{c}: 最小值={model_df[c].min():.4f}, "
            f"最大值={model_df[c].max():.4f}, "
            f"均值={model_df[c].mean():.4f}"
        )

    # =========================
    # 6. 构造真正训练输入列顺序
    # =========================
    # 注意：训练时不把 学号 喂进去
    train_cols = cat_cols + num_cols
    train_df = model_df[id_cols + train_cols].copy()

    # categorical 索引：相对于 train_cols 而言
    categorical_idx = list(range(len(cat_cols)))

    # =========================
    # 7. 自查
    # =========================
    print("\n===== 训练版自查 =====")
    print(f"训练版行数：{len(train_df)}")
    print(f"训练版列数（含学号）：{len(train_df.columns)}")
    print(f"实际训练列数（不含学号）：{len(train_cols)}")
    print(f"类别列数量：{len(cat_cols)}")
    print(f"数值列数量：{len(num_cols)}")
    print(f"categorical_idx：{categorical_idx}")

    # 检查是否还有缺失
    missing_total = train_df[train_cols].isna().sum().sum()
    print(f"训练列总缺失数：{missing_total}")

    # 检查类别列是否为空字符串
    empty_cat = 0
    for c in cat_cols:
        empty_cat += (train_df[c].astype(str).str.strip() == "").sum()
    print(f"类别列空字符串总数：{empty_cat}")

    print("\n===== 训练版预览 =====")
    print(train_df.head(10))

    # =========================
    # 8. 输出
    # =========================
    train_df.to_excel(OUTPUT_XLSX, index=False)
    train_df.to_csv(OUTPUT_CSV, index=False, encoding="utf-8-sig")

    # 输出配置说明
    with open(OUTPUT_INFO, "w", encoding="utf-8") as f:
        f.write("k-prototypes 训练配置\n")
        f.write("=" * 60 + "\n")
        f.write(f"输入文件：{INPUT_FILE}\n")
        f.write(f"输出 Excel：{OUTPUT_XLSX}\n")
        f.write(f"输出 CSV：{OUTPUT_CSV}\n\n")

        f.write("回查列（不参与训练）：\n")
        for c in id_cols:
            f.write(f"- {c}\n")

        f.write("\n类别列（categorical columns）：\n")
        for i, c in enumerate(cat_cols):
            f.write(f"- {c}  (训练列索引 {i})\n")

        f.write("\n数值列（numeric columns）：\n")
        for i, c in enumerate(num_cols, start=len(cat_cols)):
            f.write(f"- {c}  (训练列索引 {i})\n")

        f.write("\n训练用列顺序（不含学号）：\n")
        for i, c in enumerate(train_cols):
            f.write(f"{i}: {c}\n")

        f.write(f"\ncategorical_idx = {categorical_idx}\n")

    print("\n===== 输出完成 =====")
    print(f"Excel：{OUTPUT_XLSX}")
    print(f"CSV：{OUTPUT_CSV}")
    print(f"配置说明：{OUTPUT_INFO}")


if __name__ == "__main__":
    main()