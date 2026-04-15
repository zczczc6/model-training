# -*- coding: utf-8 -*-
from pathlib import Path
import pandas as pd
import numpy as np

from kmodes.kprototypes import KPrototypes

# =========================
# 路径配置
# =========================
BASE_DIR = Path(r"C:\Users\张超\Desktop\原始输出数据")

# 高覆盖主聚类输入
FILE_HIGH_TRAIN = BASE_DIR / "高覆盖正式建模版_KPrototypes训练输入.xlsx"
FILE_HIGH_SOURCE = BASE_DIR / "学生_学期主表_高覆盖正式建模版.xlsx"
FILE_CAT_TXT = BASE_DIR / "高覆盖正式建模版_categorical_columns.txt"

# 旧低覆盖字段（上网 / 综合测评 / 考勤）
FILE_LOW_OLD = BASE_DIR / "学生_学期主表_低覆盖修正表.xlsx"

# 新低覆盖字段（图书馆 / 门禁）
FILE_LOW_NEW = BASE_DIR / "低覆盖修正规则版_规则输入表.xlsx"

# 输出
OUT_K_SEARCH = BASE_DIR / "主聚类_k选择结果.xlsx"
OUT_RESULT = BASE_DIR / "学生_学期主表_主聚类+子类最终结果.xlsx"
OUT_MAIN_STATS = BASE_DIR / "主类统计.xlsx"
OUT_SUB_STATS = BASE_DIR / "主类_子类统计.xlsx"
OUT_CROSS = BASE_DIR / "主类_子类交叉统计.xlsx"


# =========================
# 参数配置
# =========================
CANDIDATE_K = [4, 5, 6]
RANDOM_STATE = 42
N_INIT = 3
MAX_ITER = 50
VERBOSE = 1

# 你当前主类命名建议
CLUSTER_NAME_MAP_6 = {
    0: "早期低负荷过渡型",
    1: "高投入高压力风险型",
    2: "高负荷优绩活跃型",
    3: "常规学习稳定型",
    4: "课程驱动稳态型",
    5: "高学业参与分化型",
}


# =========================
# 工具函数
# =========================
def read_categorical_indices(txt_path: Path):
    text = txt_path.read_text(encoding="utf-8-sig")
    lines = [x.strip() for x in text.splitlines() if x.strip()]

    names = []
    indices = []
    mode = None

    for line in lines:
        if line.startswith("categorical_columns_names"):
            mode = "names"
            continue
        elif line.startswith("categorical_columns_indices"):
            mode = "indices"
            continue

        if mode == "names":
            names.append(line)
        elif mode == "indices":
            indices = [int(x) for x in line.split(",") if x.strip() != ""]

    return names, indices


def to_num(s):
    return pd.to_numeric(s, errors="coerce")


def safe_read_excel(path):
    df = pd.read_excel(path, engine="openpyxl")
    df.columns = [str(c).strip() for c in df.columns]
    return df


def build_cluster_main_name(cluster_id, best_k):
    if best_k == 6:
        return CLUSTER_NAME_MAP_6.get(cluster_id, f"主类{cluster_id}")
    return f"主类{cluster_id}"


# =========================
# 旧低覆盖规则：上网 / 综合测评 / 考勤
# =========================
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
        v = row.get("综合测评总分", np.nan)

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


# =========================
# 新低覆盖规则：图书馆 / 门禁
# =========================
def make_library_tag(row):
    if row.get("规则_是否有图书馆记录", 0) == 0:
        return "无图书馆记录"

    late_tag = row.get("规则_图书馆晚间活跃等级", None)
    active_tag = row.get("规则_图书馆活跃强度", None)

    if late_tag == "高晚间活跃":
        return "晚间自习活跃"
    elif active_tag == "高活跃":
        return "图书馆高活跃"
    elif active_tag == "低活跃":
        return "图书馆低活跃"
    else:
        return "图书馆一般活跃"


def make_gate_tag(row):
    if row.get("规则_是否有门禁记录", 0) == 0:
        return "无门禁记录"

    dawn_tag = row.get("规则_凌晨门禁等级", None)
    night_tag = row.get("规则_晚间门禁等级", None)

    if dawn_tag == "高凌晨门禁":
        return "凌晨出入偏高"
    elif night_tag == "高晚间门禁":
        return "晚间出入偏高"
    else:
        return "门禁一般"


def make_behavior_tag(net_tag, library_tag, gate_tag):
    """
    行为补充标签：
    优先使用更能体现特殊行为模式的标签
    """
    if gate_tag in ["凌晨出入偏高", "晚间出入偏高"]:
        return gate_tag
    if library_tag in ["晚间自习活跃", "图书馆高活跃", "图书馆低活跃"]:
        return library_tag
    if net_tag in ["高上网活跃", "低上网活跃"]:
        return net_tag
    return "无显著行为标签"


def make_cluster_subtype(row):
    """
    主类下子类规则：
    优先级：
    1. 中高缺勤风险
    2. 轻度缺勤风险
    3. 凌晨门禁偏高 / 晚间出入偏高
    4. 综合测评较低 / 较高
    5. 晚间自习活跃 / 图书馆高活跃 / 图书馆低活跃
    6. 高上网活跃 / 低上网活跃
    7. 默认：主类保持
    """
    attend_tag = row.get("subtype_attend", "无考勤记录")
    gate_tag = row.get("subtype_gate", "无门禁记录")
    eval_tag = row.get("subtype_eval", "无综合测评")
    library_tag = row.get("subtype_library", "无图书馆记录")
    net_tag = row.get("subtype_net", "无上网记录")

    if attend_tag == "中高缺勤风险":
        return "中高缺勤风险型"
    elif attend_tag == "轻度缺勤风险":
        return "轻度缺勤风险型"
    elif gate_tag == "凌晨出入偏高":
        return "凌晨出入异常型"
    elif gate_tag == "晚间出入偏高":
        return "晚间出入波动型"
    elif eval_tag == "综合测评较低":
        return "综合测评较低型"
    elif eval_tag == "综合测评较高":
        return "综合测评较高型"
    elif library_tag == "晚间自习活跃":
        return "晚间自习活跃型"
    elif library_tag == "图书馆高活跃":
        return "图书馆高活跃型"
    elif library_tag == "图书馆低活跃":
        return "图书馆低活跃型"
    elif net_tag == "高上网活跃":
        return "高上网活跃型"
    elif net_tag == "低上网活跃":
        return "低上网活跃型"
    else:
        return "主类保持"


def build_cluster_final_name(row):
    main_name = row.get("cluster_main_name", f"主类{row.get('cluster_main', '')}")
    subtype = row.get("cluster_subtype", "主类保持")
    return f"{main_name}-{subtype}"


# =========================
# 主流程
# =========================
def main():
    print("开始执行：主聚类 + 旧低覆盖规则 + 新低覆盖规则 + 子类生成")

    if not FILE_HIGH_TRAIN.exists():
        raise FileNotFoundError(f"找不到文件：{FILE_HIGH_TRAIN}")
    if not FILE_HIGH_SOURCE.exists():
        raise FileNotFoundError(f"找不到文件：{FILE_HIGH_SOURCE}")
    if not FILE_CAT_TXT.exists():
        raise FileNotFoundError(f"找不到文件：{FILE_CAT_TXT}")

    train_df = pd.read_excel(FILE_HIGH_TRAIN, engine="openpyxl")
    train_df.columns = [str(c).strip() for c in train_df.columns]

    source_df = pd.read_excel(FILE_HIGH_SOURCE, engine="openpyxl")
    source_df.columns = [str(c).strip() for c in source_df.columns]

    cat_names, categorical_idx = read_categorical_indices(FILE_CAT_TXT)

    X = train_df.astype(object).values

    print(f"训练表行数：{len(train_df)}")
    print(f"训练表列数：{len(train_df.columns)}")
    print(f"类别字段数：{len(categorical_idx)}")

    # =========================
    # 1. 主聚类：尝试不同 k
    # =========================
    results = []

    for k in CANDIDATE_K:
        print(f"\n===== 训练 k={k} =====")
        model = KPrototypes(
            n_clusters=k,
            init="Cao",
            n_init=N_INIT,
            max_iter=MAX_ITER,
            verbose=VERBOSE,
            random_state=RANDOM_STATE,
            n_jobs=1,
        )
        clusters = model.fit_predict(X, categorical=categorical_idx)

        results.append({
            "k": k,
            "cost": float(model.cost_),
            "clusters": clusters
        })

        print(f"k={k}, cost={model.cost_}")

    k_df = pd.DataFrame([{"k": r["k"], "cost": r["cost"]} for r in results])
    k_df.to_excel(OUT_K_SEARCH, index=False)

    best = min(results, key=lambda x: x["cost"])
    best_k = best["k"]
    best_clusters = best["clusters"]

    print(f"\n最佳 k = {best_k}")

    # 回写主表
    if len(source_df) != len(train_df):
        raise ValueError(f"源主表行数({len(source_df)})与训练表行数({len(train_df)})不一致。")

    df = source_df.copy()
    df["cluster_main"] = best_clusters
    df["cluster_main_name"] = df["cluster_main"].apply(lambda x: build_cluster_main_name(x, best_k))

    # =========================
    # 2. 合并旧低覆盖字段
    # =========================
    key_cols = [c for c in ["学号", "学年", "学期"] if c in df.columns]

    if FILE_LOW_OLD.exists():
        low_old = safe_read_excel(FILE_LOW_OLD)
        use_old_cols = [
            "学号", "学年", "学期",
            "上网记录条数", "学期上网累计时长", "学期上网平均时长", "是否有上网记录",
            "综合测评总成绩", "综合测评总分", "班级排名", "专业排名", "是否有综合测评",
            "总考勤记录数", "正常次数", "缺勤次数_考勤", "代签次数_考勤",
            "迟到次数_考勤", "请假次数_考勤", "早退次数_考勤",
            "考勤出勤率", "考勤缺勤率"
        ]
        use_old_cols = [c for c in use_old_cols if c in low_old.columns]
        df = df.merge(low_old[use_old_cols], on=key_cols, how="left")
        print("已合并旧低覆盖字段。")
    else:
        print("未找到旧低覆盖文件，跳过旧低覆盖规则。")

    # =========================
    # 3. 合并新低覆盖规则字段
    # =========================
    if FILE_LOW_NEW.exists():
        low_new = safe_read_excel(FILE_LOW_NEW)
        use_new_cols = [c for c in low_new.columns if c in key_cols or c.startswith("图书馆_") or c.startswith("门禁_") or c.startswith("规则_")]
        df = df.merge(low_new[use_new_cols], on=key_cols, how="left")
        print("已合并新低覆盖规则字段。")
    else:
        print("未找到新低覆盖规则文件，跳过新低覆盖规则。")

    print(f"合并低覆盖字段后行数：{len(df)}，列数：{len(df.columns)}")

    # =========================
    # 4. 数值转换
    # =========================
    numeric_like_cols = [
        "上网记录条数", "学期上网累计时长", "学期上网平均时长", "是否有上网记录",
        "综合测评总成绩", "综合测评总分", "班级排名", "专业排名", "是否有综合测评",
        "总考勤记录数", "正常次数", "缺勤次数_考勤", "代签次数_考勤",
        "迟到次数_考勤", "请假次数_考勤", "早退次数_考勤",
        "考勤出勤率", "考勤缺勤率",
        "图书馆_总刷卡次数", "图书馆_活跃天数", "图书馆_周末刷卡次数",
        "图书馆_晚间刷卡次数", "图书馆_白天刷卡次数",
        "图书馆_最早刷卡小时", "图书馆_最晚刷卡小时", "图书馆_闸机编号去重数",
        "门禁_总刷卡次数", "门禁_活跃天数", "门禁_周末刷卡次数",
        "门禁_凌晨刷卡次数", "门禁_晚间刷卡次数", "门禁_白天刷卡次数",
        "门禁_最早刷卡小时", "门禁_最晚刷卡小时", "门禁_地点去重数",
        "规则_是否有图书馆记录", "规则_是否有门禁记录"
    ]
    numeric_like_cols = [c for c in numeric_like_cols if c in df.columns]

    for c in numeric_like_cols:
        df[c] = pd.to_numeric(df[c], errors="coerce")

    for c in ["是否有上网记录", "是否有综合测评", "规则_是否有图书馆记录", "规则_是否有门禁记录"]:
        if c in df.columns:
            df[c] = df[c].fillna(0)

    # =========================
    # 5. 生成旧低覆盖标签
    # =========================
    if "是否有上网记录" in df.columns and "学期上网累计时长" in df.columns:
        net_valid = df[df["是否有上网记录"] == 1]["学期上网累计时长"].dropna()
        if len(net_valid) > 0:
            net_q1 = net_valid.quantile(0.33)
            net_q2 = net_valid.quantile(0.67)
        else:
            net_q1, net_q2 = 0, 0
        df["subtype_net"] = df.apply(lambda r: make_net_tag(r, net_q1, net_q2), axis=1)
    else:
        df["subtype_net"] = "无上网记录"

    if "是否有综合测评" in df.columns and ("综合测评总成绩" in df.columns or "综合测评总分" in df.columns):
        eval_col = "综合测评总成绩" if "综合测评总成绩" in df.columns else "综合测评总分"
        eval_valid = df[df["是否有综合测评"] == 1][eval_col].dropna()
        if len(eval_valid) > 0:
            eval_q1 = eval_valid.quantile(0.33)
            eval_q2 = eval_valid.quantile(0.67)
        else:
            eval_q1, eval_q2 = 0, 0
        df["subtype_eval"] = df.apply(lambda r: make_eval_tag(r, eval_q1, eval_q2), axis=1)
    else:
        df["subtype_eval"] = "无综合测评"

    if "总考勤记录数" in df.columns and "考勤缺勤率" in df.columns:
        df["subtype_attend"] = df.apply(make_attend_tag, axis=1)
    else:
        df["subtype_attend"] = "无考勤记录"

    # =========================
    # 6. 生成新低覆盖标签
    # =========================
    if "规则_是否有图书馆记录" in df.columns:
        df["subtype_library"] = df.apply(make_library_tag, axis=1)
    else:
        df["subtype_library"] = "无图书馆记录"

    if "规则_是否有门禁记录" in df.columns:
        df["subtype_gate"] = df.apply(make_gate_tag, axis=1)
    else:
        df["subtype_gate"] = "无门禁记录"

    # =========================
    # 7. 生成子类和最终名称
    # =========================
    df["behavior_tag"] = df.apply(
        lambda r: make_behavior_tag(
            r.get("subtype_net", "无上网记录"),
            r.get("subtype_library", "无图书馆记录"),
            r.get("subtype_gate", "无门禁记录")
        ),
        axis=1
    )

    df["cluster_subtype"] = df.apply(make_cluster_subtype, axis=1)
    df["cluster_final_name"] = df.apply(build_cluster_final_name, axis=1)

    # =========================
    # 8. 统计输出
    # =========================
    main_stats = (
        df.groupby(["cluster_main", "cluster_main_name"], as_index=False)
        .agg(样本量=("学号", "size"))
        .sort_values("cluster_main")
    )

    sub_stats = (
        df.groupby(["cluster_main", "cluster_main_name", "cluster_subtype", "cluster_final_name"], as_index=False)
        .agg(样本量=("学号", "size"))
        .sort_values(["cluster_main", "样本量"], ascending=[True, False])
    )

    cross_stats = (
        df.groupby(
            ["cluster_main_name", "subtype_attend", "subtype_eval", "subtype_net", "subtype_library", "subtype_gate", "cluster_subtype"],
            as_index=False
        )
        .agg(样本量=("学号", "size"))
        .sort_values(["cluster_main_name", "样本量"], ascending=[True, False])
    )

    # =========================
    # 9. 导出
    # =========================
    df.to_excel(OUT_RESULT, index=False)
    main_stats.to_excel(OUT_MAIN_STATS, index=False)
    sub_stats.to_excel(OUT_SUB_STATS, index=False)
    cross_stats.to_excel(OUT_CROSS, index=False)

    print("\n输出完成：")
    print(f"主聚类+子类最终结果：{OUT_RESULT}")
    print(f"k选择结果：{OUT_K_SEARCH}")
    print(f"主类统计：{OUT_MAIN_STATS}")
    print(f"主类_子类统计：{OUT_SUB_STATS}")
    print(f"主类_子类交叉统计：{OUT_CROSS}")


if __name__ == "__main__":
    main()