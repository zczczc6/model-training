# -*- coding: utf-8 -*-
from pathlib import Path
import pandas as pd
import numpy as np

# ========= 路径 =========
DATA_DIR = Path(r"C:\Users\张超\Desktop\服务外包\数据集及类型")

FILE_MASTER = DATA_DIR / "学生_学期主表_v1_质量清洗增强版.xlsx"
FILE_COURSE = DATA_DIR / "学生选课信息.xlsx"
FILE_HW = DATA_DIR / "学生作业提交记录.xlsx"
FILE_EXAM = DATA_DIR / "考试提交记录.xlsx"

OUTPUT_FILE = DATA_DIR / "学生_学期主表_v1_质量清洗增强版_补作业测验_v2.xlsx"


# ========= 通用工具 =========
def norm_text(x):
    if pd.isna(x):
        return None
    s = str(x).strip()
    return s if s != "" else None


def norm_id(x):
    x = norm_text(x)
    if x is None:
        return None
    return str(x).strip()


def norm_year(x):
    x = norm_text(x)
    if x is None:
        return None
    s = str(x).strip()
    s = s.replace("学年", "").replace("—", "-").replace("–", "-").replace("/", "-").replace(" ", "")
    return s


def norm_term(x):
    if pd.isna(x):
        return None
    try:
        f = float(x)
        if f == 1:
            return "1"
        if f == 2:
            return "2"
    except:
        pass

    s = str(x).strip()
    s = s.replace("第", "").replace("学期", "").replace(" ", "")
    if s in ["1", "1.0", "一", "秋", "上"]:
        return "1"
    if s in ["2", "2.0", "二", "春", "下"]:
        return "2"
    return None


def safe_div(a, b):
    if pd.isna(b) or b == 0:
        return 0.0
    return a / b


def read_excel_safe(path):
    if not path.exists():
        raise FileNotFoundError(f"文件不存在：{path}")
    return pd.read_excel(path, engine="openpyxl")


def self_check(master_before, feat_df, merge_keys, first_feature_col, feature_cols, step_name):
    print(f"\n================ 自查：{step_name} ================")

    if feat_df is None or feat_df.empty:
        print("特征表为空，跳过并表自查。")
        return

    merged_preview = master_before.merge(feat_df, on=merge_keys, how="left")

    if first_feature_col not in merged_preview.columns:
        print(f"字段 {first_feature_col} 不存在，跳过并表自查。")
        return

    matched = merged_preview[first_feature_col].notna().sum()

    print(f"主表行数：{len(master_before)}")
    print(f"特征表行数：{len(feat_df)}")
    print(f"成功匹配行数：{matched}")
    print(f"未匹配行数：{len(master_before) - matched}")

    for c in feature_cols[:8]:
        if c in merged_preview.columns:
            non_zero = (merged_preview[c].fillna(0) != 0).sum()
            print(f"{c} 非0比例：{non_zero}/{len(merged_preview)} = {non_zero/len(merged_preview):.2%}")

    show_cols = merge_keys + [c for c in feature_cols[:6] if c in merged_preview.columns]
    print("\n预览：")
    print(merged_preview[show_cols].head(5))


def load_master():
    df = read_excel_safe(FILE_MASTER)
    for c in ["学号", "学年", "学期"]:
        if c not in df.columns:
            raise ValueError(f"{FILE_MASTER.name} 缺少关键字段：{c}")

    df["学号"] = df["学号"].apply(norm_id)
    df["学年"] = df["学年"].apply(norm_year)
    df["学期"] = df["学期"].apply(norm_term)
    return df


# ========= 选课映射：课程名称优先，课程编号备选 =========
def build_course_mapping():
    df = read_excel_safe(FILE_COURSE)

    need_cols = ["学号", "课程编号", "开课学年", "开课学期"]
    for c in need_cols:
        if c not in df.columns:
            raise ValueError(f"{FILE_COURSE.name} 缺少字段：{c}")

    # 课程名称在你这张表里不一定有；如果没有就只保留编号映射
    use_cols = ["学号", "课程编号", "开课学年", "开课学期"]
    if "课程名称" in df.columns:
        use_cols.append("课程名称")

    df = df[use_cols].copy()
    df["学号"] = df["学号"].apply(norm_id)
    df["课程编号"] = df["课程编号"].apply(norm_text)
    if "课程名称" in df.columns:
        df["课程名称"] = df["课程名称"].apply(norm_text)
    df["学年"] = df["开课学年"].apply(norm_year)
    df["学期"] = df["开课学期"].apply(norm_term)

    df = df.dropna(subset=["学号", "学年", "学期"]).copy()

    # 名称映射
    if "课程名称" in df.columns:
        name_map = (
            df.dropna(subset=["课程名称"])
              .drop_duplicates(subset=["学号", "课程名称"], keep="first")
              [["学号", "课程名称", "学年", "学期"]]
              .copy()
        )
    else:
        name_map = pd.DataFrame(columns=["学号", "课程名称", "学年", "学期"])

    # 编号映射
    code_map = (
        df.dropna(subset=["课程编号"])
          .drop_duplicates(subset=["学号", "课程编号"], keep="first")
          [["学号", "课程编号", "学年", "学期"]]
          .copy()
    )

    print("\n===== 选课映射自查 =====")
    print(f"课程名称映射行数：{len(name_map)}")
    print(f"课程编号映射行数：{len(code_map)}")
    if not name_map.empty:
        print("\n课程名称映射预览：")
        print(name_map.head(5))
    print("\n课程编号映射预览：")
    print(code_map.head(5))

    return name_map, code_map


def map_to_term(df, name_map, code_map, table_name):
    """
    优先按 学号+课程名称 映射
    再按 学号+课程编号 映射
    """
    out = df.copy()

    # 先按课程名称
    if "课程名称" in out.columns and not name_map.empty:
        tmp1 = out.merge(
            name_map.rename(columns={"学年": "学年_name", "学期": "学期_name"}),
            on=["学号", "课程名称"],
            how="left"
        )
    else:
        tmp1 = out.copy()
        tmp1["学年_name"] = np.nan
        tmp1["学期_name"] = np.nan

    # 再按课程编号
    if "课程编号" in out.columns and not code_map.empty:
        tmp2 = tmp1.merge(
            code_map.rename(columns={"学年": "学年_code", "学期": "学期_code"}),
            on=["学号", "课程编号"],
            how="left"
        )
    else:
        tmp2 = tmp1.copy()
        tmp2["学年_code"] = np.nan
        tmp2["学期_code"] = np.nan

    # 优先名称，其次编号
    tmp2["学年"] = tmp2["学年_name"].combine_first(tmp2["学年_code"])
    tmp2["学期"] = tmp2["学期_name"].combine_first(tmp2["学期_code"])

    mapped_rows = tmp2["学年"].notna().sum()
    unmapped_rows = len(tmp2) - mapped_rows

    print(f"\n===== 映射自查：{table_name} =====")
    print(f"原始行数：{len(df)}")
    print(f"名称映射成功：{tmp2['学年_name'].notna().sum()}")
    print(f"编号映射成功：{tmp2['学年_code'].notna().sum()}")
    print(f"最终映射成功：{mapped_rows}")
    print(f"最终映射失败：{unmapped_rows}")

    return tmp2


def build_homework_features_by_mapping(name_map, code_map):
    df = read_excel_safe(FILE_HW)

    need_cols = ["学号", "分数", "3待批阅,4已批阅,0和1未做"]
    for c in need_cols:
        if c not in df.columns:
            raise ValueError(f"{FILE_HW.name} 缺少字段：{c}")

    use_cols = ["学号", "分数", "3待批阅,4已批阅,0和1未做"]
    if "课程编号" in df.columns:
        use_cols.append("课程编号")
    if "课程名称" in df.columns:
        use_cols.append("课程名称")
    if "作业标题" in df.columns:
        use_cols.append("作业标题")

    df = df[use_cols].copy()
    df["学号"] = df["学号"].apply(norm_id)
    if "课程编号" in df.columns:
        df["课程编号"] = df["课程编号"].apply(norm_text)
    if "课程名称" in df.columns:
        df["课程名称"] = df["课程名称"].apply(norm_text)
    df["分数"] = pd.to_numeric(df["分数"], errors="coerce")
    df["状态码"] = df["3待批阅,4已批阅,0和1未做"].apply(norm_text)

    mapped = map_to_term(df, name_map, code_map, "学生作业提交记录.xlsx")
    mapped = mapped.dropna(subset=["学号", "学年", "学期"]).copy()

    if mapped.empty:
        return pd.DataFrame(columns=[
            "学号", "学年", "学期",
            "作业记录数", "作业提交数", "已批阅作业数", "待批阅作业数",
            "作业平均分", "作业最高分", "作业提交率", "作业批阅率"
        ])

    mapped["已批阅标记"] = (mapped["状态码"] == "4").astype(int)
    mapped["待批阅标记"] = (mapped["状态码"] == "3").astype(int)
    mapped["提交标记"] = mapped["状态码"].isin(["3", "4"]).astype(int)

    feat = (
        mapped.groupby(["学号", "学年", "学期"], as_index=False)
        .agg(
            作业记录数=("状态码", "size"),
            作业提交数=("提交标记", "sum"),
            已批阅作业数=("已批阅标记", "sum"),
            待批阅作业数=("待批阅标记", "sum"),
            作业平均分=("分数", "mean"),
            作业最高分=("分数", "max"),
        )
    )
    feat["作业提交率"] = feat.apply(lambda r: safe_div(r["作业提交数"], r["作业记录数"]), axis=1)
    feat["作业批阅率"] = feat.apply(lambda r: safe_div(r["已批阅作业数"], r["作业记录数"]), axis=1)

    print("\n===== 聚合自查：学生作业提交记录.xlsx =====")
    print(f"聚合后特征行数：{len(feat)}")
    print(feat.head(5))

    return feat


def build_exam_features_by_mapping(name_map, code_map):
    df = read_excel_safe(FILE_EXAM)

    need_cols = ["学号", "分数", "3待批阅,4已批阅,0和1未做"]
    for c in need_cols:
        if c not in df.columns:
            raise ValueError(f"{FILE_EXAM.name} 缺少字段：{c}")

    use_cols = ["学号", "分数", "3待批阅,4已批阅,0和1未做"]
    if "课程编号" in df.columns:
        use_cols.append("课程编号")
    if "课程名称" in df.columns:
        use_cols.append("课程名称")
    if "测验标题" in df.columns:
        use_cols.append("测验标题")

    df = df[use_cols].copy()
    df["学号"] = df["学号"].apply(norm_id)
    if "课程编号" in df.columns:
        df["课程编号"] = df["课程编号"].apply(norm_text)
    if "课程名称" in df.columns:
        df["课程名称"] = df["课程名称"].apply(norm_text)
    df["分数"] = pd.to_numeric(df["分数"], errors="coerce")
    df["状态码"] = df["3待批阅,4已批阅,0和1未做"].apply(norm_text)

    mapped = map_to_term(df, name_map, code_map, "考试提交记录.xlsx")
    mapped = mapped.dropna(subset=["学号", "学年", "学期"]).copy()

    if mapped.empty:
        return pd.DataFrame(columns=[
            "学号", "学年", "学期",
            "测验记录数", "测验提交数", "已批阅测验数", "待批阅测验数",
            "测验平均分", "测验最高分", "测验提交率", "测验批阅率"
        ])

    mapped["已批阅标记"] = (mapped["状态码"] == "4").astype(int)
    mapped["待批阅标记"] = (mapped["状态码"] == "3").astype(int)
    mapped["提交标记"] = mapped["状态码"].isin(["3", "4"]).astype(int)

    feat = (
        mapped.groupby(["学号", "学年", "学期"], as_index=False)
        .agg(
            测验记录数=("状态码", "size"),
            测验提交数=("提交标记", "sum"),
            已批阅测验数=("已批阅标记", "sum"),
            待批阅测验数=("待批阅标记", "sum"),
            测验平均分=("分数", "mean"),
            测验最高分=("分数", "max"),
        )
    )
    feat["测验提交率"] = feat.apply(lambda r: safe_div(r["测验提交数"], r["测验记录数"]), axis=1)
    feat["测验批阅率"] = feat.apply(lambda r: safe_div(r["已批阅测验数"], r["测验记录数"]), axis=1)

    print("\n===== 聚合自查：考试提交记录.xlsx =====")
    print(f"聚合后特征行数：{len(feat)}")
    print(feat.head(5))

    return feat


def main():
    print("开始重写作业和测验的映射版合并（课程名称优先）...")

    master = load_master()
    print(f"当前主表行数：{len(master)}")
    print(f"当前主表列数：{len(master.columns)}")

    name_map, code_map = build_course_mapping()

    # 作业
    hw_feat = build_homework_features_by_mapping(name_map, code_map)
    hw_cols = [c for c in hw_feat.columns if c not in ["学号", "学年", "学期"]]

    if hw_cols:
        self_check(master, hw_feat, ["学号", "学年", "学期"], hw_cols[0], hw_cols, "学生作业提交记录（映射版v2）")

        old_hw_cols = [
            "作业记录数", "作业提交数", "已批阅作业数", "待批阅作业数",
            "作业平均分", "作业最高分", "作业提交率", "作业批阅率"
        ]
        for c in old_hw_cols:
            if c in master.columns:
                master = master.drop(columns=c)

        master = master.merge(hw_feat, on=["学号", "学年", "学期"], how="left")
        for c in hw_cols:
            if c in master.columns:
                master[c] = master[c].fillna(0)
    else:
        print("\n作业特征为空，跳过并表。")

    # 测验
    exam_feat = build_exam_features_by_mapping(name_map, code_map)
    exam_cols = [c for c in exam_feat.columns if c not in ["学号", "学年", "学期"]]

    if exam_cols:
        self_check(master, exam_feat, ["学号", "学年", "学期"], exam_cols[0], exam_cols, "考试提交记录（映射版v2）")

        old_exam_cols = [
            "测验记录数", "测验提交数", "已批阅测验数", "待批阅测验数",
            "测验平均分", "测验最高分", "测验提交率", "测验批阅率"
        ]
        for c in old_exam_cols:
            if c in master.columns:
                master = master.drop(columns=c)

        master = master.merge(exam_feat, on=["学号", "学年", "学期"], how="left")
        for c in exam_cols:
            if c in master.columns:
                master[c] = master[c].fillna(0)
    else:
        print("\n测验特征为空，跳过并表。")

    print("\n================ 最终自查 ================")
    print(f"输出主表行数：{len(master)}")
    print(f"输出主表列数：{len(master.columns)}")

    final_key_cols = [
        "作业记录数", "作业平均分", "作业提交率",
        "测验记录数", "测验平均分", "测验提交率"
    ]
    for c in final_key_cols:
        if c in master.columns:
            non_zero = (master[c].fillna(0) != 0).sum()
            print(f"{c} 非0比例：{non_zero}/{len(master)} = {non_zero/len(master):.2%}")

    preview_cols = [
        "学号", "学年", "学期",
        "作业记录数", "作业平均分", "作业提交率",
        "测验记录数", "测验平均分", "测验提交率"
    ]
    preview_cols = [c for c in preview_cols if c in master.columns]
    print("\n输出预览：")
    print(master[preview_cols].head(10))

    master.to_excel(OUTPUT_FILE, index=False)
    print(f"\n输出完成：{OUTPUT_FILE}")


if __name__ == "__main__":
    main()