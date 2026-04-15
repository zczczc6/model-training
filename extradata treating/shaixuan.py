# -*- coding: utf-8 -*-
"""
功能：
1. 从高覆盖主表最终版中筛出正式主聚类字段
2. 从低覆盖修正表最终版中筛出修正规则字段
3. 输出筛选后的两张表
4. 输出字段清单

输出：
- 学生_学期主表_高覆盖正式建模版.xlsx
- 高覆盖正式建模字段清单.xlsx
- 学生_学期主表_低覆盖修正规则版.xlsx
- 低覆盖修正规则字段清单.xlsx
"""

from pathlib import Path
import pandas as pd


# =========================
# 路径配置
# =========================
BASE_DIR = Path(r"C:\Users\张超\Desktop\原始输出数据")

HIGH_INPUT = BASE_DIR / "学生_学期主表_高覆盖质量清洗版_最终版.xlsx"
LOW_INPUT = BASE_DIR / "学生_学期主表_低覆盖修正表_最终版.xlsx"

HIGH_OUTPUT = BASE_DIR / "学生_学期主表_高覆盖正式建模版.xlsx"
HIGH_FIELD_OUTPUT = BASE_DIR / "高覆盖正式建模字段清单.xlsx"

LOW_OUTPUT = BASE_DIR / "学生_学期主表_低覆盖修正规则版.xlsx"
LOW_FIELD_OUTPUT = BASE_DIR / "低覆盖修正规则字段清单.xlsx"


# =========================
# 工具函数
# =========================
def norm_col(c):
    return str(c).strip().replace("\n", "").replace("\r", "")


def safe_read_excel(path):
    df = pd.read_excel(path, dtype=object)
    df.columns = [norm_col(c) for c in df.columns]
    return df


def classify_high_field(col: str) -> str:
    if col in ["学号", "学年", "学期"]:
        return "主键字段"
    if col.startswith("作业_"):
        return "作业行为特征"
    if col.startswith("考试_"):
        return "考试行为特征"
    if col.startswith("课堂任务_"):
        return "课堂行为特征"
    return "原主表字段"


def classify_low_field(col: str) -> str:
    if col in ["学号", "学年", "学期"]:
        return "主键字段"
    if col.startswith("图书馆_"):
        return "图书馆修正规则字段"
    if col.startswith("门禁_"):
        return "门禁修正规则字段"
    return "其他字段"


# =========================
# 读取数据
# =========================
high_df = safe_read_excel(HIGH_INPUT)
low_df = safe_read_excel(LOW_INPUT)

all_high_cols = list(high_df.columns)
all_low_cols = list(low_df.columns)


# =========================
# 一、高覆盖主表字段筛选
# =========================

# 1. 主键字段
high_keep_cols = []

for c in ["学号", "学年", "学期"]:
    if c in high_df.columns:
        high_keep_cols.append(c)

# 2. 原主表字段：不是新增散表字段前缀的都保留
new_prefixes = ("作业_", "考试_", "课堂任务_", "图书馆_", "门禁_", "日常锻炼_")
original_main_cols = [c for c in high_df.columns if not c.startswith(new_prefixes)]

for c in original_main_cols:
    if c not in high_keep_cols:
        high_keep_cols.append(c)

# 3. 作业类全部保留
hw_cols = [c for c in high_df.columns if c.startswith("作业_")]
for c in hw_cols:
    if c not in high_keep_cols:
        high_keep_cols.append(c)

# 4. 考试类全部保留
exam_cols = [c for c in high_df.columns if c.startswith("考试_")]
for c in exam_cols:
    if c not in high_keep_cols:
        high_keep_cols.append(c)

# 5. 课堂任务行为字段
task_behavior_keep = [
    "课堂任务_学生任务点完成数",
    "课堂任务_学生任务点完成率",
    "课堂任务_学生视频任务点完成数",
    "课堂任务_学生视频任务点完成率",
    "课堂任务_视频任务点观看时长",
    "课堂任务_学生作业完成数",
    "课堂任务_学生作业完成率",
    "课堂任务_学生作业平均分",
    "课堂任务_学生章节测验完成数",
    "课堂任务_学生章节测验完成率",
    "课堂任务_学生章节测验平均分",
    "课堂任务_学生考试完成数",
    "课堂任务_学生考试完成率",
    "课堂任务_学生考试平均分",
    "课堂任务_学生章节访问量",
    "课堂任务_学生签到完成数",
    "课堂任务_学生平均签到率",
    "课堂任务_学生课程专题阅读时长",
    "课堂任务_学生讨论数",
    "课堂任务_学生发帖总数",
    "课堂任务_学生回帖总数",
    "课堂任务_学生课程积分",
    "课堂任务_学生投票问卷提交数",
    "课堂任务_学生投票问卷参与率",
    "课堂任务_学生抢答参与数",
    "课堂任务_学生评分参与数",
    "课堂任务_学生评分参与率",
    "课堂任务_学生小组任务参与数",
    "课堂任务_学生小组任务参与率",
    "课堂任务_学生选人被选中数",
    "课堂任务_课程直播总时长",
]

# 只保留实际存在的
task_behavior_keep = [c for c in task_behavior_keep if c in high_df.columns]

for c in task_behavior_keep:
    if c not in high_keep_cols:
        high_keep_cols.append(c)

# 6. 明确不要的课堂任务平台状态字段
task_drop_cols = [
    "课堂任务_0 学校课程 1 尔雅课程",
    "课堂任务_1已归档 0 未归档",
    "课堂任务_学生状态 0 正常 1 已冻结",
    "课堂任务_教学班状态（0学习模式；1复习模式）",
    "课堂任务_课程是否删除（0 未删除 1 已删除）",
    "课堂任务_课程状态 0 未归档 1 已归档",
]

# 如果这些字段误被包含，则删掉
high_keep_cols = [c for c in high_keep_cols if c not in task_drop_cols]

# 去重并按原表顺序重排
high_keep_cols = [c for c in all_high_cols if c in set(high_keep_cols)]

high_model_df = high_df[high_keep_cols].copy()

high_field_rows = []
for c in high_keep_cols:
    high_field_rows.append({
        "字段名": c,
        "字段类别": classify_high_field(c),
        "是否保留": "是"
    })

# 额外补一个被删字段表
for c in all_high_cols:
    if c not in high_keep_cols:
        high_field_rows.append({
            "字段名": c,
            "字段类别": classify_high_field(c),
            "是否保留": "否"
        })

high_field_df = pd.DataFrame(high_field_rows)


# =========================
# 二、低覆盖修正表字段筛选
# =========================

low_keep_cols = []

for c in ["学号", "学年", "学期"]:
    if c in low_df.columns:
        low_keep_cols.append(c)

# 保留图书馆字段
library_cols = [c for c in low_df.columns if c.startswith("图书馆_")]
for c in library_cols:
    if c not in low_keep_cols:
        low_keep_cols.append(c)

# 保留门禁字段
gate_cols = [c for c in low_df.columns if c.startswith("门禁_")]
for c in gate_cols:
    if c not in low_keep_cols:
        low_keep_cols.append(c)

# 去重并按原顺序
low_keep_cols = [c for c in all_low_cols if c in set(low_keep_cols)]

low_rule_df = low_df[low_keep_cols].copy()

low_field_rows = []
for c in low_keep_cols:
    low_field_rows.append({
        "字段名": c,
        "字段类别": classify_low_field(c),
        "是否保留": "是"
    })

for c in all_low_cols:
    if c not in low_keep_cols:
        low_field_rows.append({
            "字段名": c,
            "字段类别": classify_low_field(c),
            "是否保留": "否"
        })

low_field_df = pd.DataFrame(low_field_rows)


# =========================
# 导出
# =========================
high_model_df.to_excel(HIGH_OUTPUT, index=False)
low_rule_df.to_excel(LOW_OUTPUT, index=False)

with pd.ExcelWriter(HIGH_FIELD_OUTPUT, engine="openpyxl") as writer:
    high_field_df.to_excel(writer, index=False, sheet_name="字段清单")
    pd.DataFrame({"正式建模字段": high_keep_cols}).to_excel(writer, index=False, sheet_name="最终保留字段")

with pd.ExcelWriter(LOW_FIELD_OUTPUT, engine="openpyxl") as writer:
    low_field_df.to_excel(writer, index=False, sheet_name="字段清单")
    pd.DataFrame({"修正规则字段": low_keep_cols}).to_excel(writer, index=False, sheet_name="最终保留字段")

print("筛选完成。")
print(f"高覆盖正式建模版：{HIGH_OUTPUT}")
print(f"高覆盖正式建模字段清单：{HIGH_FIELD_OUTPUT}")
print(f"低覆盖修正规则版：{LOW_OUTPUT}")
print(f"低覆盖修正规则字段清单：{LOW_FIELD_OUTPUT}")
print(f"高覆盖正式建模字段数：{len(high_keep_cols)}")
print(f"低覆盖修正规则字段数：{len(low_keep_cols)}")