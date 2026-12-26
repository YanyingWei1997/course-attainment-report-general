---
name: course-attainment-report-general
description: 生成通用课程目标达成值计算及分数明细、课程目标达成评价报告（2026.12.24优化版3-section、10列表4、考试/大作业双模式表3与OBE木桶理论口径，兼容加权求和模式）。适用于任意学校、学院或课程提供课程大纲、考核合理性审核表、成绩登分册、期末总评成绩单、试卷分析表等材料，需要自动提取课程目标、大纲各考核方式占比、目标内归一化权重、自身满分与所占分值，输出不绑定固定院校名称的可核验Excel计算表与Word报告时使用。
---

# Course Attainment Report（通用 2026.12.24 优化版）

## 核心定位

用本 skill 处理任意学校或课程的课程目标达成度材料归档任务：从教学大纲、审核表、成绩材料中识别课程目标与考核依据，动态生成可核验的独立 Excel 计算表与 2026.12.24 优化版 Word 报告（课程目标达成评价报告）。

核心理念：**评价课程教学效果 ≠ 评价学生个体成绩**。课程目标达成度评价面向课程整体与班级群体，不写个体学生分数或排名，而是以定量数据为主、定性反馈为补充，诊断教学短板并驱动跨年度持续改进。

### 2026.12.24 优化版核心口径

- **整体课程目标达成值默认采用木桶理论（`overall_method: "min"`）**：取各课程目标达成评价值的最小值；如需旧版加权求和，可设 `"overall_method": "weighted"`（或 `--overall-method weighted`）。
- **两级权重溯源体系**：
  - 区分“毕业要求达成度权重”与“课程考核方式占比”，严禁混用。
  - 优先提取教学大纲表五中的 **`各考核方式占比（%）`**（`course_share`，全课程所有行之和等于 **100%**），自动按目标内归一化换算 **`该考核方式在课程目标中的权重`**（`evidence_weight = course_share / 同目标占比之和`，单目标内之和等于 100%）；同时兼容直接提供 `evidence_weight` 的配置。
- **区分“该考核方式自身满分（`assessment_max`）”与“该目标在本考核方式中所占的分值（`target_score`）”**：
  - 1 对 1 考核方式：所占分值 = 自身满分；
  - 1 对多分题计分（如期末考试各题型）：各目标分值之和 = 自身满分；
  - 1 对多单一总评分（如期末大作业、课堂表现）：按各目标在该考核方式中的占比比例划分分值与平均分，各目标达成值相等，并在 Word 表 4 下方自动生成 `注释1`。
- **多教学班统一口径**：同一门课程有多个教学班只需撰写一份报告（表 1 下方内置注释），支持 `student_list`（全年级学生含 `班级` 列直算均值）与 `class_summary`（各班平均分 + 参评人数加权平均 `∑(各班平均分×该班人数)÷年级总人数`）。
- **Excel 计算表升级为双文件活公式输出**：运行一次默认同时输出① 主计算表（`达成度计算` + `柱状图` + `达成评价结果` 三个联动工作表，按考核方式分列 + 顶部 10 行汇总 + `班级` 列，自动适配大作业合并单总分与考试分题型）与② 独立 `四、课程目标达成评价结果.xlsx`（左白右暖橙 10 列、自包含活公式、占比合计 `100.0%` 校核行与自动 `注释1/2`）；传 `--values-only` 可导出零公式纯数值版。
- **Word 报告升级为 10 列表 4 + 双模式表 3**：
  - 3 个 section（竖向 → 横向 → 竖向）、6 个表、1 个零外链原生 Word 柱状图（纵轴 `0~1.0`、顶部数值标签）。
  - 表 3 支持 **`exam`（13 列期末考试题型分布）** 与 **`task`（9 列期末考核子任务分布）** 自动切换。
  - 表 4 升级为 10 列固定列宽表，默认达成值 **2 位小数**（如 `0.85`、`0.78`）、占比与权重 **1 位小数百分比**（如 `7.0%`、`35.0%`）；支持 `attainment_decimals: 3` 切换 3 位小数与紧凑百分比。

### 院校脱敏与外校模板学习

本通用版**不得绑定任何固定学校、学院、专业、教师、课程或班级**。报告标题、开课单位、教研室、课程类别、考核形式和评价责任人都必须从 `config.json` 或 `report_metadata.json` 读取：若提供 `institution_name` / `school_name`，标题输出为“学校名 + 课程目标达成评价报告”；未提供时标题只写“课程目标达成评价报告”。

若用户提供本校或外校已有的 Word 模板/往年报告，可用 `scripts/build_report_template_from_source.py` 剥离旧课程数据、隐私信息、图表外链与固定校名，并另存为清晰中文文件名（如 `templates/课程目标达成评价报告_空模板_某校版.docx`）及对应 manifest；除非用户明确要求，不覆盖默认模板。

新生成的交付文件夹优先使用中文命名（如 `课程目标达成度报告生成结果_YYYYMMDD`），内部包含 `报告`、`计算表`、`配置数据`、`校验结果` 等中文子目录。

## 第五部分写作与 OBE 闭环规范

1. **面向课程整体而非个体**：表 5/表 6 分析全体学生的目标达成率、失分共性与教学环节短板，不写个别学生考分或排名。
2. **定量为主、定性反馈有机嵌入**：将课堂观察、学情调查、学生座谈、学生期评等定性证据嵌入达成描述、存在问题、改进建议与改进成效中，不单列章节。
3. **跨年度螺旋闭环与下降诊断**：表 6 回答上一年度遗留问题的改进措施及真实成效；达成度略降（≤ 0.1）可结合“聚焦短板挤水分”核查，降幅 > 0.1 须从考核难度、过程性数据、失分点迁移综合排查；禁止单纯调低期望值换取达标。
4. **表 6 四项硬要求**：① 问题具体（指向真实知识点/能力/题型失分点）；② 措施可执行（具体可检教学动作）；③ 内容真实不编造（缺材料或首开课须先向用户确认，严禁杜撰成效或写成成绩归档处理）；④ 跨课程通用（不绑定单一学科）。

## 工作流程与命令

```bash
# 1. 校验配置与成绩（默认 min 木桶法、2 位小数；支持 --overall-method weighted / --attainment-decimals 3 / --grade-mode class_summary）
python scripts/check_attainment_config.py 配置数据/config.json \
  --grades grades.csv \
  --out-dir 校验结果/配平校验

# 2. 生成 2026.12.24 版双 Excel（主计算表含3表 + 同目录自动生成 四、课程目标达成评价结果.xlsx；可选 --values-only）
python scripts/render_attainment_template.py 配置数据/config.json \
  --grades grades.csv \
  --metadata 配置数据/report_metadata.json \
  --output 计算表/课程目标达成值计算及分数明细.xlsx

# 3. 学习自定义学校模板（可选）
python scripts/build_report_template_from_source.py 学校报告模板.docx \
  --output templates/课程目标达成评价报告_空模板_自定义版.docx \
  --manifest references/report-template-manifest_自定义版.json

python scripts/verify_report_template.py \
  templates/课程目标达成评价报告_空模板_自定义版.docx \
  --manifest references/report-template-manifest_自定义版.json

# 4. 生成与校验 2026.12.24 版 Word 报告（自动切换 exam 13列 / task 9列 表3）
python scripts/render_report_template.py 配置数据/config.json \
  --check-json 校验结果/配平校验/attainment_check.json \
  --metadata 配置数据/report_metadata.json \
  --output 报告/课程目标达成评价报告.docx

python scripts/verify_report_output.py 报告/课程目标达成评价报告.docx \
  --config 配置数据/config.json \
  --check-json 校验结果/配平校验/attainment_check.json \
  --metadata 配置数据/report_metadata.json
```

## 可复制提示词

```text
请使用 $course-attainment-report-general 按 2026.12.24 优化版模板与 OBE 木桶理论口径处理这些课程材料。先读取教学大纲（使用表五考核方式占比，勿混用毕业要求权重）、合理性审核表、成绩单/登分册、分析表与往年改进材料，动态识别课程目标、大纲各考核方式占比、目标内归一化权重、自身满分、所占分值及期末题型或子任务分布。报告标题、开课单位、教研室和考核形式均来自本次材料或 report_metadata.json，不得默认写入固定院校名称。校验无 warnings 后，在中文交付目录中生成带活公式的 Excel 计算表和 10 列表 4 Word 报告，并通过全部校验。
```

## 完成标准

- 若提供大纲占比 `course_share`，全课程之和严格为 100%，各目标内归一化权重之和严格为 100%，校验输出 `warnings` 为空。
- 共用单一总评分的考核方式，各目标分值之和等于自身满分，表 4 下方自动生成 `注释1`。
- 正式报告不默认写入固定院校名称，不残留 `【...】` 占位符、示例数据或隐私信息。
- Excel 与 Word 数值完全一致，通过 `verify_report_template.py` 与 `verify_report_output.py`（`ok: true`、`errors: []`）。
