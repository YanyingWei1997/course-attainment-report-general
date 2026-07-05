# course-attainment-report-general 配置说明

用 JSON 描述任意学校或课程的课程目标 M、评价依据、目标分值、赋分和成绩列映射。先生成配置，再运行脚本校验。配置示例只使用通用占位，不绑定固定院校。

## 最小结构

```json
{
  "course": {
    "name": "示例课程名称",
    "code": "COURSE-CODE",
    "term": "2025-2026-1",
    "teacher": "任课教师姓名",
    "classes": "专业年级班级"
  },
  "objectives": [
    {
      "id": "M1",
      "name": "目标1：填写课程目标文本。",
      "target_weight": 0.4,
      "graduation_requirement": "4.2 发展提问能力。",
      "assessment_content": "填写该课程目标对应的考核内容。",
      "assessment_method": "课堂表现、平时作业、期末考试",
      "assessment_task": "线上机考或课程设计任务",
      "subtasks": [
        {"name": "题型/子任务1", "score": 20},
        {"name": "题型/子任务2", "score": 20},
        {"name": "题型/子任务3", "score": 60}
      ],
      "evidence": [
        {
          "id": "classroom",
          "label": "课堂表现",
          "evidence_weight": 0.25,
          "target_score": 40,
          "raw_column": "M1课堂表现",
          "raw_max": 100
        },
        {
          "id": "homework",
          "label": "平时作业",
          "evidence_weight": 0.25,
          "target_score": 40,
          "raw_column": "M1平时作业",
          "raw_max": 100
        },
        {
          "id": "final_exam",
          "label": "期末考试",
          "evidence_weight": 0.5,
          "target_score": 40,
          "raw_column": "M1期末考试",
          "raw_max": 100
        }
      ]
    }
  ]
}
```

## 字段含义

- `target_weight`：课程目标权重，0.4 表示总成绩 40%。
- `evidence_weight`：评价依据权重，0.25 表示该 M 内部权重 25%。
- `target_score`：目标分值，用于把百分制原始分折算为实得分。
- `assigned_points`：可选。该评价依据对总成绩的实际贡献点数。若提供 `assigned_points` 但未提供 `target_score`，脚本会按 `target_score = assigned_points / evidence_weight` 反推。
- `raw_column`：CSV 成绩文件中的原始分列名。
- `raw_max`：原始分满分，默认 100。
- `graduation_requirement`：该课程目标支撑的毕业要求或指标点，用于 Word 报告表 2。
- `assessment_content`：该课程目标对应的考核内容，用于 Word 报告表 2。
- `assessment_method`：该课程目标对应的考核方式，用于 Word 报告表 2。
- `assessment_task`：期末考试、课程设计、项目任务或综合考核任务名称，用于 Word 报告表 3。
- `subtasks`：表 3 中最多 3 组“题型/子任务 + 分值”。若不提供，脚本会用该目标下的评价依据自动生成，但正式报告建议显式填写。

## Word 报告元数据

Word 复刻报告中与版式和课程归档相关、但不属于 M 配平计算的字段，建议单独写入 `report_metadata.json`，供 `render_report_template.py` 使用：

```json
{
  "institution_name": "学校名称",
  "open_unit": "开课单位名称",
  "teaching_office": "教研室或课程组名称",
  "course_category": "专业选修",
  "selected_count": 109,
  "evaluated_count": 109,
  "expected_value": 0.7,
  "assessment_form_text": "闭卷笔试（ ）  开卷笔试（ ）  实验操作（ ） 课程设计（ ）\n调查报告（ ）  课程论文（ ）  案例分析（ ） 技术演示（ ）\n艺术创作（ ）  表演（ ）  体测（ ） 其他（√）考核形式名称",
  "evidence_sources": {
    "M1": [
      "课堂表现：课堂表现及考勤记录",
      "期末成绩：期末考试"
    ]
  },
  "objective_analysis": {
    "M1": {
      "description": "课程目标 1 达成情况描述",
      "problem": "课程目标 1 存在问题",
      "improvement": "课程目标 1 改进建议"
    }
  },
  "previous_improvements": [
    {
      "problem": "问题 1：上一次考核存在的问题",
      "measure": "改进措施 1：针对问题采取的改进措施",
      "effect": "成效 1：改进措施实施效果"
    }
  ]
}
```

这些字段不得硬编码到脚本中。换学校、换学院、换课程、换班级、换教师、换 M 数量时，只修改 `config.json`、成绩 CSV 和 `report_metadata.json`。

## 配平校验

脚本按以下公式校验：

```text
assigned_points = evidence_weight * target_score
objective_points = sum(assigned_points)
expected_points = target_weight * 100
```

若 `objective_points` 不等于 `expected_points`，该 M 未配平。

## 成绩 CSV 要求

CSV 至少包含 `学号`、`姓名`，以及每个评价依据的 `raw_column`。列名可使用中文。

```csv
学号,姓名,M1课堂表现,M1平时作业,M1期末考试
20250000001,学生甲,90,95,68
```

成绩计算：

```text
evidence_actual = raw_score / raw_max * target_score
objective_score = sum(evidence_actual * evidence_weight)
objective_attainment = objective_score / sum(assigned_points)
```

课程汇总：

```text
evidence_attainment = average(evidence_actual) / target_score
objective_attainment = sum(evidence_attainment * evidence_weight)
overall_attainment = sum(objective_attainment * target_weight)
```

## 基于模板生成 Excel 计算表

正式的“课程目标达成值计算及分数明细”优先基于 skill 内置模板生成：

```text
templates/课程目标达成值计算及分数明细_空模板.xlsx
```

先运行配平和成绩校验：

```bash
python scripts/check_attainment_config.py 配置数据/config.json --grades grades.csv --out-dir 校验结果/配平校验
```

确认 `warnings` 为空后，再生成模板版 Excel：

```bash
python scripts/render_attainment_template.py config.json \
  --grades grades.csv \
  --output 计算表/课程目标达成值计算及分数明细.xlsx
```

渲染脚本会根据 `objectives` 和 `evidence` 动态生成课程目标列，不硬套模板原始的 3 个课程目标布局。正式输出写入已计算数值，不依赖 Excel 公式重算。

## 基于模板生成 Word 复刻报告

正式 Word 报告必须基于 skill 内置模板和通用脚本生成：

```bash
python scripts/render_report_template.py 配置数据/config.json \
  --check-json 校验结果/配平校验/attainment_check.json \
  --detail-image 预览图/课程目标达成值计算及分数明细.png \
  --metadata 配置数据/report_metadata.json \
  --output 报告/课程目标达成评价报告.docx
```

生成后必须校验：

```bash
python scripts/verify_report_output.py 报告/课程目标达成评价报告.docx \
  --config 配置数据/config.json \
  --check-json 校验结果/配平校验/attainment_check.json \
  --metadata 配置数据/report_metadata.json \
  --detail-image 预览图/课程目标达成值计算及分数明细.png
```

校验通过才可以交付。该校验会检查 section、表格、Word 图表、明细图、占位符、图表数据、目标数量和评价依据行数。
