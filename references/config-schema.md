# course-attainment-report-general 配置说明（2026 版）

用 JSON 描述任意学校或课程的课程目标 M、评价依据权重、目标分值、期末考试题型分布和成绩列映射。默认采用 2026 木桶理论（`overall_method: "min"`），也支持通过 `"overall_method": "weighted"` 切回加权求和模式。配置示例只使用通用占位，不绑定固定院校。

## 最小结构（2026 木桶理论默认模式）

```json
{
  "overall_method": "min",
  "course": {
    "name": "示例课程名称",
    "code": "COURSE-CODE",
    "term": "2026-2027-1",
    "teacher": "任课教师姓名",
    "classes": "专业年级班级"
  },
  "exam_question_types": ["选择题", "填空题", "计算题"],
  "objectives": [
    {
      "id": "M1",
      "name": "课程目标1：填写课程目标文本。",
      "graduation_requirement": "填写支撑的毕业要求指标点。",
      "assessment_content": "填写该课程目标对应的考核内容。",
      "assessment_method": "期末考核\n平时作业\n课堂表现",
      "assessment_task": "选择题",
      "expected_attainment": 0.75,
      "exam_items": [
        {"type": "选择题", "question_no": "一、1-10", "score": 30}
      ],
      "evidence": [
        {
          "id": "final_exam",
          "label": "期末考核",
          "evidence_weight": 0.7,
          "target_score": 30,
          "raw_column": "M1期末考核",
          "raw_max": 30
        },
        {
          "id": "homework",
          "label": "平时作业",
          "evidence_weight": 0.2,
          "target_score": 40,
          "raw_column": "M1平时作业",
          "raw_max": 100
        },
        {
          "id": "classroom",
          "label": "课堂表现",
          "evidence_weight": 0.1,
          "target_score": 40,
          "raw_column": "M1课堂表现",
          "raw_max": 100
        }
      ]
    }
  ]
}
```

## 字段含义

- `overall_method`：可选，默认 `"min"`（2026 木桶理论：取各目标达成评价值最小值）；设为 `"weighted"` 时切回按 `target_weight` 加权求和并启用完整配平校验。
- `exam_question_types`：可选，最多 5 项，指定 2026 版表 3（13 列）的 5 组题型列头名称；省略时自动从各目标的 `exam_items` 提取。
- `target_weight`：`"min"` 模式下可选；`"weighted"` 模式下必需，所有目标合计必须为 1.0。
- `evidence_weight`：该 M 内部评价依据权重，同一 M 内之和必须为 1.0。
- `target_score`：目标分值，用于按 `原始分 / raw_max × target_score` 折算实得分。
- `assigned_points`：可选，默认 `evidence_weight × target_score`；仅在 `"weighted"` 模式下强制校验配平。
- `raw_column`：CSV 成绩列名。
- `raw_max`：原始满分，默认 100。
- `expected_attainment` / `expected_value`：可选，单个目标的达成期望值。
- `graduation_requirement` / `assessment_content` / `assessment_method`：用于 Word 表 2。
- `assessment_task` / `exam_items`：用于 2026 版 Word 表 3（13 列）；同时兼容旧版 `subtasks`。

## Word 报告元数据（`report_metadata.json`）

```json
{
  "institution_name": "学校名称",
  "open_unit": "开课单位名称",
  "teaching_office": "教研室或课程组名称",
  "course_category": "学科专业必修",
  "selected_count": 60,
  "evaluated_count": 60,
  "expected_value": 0.7,
  "assessment_form_text": "闭卷笔试（√）  开卷笔试（ ）  实验操作（ ） 课程设计（ ）\n调查报告（ ）  课程论文（ ）  案例分析（ ） 技术演示（ ）\n艺术创作（ ）  表演（ ）  体测（ ） 其他（ ）\n（符合的打√，包含过程性考核和期末考核的主要形式）",
  "evidence_sources": {
    "M1": [
      "1.课堂作业4次。",
      "2.小组讨论2次。",
      "3.期末考试。"
    ]
  },
  "objective_analysis": {
    "M1": {
      "description": "课程目标1达成情况描述",
      "problem": "课程目标1存在问题",
      "improvement": "课程目标1改进建议"
    }
  },
  "previous_improvements": [
    {
      "problem": "问题1：上一次考核存在的问题",
      "measure": "改进措施1：针对课程教学采取的改进措施",
      "effect": "成效1：教学改进后的学生学习表现或课程实施效果"
    }
  ]
}
```

## 计算公式

```text
evidence_actual = raw_score / raw_max * target_score
evidence_attainment = evidence_actual / target_score
objective_score = sum(evidence_actual * evidence_weight)
student_objective_attainment = sum(evidence_attainment * evidence_weight)

course_evidence_attainment = average(evidence_actual) / target_score
course_objective_attainment = sum(course_evidence_attainment * evidence_weight)
overall_attainment (min模式，默认) = min(course_objective_attainment)
overall_attainment (weighted模式) = sum(course_objective_attainment * target_weight)
```

## 标准命令

```bash
python scripts/check_attainment_config.py 配置数据/config.json \
  --grades grades.csv \
  --out-dir 校验结果/配平校验

python scripts/render_attainment_template.py 配置数据/config.json \
  --grades grades.csv \
  --output 计算表/课程目标达成值计算及分数明细.xlsx

python scripts/render_report_template.py 配置数据/config.json \
  --check-json 校验结果/配平校验/attainment_check.json \
  --metadata 配置数据/report_metadata.json \
  --output 报告/课程目标达成评价报告.docx

python scripts/verify_report_output.py 报告/课程目标达成评价报告.docx \
  --config 配置数据/config.json \
  --check-json 校验结果/配平校验/attainment_check.json \
  --metadata 配置数据/report_metadata.json
```
