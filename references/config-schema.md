# course-attainment-report 配置说明（2026.12.24 优化版）

用 JSON 描述课程目标、大纲各考核方式占比（`course_share`）、目标内权重（`evidence_weight`）、自身满分（`assessment_max`）、目标所占分值（`target_score`）、期末题型/子任务分布及成绩列映射。

默认采用 2026.12.24 优化口径：`overall_method: "min"`（木桶理论取最小值）、`attainment_decimals: 2`（2 位小数显示，底层完整精度计算）、`table3_mode: "auto"`（自动识别 13 列考试题型表或 9 列大作业子任务表）。同时完全向后兼容 2026.12.22 配置、3 位小数模式和旧版 `weighted` 加权模式。

## 示例 1：期末考试型课程（13 列表 3 + 分题型独立得分）

```json
{
  "overall_method": "min",
  "attainment_decimals": 2,
  "table3_mode": "exam",
  "course": {
    "name": "结构力学基础",
    "code": "CE201",
    "term": "2026-2027-1",
    "teacher": "任课教师",
    "classes": "2024级土木工程1-4班"
  },
  "exam_question_types": ["一、填空题", "二、单选题", "三、判断题", "四、综合题"],
  "objectives": [
    {
      "id": "M1",
      "name": "课程目标1：掌握核心基本概念与基本原理。",
      "graduation_requirement": "1.2 掌握相关工程基础与专业基础知识。",
      "assessment_content": "基本概念、理论判断与基础运算。",
      "assessment_method": "1.平时作业（基本概念）\n2.期末考试（填空、单选、判断）",
      "expected_attainment": 0.70,
      "exam_items": [
        {"type": "一、填空题", "question_no": "一、1-5", "score": 10},
        {"type": "二、单选题", "question_no": "二、1-10", "score": 20},
        {"type": "三、判断题", "question_no": "三、1-10", "score": 10}
      ],
      "evidence": [
        {
          "id": "hw_concept",
          "label": "平时作业基本概念题",
          "assessment_group": "平时成绩",
          "course_share": 0.06,
          "assessment_max": 100,
          "target_score": 100,
          "raw_max": 100,
          "raw_column": "平时_基本概念"
        },
        {
          "id": "final_fill",
          "label": "期末考试填空题",
          "assessment_group": "期末考试",
          "course_share": 0.06,
          "assessment_max": 100,
          "target_score": 10,
          "raw_max": 10,
          "raw_column": "期末_填空题"
        },
        {
          "id": "final_choice",
          "label": "期末考试单选题",
          "assessment_group": "期末考试",
          "course_share": 0.12,
          "assessment_max": 100,
          "target_score": 20,
          "raw_max": 20,
          "raw_column": "期末_单选题"
        },
        {
          "id": "final_judge",
          "label": "期末考试判断题",
          "assessment_group": "期末考试",
          "course_share": 0.06,
          "assessment_max": 100,
          "target_score": 10,
          "raw_max": 10,
          "raw_column": "期末_判断题"
        }
      ]
    },
    {
      "id": "M2",
      "name": "课程目标2：能运用理论完成构件设计与综合计算。",
      "graduation_requirement": "2.1 能识别与求解专业复杂工程问题。",
      "assessment_content": "综合应用、实验分析与构件设计计算。",
      "assessment_method": "1.平时作业（设计题）\n2.实验成绩\n3.期末考试（综合题）",
      "expected_attainment": 0.70,
      "exam_items": [
        {"type": "四、综合题", "question_no": "四、1-3", "score": 60}
      ],
      "evidence": [
        {
          "id": "hw_design",
          "label": "平时作业设计题",
          "assessment_group": "平时成绩",
          "course_share": 0.24,
          "assessment_max": 100,
          "target_score": 100,
          "raw_max": 100,
          "raw_column": "平时_设计题"
        },
        {
          "id": "lab",
          "label": "实验成绩",
          "assessment_group": "实验成绩",
          "course_share": 0.10,
          "assessment_max": 100,
          "target_score": 100,
          "raw_max": 100,
          "raw_column": "实验成绩"
        },
        {
          "id": "final_comp",
          "label": "期末考试综合题",
          "assessment_group": "期末考试",
          "course_share": 0.36,
          "assessment_max": 100,
          "target_score": 60,
          "raw_max": 60,
          "raw_column": "期末_综合题"
        }
      ]
    }
  ]
}
```

## 示例 2：期末大作业/非笔试型课程（9 列表 3 + 共用单一总评分按比例拆分）

```json
{
  "overall_method": "min",
  "attainment_decimals": 2,
  "table3_mode": "task",
  "task_subtask_headers": ["子任务1", "子任务2", "子任务3"],
  "course": {
    "name": "数字化建模应用",
    "code": "DM305",
    "term": "2026-2027-1",
    "teacher": "任课教师",
    "classes": "2024级工程管理1-4班"
  },
  "objectives": [
    {
      "id": "M1",
      "name": "课程目标1：能辨识核心技术并阐释基础规则。",
      "graduation_requirement": "1.2 掌握工程基础与专业基础知识。",
      "assessment_content": "基础识图与规则应用。",
      "assessment_method": "1.平时测试（4次）\n2.期末大作业",
      "expected_attainment": 0.70,
      "subtasks": [
        {"slot": 1, "name": "结合大作业工程完成基础识图与规则应用", "score": 20}
      ],
      "evidence": [
        {
          "id": "m1_final",
          "label": "期末大作业",
          "sub_label": "大作业综合评分",
          "assessment_group": "期末大作业50%",
          "shared_score_key": "final_project",
          "course_share": 0.10,
          "assessment_max": 100,
          "target_score": 20,
          "raw_max": 100,
          "raw_column": "期末大作业总分"
        },
        {
          "id": "m1_quiz1",
          "label": "平时基础测试",
          "assessment_group": "平时成绩50%",
          "course_share": 0.15,
          "assessment_max": 100,
          "target_score": 100,
          "raw_max": 100,
          "raw_column": "平时基础测试"
        }
      ]
    },
    {
      "id": "M2",
      "name": "课程目标2：能运用专业工具独立完成综合建模与分析。",
      "graduation_requirement": "5.1 掌握现代工程与信息技术工具使用原理。",
      "assessment_content": "独立建模实操与结果分析。",
      "assessment_method": "1.平时实操项目\n2.期末大作业",
      "expected_attainment": 0.70,
      "subtasks": [
        {"slot": 2, "name": "独立完成大作业综合建模与关键构件校核", "score": 80}
      ],
      "evidence": [
        {
          "id": "m2_final",
          "label": "期末大作业",
          "sub_label": "大作业综合评分",
          "assessment_group": "期末大作业50%",
          "shared_score_key": "final_project",
          "course_share": 0.40,
          "assessment_max": 100,
          "target_score": 80,
          "raw_max": 100,
          "raw_column": "期末大作业总分"
        },
        {
          "id": "m2_practice",
          "label": "平时实操项目",
          "assessment_group": "平时成绩50%",
          "course_share": 0.35,
          "assessment_max": 100,
          "target_score": 100,
          "raw_max": 100,
          "raw_column": "平时实操项目"
        }
      ]
    }
  ]
}
```

## 字段含义

### 顶层字段

- `overall_method`：可选，默认 `"min"`（2026 木桶理论取最小值）；设为 `"weighted"` 切回旧版加权求和与全配平校验。
- `attainment_decimals`：可选，默认 `2`（对齐 2026.12.24 示范，表 4 与柱状图保留 2 位小数、占比/权重保留 1 位小数百分比）；设为 `3` 时切回 3 位小数与紧凑百分比。
- `table3_mode`：可选，默认 `"auto"`（根据 `exam_items` / `subtasks` 自动判断）；可显式指定 `"exam"`（13 列期末考试题型分布表）或 `"task"`（9 列期末考试考核任务分布表）。
- `grade_mode`：可选，默认 `"auto"`；支持 `"student_list"`（学生明细，含可选 `班级` 列）或 `"class_summary"`（多班汇总：各班平均分 + `人数`/`参评人数` 列，按人数加权平均）。
- `exam_question_types`：`exam` 模式下指定表 3 的题型列头（最多 5 组）。
- `task_subtask_headers`：`task` 模式下指定表 3 的 3 组子任务列头（默认 `["子任务1", "子任务2", "子任务3"]`）。
- `excel_group_order`：可选，自定义新版 Excel `达成度计算` 表中考核大类的左右排列顺序（默认过程性考核在前、含“期末”的考核大类在后）。

### 评价依据（`evidence`）字段

- `course_share`：2026.12.24 新增，来自教学大纲表五的“各考核方式占比（%）”（如 `0.07` 或 `"7%"`）。若填写，全课程所有行之和必须等于 `1.0`（100%），脚本自动推导 `evidence_weight = course_share / 同目标占比之和`（若同时手填 `evidence_weight` 则双向一致性校验）。旧配置省略此字段时仍兼容。
- `evidence_weight`：该考核方式在当前课程目标中的权重（单目标内之和必须为 1.0）；提供 `course_share` 时可省略。
- `assessment_max`：2026.12.24 新增，“该考核方式自身满分”（如 `100`）；省略时默认等于 `raw_max`。
- `target_score`：“该目标在本考核方式中所占的分值”（1 对 1 直接填自身满分；1 对多分题计分填该目标题分；1 对多共用总分时可按占比比例自动拆分，或显式填写并校验之和等于 `assessment_max`）。
- `shared_score_key`：可选，同一考核方式只有一个总评分且支撑多个课程目标时赋予相同标识（如 `"final_project"`），Excel 自动横向合并学生评分列并按比例拆分平均分，Word 表 4 下方自动生成 `注释1`。
- `assessment_group`：可选，新版 Excel 第一行考核大类名称（如 `"平时成绩50%"`、`"实验成绩"`、`"期末大作业50%"`、`"期末考试"`）。
- `sub_label`：可选，共用总分在 Excel 第 2 行合并显示的考核名称（如 `"建模综合"`）。
- `raw_column` / `raw_max`：成绩 CSV 中的列名与该列原始满分（默认 `100`）。

## Word 报告元数据（`report_metadata.json`）

```json
{
  "open_unit": "示例学院",
  "teaching_office": "示例教研室",
  "course_category": "学科专业必修",
  "selected_count": 156,
  "evaluated_count": 156,
  "expected_value": 0.70,
  "assessment_form_text": "闭卷笔试（√）  开卷笔试（ ）  实验操作（ ） 课程设计（ ）\n调查报告（ ）  课程论文（ ）  案例分析（ ） 技术演示（ ）\n艺术创作（ ）  表演（ ）  体测（ ） 其他（ ）\n（符合的打√，包含过程性考核和期末考核的主要形式）",
  "evidence_sources": {
    "M1": [
      "1.围绕核心基础概念布置平时测试与作业。",
      "2.期末考试。"
    ]
  },
  "table4_note": "",
  "objective_analysis": {
    "M1": {
      "description": "课程目标1达成度为0.85，大于期望值0.70，目标达成。课堂观察发现多数学生能主动查阅规范对照分析，基础掌握较扎实。",
      "problem": "学情调查显示，部分学生对参数设置与底层原理之间的关联理解仍偏浅。",
      "improvement": "下一轮增加参数对比演示与原理剖析案例，强化知识迁移训练。"
    }
  },
  "previous_improvements": [
    {
      "problem": "问题1：基础知识与规则应用不扎实",
      "measure": "改进措施1：增设课前预习自测清单与实时课堂点评，围绕高频易错点强化课前、课中、课后针对性训练。",
      "effect": "成效1：课程目标1达成度由0.78提升至0.85，课堂观察显示学生独立识图与基础操作能力明显增强。"
    }
  ]
}
```

## 成绩 CSV 格式

### 模式 1：学生明细（`student_list`，支持多教学班合并）

```csv
序号,学号,姓名,班级,平时基础测试,平时实操项目,期末大作业总分
1,20260001,学生甲,24级1班,88.0,82.5,79.11
2,20260002,学生乙,24级2班,92.0,76.0,84.50
```

### 模式 2：多班平均分汇总（`class_summary`，按人数加权平均）

```csv
班级,参评人数,平时基础测试,平时实操项目,期末大作业总分
24级1班,40,86.50,80.20,78.10
24级2班,38,89.10,79.50,76.40
```

## 标准执行命令

```bash
# 1. 校验配置与计算汇总（默认 min 木桶法、2 位小数）
python scripts/check_attainment_config.py 配置数据/config.json \
  --grades grades.csv \
  --out-dir 校验结果/配平校验

# 2. 生成 2026.12.24 版双 Excel（主计算表含3表 + 同目录自动生成 四、课程目标达成评价结果.xlsx，默认活公式）
python scripts/render_attainment_template.py 配置数据/config.json \
  --grades grades.csv \
  --metadata 配置数据/report_metadata.json \
  --output 计算表/课程目标达成值计算及分数明细.xlsx

# 3. 生成 2026.12.24 版 Word 报告（自动识别 13 列考试表 3 或 9 列任务表 3）
python scripts/render_report_template.py 配置数据/config.json \
  --check-json 校验结果/配平校验/attainment_check.json \
  --metadata 配置数据/report_metadata.json \
  --output 报告/课程目标达成评价报告.docx

# 4. 校验正式 Word 报告
python scripts/verify_report_output.py 报告/课程目标达成评价报告.docx \
  --config 配置数据/config.json \
  --check-json 校验结果/配平校验/attainment_check.json \
  --metadata 配置数据/report_metadata.json
```
