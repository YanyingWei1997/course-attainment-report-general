# 通用课程目标达成度报告 Skill（2026.12.24 优化版）

这个仓库保存一个可复用的技能：`course-attainment-report-general`。它用于根据课程教学大纲、考核合理性审核材料、成绩明细（或各班汇总成绩）和 2026.12.24 优化版报告模板，生成：

- **两份可核验活公式 Excel**：
  1. `课程目标达成值计算及分数明细.xlsx`：含 `达成度计算`（按考核方式分列 + 顶部 10 行汇总 + `班级` 列，支持期末大作业共用总分合并与期末分题型独立列）+ `柱状图` + `达成评价结果` 三个联动工作表；
  2. `四、课程目标达成评价结果.xlsx`：独立 10 列表 4 核对表（自包含活公式、暖橙数据区、全课程占比 `100.0%` 校核行与自动 `注释1/2`），可直接单独打开核对或复制进 Word（可选 `--values-only` 导出零公式纯数值版）。
- **Word 课程目标达成评价报告**：3-section 结构、双模式表 3（13 列考试题型分布 / 9 列大作业子任务分布）、10 列固定列宽表 4（含大纲占比、目标内归一化权重、自身满分、目标所占分值及自动 `注释1`）、零外链原生可编辑 Word 柱状图
- **配置与成绩校验结果**：默认木桶理论 `min`、达成值 2 位小数（支持切回 3 位小数与旧版 `weighted` 加权求和）

该版本是**院校中立的通用流程仓库**，不绑定任何固定学校名称，也不提交任何学校专属模板、真实学生名单、成绩明细或个人隐私信息。

## 2026.12.24 核心更新

- **两级权重溯源与 10 列表 4**：新增教学大纲 `各考核方式占比（%）`（`course_share`，全课程合计 100%）自动归一化换算目标内权重，并拆清 `该考核方式自身满分` 与 `该目标在本考核方式中所占的分值`；1 对多单一总评分考核方式自动按比例拆分分值与平均分，并在表 4 下方生成 `注释1`。
- **Excel 计算表按考核方式重构**：顶部 10 行集中展示各目标最终达成值、木桶法整体达成值与考核项指标，新增 `班级` 列，支持全年级学生明细（`student_list`）和多班均值人数加权汇总（`class_summary`），默认保留活公式方便核查。
- **表 3 考试 / 大作业双形态自动切换与动态扩列**：笔试/机考课自动渲染考试题型分布表（`exam`，≤5 种题型为 13 列，>5 种自动按固定宽度扩展为 `3+2×题型数` 列），期末大作业/课程设计/实训课自动渲染子任务分布表（`task`，≤3 项为 9 列，>3 项自动扩展为 `3+2×子任务数` 列）；支持 1～7 个及以上课程目标与 25+ 列混合考核方式稳定输出，并内置成绩越界、重复学号/班级、缺失列、共用项分组冲突与参评人数一致性校验。
- **排版加固与 OBE 写作闭环**：锁定表 1/表 4/表 5/表 6 固定列宽与内联排版（杜绝浮动重叠与列宽变形），原生柱状图纵轴标准 `0~1.0` 零外链；完善定量+定性嵌入与跨年度持续改进写作规范。

## 使用前必须具备的数据（完整清单见 [references/data-requirements.md](references/data-requirements.md)）

开始前请确保已备齐以下 **5 项必备数据**（任一项缺失都会导致校验拦截或口径偏差）：

1. **课程基础档案**：学校名称（通用版必填）、学院、教研室、学年学期、课程名称与代码、课程类别、学分/学时、考核形式、教学班、选课人数、**实际参评人数**（须与成绩表明细人数一致，缺考/缓考单独剔除并列异常名单）、任课教师、评价责任人、审核日期。
2. **课程目标与毕业要求对应表**：全部课程目标表述（支持 1～7 个及以上）、毕业要求指标点、考核内容、考核方式及目标期望值。
3. **教学大纲考核占比与分值口径**：各考核项在全课程中的占比 `course_share`（**全课程之和 = 100%**，切勿混用毕业要求权重）、考核**自身满分**与**目标所占分值**（1 对 1 填自身满分；1 对多分题填各题分值；1 对多单一总评分标同一 `shared_score_key` 且同 `assessment_group`）。
4. **期末题型或子任务分布**：笔试/机考提供各目标对应的题型、题号与分值；大作业/设计/实训提供子任务名称与分值。
5. **可溯源的原始分项成绩**：全年级学生分项成绩明细（`学号`不重复、`姓名`、`班级` + 各考核项独立分项列，得分在 `[0, raw_max]` 合法区间），或多班汇总均分与参评人数（`教学班`不重复、`参评人数 > 0`）。**不可仅凭总评成绩或未拆分的平时总分直接计算。**

推荐同时备齐：**上一年度达成度评价报告/考核分析记录**（表 6 必须真实，严禁编造）和**课堂观察/学情调查/学生座谈等定性反馈**（有机嵌入表 5/表 6）。

## 文件结构

```text
course-attainment-report-general/
├── SKILL.md
├── README.md
├── requirements.txt
├── agents/
│   └── openai.yaml
├── references/
│   ├── config-schema.md
│   ├── data-requirements.md
│   ├── report-template-manifest.json
│   ├── report-template-usage.md
│   └── template-usage.md
├── scripts/
│   ├── build_report_template_from_source.py
│   ├── check_attainment_config.py
│   ├── render_attainment_template.py
│   ├── render_report_template.py
│   ├── verify_report_output.py
│   └── verify_report_template.py
└── templates/
    ├── README.md
    ├── 课程目标达成值计算及分数明细_空模板.xlsx
    └── 课程目标达成评价报告_空模板.docx
```

## 安装依赖

建议使用 Python 3.10 及以上版本：

```bash
pip install -r requirements.txt
```

## 快速开始

准备中文交付目录：

```text
课程目标达成度报告生成结果_YYYYMMDD/
├── 配置数据/
├── 校验结果/
│   └── 配平校验/
├── 计算表/
└── 报告/
```

1. 校验配置与成绩（默认木桶理论 `min`、2 位小数）：

```bash
python scripts/check_attainment_config.py 配置数据/config.json \
  --grades grades.csv \
  --out-dir 校验结果/配平校验
```

2. 生成 2026.12.24 版双 Excel（主计算表含 3 表 + 同目录自动生成 `四、课程目标达成评价结果.xlsx`，默认活公式；加 `--values-only` 导纯数值版）：

```bash
python scripts/render_attainment_template.py 配置数据/config.json \
  --grades grades.csv \
  --metadata 配置数据/report_metadata.json \
  --output 计算表/课程目标达成值计算及分数明细.xlsx
```

3. 生成 Word 报告（自动适配 13 列考试表 3 或 9 列任务表 3）：

```bash
python scripts/render_report_template.py 配置数据/config.json \
  --check-json 校验结果/配平校验/attainment_check.json \
  --metadata 配置数据/report_metadata.json \
  --output 报告/课程目标达成评价报告.docx
```

4. 校验正式报告：

```bash
python scripts/verify_report_output.py 报告/课程目标达成评价报告.docx \
  --config 配置数据/config.json \
  --check-json 校验结果/配平校验/attainment_check.json \
  --metadata 配置数据/report_metadata.json
```

校验结果必须满足 `ok: true` 且 `errors: []`。

## 配置最小示例（支持 `course_share` 自动归一化）

```json
{
  "overall_method": "min",
  "attainment_decimals": 2,
  "table3_mode": "exam",
  "course": {
    "name": "示例课程名称",
    "code": "COURSE-CODE",
    "term": "2026-2027-1",
    "teacher": "任课教师姓名",
    "classes": "2024级某专业1-4班"
  },
  "exam_question_types": ["选择题", "填空题", "综合题"],
  "objectives": [
    {
      "id": "M1",
      "name": "课程目标1：填写课程目标文本。",
      "graduation_requirement": "1.2 填写支撑的毕业要求指标点。",
      "assessment_content": "填写考核内容。",
      "assessment_method": "1.平时作业\n2.期末考试",
      "expected_attainment": 0.70,
      "exam_items": [
        {"type": "选择题", "question_no": "一、1-10", "score": 30},
        {"type": "填空题", "question_no": "二、1-5", "score": 10}
      ],
      "evidence": [
        {
          "id": "hw1",
          "label": "平时作业",
          "assessment_group": "平时成绩",
          "course_share": 0.15,
          "assessment_max": 100,
          "target_score": 100,
          "raw_max": 100,
          "raw_column": "平时作业"
        },
        {
          "id": "final_choice",
          "label": "期末考试选择题",
          "assessment_group": "期末考试",
          "course_share": 0.25,
          "assessment_max": 100,
          "target_score": 30,
          "raw_max": 30,
          "raw_column": "期末选择题"
        }
      ]
    }
  ]
}
```

完整双形态示例（考试型 + 大作业共用总分型 + 多班汇总 CSV）见 [references/config-schema.md](references/config-schema.md)。

## 学习自定义院校模板

```bash
python scripts/build_report_template_from_source.py 本校报告模板.docx \
  --output templates/课程目标达成评价报告_空模板_某校版.docx \
  --manifest references/report-template-manifest_某校版.json

python scripts/verify_report_template.py templates/课程目标达成评价报告_空模板_某校版.docx \
  --manifest references/report-template-manifest_某校版.json
```

## 隐私提醒

上传到公开仓库前请确认不包含真实学生名单、成绩明细、教师隐私材料、学校内部审核文件、固定院校专属模板或本机私有路径。
