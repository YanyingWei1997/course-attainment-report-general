# 通用课程目标达成度报告 Skill（2026 版）

这个仓库保存一个可复用的技能：`course-attainment-report-general`。它用于根据课程大纲、考核审核材料、成绩登分册和 2026 版报告模板，生成：

- 课程目标达成值计算及分数明细 Excel（独立无公式数值版）
- 课程目标达成评价报告 Word（2026 版 3-section 结构、13 列表 3、原生可编辑 Word 柱状图）
- 配置与成绩校验结果（默认 2026 木桶理论 `min`，可选切回旧版 `weighted` 加权求和）

该版本是通用流程仓库，不绑定任何固定学校。学校名、学院名、开课单位、教研室、课程类别、考核形式等内容都应来自本次材料、`config.json` 或 `report_metadata.json`。

注意：这个通用仓库只提交已脱敏的 2026 示例空模板，便于克隆后直接测试流程；不提交任何学校专属模板、真实课程材料、真实学生名单或成绩数据。

## 2026 版核心更新

- **整体达成度默认采用木桶理论（`overall_method: "min"`）**：取各课程目标达成评价值的最小值，不再强制要求跨目标权重配平，仅强制要求各 M 内部评价依据权重之和为 100%；如需旧版加权汇总，可通过 `"overall_method": "weighted"` 或 `--overall-method weighted` 切换。
- **Word 模板升级为 3-section 结构**：竖向 → 横向 → 竖向，保留 6 个表（表 3 升级为 13 列双行表头期末考试分布表，表 4 取消默认目标权重公式并改为木桶理论汇总），移除旧版第六部分明细截图页，`--detail-image` 改为可选。
- **`图1` 为原生可编辑 Word 柱状图**：蓝橙双色、顶部自动显示数值标签、底部图例、无外部 Excel 链接。
- **精度统一**：表 4 达成值、图 1 达成度及 Excel 达成度汇总统一保留 3 位小数，实际平均分与学生成绩保留 2 位小数。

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

建议使用 Python 3.10 以上版本：

```bash
pip install -r requirements.txt
```

## 快速开始

准备一个中文交付文件夹：

```text
课程目标达成度报告生成结果_YYYYMMDD/
├── 配置数据/
├── 校验结果/
│   └── 配平校验/
├── 计算表/
└── 报告/
```

1. 校验课程目标配置与成绩（默认 `min` 木桶理论）：

```bash
python scripts/check_attainment_config.py 配置数据/config.json \
  --grades grades.csv \
  --out-dir 校验结果/配平校验
```

2. 生成独立 Excel 计算表（无公式数值版）：

```bash
python scripts/render_attainment_template.py 配置数据/config.json \
  --grades grades.csv \
  --output 计算表/课程目标达成值计算及分数明细.xlsx
```

3. 生成 2026 版 Word 报告：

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

## 配置文件最小示例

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
      "assessment_content": "填写考核内容。",
      "assessment_method": "期末考核\n平时作业\n课堂表现",
      "assessment_task": "选择题",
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

## 核心计算口径

```text
评价依据实得分 = 原始分 / 原始满分 × 目标分值
评价依据达成值 = 评价依据平均实得分 / 目标分值
课程目标达成评价值 = sum(评价依据达成值 × 评价依据权重)
整体课程目标达成值（默认 min 木桶理论） = min(各课程目标达成评价值)
整体课程目标达成值（可选 weighted 模式） = sum(课程目标达成评价值 × 目标权重)
```

## 学习外校模板

```bash
python scripts/build_report_template_from_source.py 外校课程目标达成报告.docx \
  --output templates/课程目标达成评价报告_空模板_某校版.docx \
  --manifest references/report-template-manifest_某校版.json

python scripts/verify_report_template.py templates/课程目标达成评价报告_空模板_某校版.docx \
  --manifest references/report-template-manifest_某校版.json

python scripts/render_report_template.py 配置数据/config.json \
  --check-json 校验结果/配平校验/attainment_check.json \
  --metadata 配置数据/report_metadata.json \
  --template templates/课程目标达成评价报告_空模板_某校版.docx \
  --output 报告/课程目标达成评价报告.docx

python scripts/verify_report_output.py 报告/课程目标达成评价报告.docx \
  --config 配置数据/config.json \
  --check-json 校验结果/配平校验/attainment_check.json \
  --metadata 配置数据/report_metadata.json \
  --template-manifest references/report-template-manifest_某校版.json
```

## 隐私提醒

上传到公开仓库前请确认不要提交真实学生名单、成绩明细、教师隐私材料、学校内部审核文件、学校专属模板或未授权的原始报告。
