# 通用课程目标达成度报告 Skill

这个仓库保存一个可复用的 Codex skill：`course-attainment-report-general`。它用于根据课程大纲、考核审核材料、成绩登分册和报告模板，生成：

- 课程目标达成值计算及分数明细 Excel
- 课程目标达成评价报告 Word
- 配平校验结果
- 报告明细截图或预览图

该版本是通用流程仓库，不绑定任何固定学校。学校名、学院名、开课单位、教研室、课程类别、考核形式等内容都应来自本次材料、`config.json` 或 `report_metadata.json`。

注意：这个通用仓库可以提交去除学校信息的示例模板，便于克隆后直接测试流程；但不提交任何学校专属模板、真实课程材料、真实学生名单或成绩数据。

## 适用场景

适用于以下教学归档任务：

- 课程目标达成度计算
- 课程目标达成评价报告生成
- 多课程目标 M1、M2、M3、M4 动态计算
- 平时作业、课堂表现、实验/实训、期末考试或课程设计成绩归因
- 根据学校模板复刻 Word 报告格式
- 根据 Excel 模板输出无公式痕迹的正式计算表
- 外校模板上传后学习并生成新的空模板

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

## 至少需要哪些材料

要达到当前这种“可计算、可配平、可复刻、可校验”的效果，建议至少准备以下材料。

| 材料 | 必要性 | 用途 |
|---|---:|---|
| 课程教学大纲 | 必需 | 提取课程目标、毕业要求指标点、课程目标权重、考核结构 |
| 课程考核内容合理性审核表 | 强烈建议 | 校验每个课程目标对应的评价依据、权重、目标分值和赋分 |
| 考核方式改革审批表 | 建议 | 解释考核形式，如课程设计、项目报告、机考、实操等 |
| 成绩登分册 | 必需 | 提取课堂表现、考勤、平时作业、实验/实训、期末或课程设计成绩 |
| 期末总评成绩单 | 强烈建议 | 校验学生名单、平时成绩、期末成绩、总评成绩和参评人数 |
| 试卷分析表或考核质量分析表 | 建议 | 支撑报告中的成绩分析、问题和改进建议 |
| 学校 Word 报告模板或往年报告 | 建议 | 复刻学校要求的报告版式；没有时可使用仓库中的脱敏示例模板，但不能保证符合本校版式 |
| Excel 达成值计算表模板 | 已提供脱敏示例 | 用于生成正式计算明细表；如学校有专属表样，应替换为本校模板 |
| `config.json` | 必需 | 存储课程目标、权重、评价依据、目标分值、赋分、成绩列映射 |
| `grades.csv` | 必需 | 存储学生学号、姓名和各评价依据原始成绩 |
| `report_metadata.json` | 强烈建议 | 存储学校名、开课单位、课程类别、人数、考核形式、来源说明和改进建议 |

## 缺少材料会产生什么影响

| 缺少内容 | 可能结果 |
|---|---|
| 缺少课程大纲 | 无法确认课程目标、毕业要求和目标权重，只能生成草稿或待确认配置 |
| 缺少合理性审核表 | 评价依据权重、目标分值和赋分难以严格对上，正式报告可能无法通过配平校验 |
| 缺少作业或实验明细 | 只能用平时总评近似替代，无法追溯到具体作业、实验或项目任务 |
| 缺少课堂表现或考勤记录 | 课堂表现只能留空、使用已有课堂表现列，或按用户指定规则补算 |
| 缺少期末考试或课程设计成绩 | 无法完成终结性评价部分，课程目标达成值会不完整 |
| 缺少期末总评成绩单 | 学生名单、参评人数和总评成绩无法交叉核对，容易出现漏人或重复 |
| 缺少原始满分说明 | 默认按百分制处理，若实际不是 100 分制，会导致折算错误 |
| 缺少报告元数据 | 报告标题、开课单位、课程类别、考核形式、人数等可能为空或使用通用占位 |
| 缺少学校 Word 模板 | 可以用脱敏示例模板跑通流程，但无法完全复刻某个学校的版式要求 |
| 缺少来源说明 | 报告可计算，但归档可追溯性不足，审核时可能需要补充说明 |

## 安装依赖

建议使用 Python 3.10 以上版本。

```bash
pip install -r requirements.txt
```

如果在 Codex 桌面环境中运行，可直接使用 Codex 自带的 Python 运行时和依赖。

## 快速开始

准备一个中文交付文件夹：

```text
课程目标达成度报告生成结果_YYYYMMDD/
├── 配置数据/
├── 校验结果/
│   └── 配平校验/
├── 计算表/
├── 预览图/
└── 报告/
```

先校验课程目标和成绩配置：

```bash
python scripts/check_attainment_config.py 配置数据/config.json \
  --grades grades.csv \
  --out-dir 校验结果/配平校验
```

再生成 Excel 计算表：

```bash
python scripts/render_attainment_template.py 配置数据/config.json \
  --grades grades.csv \
  --output 计算表/课程目标达成值计算及分数明细.xlsx
```

生成 Word 报告：

```bash
python scripts/render_report_template.py 配置数据/config.json \
  --check-json 校验结果/配平校验/attainment_check.json \
  --detail-image 预览图/课程目标达成值计算及分数明细.png \
  --metadata 配置数据/report_metadata.json \
  --output 报告/课程目标达成评价报告.docx
```

最后校验正式报告：

```bash
python scripts/verify_report_output.py 报告/课程目标达成评价报告.docx \
  --config 配置数据/config.json \
  --check-json 校验结果/配平校验/attainment_check.json \
  --metadata 配置数据/report_metadata.json \
  --detail-image 预览图/课程目标达成值计算及分数明细.png
```

校验结果必须满足：

```text
ok: true
errors: []
```

## 配置文件最小示例

`config.json` 至少要包含课程基本信息、课程目标和评价依据。

```json
{
  "course": {
    "name": "示例课程名称",
    "code": "COURSE-CODE",
    "term": "2025-2026-2",
    "teacher": "任课教师姓名",
    "classes": "专业年级班级"
  },
  "prefer_integer_evidence_weights": true,
  "objectives": [
    {
      "id": "M1",
      "name": "目标1：填写课程目标文本。",
      "target_weight": 0.5,
      "graduation_requirement": "填写支撑的毕业要求指标点。",
      "assessment_content": "填写考核内容。",
      "assessment_method": "课堂表现、平时作业、期末考试",
      "assessment_task": "综合考核任务",
      "evidence": [
        {
          "id": "classroom",
          "label": "课堂表现",
          "evidence_weight": 0.2,
          "target_score": 50,
          "assigned_points": 10,
          "raw_column": "M1课堂表现",
          "raw_max": 100
        }
      ]
    }
  ]
}
```

`grades.csv` 至少包含：

```csv
学号,姓名,M1课堂表现,M1平时作业,M1期末考试
20250000001,学生甲,90,95,88
```

`report_metadata.json` 建议包含：

```json
{
  "institution_name": "学校名称",
  "open_unit": "开课单位名称",
  "teaching_office": "教研室或课程组名称",
  "course_category": "专业选修",
  "selected_count": 50,
  "evaluated_count": 50,
  "expected_value": 0.7,
  "assessment_form_text": "其他（√）考核形式名称",
  "evidence_sources": {
    "M1": [
      "课堂表现：课堂表现及考勤记录",
      "平时作业：平时作业1、2",
      "期末考试：期末考试"
    ]
  }
}
```

## 核心计算口径

配平公式：

```text
赋分 = 评价依据权重 × 目标分值
某个 M 的赋分合计 = 该 M 的目标权重 × 100
全部 M 的赋分合计 = 100
```

达成度公式：

```text
评价依据达成值 = 评价依据平均实得分 / 评价依据目标分值
课程目标达成评价值 = sum(评价依据达成值 × 评价依据权重)
整体课程目标达成值 = sum(课程目标达成评价值 × 课程目标权重)
```

格式要求：

- 整数百分比显示为 `10%`、`20%`、`50%`
- 非整数百分比显示为 `9.09%`
- 正式 Excel 不保留公式痕迹，只保留数值
- 正式 Word 不残留 `【...】` 占位符
- 新生成文件夹尽可能使用中文名

## 学习外校模板

如果其他学校有自己的 Word 报告模板或往年成品报告，可以上传后生成新的模板：

```bash
python scripts/build_report_template_from_source.py 外校课程目标达成报告.docx \
  --output templates/课程目标达成评价报告_空模板_某校版.docx \
  --manifest references/report-template-manifest_某校版.json
```

校验新模板：

```bash
python scripts/verify_report_template.py templates/课程目标达成评价报告_空模板_某校版.docx \
  --manifest references/report-template-manifest_某校版.json
```

使用新模板生成报告：

```bash
python scripts/render_report_template.py 配置数据/config.json \
  --check-json 校验结果/配平校验/attainment_check.json \
  --detail-image 预览图/课程目标达成值计算及分数明细.png \
  --metadata 配置数据/report_metadata.json \
  --template templates/课程目标达成评价报告_空模板_某校版.docx \
  --output 报告/课程目标达成评价报告.docx
```

使用新模板校验报告：

```bash
python scripts/verify_report_output.py 报告/课程目标达成评价报告.docx \
  --config 配置数据/config.json \
  --check-json 校验结果/配平校验/attainment_check.json \
  --metadata 配置数据/report_metadata.json \
  --detail-image 预览图/课程目标达成值计算及分数明细.png \
  --template-manifest references/report-template-manifest_某校版.json
```

注意：如果外校模板章节、表格和图表结构与默认报告差异很大，应先整理字段映射方案，再扩展渲染脚本。不要强行套默认脚本，否则可能出现表格错位、标题错页、图表数据不更新等问题。

通用仓库只跟踪已脱敏的示例模板。学校专属模板应放入私有模板库或本地目录，不要提交到通用仓库。

## 输出结果

推荐输出结构：

```text
课程目标达成度报告生成结果_YYYYMMDD/
├── 报告/
│   └── 课程目标达成评价报告.docx
├── 计算表/
│   └── 课程目标达成值计算及分数明细.xlsx
├── 预览图/
│   └── 课程目标达成值计算及分数明细.png
├── 配置数据/
│   ├── config.json
│   └── report_metadata.json
└── 校验结果/
    └── 配平校验/
        └── attainment_check.json
```

## 常见问题

### 为什么不能只给最终成绩单？

只给最终成绩单通常只能计算总评结果，不能判断每个课程目标对应哪些作业、实验、课堂表现或期末任务，也无法保证课程目标达成值和大纲、审核表完全对齐。

### 为什么要有合理性审核表？

审核表能说明评价依据、课程目标、目标分值和赋分之间的对应关系。缺少它时，脚本可以根据配平规则推断，但正式归档时需要人工确认。

### 为什么正式 Excel 不保留公式？

很多学校归档要求成绩表不能有公式痕迹，防止打开环境不同导致公式重算或显示异常。因此正式版输出为数值版；如需公式版，应另存。

### 如果校验有 warning 能不能交付？

不建议。`warnings` 通常意味着权重、赋分、来源口径或成绩映射仍有不确定项。正式报告应继续修正到 `warnings` 为空。

## 隐私提醒

上传到 GitHub 前请确认不要提交真实学生名单、成绩明细、教师隐私材料、学校内部审核文件、学校专属模板或未授权的原始报告。这个通用仓库只应保存 skill、脚本、配置说明、模板学习流程和已脱敏示例模板。
