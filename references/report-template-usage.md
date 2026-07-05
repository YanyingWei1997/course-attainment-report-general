# 课程目标达成评价报告模板使用说明

## 模板位置

默认 Word 报告模板：

```text
templates/课程目标达成评价报告_空模板.docx
```

该模板是从用户提供的正式课程目标达成评价报告中剥离出的通用复刻底版，不绑定固定学校、学院、专业、教师、课程或班级。生成报告时必须基于该 docx 复制填充，不得从空白 Word 文档重新排版。

模板清单：

```text
references/report-template-manifest.json
```

模板构建脚本：

```text
scripts/build_report_template_from_source.py
```

模板校验脚本：

```text
scripts/verify_report_template.py
```

正式报告渲染脚本：

```text
scripts/render_report_template.py
```

正式报告校验脚本：

```text
scripts/verify_report_output.py
```

若用户后续提供新的学校或学院报告样式，必须先运行构建脚本剥离新模板，再运行校验脚本通过后，才能替换 `templates/课程目标达成评价报告_空模板.docx`。

默认不要直接替换内置模板。若只是新增某个学校、学院或专业的样式，应另存为独立模板文件，例如：

```text
templates/课程目标达成评价报告_空模板_某校版.docx
references/report-template-manifest_某校版.json
```

只有用户明确要求“设为默认模板”时，才覆盖 `templates/课程目标达成评价报告_空模板.docx`。

## 上传新模板学习流程

当用户上传其他学校已有课程目标达成评价报告、空白模板或往年成品报告时，按以下步骤处理：

1. 先检查源文件是否含学生名单、成绩、教师个人信息或旧外部链接；含隐私时只用于剥离空模板，不长期保存源文件到 skill 资产。
2. 用 `scripts/build_report_template_from_source.py` 剥离固定课程数据、学生数据、旧图表外链和固定校名，生成独立命名的空模板。
3. 同步生成 manifest，记录该模板的 section、表格、图表和图片占位结构。
4. 运行 `scripts/verify_report_template.py --manifest ...` 校验新模板。
5. 若新模板仍符合本 skill 的报告合同，即保留课程基本情况、课程目标及评价方法、任务分布、达成评价结果、改进措施和明细图等核心位置，可在正式渲染时通过 `--template` 指定该模板。
6. 若新模板结构明显不同，应先输出模板结构清单和字段映射方案，再决定是否新增学校专用渲染逻辑；不得强行用默认渲染脚本覆盖错位字段。

示例命令：

```bash
python /Users/ying/.codex/skills/course-attainment-report-general/scripts/build_report_template_from_source.py 外校课程目标达成报告.docx \
  --output /Users/ying/.codex/skills/course-attainment-report-general/templates/课程目标达成评价报告_空模板_某校版.docx \
  --manifest /Users/ying/.codex/skills/course-attainment-report-general/references/report-template-manifest_某校版.json

python /Users/ying/.codex/skills/course-attainment-report-general/scripts/verify_report_template.py \
  /Users/ying/.codex/skills/course-attainment-report-general/templates/课程目标达成评价报告_空模板_某校版.docx \
  --manifest /Users/ying/.codex/skills/course-attainment-report-general/references/report-template-manifest_某校版.json
```

## 模板结构

模板必须完整保留原报告的页面、段落、表格和图表占位结构：

- 标题与学期信息。
- 一、课程基本情况。
- 二、课程目标及评价方法。
- 三、课程目标期末考试考核任务分布。
- 四、课程目标达成评价结果。
- 图1 课程目标达成评价值柱状图占位。
- 五、课程总结与改进措施。
- 六、课程目标达成值计算及分数明细。

模板包含 4 个 section，其中第 2 个 section 为横向页面，用于放置课程目标达成评价结果表和柱状图。不得删除 section break，不得把整份报告改成单一页面方向。

模板包含 6 个表，表格数量、顺序和基础列数必须保持：

1. 课程基本情况表。
2. 课程目标及评价方法表。
3. 课程目标期末考试考核任务分布表。
4. 课程考核成绩评价结果表。
5. 课程目标达成情况、问题与改进建议表。
6. 上一次考核问题、改进措施及成效表。

模板还包含两个关键绘图对象：

- `图1` 前的原生 Word 图表对象，尺寸必须保留为原报告尺寸，用于展示各课程目标达成值和期望值。
- 第六部分的“课程目标达成值计算及分数明细”截图占位图，必须替换为正式 Excel 明细表的截图或图片导出，不得删除该位置后只写附件说明。

## 填充规则

1. 基本信息来自课程大纲、考核方案、成绩材料或用户说明。
2. 课程目标、毕业要求、考核内容和考核方式来自课程大纲或合理性审核表。
3. 考核任务分布表必须与期末考试、课程设计、项目任务或实操任务的实际口径一致。
4. 达成评价结果表必须使用已经通过配平校验的 M 配置和成绩汇总。
5. 课程总结与改进措施必须围绕每个课程目标的达成值、薄弱评价依据和后续教学改进展开。
6. Word 图表必须使用与 Excel `绘图` sheet 一致的数据：横轴为课程目标，系列为“达成度”和“期望值”；数值保留两位小数，图表位置、大小、图注位置不变。
7. 第六部分必须嵌入基于 `课程目标达成值计算及分数明细_空模板.xlsx` 生成的正式明细表图片；图片位置、宽度和页面结构沿用模板。
8. 正式报告不得残留 `【...】` 占位符，也不得残留原模板课程数据或固定院校名称。

正式报告必须使用 `scripts/render_report_template.py` 生成。不要为某一门课写一次性 Word 生成脚本；如确实需要补充学校名称、学院、教研室、课程类别、人数、考核形式、来源说明、达成情况或改进措施，应写入 `report_metadata.json`，再交给通用渲染脚本读取。

推荐元数据文件结构：

```json
{
  "institution_name": "学校名称",
  "open_unit": "开课单位名称",
  "teaching_office": "教研室或课程组名称",
  "course_category": "专业选修",
  "selected_count": 109,
  "evaluated_count": 109,
  "expected_value": 0.7,
  "assessment_form_text": "其他（√）考核形式名称",
  "evidence_sources": {
    "M1": ["课堂表现：课堂表现及考勤记录", "期末成绩：期末考试"]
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
      "problem": "问题 1：...",
      "measure": "改进措施 1：...",
      "effect": "成效 1：..."
    }
  ]
}
```

## 动态扩展

模板原始结构适合 3 个课程目标。实际课程目标数量不等于 3 时：

- 少于 3 个目标：删除多余目标行，不得留空假目标。
- 多于 3 个目标：复制目标行或表格区块，保持栏目一致。
- 每个目标的评价依据数量不同时：按实际评价依据动态增删行，不能为了贴合模板而改变权重或成绩口径。
- 只有 `M1` 时，报告仍必须保留完整章节、图表和第六部分明细图。
- 有 `M3`、`M4` 或更多目标时，报告表格、图表和文字分析必须同步扩展，不能只在 Excel 明细中体现。

动态扩展时必须优先复制模板中的既有行样式和单元格边框，不得新建无样式表格。表 4 的课程目标列、评价依据列和目标达成评价值列应按同一目标合并或视觉上连续呈现；目标数量变化后，整体课程目标达成值行仍位于表 4 最后一行。

## 质量检查

生成正式报告前必须检查：

- 运行 `scripts/verify_report_template.py templates/课程目标达成评价报告_空模板.docx`，模板校验结果必须为 `ok: true`。
- 不残留 `【...】` 占位符，除非用户明确要求输出空模板。
- 不残留其他课程的课程名、班级、教师、达成值或图表数据。
- 不残留指向旧 Excel 文件或本机旧路径的外部图表链接。
- 报告中的课程目标达成值与 Excel 计算表一致。
- 达成评价结果表中的目标权重、评价依据权重、目标分值、赋分关系已经配平。
- 课程总结与改进措施能对应具体课程目标，不使用泛泛表述。
- 报告必须保留 4 个 section、6 个表、1 个 Word 图表对象和 1 个第六部分明细表图片占位或正式图片。
- 正式报告必须运行 `scripts/verify_report_output.py`，校验结果必须为 `ok: true`，且 `errors` 为空。
- 动态目标数量必须通过报告级验证：只有 `M1`、有 `M1-M3`、有 `M1-M4` 时，表 2、表 3、表 4、表 5 行数和图表分类必须与实际目标数量一致。

推荐校验命令：

```bash
python /Users/ying/.codex/skills/course-attainment-report-general/scripts/verify_report_template.py \
  /Users/ying/.codex/skills/course-attainment-report-general/templates/课程目标达成评价报告_空模板.docx

python /Users/ying/.codex/skills/course-attainment-report-general/scripts/verify_report_output.py \
  报告/课程目标达成评价报告.docx \
  --config 配置数据/config.json \
  --check-json 校验结果/配平校验/attainment_check.json \
  --metadata 配置数据/report_metadata.json \
  --detail-image 预览图/课程目标达成值计算及分数明细.png
```

若正式报告使用的是上传学习得到的新模板，还必须显式指定模板和 manifest：

```bash
python /Users/ying/.codex/skills/course-attainment-report-general/scripts/render_report_template.py 配置数据/config.json \
  --check-json 校验结果/配平校验/attainment_check.json \
  --detail-image 预览图/课程目标达成值计算及分数明细.png \
  --metadata 配置数据/report_metadata.json \
  --template /Users/ying/.codex/skills/course-attainment-report-general/templates/课程目标达成评价报告_空模板_某校版.docx \
  --output 报告/课程目标达成评价报告.docx

python /Users/ying/.codex/skills/course-attainment-report-general/scripts/verify_report_output.py 报告/课程目标达成评价报告.docx \
  --config 配置数据/config.json \
  --check-json 校验结果/配平校验/attainment_check.json \
  --metadata 配置数据/report_metadata.json \
  --detail-image 预览图/课程目标达成值计算及分数明细.png \
  --template-manifest /Users/ying/.codex/skills/course-attainment-report-general/references/report-template-manifest_某校版.json
```

正式报告生成后，应再人工或脚本检查：

- `【` 和 `】` 不存在。
- 原课程名、原班级、原教师、旧学生名单、旧达成值不出现。
- 图表数据与 Excel `绘图` sheet 完全一致。
- 第六部分嵌入的是本次课程的明细表图，不是模板占位图。
