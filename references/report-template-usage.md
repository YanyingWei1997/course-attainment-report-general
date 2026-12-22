# 课程目标达成评价报告模板使用说明（通用 2026 版）

## 模板位置

默认 Word 报告模板（不绑定任何固定院校名称）：

```text
templates/课程目标达成评价报告_空模板.docx
references/report-template-manifest.json
```

配套脚本：

- `scripts/build_report_template_from_source.py`（默认剥离固定院校名、移除顶部“附件5”、并将静态图 1 升级为原生 Word 柱状图）
- `scripts/verify_report_template.py`
- `scripts/render_report_template.py`
- `scripts/verify_report_output.py`

## 上传外校模板学习流程

1. 检查源文件是否含学生名单、成绩或教师隐私信息；含隐私时只用于剥离模板，不保存到通用仓库。
2. 运行构建脚本生成独立命名的空模板和 manifest：

```bash
python scripts/build_report_template_from_source.py 外校课程目标达成报告.docx \
  --output templates/课程目标达成评价报告_空模板_某校版.docx \
  --manifest references/report-template-manifest_某校版.json
```

若需要保留源模板中的学校名称，可追加 `--keep-institution`。

3. 校验新模板：

```bash
python scripts/verify_report_template.py \
  templates/课程目标达成评价报告_空模板_某校版.docx \
  --manifest references/report-template-manifest_某校版.json \
  --allow-institution
```

4. 渲染与校验正式报告时显式传入 `--template` 和 `--template-manifest`。

## 2026 默认模板结构

- **3 个 section**（竖向 → 横向 → 竖向），移除旧版第六部分明细截图页（兼容旧版 4-section 模板时可选传 `--detail-image`）。
- **6 个表**，列结构 `[8, 4, 13, 8, 4, 2]`：
  1. 课程基本情况表（6×8）：含“课程考核主要形式”与末尾提示行、“课程目标达成度期望值”。
  2. 课程目标及评价方法表（4×4）：列头为“课程目标 / 支撑毕业要求指标点 / 考核内容 / 考核方式”。
  3. 课程目标期末考试分布表（6×13）：双行表头、5 组题型（题号/分值）列、`合计` 行首两列合并。
  4. 课程考核成绩评价结果表（11×8）：默认 2026 木桶理论（列 1 仅显示 `课程目标1`，末行取达成最小值；可切回 `weighted` 模式）。
  5. 课程考核成绩评价分析表（4×4）。
  6. 上一次考核问题、改进措施及成效表（4×2，围绕课程教学改进）。
- **1 个原生可编辑 Word 柱状图**（尺寸 `6616700 × 3657600` EMU，蓝 `#5B9BD5` 达成度 + 橙 `#ED7D31` 期望值，开启顶部数值标签，底部图例，无外部 Excel 链接）。

## 填充与校验要求

- 动态适配 1、2、3、4 或更多课程目标，表 2、表 3、表 4、表 5 行数及图 1 分类同步变化。
- 表 4 达成值、图 1 达成度均保留 **3 位小数**；实际平均分保留 2 位小数；评价依据权重采用紧凑百分比（整数不保留 `.00`）。
- 第四部分标题单独新页开始并与表 4 同页；`图1` 柱状图单独新页开始并与图注同页。
- 学年学期仅起止年份后两位和学期值加下划线；课程类别整行连续下划线；考核形式“其他（√）”仅同行补充内容加下划线。
- 正式报告不得残留 `【...】` 占位符、示例数据或未指定的固定院校名称；运行 `verify_report_output.py` 必须返回 `ok: true` 且 `errors: []`。
- 表 5（评价分析）为内联固定列宽表（非浮动），表 6（上一次考核改进措施及效果）锁定左窄右宽固定列宽（`1600 + 6637 dxa`）防变形；表 6 内容必须满足：**问题具体且凝练（左侧 8–18 字短句、不超 24 字）、措施具体可执行（2–3 行可落地动作）、内容真实不编造（必须来自真实往年记录或用户确认）、跨课程通用（不绑定单一学科）**。
