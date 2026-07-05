# 模板目录

本目录提交的是去除学校信息的示例空模板，用于让公开仓库克隆后可以直接测试完整流程。

已跟踪的示例模板：

```text
templates/课程目标达成评价报告_空模板.docx
templates/课程目标达成值计算及分数明细_空模板.xlsx
references/report-template-manifest.json
```

这些模板不得包含真实学校名称、学院名称、教师姓名、学生名单、成绩数据或本机私有路径。

如果要使用某个学校的专属模板，请任选一种方式：

1. 将本校 Word 报告模板或往年成品报告上传后，用 `scripts/build_report_template_from_source.py` 剥离为空模板。
2. 将学校专属模板保存在私有 skill library 或本地目录中。
3. 在渲染命令中用 `--template` 和 `--template-manifest` 显式指定学校专属模板。

`.gitignore` 会忽略其他 `.docx/.xlsx` 模板，避免误提交学校专属版式或含隐私来源的模板。
