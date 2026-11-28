---
name: thesis-docx-formatting
display_name: Word论文智能排版
display_name_en: DOCX Thesis Formatting
description: 解析 Word 论文结构，按确认的规则修改样式和页边距，进行正文指纹保护并输出检测报告。
description_zh: 解析 Word 论文结构，按确认的规则修改样式和页边距，进行正文指纹保护并输出检测报告。
description_en: Inspect DOCX structure, apply confirmed styles and margins, protect text fingerprints and create audit reports.
version: 1.0.0
author: "AIBOT研发与探索"
examples_zh:
  - "按我上传的学校模板排版这份论文。"
  - "先检查 Word 论文格式，给我变更预览，不要直接修改。"
  - "排版后检查正文内容是否保持不变。"
examples_en:
  - "Format this thesis using my uploaded university template."
  - "Audit my DOCX and preview changes without applying them."
  - "Verify that text remains unchanged after formatting."
---

# Word 论文智能排版技能

## 前置检查
先运行 `python scripts/thesis_assistant.py doctor`。缺少 python-docx 时，先告知用户依赖和安装行为，获得明确授权后才运行 `setup --yes`。

## 标准流程
1. `inspect <input.docx>`：读取段落、样式、表格、分节、页边距和正文指纹。
2. 如果用户提供模板，运行 `extract-template <template.docx> --output <rules.json>`，将提取结果标记为用户模板待核验。
3. 根据已确认规则生成规则 JSON，执行 `rules-validate <rules.json>`。
4. `audit <input.docx> --rules <rules.json>`：输出 JSON 与 Markdown 检测报告。
5. `format <input.docx> --rules <rules.json> --output <new.docx>`：默认只 dry-run。
6. 展示变更项，获得用户明确确认后执行同一命令并增加 `--apply`。
7. 再次 inspect，确认 `text_fingerprint_before` 与 `text_fingerprint_after` 一致。
8. 若本机已安装 LibreOffice，使用 `export-pdf` 导出 PDF；目录和页码域需在 Word/WPS 中更新。

## 内容保护
- 原文件只读，输出到新文件。
- 正文指纹不一致时，脚本删除输出文件并终止交付。
- 默认仅修改规则明确配置的页面设置和样式。
- 目录域、页码域需在 Word/WPS 中更新。
- 复杂公式、文本框、SmartArt、嵌入对象、修订痕迹和浮动图形必须人工复核。

## 盲审脱敏
先生成精确脱敏词条清单并预览，用户确认后才运行 `redact --apply`。对拆分 run、图片 OCR、批注、修订历史和嵌入对象不得声称已完全脱敏。
