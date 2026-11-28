---
name: thesis-guideline-engine
display_name: 高校论文规范规则库
display_name_en: University Thesis Guideline Engine
description: 从学校官方 PDF、DOCX 和模板提取规则，建立带版本、来源、生效日期和核验状态的规则包。
description_zh: 从学校官方 PDF、DOCX 和模板提取规则，建立带版本、来源、生效日期和核验状态的规则包。
description_en: Extract rules from official university PDFs, DOCX files and templates with versioned sources and verification status.
version: 1.0.0
author: "AIBOT研发与探索"
examples_zh:
  - "从这份学校论文规范 PDF 提取排版要求。"
  - "比较学校旧版和新版论文规范有哪些变化。"
  - "把学院补充要求合并进学校规则包。"
examples_en:
  - "Extract formatting rules from this university guideline PDF."
  - "Compare the old and new thesis guideline versions."
  - "Merge department-specific rules into the university rule pack."
---

# 高校论文规范规则库技能

## 规则来源层级
国家标准基线 → 学校正式规范 → 学院/专业细则 → 学校官方 Word 模板 → 用户指定导师模板。不同来源冲突时必须展示冲突，不得自动覆盖。

## 规范文本提取
- PDF：`python scripts/thesis_assistant.py extract-guideline <guideline.pdf> --output <guideline.txt>`。
- DOCX：同一命令支持 DOCX 模板/规范文本提取。
- DOCX 模板：`extract-template` 只提取样式与页面设置候选值，不会自动认定为官方规范。

## 规则包字段
至少包含 schema_version、rule_pack.id/name/version/verification_status、学校/学院/学科/学位/论文类型适用范围、source_url、source_file_hash、effective_from/effective_to、last_verified_at、format、structure、references 和 notes。

## 核验状态
- `official-verified`：官方来源、版本和适用范围已核验。
- `official-source-needs-review`：有官方来源，但规则抽取尚未完成核验。
- `user-uploaded-template-unverified`：用户上传模板提取，尚未验证官方性。
- `community-contributed-unverified`：社区贡献，尚未核验。
- `reference-only`：国家标准参考基线，不代表完整学校规则。

## 更新与冲突
保存原始文件名、URL、文件哈希、发布日期、生效日期、采集时间和页码。新旧版本并存；旧版本不能静默替换。规则变更后必须重跑测试样例。
