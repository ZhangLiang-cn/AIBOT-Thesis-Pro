---
name: thesis-reference-management
display_name: 文献与引用核验
display_name_en: Reference & Citation Audit
description: 整理 RIS、BibTeX、CSL 文献，检查重复 DOI、缺失字段，并核验文内引用与参考文献。
description_zh: 整理 RIS、BibTeX、CSL 文献，检查重复 DOI、缺失字段，并核验文内引用与参考文献。
description_en: Organize RIS, BibTeX and CSL records; audit duplicate DOIs, missing fields and citation consistency.
version: 1.0.0
author: "AIBOT研发与探索"
examples_zh:
  - "检查我导出的 RIS 文献是否有重复 DOI。"
  - "核对论文里的文内引用和文末参考文献。"
  - "整理这些文献为可筛选的综述矩阵。"
examples_en:
  - "Check my RIS export for duplicate DOIs."
  - "Compare in-text citations with the bibliography."
  - "Turn these references into a review matrix."
---

# 文献与引用核验技能

## 本地检查
使用 `python scripts/thesis_assistant.py reference-audit <file.ris|file.bib|file.json>`，生成 JSON 核验报告和 CSV 文献矩阵。对 DOCX 中常见数字引用可运行 `python scripts/thesis_assistant.py citation-audit <paper.docx>`，结果仅为启发式匹配。

## 在线核验
1. 对 DOI 使用 DOI.org、Crossref、OpenAlex 或出版商官网核对。
2. 比对题名、作者、年份、期刊/会议、卷期页码和 DOI。
3. 标记“已核实、部分核实、待核验、疑似重复、无法访问”。
4. 不因 DOI 语法正确就认定文献真实。

## 文内引用
- 对数字顺序编码引用，核对引用编号是否存在对应文末条目。
- 对著者—出版年制，核对作者与年份。
- 对无法可靠解析的复杂引用格式，列出人工复核清单。

## 规范
国家标准 GB/T 7714—2025 已于 2026-07-01 实施，但各校可能有过渡要求。必须按学校当前正式文件确定采用版本。
