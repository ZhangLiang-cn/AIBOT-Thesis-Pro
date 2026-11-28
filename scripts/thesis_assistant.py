#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""论文助手专业版 - deterministic local document tools.

The CLI never overwrites the input file. Mutating commands require --apply and
write to a separate output path. Network access is not used by this script.
"""
from __future__ import annotations
import argparse
import csv
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, Iterable, List, Tuple
import xml.etree.ElementTree as ET

VERSION = "1.0.0"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W_NS}


def now_iso() -> str:
    return datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds")


def emit(data: Any) -> None:
    print(json.dumps(data, ensure_ascii=False, indent=2, default=str))


def fail(message: str, code: int = 2) -> None:
    print(f"ERROR: {message}", file=sys.stderr)
    raise SystemExit(code)


def require_docx():
    try:
        from docx import Document  # type: ignore
        from docx.shared import Cm, Pt  # type: ignore
        from docx.enum.text import WD_ALIGN_PARAGRAPH  # type: ignore
        from docx.oxml import OxmlElement  # type: ignore
        from docx.oxml.ns import qn  # type: ignore
        return Document, Cm, Pt, WD_ALIGN_PARAGRAPH, OxmlElement, qn
    except Exception as exc:
        fail("缺少 python-docx。先运行 doctor；获得用户明确授权后，再执行 setup 安装依赖。原文件未被修改。详情：" + str(exc), 4)


def iter_paragraphs(container) -> Iterable[Any]:
    """Yield paragraphs from body/tables and only headers/footers that already exist.

    Accessing python-docx section.header/footer can create empty parts. We first
    inspect sectPr references so read-only operations do not mutate the package.
    """
    if hasattr(container, "paragraphs"):
        for p in container.paragraphs:
            yield p
    if hasattr(container, "tables"):
        for table in container.tables:
            for row in table.rows:
                for cell in row.cells:
                    yield from iter_paragraphs(cell)
    if hasattr(container, "sections"):
        from docx.oxml.ns import qn  # type: ignore
        seen_parts = set()
        for section in container.sections:
            sect_pr = section._sectPr
            for ref in sect_pr.findall(qn("w:headerReference")):
                kind = ref.get(qn("w:type"), "default")
                part = section.first_page_header if kind == "first" else (section.even_page_header if kind == "even" else section.header)
                marker = id(part._element)
                if marker in seen_parts: continue
                seen_parts.add(marker)
                for p in part.paragraphs: yield p
                for table in part.tables:
                    for row in table.rows:
                        for cell in row.cells: yield from iter_paragraphs(cell)
            for ref in sect_pr.findall(qn("w:footerReference")):
                kind = ref.get(qn("w:type"), "default")
                part = section.first_page_footer if kind == "first" else (section.even_page_footer if kind == "even" else section.footer)
                marker = id(part._element)
                if marker in seen_parts: continue
                seen_parts.add(marker)
                for p in part.paragraphs: yield p
                for table in part.tables:
                    for row in table.rows:
                        for cell in row.cells: yield from iter_paragraphs(cell)


def docx_text_fingerprint(path: Path) -> Dict[str, Any]:
    """Hash visible text nodes in document/header/footer/notes/comments XML parts."""
    relevant = re.compile(r"^word/(document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$")
    parts: Dict[str, str] = {}
    with zipfile.ZipFile(path, "r") as zf:
        for name in sorted(zf.namelist()):
            if not relevant.match(name):
                continue
            try:
                root = ET.fromstring(zf.read(name))
                values = []
                for node in root.iter():
                    if node.tag == f"{{{W_NS}}}t":
                        values.append(node.text or "")
                parts[name] = "\u241e".join(values)
            except ET.ParseError:
                parts[name] = "[XML_PARSE_ERROR]"
    canonical = json.dumps(parts, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return {"sha256": hashlib.sha256(canonical.encode("utf-8")).hexdigest(), "parts": list(parts.keys()), "part_count": len(parts)}


def load_rules(path: Path) -> Dict[str, Any]:
    try:
        data = json.loads(path.read_text(encoding="utf-8-sig"))
    except Exception as exc:
        fail(f"规则文件无法读取：{path}；{exc}")
    errors = validate_rules_obj(data)
    if errors:
        fail("规则文件不符合规则结构：\n- " + "\n- ".join(errors))
    return data


def validate_rules_obj(data: Any) -> List[str]:
    errors: List[str] = []
    if not isinstance(data, dict):
        return ["根节点必须是 JSON 对象"]
    if data.get("schema_version") != "1.0":
        errors.append("schema_version 必须为 1.0")
    pack = data.get("rule_pack")
    if not isinstance(pack, dict):
        errors.append("缺少 rule_pack 对象")
    else:
        for key in ("id", "name", "version", "verification_status"):
            if not pack.get(key):
                errors.append(f"rule_pack.{key} 为必填项")
    if not isinstance(data.get("format", {}), dict):
        errors.append("format 必须为对象")
    if not isinstance(data.get("structure", {}), dict):
        errors.append("structure 必须为对象")
    fmt = data.get("format", {}) if isinstance(data.get("format", {}), dict) else {}
    page = fmt.get("page", {})
    if page and not isinstance(page, dict):
        errors.append("format.page 必须为对象")
    else:
        for key, value in (page or {}).items():
            if key.endswith("_cm") and (not isinstance(value, (int, float)) or value <= 0 or value > 10):
                errors.append(f"format.page.{key} 必须是 0 到 10 之间的厘米数")
    styles = fmt.get("styles", {})
    if styles and not isinstance(styles, dict):
        errors.append("format.styles 必须为对象")
    elif isinstance(styles, dict):
        for style_name, cfg in styles.items():
            if not isinstance(cfg, dict):
                errors.append(f"format.styles.{style_name} 必须为对象")
                continue
            for key in ("font_size_pt", "line_spacing", "first_line_indent_pt", "first_line_indent_chars", "space_before_pt", "space_after_pt"):
                if key in cfg and not isinstance(cfg[key], (int, float)):
                    errors.append(f"format.styles.{style_name}.{key} 必须为数字")
    return errors


def command_doctor(args):
    checks = {"python": sys.version.split()[0], "python_ok": sys.version_info >= (3, 10)}
    try:
        import docx  # type: ignore
        checks["python_docx"] = getattr(docx, "__version__", "installed")
        checks["python_docx_ok"] = True
    except Exception:
        checks["python_docx"] = None
        checks["python_docx_ok"] = False
    try:
        import fitz  # type: ignore
        checks["pymupdf"] = getattr(fitz, "VersionBind", "installed")
        checks["pymupdf_ok"] = True
    except Exception:
        checks["pymupdf"] = None
        checks["pymupdf_ok"] = False
    checks["libreoffice"] = shutil.which("libreoffice") or shutil.which("soffice")
    checks["timestamp"] = now_iso()
    checks["network_used"] = False
    checks["notes"] = [
        "核心规则校验不依赖第三方库。DOCX 读取/排版需要 python-docx。",
        "PDF 文本提取需要 PyMuPDF。PDF 导出建议使用 LibreOffice；本工具不会自动安装系统软件。",
        "缺少依赖时必须先向用户说明并征求明确授权。"
    ]
    emit(checks)
    return 0 if checks["python_ok"] else 2


def command_setup(args):
    if not args.yes:
        emit({"status": "consent_required", "message": "此操作将通过 pip 联网安装 python-docx 与 PyMuPDF。请先向用户说明并获得明确授权，再使用 --yes 执行。未执行安装。"})
        return 4
    req = Path(__file__).resolve().parent / "requirements.txt"
    if not req.exists():
        fail("找不到 requirements.txt")
    cmd = [sys.executable, "-m", "pip", "install", "--user", "-r", str(req)]
    print("执行：", " ".join(cmd))
    return subprocess.call(cmd)


def command_inspect(args):
    Document, *_ = require_docx()
    path = Path(args.input).expanduser().resolve()
    if not path.is_file():
        fail(f"找不到文件：{path}")
    doc = Document(str(path))
    paras = list(iter_paragraphs(doc))
    styles: Dict[str, int] = {}
    nonempty = []
    for p in paras:
        sn = getattr(getattr(p, "style", None), "name", "(unknown)")
        styles[sn] = styles.get(sn, 0) + 1
        txt = (p.text or "").strip()
        if txt and len(nonempty) < 80:
            nonempty.append({"style": sn, "text": txt[:300]})
    sections = []
    for i, s in enumerate(doc.sections, 1):
        sections.append({
            "index": i,
            "page_width_cm": round(s.page_width.cm, 3),
            "page_height_cm": round(s.page_height.cm, 3),
            "top_cm": round(s.top_margin.cm, 3) if s.top_margin else None,
            "bottom_cm": round(s.bottom_margin.cm, 3) if s.bottom_margin else None,
            "left_cm": round(s.left_margin.cm, 3) if s.left_margin else None,
            "right_cm": round(s.right_margin.cm, 3) if s.right_margin else None,
            "orientation": str(s.orientation)
        })
    emit({
        "file": str(path), "file_size_bytes": path.stat().st_size,
        "paragraph_count_including_tables_and_headers": len(paras),
        "table_count": len(doc.tables), "inline_shape_count": len(doc.inline_shapes),
        "style_counts": styles, "sections": sections,
        "sample_paragraphs": nonempty,
        "text_fingerprint": docx_text_fingerprint(path),
        "limitations": ["不对公式对象、SmartArt、文本框、修订痕迹及嵌入对象作完整语义识别。", "目录域是否更新需在 Word/WPS 中复核。"]
    })
    return 0


def command_extract_template(args):
    Document, *_ = require_docx()
    source = Path(args.input).expanduser().resolve()
    output = Path(args.output).expanduser().resolve()
    if not source.is_file():
        fail(f"找不到模板文件：{source}")
    doc = Document(str(source))
    fmt: Dict[str, Any] = {"page": {}, "styles": {}}
    if doc.sections:
        s = doc.sections[0]
        fmt["page"] = {
            "top_cm": round(s.top_margin.cm, 3) if s.top_margin else None,
            "bottom_cm": round(s.bottom_margin.cm, 3) if s.bottom_margin else None,
            "left_cm": round(s.left_margin.cm, 3) if s.left_margin else None,
            "right_cm": round(s.right_margin.cm, 3) if s.right_margin else None
        }
        fmt["page"] = {k:v for k,v in fmt["page"].items() if v is not None}
    for style_name in ("Normal", "正文", "Body Text", "Heading 1", "Heading 2", "Heading 3", "标题 1", "标题 2", "标题 3"):
        try:
            st = doc.styles[style_name]
        except Exception:
            continue
        cfg: Dict[str, Any] = {}
        if st.font.name:
            cfg["font_ascii"] = st.font.name
            cfg["font_east_asia"] = st.font.name
        if st.font.size:
            cfg["font_size_pt"] = round(st.font.size.pt, 2)
        if st.font.bold is not None:
            cfg["bold"] = bool(st.font.bold)
        pf = st.paragraph_format
        if pf.line_spacing and isinstance(pf.line_spacing, (float, int)):
            cfg["line_spacing"] = float(pf.line_spacing)
        if pf.space_before:
            cfg["space_before_pt"] = round(pf.space_before.pt, 2)
        if pf.space_after:
            cfg["space_after_pt"] = round(pf.space_after.pt, 2)
        if pf.first_line_indent:
            cfg["first_line_indent_pt"] = round(pf.first_line_indent.pt, 2)
        if cfg:
            fmt["styles"][style_name] = cfg
    data = {
        "schema_version": "1.0",
        "rule_pack": {
            "id": re.sub(r"[^a-z0-9-]+", "-", source.stem.lower()).strip("-") or "user-template",
            "name": f"用户上传模板提取规则：{source.name}", "version": "1.0.0",
            "verification_status": "user-uploaded-template-unverified",
            "source_type": "user-uploaded-docx-template", "source_file": source.name,
            "source_file_sha256": hashlib.sha256(source.read_bytes()).hexdigest(),
            "effective_from": None, "effective_to": None,
            "last_verified_at": now_iso(),
            "scope": {"school": None, "college": None, "discipline": None, "degree_level": None, "paper_type": None}
        },
        "format": fmt,
        "structure": {"required_sections": [], "abstract_length_chars": None, "keyword_count": None},
        "references": {"style": None, "citation_mode": None},
        "notes": ["此文件仅从上传的 DOCX 样式与页面设置提取候选值，不等同于学校官方规则。", "请结合学校当期正式文件人工核验后再应用。"]
    }
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    emit({"status":"extracted", "source":str(source), "output":str(output), "rule_pack":data["rule_pack"], "format":fmt})
    return 0


def command_extract_guideline(args):
    source = Path(args.input).expanduser().resolve()
    output = Path(args.output).expanduser().resolve()
    if not source.is_file():
        fail(f"找不到规范文件：{source}")
    suffix = source.suffix.lower()
    text_content = ""
    if suffix == ".pdf":
        try:
            import fitz  # type: ignore
        except Exception:
            fail("PDF 文本提取需要 PyMuPDF。先 doctor；获得用户授权后执行 setup。", 4)
        pdf = fitz.open(str(source))
        chunks = []
        for i, page in enumerate(pdf, 1):
            chunks.append(f"\n\n===== PAGE {i} =====\n" + page.get_text("text"))
        text_content = "".join(chunks)
    elif suffix == ".docx":
        Document, *_ = require_docx()
        doc = Document(str(source))
        chunks = [p.text for p in iter_paragraphs(doc) if p.text.strip()]
        text_content = "\n".join(chunks)
    elif suffix in (".txt", ".md"):
        text_content = source.read_text(encoding="utf-8", errors="replace")
    else:
        fail("支持的规范文件格式：PDF、DOCX、TXT、MD")
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(text_content, encoding="utf-8")
    emit({"status":"extracted", "source":str(source), "output":str(output), "characters":len(text_content), "pages":text_content.count("===== PAGE "), "next_step":"由专家从文本中抽取规则，保留来源页码/段落；人工核验后再生成规则 JSON。"})
    return 0


def get_style_east_asia(style) -> str | None:
    try:
        rpr = style._element.rPr
        if rpr is not None and rpr.rFonts is not None:
            return rpr.rFonts.get(f"{{{W_NS}}}eastAsia")
    except Exception:
        pass
    return None


def command_audit(args):
    Document, *_ = require_docx()
    path = Path(args.input).expanduser().resolve()
    if not path.is_file():
        fail(f"找不到论文文件：{path}")
    rules = load_rules(Path(args.rules).expanduser().resolve())
    doc = Document(str(path))
    findings: List[Dict[str, Any]] = []
    def add(sev, code, title, detail, location="文档级", auto_fix=False, source=""):
        findings.append({"severity":sev,"rule_id":code,"title":title,"detail":detail,"location":location,"auto_fix_available":auto_fix,"source":source})
    fmt = rules.get("format", {})
    page_cfg = fmt.get("page", {}) if isinstance(fmt.get("page", {}), dict) else {}
    for idx, sec in enumerate(doc.sections, 1):
        for edge in ("top", "bottom", "left", "right"):
            expected = page_cfg.get(f"{edge}_cm")
            actual = getattr(sec, f"{edge}_margin").cm if getattr(sec, f"{edge}_margin") else None
            if expected is not None and actual is not None and abs(actual - expected) > 0.08:
                add("error", f"PAGE-{edge.upper()}", f"{edge} 页边距不符合规则", f"当前 {actual:.2f} cm，规则要求 {expected:.2f} cm。", f"第 {idx} 节", True, rules["rule_pack"].get("name", ""))
    style_cfgs = fmt.get("styles", {}) if isinstance(fmt.get("styles", {}), dict) else {}
    for style_name, cfg in style_cfgs.items():
        try:
            st = doc.styles[style_name]
        except Exception:
            add("warning", f"STYLE-MISSING-{style_name}", f"缺少样式：{style_name}", "文档中未找到规则指定的样式。", "样式表", False, rules["rule_pack"].get("name", ""))
            continue
        expected_size = cfg.get("font_size_pt")
        if expected_size is not None and (st.font.size is None or abs(st.font.size.pt - expected_size) > 0.2):
            actual = f"{st.font.size.pt:.1f} pt" if st.font.size else "未显式设置"
            add("warning", f"FONT-SIZE-{style_name}", f"{style_name} 字号不一致", f"样式当前 {actual}，规则要求 {expected_size} pt。", "样式表", True, rules["rule_pack"].get("name", ""))
        expected_font = cfg.get("font_east_asia") or cfg.get("font_ascii")
        actual_font = get_style_east_asia(st) or st.font.name
        if expected_font and actual_font != expected_font:
            add("warning", f"FONT-{style_name}", f"{style_name} 字体不一致", f"当前 {actual_font or '未显式设置'}，规则要求 {expected_font}。", "样式表", True, rules["rule_pack"].get("name", ""))
    structure = rules.get("structure", {})
    all_text = "\n".join((p.text or "") for p in iter_paragraphs(doc))
    for required in structure.get("required_sections", []) or []:
        if required and not re.search(re.escape(str(required)), all_text, re.I):
            add("error", "SECTION-MISSING", f"缺少必要章节：{required}", "未在文档可提取文本中发现该章节标题，请人工确认。", "全文", False, rules["rule_pack"].get("name", ""))
    # Optional abstract length check. This is intentionally a warning because
    # school/discipline rules may override the national baseline.
    paras_text = [(p.text or "").strip() for p in iter_paragraphs(doc)]
    abstract_cfg = structure.get("abstract_length_chars")
    if isinstance(abstract_cfg, dict):
        start = None
        for i, txt in enumerate(paras_text):
            if re.match(r"^(中文摘要|摘\s*要)\s*[:：]?$", txt):
                start = i + 1; break
            if re.match(r"^(中文摘要|摘\s*要)\s*[:：]", txt):
                start = i; break
        if start is not None:
            chunks=[]
            for txt in paras_text[start:]:
                if not txt: continue
                if re.match(r"^(关键词|关\s*键\s*词|ABSTRACT|英文摘要|目录)\s*[:：]?", txt, re.I): break
                if re.match(r"^(第[一二三四五六七八九十0-9]+章|[0-9]+(?:\.[0-9]+)*\s+)", txt): break
                chunks.append(txt)
            n=len("".join(chunks))
            low=abstract_cfg.get("min"); high=abstract_cfg.get("max")
            if low is not None and n < low or high is not None and n > high:
                add(abstract_cfg.get("severity","warning"), "ABSTRACT-LENGTH", "中文摘要字数超出规则范围", f"检测到约 {n} 个字符；规则范围为 {low}—{high}。请确认该规则是否适用于本校、本专业和本学位类型。", "摘要", False, rules["rule_pack"].get("name", ""))
        else:
            add("manual", "ABSTRACT-NOT-LOCATED", "未能自动定位中文摘要", "请人工确认摘要标题和正文范围，系统未将其视为通过。", "前置部分", False, rules["rule_pack"].get("name", ""))
    keyword_cfg = structure.get("keyword_count")
    if isinstance(keyword_cfg, dict):
        found=None
        for txt in paras_text:
            m=re.match(r"^(?:关键词|关\s*键\s*词)\s*[:：]?\s*(.*)$", txt)
            if m:
                found=m.group(1); break
        if found is not None:
            tokens=[x.strip() for x in re.split(r"[;；、,，]", found) if x.strip()]
            n=len(tokens); low=keyword_cfg.get("min"); high=keyword_cfg.get("max")
            if low is not None and n < low or high is not None and n > high:
                add(keyword_cfg.get("severity","warning"), "KEYWORD-COUNT", "关键词数量超出规则范围", f"检测到 {n} 个关键词；规则范围为 {low}—{high}。请确认学校规范是否另有规定。", "摘要/关键词", False, rules["rule_pack"].get("name", ""))
        else:
            add("manual", "KEYWORDS-NOT-LOCATED", "未能自动定位关键词", "请人工确认关键词是否存在或是否采用其他排版形式。", "摘要/关键词", False, rules["rule_pack"].get("name", ""))
    findings.sort(key=lambda x: {"error":0,"warning":1,"manual":2,"info":3}.get(x["severity"],4))
    summary = {k:sum(1 for f in findings if f["severity"]==k) for k in ("error","warning","manual","info")}
    result = {
        "report_type":"thesis-format-audit", "generated_at":now_iso(), "file":str(path),
        "rule_pack":{"id":rules["rule_pack"].get("id"),"name":rules["rule_pack"].get("name"),"version":rules["rule_pack"].get("version"),"verification_status":rules["rule_pack"].get("verification_status"),"source":rules["rule_pack"].get("source",[])},
        "summary":summary,"findings":findings,
        "disclaimer":"这是规则包范围内的自动检查，不代表学校最终审核或论文质量评价。未配置的格式项不会被假定为通过。复杂公式、文本框、SmartArt、修订痕迹、目录域和嵌入对象需要人工复核。"
    }
    output_json = Path(args.output).expanduser().resolve() if args.output else path.with_name(path.stem + "_论文规范检测报告.json")
    output_md = output_json.with_suffix(".md")
    output_json.parent.mkdir(parents=True, exist_ok=True)
    output_json.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    md = ["# 论文规范检测报告", "", f"- 文件：`{path.name}`", f"- 规则：{result['rule_pack']['name']}（{result['rule_pack']['version']}）", f"- 规则状态：{result['rule_pack']['verification_status']}", f"- 检测时间：{result['generated_at']}", f"- 统计：错误 {summary['error']}，警告 {summary['warning']}，人工复核 {summary['manual']}", "", "## 检测结果"]
    if not findings:
        md.append("当前规则包范围内未发现问题；这不代表未配置规则的项目均已通过。")
    for f in findings:
        md += [f"### [{f['severity'].upper()}] {f['title']}", f"- 规则：`{f['rule_id']}`", f"- 位置：{f['location']}", f"- 说明：{f['detail']}", f"- 可自动修复：{'是' if f['auto_fix_available'] else '否'}", ""]
    md += ["## 说明", result["disclaimer"]]
    output_md.write_text("\n".join(md), encoding="utf-8")
    emit({"status":"completed","json_report":str(output_json),"markdown_report":str(output_md),"summary":summary,"rule_verification_status":result["rule_pack"]["verification_status"]})
    return 0


def apply_style_config(style, cfg, Pt, qn):
    from docx.oxml import OxmlElement  # type: ignore
    font_name = cfg.get("font_ascii") or cfg.get("font_east_asia")
    if font_name:
        style.font.name = font_name
        rpr = style._element.get_or_add_rPr()
        rfonts = rpr.rFonts
        if rfonts is None:
            rfonts = OxmlElement("w:rFonts")
            rpr.insert(0, rfonts)
        if cfg.get("font_ascii") or font_name:
            rfonts.set(qn("w:ascii"), cfg.get("font_ascii", font_name))
            rfonts.set(qn("w:hAnsi"), cfg.get("font_ascii", font_name))
        if cfg.get("font_east_asia") or font_name:
            rfonts.set(qn("w:eastAsia"), cfg.get("font_east_asia", font_name))
    if "font_size_pt" in cfg:
        style.font.size = Pt(float(cfg["font_size_pt"]))
    if "bold" in cfg:
        style.font.bold = bool(cfg["bold"])
    pf = style.paragraph_format
    if "line_spacing" in cfg:
        pf.line_spacing = float(cfg["line_spacing"])
    if "space_before_pt" in cfg:
        pf.space_before = Pt(float(cfg["space_before_pt"]))
    if "space_after_pt" in cfg:
        pf.space_after = Pt(float(cfg["space_after_pt"]))
    if "first_line_indent_pt" in cfg:
        pf.first_line_indent = Pt(float(cfg["first_line_indent_pt"]))
    elif "first_line_indent_chars" in cfg:
        size = float(cfg.get("font_size_pt", 12))
        pf.first_line_indent = Pt(size * float(cfg["first_line_indent_chars"]))
    if "keep_with_next" in cfg:
        pf.keep_with_next = bool(cfg["keep_with_next"])


def command_format(args):
    Document, Cm, Pt, _, OxmlElement, qn = require_docx()
    source = Path(args.input).expanduser().resolve()
    rules_path = Path(args.rules).expanduser().resolve()
    output = Path(args.output).expanduser().resolve() if args.output else source.with_name(source.stem + "_规范排版版.docx")
    if not source.is_file(): fail(f"找不到论文文件：{source}")
    if source == output: fail("输出路径不能与原文件相同；原文件必须保持只读。")
    rules = load_rules(rules_path)
    doc = Document(str(source))
    if not args.apply:
        planned = []
        page_cfg = rules.get("format", {}).get("page", {})
        if doc.sections:
            sec = doc.sections[0]
            for edge in ("top", "bottom", "left", "right"):
                key=f"{edge}_cm"
                if key in page_cfg:
                    actual=getattr(sec,f"{edge}_margin").cm if getattr(sec,f"{edge}_margin") else None
                    expected=float(page_cfg[key])
                    if actual is None or abs(actual-expected)>0.08:
                        planned.append({"target":f"第1节 {edge} 页边距","current_cm":round(actual,3) if actual is not None else None,"expected_cm":expected,"action":"修改页面设置"})
        for style_name,cfg in rules.get("format",{}).get("styles",{}).items():
            try: st=doc.styles[style_name]
            except Exception:
                planned.append({"target":f"样式 {style_name}","action":"样式不存在，需人工确认或创建"}); continue
            if "font_size_pt" in cfg:
                actual=st.font.size.pt if st.font.size else None
                if actual is None or abs(actual-float(cfg["font_size_pt"]))>0.2:
                    planned.append({"target":f"样式 {style_name} 字号","current_pt":round(actual,2) if actual is not None else None,"expected_pt":float(cfg["font_size_pt"]),"action":"更新样式字号"})
            expected_font=cfg.get("font_east_asia") or cfg.get("font_ascii")
            actual_font=get_style_east_asia(st) or st.font.name
            if expected_font and actual_font != expected_font:
                planned.append({"target":f"样式 {style_name} 字体","current":actual_font,"expected":expected_font,"action":"更新样式字体"})
            if "line_spacing" in cfg:
                actual=st.paragraph_format.line_spacing
                if actual is None or not isinstance(actual,(int,float)) or abs(float(actual)-float(cfg["line_spacing"]))>0.02:
                    planned.append({"target":f"样式 {style_name} 行距","current":actual,"expected":float(cfg["line_spacing"]),"action":"更新段落行距"})
        emit({"status":"dry_run_only","input":str(source),"output_if_applied":str(output),"rule_pack":rules["rule_pack"],"planned_changes":planned,"planned_change_count":len(planned),"original_overwritten":False,"message":"仅预览，没有写入文件。确认变更清单后，明确传入 --apply 才会生成新 DOCX。"})
        return 0
    before = docx_text_fingerprint(source)
    changes = []
    page_cfg = rules.get("format", {}).get("page", {})
    for sec in doc.sections:
        for edge in ("top", "bottom", "left", "right"):
            key = f"{edge}_cm"
            if key in page_cfg:
                setattr(sec, f"{edge}_margin", Cm(float(page_cfg[key])))
                changes.append(f"页面 {edge} 页边距 → {page_cfg[key]} cm")
    style_cfgs = rules.get("format", {}).get("styles", {})
    for style_name, cfg in style_cfgs.items():
        try:
            st = doc.styles[style_name]
        except Exception:
            continue
        apply_style_config(st, cfg, Pt, qn)
        changes.append(f"样式 {style_name} 已按规则更新")
    # Direct paragraph formatting is opt-in per rule to avoid flattening template-specific runs.
    for p in iter_paragraphs(doc):
        cfg = style_cfgs.get(getattr(getattr(p, "style", None), "name", ""))
        if not cfg or not cfg.get("apply_direct_formatting", False):
            continue
        pf = p.paragraph_format
        if "line_spacing" in cfg: pf.line_spacing = float(cfg["line_spacing"])
        if "space_before_pt" in cfg: pf.space_before = Pt(float(cfg["space_before_pt"]))
        if "space_after_pt" in cfg: pf.space_after = Pt(float(cfg["space_after_pt"]))
        if "first_line_indent_pt" in cfg: pf.first_line_indent = Pt(float(cfg["first_line_indent_pt"]))
        elif "first_line_indent_chars" in cfg: pf.first_line_indent = Pt(float(cfg.get("font_size_pt",12))*float(cfg["first_line_indent_chars"]))
        font_name = cfg.get("font_east_asia") or cfg.get("font_ascii")
        for run in p.runs:
            if font_name:
                run.font.name = font_name
                rpr = run._element.get_or_add_rPr()
                rfonts = rpr.rFonts
                if rfonts is None:
                    rfonts = OxmlElement("w:rFonts"); rpr.insert(0, rfonts)
                rfonts.set(qn("w:eastAsia"), cfg.get("font_east_asia", font_name))
                rfonts.set(qn("w:ascii"), cfg.get("font_ascii", font_name))
                rfonts.set(qn("w:hAnsi"), cfg.get("font_ascii", font_name))
            if "font_size_pt" in cfg: run.font.size = Pt(float(cfg["font_size_pt"]))
    output.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output))
    after = docx_text_fingerprint(output)
    if before["sha256"] != after["sha256"]:
        try: output.unlink()
        except Exception: pass
        fail("正文指纹校验失败：输出文件已删除，未交付可能改变正文的文档。请人工检查复杂对象或修订痕迹。", 5)
    result = {
        "status":"completed", "input":str(source), "output":str(output),
        "rule_pack":rules["rule_pack"], "changes":changes,
        "text_fingerprint_before":before["sha256"], "text_fingerprint_after":after["sha256"],
        "text_integrity":"passed", "original_overwritten":False,
        "manual_review_required":["目录域与页码字段需在 Word/WPS 中更新并复核。","复杂公式、文本框、SmartArt、修订痕迹和嵌入对象需人工复核。"],
        "generated_at":now_iso()
    }
    report = output.with_name(output.stem + "_格式变更清单.json")
    report.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    emit({**result, "change_report":str(report)})
    return 0


def parse_ris(text: str) -> List[Dict[str, Any]]:
    records, cur = [], {}
    for line in text.splitlines():
        m = re.match(r"^([A-Z0-9]{2})\s+-\s+(.*)$", line.rstrip())
        if not m: continue
        tag, val = m.group(1), m.group(2).strip()
        if tag == "TY" and cur:
            records.append(cur); cur = {}
        if tag == "ER":
            if cur: records.append(cur); cur = {}
            continue
        cur.setdefault(tag, []).append(val)
    if cur: records.append(cur)
    out=[]
    for r in records:
        authors = r.get("AU", [])
        out.append({"type":(r.get("TY") or [""])[0], "title":(r.get("TI") or r.get("T1") or [""])[0], "authors":authors, "year":(r.get("PY") or r.get("Y1") or [""])[0][:4], "journal":(r.get("JO") or r.get("JF") or [""])[0], "doi":(r.get("DO") or [""])[0].replace("https://doi.org/", "").strip(), "url":(r.get("UR") or [""])[0], "abstract":(r.get("AB") or [""])[0], "keywords":r.get("KW", [])})
    return out


def parse_bib(text: str) -> List[Dict[str, Any]]:
    records=[]
    # Lightweight parser for common BibTeX entries; nested-brace edge cases are flagged for manual review.
    pattern = re.compile(r"@([A-Za-z]+)\s*\{\s*([^,]+)\s*,(.*?)\n\s*\}", re.S)
    for m in pattern.finditer(text):
        fields={}
        body=m.group(3)
        for fm in re.finditer(r"([A-Za-z]+)\s*=\s*(\{([^{}]*)\}|\"([^\"]*)\"|([^,\n]+))", body):
            fields[fm.group(1).lower()] = (fm.group(3) or fm.group(4) or fm.group(5) or "").strip()
        records.append({"type":m.group(1), "key":m.group(2).strip(), "title":fields.get("title",""), "authors":[x.strip() for x in re.split(r"\s+and\s+", fields.get("author","")) if x.strip()], "year":fields.get("year",""), "journal":fields.get("journal",fields.get("booktitle","")), "doi":fields.get("doi",""), "url":fields.get("url",""), "abstract":fields.get("abstract",""), "keywords":[x.strip() for x in fields.get("keywords","").split(",") if x.strip()]})
    return records


def parse_refs(path: Path) -> List[Dict[str, Any]]:
    text = path.read_text(encoding="utf-8-sig", errors="replace")
    if path.suffix.lower() == ".ris": return parse_ris(text)
    if path.suffix.lower() == ".bib": return parse_bib(text)
    if path.suffix.lower() == ".json":
        data=json.loads(text)
        if isinstance(data, dict): data=[data]
        out=[]
        for r in data:
            authors=[]
            for a in r.get("author", []):
                if isinstance(a, dict): authors.append(" ".join(x for x in [a.get("given"),a.get("family")] if x))
                else: authors.append(str(a))
            out.append({"type":r.get("type",""),"title":r.get("title",""),"authors":authors,"year":str(r.get("issued",{}).get("date-parts",[[""]])[0][0]) if isinstance(r.get("issued"),dict) else str(r.get("year","")),"journal":r.get("container-title",""),"doi":r.get("DOI",r.get("doi","")),"url":r.get("URL",r.get("url","")),"abstract":r.get("abstract",""),"keywords":r.get("keyword",[])})
        return out
    fail("文献导入支持 RIS、BibTeX（.bib）和 CSL JSON（.json）")


def command_reference_audit(args):
    source=Path(args.input).expanduser().resolve()
    if not source.is_file(): fail(f"找不到文献文件：{source}")
    records=parse_refs(source)
    doi_map={}; findings=[]
    for i,r in enumerate(records,1):
        doi=re.sub(r"^https?://(dx\.)?doi\.org/", "", (r.get("doi") or "").strip(), flags=re.I).lower()
        if not r.get("title"): findings.append({"record":i,"severity":"error","issue":"缺少题名"})
        if not r.get("authors"): findings.append({"record":i,"severity":"warning","issue":"缺少作者字段"})
        if not r.get("year"): findings.append({"record":i,"severity":"warning","issue":"缺少年份字段"})
        if doi:
            doi_map.setdefault(doi,[]).append(i)
            if not re.match(r"^10\.\d{4,9}/\S+$", doi): findings.append({"record":i,"severity":"warning","issue":"DOI 格式疑似异常","value":doi})
    for doi, ids in doi_map.items():
        if len(ids)>1: findings.append({"records":ids,"severity":"error","issue":"重复 DOI","value":doi})
    result={"report_type":"reference-metadata-audit","generated_at":now_iso(),"input":str(source),"record_count":len(records),"findings":findings,"records":records,"verification":"仅做本地字段完整性、重复 DOI 与格式检查；未联网核实文献真实性。"}
    out=Path(args.output).expanduser().resolve() if args.output else source.with_name(source.stem+"_文献核验报告.json")
    out.parent.mkdir(parents=True,exist_ok=True); out.write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding="utf-8")
    csv_path=out.with_suffix(".csv")
    with csv_path.open("w",encoding="utf-8-sig",newline="") as f:
        writer=csv.DictWriter(f,fieldnames=["title","authors","year","journal","doi","url","abstract","keywords"])
        writer.writeheader()
        for r in records:
            writer.writerow({k:("; ".join(r.get(k,[])) if k in ("authors","keywords") else r.get(k,"")) for k in writer.fieldnames})
    emit({"status":"completed","report":str(out),"matrix_csv":str(csv_path),"record_count":len(records),"finding_count":len(findings),"verification":result["verification"]})
    return 0


def command_redact(args):
    if not args.apply:
        emit({"status":"dry_run_only","message":"盲审脱敏默认仅预览。请先确认待脱敏词条、替换方式和输出版本，明确授权后使用 --apply。", "input":str(Path(args.input).resolve()), "terms_file":args.terms, "output":args.output})
        return 0
    Document, *_ = require_docx()
    source=Path(args.input).expanduser().resolve(); terms_path=Path(args.terms).expanduser().resolve()
    output=Path(args.output).expanduser().resolve() if args.output else source.with_name(source.stem+"_盲审脱敏版.docx")
    if not source.is_file() or not terms_path.is_file(): fail("论文文件或脱敏词条文件不存在")
    if source==output: fail("输出路径不能覆盖原文件")
    terms=[x.strip() for x in terms_path.read_text(encoding="utf-8-sig").splitlines() if x.strip() and not x.strip().startswith("#")]
    if not terms: fail("脱敏词条为空")
    doc=Document(str(source)); counts={t:0 for t in terms}; split_run=[]
    for p in iter_paragraphs(doc):
        joined=p.text or ""
        for term in terms:
            if term in joined:
                local=sum(run.text.count(term) for run in p.runs)
                if local:
                    for run in p.runs:
                        if term in run.text:
                            n=run.text.count(term); run.text=run.text.replace(term,"[已隐去]"); counts[term]+=n
                else:
                    split_run.append({"term":term,"paragraph":joined[:180],"issue":"词条跨多个 run，未自动替换"})
    props=doc.core_properties
    props.author=""; props.last_modified_by=""
    output.parent.mkdir(parents=True,exist_ok=True); doc.save(str(output))
    remaining=[]
    with zipfile.ZipFile(output,"r") as zf:
        for name in zf.namelist():
            if name.endswith(".xml"):
                raw=zf.read(name).decode("utf-8","ignore")
                for term in terms:
                    if term in raw:
                        remaining.append({"term":term,"xml_part":name})
    result={"status":"completed_with_review","input":str(source),"output":str(output),"replacements":counts,"split_run_unresolved":split_run,"remaining_exact_matches_in_xml":remaining,"note":"此工具仅替换可识别的精确文本 run 并清空部分文档属性；不保证清除图片 OCR、嵌入对象、批注、修订历史或被拆分的身份信息。必须人工复核全文及文件属性后才能提交盲审。原文件未覆盖。"}
    report=output.with_suffix(".redaction-report.json"); report.write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding="utf-8")
    emit({**result,"report":str(report)})
    return 0


def command_rules_validate(args):
    path=Path(args.input).expanduser().resolve()
    try: data=json.loads(path.read_text(encoding="utf-8-sig"))
    except Exception as exc: fail(f"JSON 读取失败：{exc}")
    errors=validate_rules_obj(data)
    emit({"status":"failed" if errors else "passed","file":str(path),"errors":errors})
    return 1 if errors else 0



def command_export_pdf(args):
    source=Path(args.input).expanduser().resolve()
    output=Path(args.output).expanduser().resolve() if args.output else source.with_suffix('.pdf')
    if not source.is_file(): fail(f"找不到输入文件：{source}")
    if source.suffix.lower() != '.docx': fail("当前 PDF 导出仅接受 DOCX 输入")
    if output.exists(): fail(f"输出文件已存在，为保护原文件不会覆盖：{output}")
    office=shutil.which('libreoffice') or shutil.which('soffice')
    if not office: fail("未检测到 LibreOffice/soffice。请使用设备已安装的 Word/WPS/LibreOffice 导出，或在有权限的环境自行安装；本插件不会自动安装系统软件。",4)
    import tempfile
    output.parent.mkdir(parents=True,exist_ok=True)
    with tempfile.TemporaryDirectory(prefix='aibot-thesis-pdf-') as tmp:
        cmd=[office,'--headless','--convert-to','pdf','--outdir',tmp,str(source)]
        try:
            proc=subprocess.run(cmd,capture_output=True,text=True,timeout=180)
        except subprocess.TimeoutExpired:
            fail("LibreOffice PDF 导出超时；原文件未修改。")
        candidate=Path(tmp)/(source.stem+'.pdf')
        if proc.returncode != 0 or not candidate.is_file():
            fail("PDF 导出失败。LibreOffice 输出：" + (proc.stderr or proc.stdout or f"exit={proc.returncode}"))
        shutil.copy2(candidate,output)
    pages=None
    try:
        import fitz  # type: ignore
        with fitz.open(str(output)) as pdf: pages=pdf.page_count
    except Exception:
        pass
    emit({"status":"completed","input":str(source),"output":str(output),"size_bytes":output.stat().st_size,"pdf_pages":pages,"converter":Path(office).name,"original_overwritten":False,"note":"PDF 已由本机 LibreOffice 导出；目录和页码域是否最新仍需在 Word/WPS 中更新并复核。"})
    return 0


def command_citation_audit(args):
    Document, *_ = require_docx()
    source=Path(args.input).expanduser().resolve()
    if not source.is_file(): fail(f"找不到论文文件：{source}")
    doc=Document(str(source))
    paragraphs=[(p.text or '').strip() for p in iter_paragraphs(doc)]
    ref_start=None
    for i,txt in enumerate(paragraphs):
        if re.match(r"^(参考文献|References|Bibliography)\s*$",txt,re.I):
            ref_start=i; break
    if ref_start is None:
        result={"status":"manual_review_required","input":str(source),"reason":"未能定位参考文献章节标题，未执行自动匹配。","cited_numbers":[],"reference_numbers":[],"missing_references":[],"uncited_references":[],"limitations":"仅支持常见数字顺序编码形式；作者—年份制、脚注式引用、复杂域代码和非标准编号需要人工复核。"}
    else:
        body='\n'.join(paragraphs[:ref_start]); refs='\n'.join(paragraphs[ref_start+1:])
        cited=set()
        for m in re.finditer(r"\[(\d+(?:\s*[-–,，、]\s*\d+)*)\]",body):
            expr=m.group(1)
            for part in re.split(r"\s*[,，、]\s*",expr):
                if '-' in part or '–' in part:
                    bits=re.split(r"[-–]",part)
                    if len(bits)==2 and bits[0].isdigit() and bits[1].isdigit() and int(bits[1])-int(bits[0])<=100:
                        cited.update(range(int(bits[0]),int(bits[1])+1))
                elif part.strip().isdigit(): cited.add(int(part.strip()))
        reference_numbers=set()
        for line in refs.splitlines():
            m=re.match(r"^\s*\[?(\d{1,4})\]?[.．、\s]+\S",line)
            if m: reference_numbers.add(int(m.group(1)))
        result={"status":"completed_with_heuristics","input":str(source),"cited_numbers":sorted(cited),"reference_numbers":sorted(reference_numbers),"missing_references":sorted(cited-reference_numbers),"uncited_references":sorted(reference_numbers-cited),"limitations":"仅支持常见数字顺序编码与简单编号条目。作者—年份制、脚注、复杂域代码、跨段引用和非标准编号需人工复核；自动匹配结果不是最终学术审查。"}
    result["generated_at"]=now_iso()
    out=Path(args.output).expanduser().resolve() if args.output else source.with_name(source.stem+'_文内引用核验报告.json')
    out.parent.mkdir(parents=True,exist_ok=True); out.write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding='utf-8')
    emit({"status":result["status"],"report":str(out),"cited_count":len(result.get("cited_numbers",[])),"reference_count":len(result.get("reference_numbers",[])),"missing_references":result.get("missing_references",[])})
    return 0

def build_parser():
    p=argparse.ArgumentParser(description="论文助手专业版本地文档工具")
    p.add_argument("--version",action="version",version=VERSION)
    sub=p.add_subparsers(dest="command",required=True)
    s=sub.add_parser("doctor",help="检查运行环境"); s.set_defaults(func=command_doctor)
    s=sub.add_parser("setup",help="在用户明确授权后安装依赖"); s.add_argument("--yes",action="store_true"); s.set_defaults(func=command_setup)
    s=sub.add_parser("inspect",help="分析 DOCX 结构、样式与文本指纹"); s.add_argument("input"); s.set_defaults(func=command_inspect)
    s=sub.add_parser("extract-template",help="从 DOCX 模板提取候选排版规则"); s.add_argument("input"); s.add_argument("--output",required=True); s.set_defaults(func=command_extract_template)
    s=sub.add_parser("extract-guideline",help="提取 PDF/DOCX/TXT/MD 规范文本"); s.add_argument("input"); s.add_argument("--output",required=True); s.set_defaults(func=command_extract_guideline)
    s=sub.add_parser("audit",help="按规则包检测论文格式"); s.add_argument("input"); s.add_argument("--rules",required=True); s.add_argument("--output"); s.set_defaults(func=command_audit)
    s=sub.add_parser("format",help="按规则包排版；默认 dry-run，--apply 才写出新文件"); s.add_argument("input"); s.add_argument("--rules",required=True); s.add_argument("--output"); s.add_argument("--apply",action="store_true"); s.set_defaults(func=command_format)
    s=sub.add_parser("reference-audit",help="检查 RIS/BibTeX/CSL JSON 文献字段"); s.add_argument("input"); s.add_argument("--output"); s.set_defaults(func=command_reference_audit)
    s=sub.add_parser("citation-audit",help="启发式核对 DOCX 数字引用与参考文献编号"); s.add_argument("input"); s.add_argument("--output"); s.set_defaults(func=command_citation_audit)
    s=sub.add_parser("export-pdf",help="使用本机 LibreOffice 将 DOCX 导出为 PDF，不覆盖原文件"); s.add_argument("input"); s.add_argument("--output"); s.set_defaults(func=command_export_pdf)
    s=sub.add_parser("redact",help="盲审脱敏预览/执行；执行需要 --apply"); s.add_argument("input"); s.add_argument("--terms",required=True); s.add_argument("--output"); s.add_argument("--apply",action="store_true"); s.set_defaults(func=command_redact)
    s=sub.add_parser("rules-validate",help="校验规则 JSON 结构"); s.add_argument("input"); s.set_defaults(func=command_rules_validate)
    return p


def main():
    args=build_parser().parse_args()
    try: return args.func(args)
    except SystemExit: raise
    except Exception as exc:
        fail(f"执行失败：{type(exc).__name__}: {exc}", 10)

if __name__ == "__main__":
    raise SystemExit(main())
