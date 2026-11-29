#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""refkit.py — GB/T 7714 参考文献整理 + Word 交叉引用重建引擎（零依赖，Python>=3.9）

子命令:
  extract    input.docx -o document.json
  render     entries.json [-o entries.json]          # 回填 rendered / warnings
  auto-plan  document.json entries.json -o plan.json [--keep-order] [--keep-doi] [--no-update-fields]
  apply      input.docx plan.json -o output.docx
  verify     output.docx --orig input.docx --plan plan.json -o report.json
  report     report.json -o report.md
  roundtrip  input.docx -o output.docx               # no-op 冒烟：命名空间保真自检
"""
import argparse
import copy
import hashlib
import io
import json
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def w(tag):
    return "{%s}%s" % (W, tag)


# ---------------------------------------------------------------- XML 保真
def parse_xml(raw):
    """注册源文件全部命名空间前缀，防止 ET 重写为 ns0/ns1。"""
    seen = {}
    for _, (prefix, uri) in ET.iterparse(io.BytesIO(raw), events=["start-ns"]):
        if prefix not in seen:
            seen[prefix] = uri
    for prefix, uri in seen.items():
        ET.register_namespace(prefix, uri)
    return ET.fromstring(raw)


def root_start_tag(raw):
    m = re.match(rb"(?:<\?xml[^>]*\?>)?\s*(<[^>]+>)", raw)
    return m.group(1) if m else b""


def root_tag_compatible(raw1, raw2):
    """输出根标签须保留输入的全部命名空间声明与标签名（允许新增声明）。"""
    t1, t2 = root_start_tag(raw1), root_start_tag(raw2)
    name1 = re.match(rb"<([\w:.-]+)", t1).group(1)
    name2 = re.match(rb"<([\w:.-]+)", t2).group(1)
    if name1 != name2:
        return False
    d1 = dict(re.findall(rb'xmlns(?::([\w.-]+))?="([^"]*)"', t1))
    d2 = dict(re.findall(rb'xmlns(?::([\w.-]+))?="([^"]*)"', t2))
    return all(d2.get(k) == v for k, v in d1.items())


def serialize_xml(root, raw):
    """序列化并保留原始根起始标签；ET 提升到根的额外声明（源文件局部声明）合并补回。"""
    out = ET.tostring(root, encoding="unicode")
    m = re.match(r"<[^>]+>", out)
    out_root = m.group(0)
    orig = root_start_tag(raw).decode("utf-8")
    orig_decls = dict(re.findall(r'xmlns(?::([\w.-]+))?="([^"]*)"', orig))
    out_decls = dict(re.findall(r'xmlns(?::([\w.-]+))?="([^"]*)"', out_root))
    extra = ""
    for prefix, uri in out_decls.items():
        if prefix not in orig_decls:
            extra += (' xmlns:%s="%s"' % (prefix, uri)) if prefix else (' xmlns="%s"' % uri)
    merged = (orig[:-2] if orig.endswith("/>") else orig[:-1]) + extra + ">"
    out = merged + out[m.end():]
    decl = re.match(rb"(<\?xml[^>]*\?>)", raw)
    decl = decl.group(1) if decl else b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    return decl + b"\r\n" + out.encode("utf-8")


def rewrite_zip(src, dst, replacements):
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w") as zout:
        for item in zin.infolist():
            data = replacements.get(item.filename)
            if data is None:
                data = zin.read(item.filename)
            zout.writestr(item, data)
        # Parts created during apply (e.g. numbering.xml when the source has
        # none) must be added, not just replaced — otherwise rels dangle.
        existing = set(zin.namelist())
        for name, data in replacements.items():
            if name not in existing:
                zout.writestr(name, data)


def read_part(zf, name):
    try:
        return zf.read(name)
    except KeyError:
        return None


# ---------------------------------------------------------------- 段落工具
def collect_paragraphs(root):
    parent_map = {c: p for p in root.iter() for c in p}
    paras = []
    for p in root.iter(w("p")):
        anc, skip = p, False
        while anc in parent_map:
            anc = parent_map[anc]
            if anc.tag == MC + "Fallback":
                skip = True
                break
        if not skip:
            paras.append(p)
    return paras, parent_map


def run_text(r):
    return "".join(t.text or "" for t in r.findall(w("t")))


def para_runs(p):
    return p.findall(w("r"))


def para_text(p):
    return "".join(run_text(r) for r in para_runs(p))


def rpr_of(r):
    return r.find(w("rPr"))


def is_superscript(r):
    rpr = rpr_of(r)
    if rpr is None:
        return False
    va = rpr.find(w("vertAlign"))
    return va is not None and va.get(w("val")) == "superscript"


def scan_fields(p):
    """返回 (fields, field_result_run_indexes)。fields: [{instr, cached}]"""
    fields, result_idx = [], set()
    state, instr, cached, start_i = None, "", "", None
    for i, r in enumerate(para_runs(p)):
        fc = r.find(w("fldChar"))
        if fc is not None:
            typ = fc.get(w("fldCharType"))
            if typ == "begin":
                state, instr, cached, start_i = "instr", "", "", i
            elif typ == "separate" and state == "instr":
                state = "cache"
            elif typ == "end" and state in ("instr", "cache"):
                fields.append({"instr": instr.strip(), "cached": cached})
                state = None
        elif state == "instr":
            it = r.find(w("instrText"))
            if it is not None:
                instr += it.text or ""
        elif state == "cache":
            cached += run_text(r)
            result_idx.add(i)
    return fields, result_idx


PPR_ORDER = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
             "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs",
             "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
             "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
             "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
             "suppressOverlap", "jc", "textDirection", "textAlignment",
             "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr",
             "pPrChange"]


def ppr_insert_ordered(ppr, elem):
    tag = elem.tag.split("}")[-1]
    idx = PPR_ORDER.index(tag)
    pos = 0
    for i, child in enumerate(ppr):
        ctag = child.tag.split("}")[-1]
        if ctag in PPR_ORDER and PPR_ORDER.index(ctag) < idx:
            pos = i + 1
    ppr.insert(pos, elem)


def ensure_ppr(p):
    ppr = p.find(w("pPr"))
    if ppr is None:
        ppr = ET.Element(w("pPr"))
        p.insert(0, ppr)
    return ppr


def make_rpr_superscript(host_rpr):
    rpr = copy.deepcopy(host_rpr) if host_rpr is not None else ET.Element(w("rPr"))
    for va in rpr.findall(w("vertAlign")):
        rpr.remove(va)
    ET.SubElement(rpr, w("vertAlign")).set(w("val"), "superscript")
    return rpr


def set_t(r, text):
    t = ET.SubElement(r, w("t"))
    t.set(XML_SPACE, "preserve")
    t.text = text
    return t


# ---------------------------------------------------------------- extract
HEADING_RE = re.compile(r"^\s*(?:\d+(?:\.\d+)*\s*)?(?:主要)?参考文献\s*$")
ENTRY_RE = re.compile(r"^\s*\[(\d{1,3})\]\s*")
CITE_RE = re.compile(r"\[(\d{1,3})\]")


def extract_doc(path):
    with zipfile.ZipFile(path) as zf:
        doc_raw = zf.read("word/document.xml")
        num_raw = read_part(zf, "word/numbering.xml")
    root = parse_xml(doc_raw)
    paras, _ = collect_paragraphs(root)

    p_data, texts = [], []
    for i, p in enumerate(paras):
        runs = para_runs(p)
        fields, result_idx = scan_fields(p)
        r_data, spans, off = [], [], 0
        for j, r in enumerate(runs):
            txt = run_text(r)
            rpr = rpr_of(r)
            r_data.append({
                "r_index": j, "text": txt,
                "rpr_xml": ET.tostring(rpr, encoding="unicode") if rpr is not None else None,
                "superscript": is_superscript(r),
                "field_result": j in result_idx,
            })
            spans.append((off, off + len(txt), j))
            off += len(txt)
        text = "".join(x["text"] for x in r_data)
        texts.append(text)
        ppr = p.find(w("pPr"))
        style = numpr = None
        if ppr is not None:
            ps = ppr.find(w("pStyle"))
            style = ps.get(w("val")) if ps is not None else None
            np = ppr.find(w("numPr"))
            if np is not None:
                nid = np.find(w("numId"))
                ilvl = np.find(w("ilvl"))
                numpr = {"num_id": int(nid.get(w("val"))) if nid is not None else None,
                         "ilvl": int(ilvl.get(w("val"))) if ilvl is not None else 0}
        p_data.append({
            "p_index": i, "style": style, "text": text, "runs": r_data,
            "spans": spans, "num_pr": numpr,
            "bookmarks": [b.get(w("name")) for b in p.iter(w("bookmarkStart"))],
            "fields": fields,
        })

    # 定位参考文献列表区：标题段 + 其后连续 [n] 段或 [%1] 自动编号段（>=2 条）
    numbering = {"existing_nums": {}, "abstracts": {}, "max_abstract_id": -1, "max_num_id": 0}
    if num_raw is not None:
        nroot = parse_xml(num_raw)
        for an in nroot.findall(w("abstractNum")):
            aid = int(an.get(w("abstractNumId")))
            lvl0 = an.find(w("lvl"))
            lvl_text, has_pstyle = None, False
            if lvl0 is not None:
                lt = lvl0.find(w("lvlText"))
                lvl_text = lt.get(w("val")) if lt is not None else None
            has_pstyle = an.find(".//" + w("pStyle")) is not None
            numbering["abstracts"][str(aid)] = {"lvl_text": lvl_text, "has_pstyle": has_pstyle}
            numbering["max_abstract_id"] = max(numbering["max_abstract_id"], aid)
        for num in nroot.findall(w("num")):
            nid = int(num.get(w("numId")))
            aid = num.find(w("abstractNumId"))
            numbering["existing_nums"][str(nid)] = int(aid.get(w("val"))) if aid is not None else None
            numbering["max_num_id"] = max(numbering["max_num_id"], nid)

    def is_bracket_numbered(pd):
        np = pd["num_pr"]
        if not np or np["num_id"] is None:
            return False
        aid = numbering["existing_nums"].get(str(np["num_id"]))
        info = numbering["abstracts"].get(str(aid))
        return bool(info and info["lvl_text"] == "[%1]")

    list_region = None
    for i, pd in enumerate(p_data):
        if not HEADING_RE.match(pd["text"]):
            continue
        entries, j = [], i + 1
        while j < len(p_data):
            m = ENTRY_RE.match(p_data[j]["text"])
            if m:
                entries.append({"p_index": j, "label_number": int(m.group(1)),
                                "raw_text": p_data[j]["text"],
                                "body": p_data[j]["text"][m.end():].strip()})
            elif is_bracket_numbered(p_data[j]):
                entries.append({"p_index": j, "label_number": len(entries) + 1,
                                "raw_text": p_data[j]["text"],
                                "body": p_data[j]["text"], "numbered": True})
            else:
                break
            j += 1
        if len(entries) >= 2:
            list_region = {"heading_p_index": i, "entries": entries}
            break
    list_pidx = {e["p_index"] for e in list_region["entries"]} if list_region else set()
    if list_region:
        list_pidx.add(list_region["heading_p_index"])

    candidates = []
    for pd in p_data:
        if pd["p_index"] in list_pidx:
            continue
        excluded = [(a, b) for a, b, j in pd["spans"] if pd["runs"][j]["field_result"]]
        for m in CITE_RE.finditer(pd["text"]):
            a, b = m.span()
            if any(a < eb and ea < b for ea, eb in excluded):
                continue
            run_index = next((j for sa, sb, j in pd["spans"] if sa <= a < sb), None)
            if run_index is None:
                continue
            candidates.append({"p_index": pd["p_index"], "run_index": run_index,
                               "char_start": a, "char_end": b,
                               "raw": m.group(0), "number": int(m.group(1))})

    max_bm = -1
    for b in root.iter(w("bookmarkStart")):
        try:
            max_bm = max(max_bm, int(b.get(w("id"))))
        except (TypeError, ValueError):
            pass

    return {
        "source": path, "paragraphs": p_data, "list_region": list_region,
        "citation_candidates": candidates, "numbering": numbering,
        "max_bookmark_id": max_bm,
        "_root_tag": root_start_tag(doc_raw).decode("utf-8"),
    }


def cmd_extract(args):
    data = extract_doc(args.input)
    with open(args.output, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    lr = data["list_region"]
    print("paragraphs=%d entries=%d citation_candidates=%d" % (
        len(data["paragraphs"]), len(lr["entries"]) if lr else 0,
        len(data["citation_candidates"])))


# ---------------------------------------------------------------- render
def render_authors(authors, truncated=False):
    if not authors:
        return ""
    parts = []
    for a in authors:
        if a.get("lang") == "en":
            fam = (a.get("family") or "").upper()
            giv = (a.get("given") or "").replace(".", "").strip()
            parts.append((fam + " " + giv).strip())
        else:
            parts.append(a.get("name", ""))
    zh = authors[0].get("lang") != "en"
    if len(parts) > 3:
        parts = parts[:3]
        truncated = True
    if truncated:
        suffix = "等" if zh else "et al"
        return ("," if zh else ", ").join(parts) + ("," if zh else ", ") + suffix
    return ("," if zh else ", ").join(parts)


def clean_issue(v):
    if v is None:
        return None
    s = str(v).strip()
    return str(int(s)) if s.isdigit() else s


def render_entry(fields, options=None):
    options = options or {}
    warns = []
    f = fields
    typ = (f.get("type") or "J").upper()
    online = bool(f.get("online"))
    mark = "[%s%s]" % (typ, "/OL" if online else "")
    authors = render_authors(f.get("authors") or [], f.get("authors_truncated", False))
    title = f.get("title") or ""
    year = f.get("year")
    pages = f.get("pages")
    head = (authors + ". " if authors else "") + title + mark
    tail = ""

    if typ == "J":
        journal = f.get("journal") or ""
        vol, iss = f.get("volume"), clean_issue(f.get("issue"))
        tail = ". " + journal if journal else ""
        if year:
            tail += ", %s" % year
        if vol and iss:
            tail += ", %s(%s)" % (vol, iss)
        elif iss:
            tail += ", (%s)" % iss
        elif vol:
            tail += ", %s" % vol
        if pages:
            tail += ": %s" % pages
        elif journal and year and (vol or iss):
            warns.append({"code": "missing_pages", "msg": "期刊条目缺页码，未编造"})
        if online and f.get("url"):
            tail += ". " + f["url"]
    elif typ == "M":
        if f.get("edition"):
            tail += ". %s" % f["edition"]
        if f.get("translators"):
            tail += ". %s" % f["translators"]
        pub = []
        if f.get("place"):
            pub.append("%s: %s" % (f["place"], f.get("publisher") or ""))
        elif f.get("publisher"):
            pub.append(f["publisher"])
        if pub:
            tail += ". " + pub[0]
        if year:
            tail += ", %s" % year
        if pages:
            tail += ": %s" % pages
    elif typ == "C":
        if f.get("container"):
            tail = "//" + f["container"]
        if f.get("place") and f.get("publisher"):
            tail += ". %s: %s" % (f["place"], f["publisher"])
            if year:
                tail += ", %s" % year
        elif year:
            tail += ". %s" % year
        if pages:
            tail += ": %s" % pages
        else:
            warns.append({"code": "missing_pages", "msg": "会议条目缺页码，未编造"})
    elif typ == "D":
        if f.get("place") and f.get("publisher"):
            tail += ". %s: %s" % (f["place"], f["publisher"])
        if year:
            tail += ", %s" % year
    elif typ == "S":
        if f.get("standard_no"):
            head = (authors + ". " if authors else "") + title + ": " + f["standard_no"] + mark
        if f.get("place") and f.get("publisher"):
            tail += ". %s: %s" % (f["place"], f["publisher"])
        if year:
            tail += ", %s" % year
    elif typ in ("R", "EB"):
        if f.get("place") and f.get("publisher"):
            tail += ". %s: %s" % (f["place"], f["publisher"])
        if year:
            tail += ", %s" % year
        if online:
            if f.get("access_date"):
                tail += ". [%s]" % f["access_date"]
            if f.get("url"):
                tail += ". " + f["url"]
    else:
        warns.append({"code": "unknown_type", "msg": "未知文献类型 %s，保留原文" % typ})
        return None, warns

    s = head + tail
    s = re.sub(r"\s+$", "", s)
    if not s.endswith("."):
        s += "."
    if f.get("doi") and options.get("strip_doi", True):
        warns.append({"code": "doi_stripped", "msg": "DOI 已按选项剥离: %s" % f["doi"]})
    if f.get("issue") and str(f["issue"]).strip().isdigit() and str(f["issue"]).strip() != clean_issue(f["issue"]):
        warns.append({"code": "issue_depadded", "msg": "期号去零填充: (%s)→(%s)" % (f["issue"], clean_issue(f["issue"]))})
    return s, warns


def cmd_render(args):
    with open(args.entries, encoding="utf-8") as f:
        data = json.load(f)
    options = data.get("options", {})
    n_warn = 0
    for e in data["entries"]:
        if e.get("keep_original"):
            e["rendered"] = e["original_text"]
            e["warnings"] = [{"code": "kept_original", "msg": "存疑降级：保留原文，仅编号与建引用"}]
            continue
        s, warns = render_entry(e["fields"], options)
        if s is None:
            e["rendered"] = e["original_text"]
            e["warnings"] = warns
        else:
            e["rendered"] = s
            e["warnings"] = warns
        n_warn += len(warns)
    out = args.output or args.entries
    with open(out, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    print("rendered %d entries, %d warnings -> %s" % (len(data["entries"]), n_warn, out))


# ---------------------------------------------------------------- auto-plan
def cmd_auto_plan(args):
    with open(args.document, encoding="utf-8") as f:
        doc = json.load(f)
    with open(args.entries, encoding="utf-8") as f:
        edata = json.load(f)
    entries = sorted(edata["entries"], key=lambda e: e.get("label_number", 0))
    by_label = {e["label_number"]: e for e in entries}
    cands = sorted(doc["citation_candidates"], key=lambda c: (c["p_index"], c["char_start"]))

    first_order, seen = [], set()
    dangling = []
    for c in cands:
        e = by_label.get(c["number"])
        if e is None:
            dangling.append(c)
        elif e["id"] not in seen:
            seen.add(e["id"])
            first_order.append(e["id"])
    uncited = [e["id"] for e in entries if e["id"] not in seen]
    reorder = not args.keep_order
    list_order = (first_order + uncited) if reorder else [e["id"] for e in entries]
    pos = {eid: k + 1 for k, eid in enumerate(list_order)}

    existing_bm = set()
    for pd in doc["paragraphs"]:
        existing_bm.update(pd["bookmarks"])
    bookmarks, n = {}, 90001
    for eid in list_order:
        while "_Ref%d" % n in existing_bm:
            n += 1
        bookmarks[eid] = "_Ref%d" % n
        n += 1

    num_info = doc["numbering"]
    reuse_abstract = None
    for aid, info in num_info["abstracts"].items():
        if info["lvl_text"] == "[%1]" and not info["has_pstyle"]:
            reuse_abstract = int(aid)
            break
    if reuse_abstract is not None:
        abstract_id = reuse_abstract
        num_id = next((int(nid) for nid, aid in num_info["existing_nums"].items()
                       if aid == abstract_id), num_info["max_num_id"] + 1)
    else:
        abstract_id = num_info["max_abstract_id"] + 1
        num_id = num_info["max_num_id"] + 1

    entry_ops = [{"p_index": e["source_p_index"], "entry_id": e["id"],
                  "new_text": e.get("rendered") or e["original_text"]} for e in entries]
    citation_ops = []
    for c in cands:
        e = by_label.get(c["number"])
        if e is None:
            continue
        citation_ops.append({"p_index": c["p_index"], "run_index": c["run_index"],
                             "char_start": c["char_start"], "char_end": c["char_end"],
                             "entry_id": e["id"], "cached_number": pos[e["id"]]})

    plan = {
        "options": {"reorder_by_first_cite": reorder, "strip_doi": not args.keep_doi,
                    "update_fields": not args.no_update_fields},
        "list_order": list_order, "bookmarks": bookmarks,
        "entry_ops": entry_ops, "citation_ops": citation_ops,
        "numbering": {"num_id": num_id, "abstract_num_id": abstract_id},
        "reorder_map": {str(e["label_number"]): pos[e["id"]] for e in entries},
        "dangling_citations": dangling,
        "uncited_entries": [by_label_id(entries, eid) for eid in uncited],
        "max_bookmark_id": doc["max_bookmark_id"],
    }
    with open(args.output, "w", encoding="utf-8") as f:
        json.dump(plan, f, ensure_ascii=False, indent=1)
    print("plan: %d entries, %d citations, reorder=%s, dangling=%d, uncited=%d, numId=%d" % (
        len(entries), len(citation_ops), reorder, len(dangling), len(uncited), num_id))


def by_label_id(entries, eid):
    e = next(x for x in entries if x["id"] == eid)
    return {"id": eid, "label_number": e.get("label_number"), "title": e["fields"].get("title")}


# ---------------------------------------------------------------- apply
def build_abstract_num(abstract_id):
    an = ET.Element(w("abstractNum"))
    an.set(w("abstractNumId"), str(abstract_id))
    ET.SubElement(an, w("nsid")).set(w("val"), "%08X" % (abstract_id * 2654435761 % 0xFFFFFFFF))
    ET.SubElement(an, w("multiLevelType")).set(w("val"), "singleLevel")
    ET.SubElement(an, w("tmpl")).set(w("val"), "%08X" % (abstract_id * 40503 % 0xFFFFFFFF))
    lvl = ET.SubElement(an, w("lvl"))
    lvl.set(w("ilvl"), "0")
    ET.SubElement(lvl, w("start")).set(w("val"), "1")
    ET.SubElement(lvl, w("numFmt")).set(w("val"), "decimal")
    ET.SubElement(lvl, w("lvlText")).set(w("val"), "[%1]")
    ET.SubElement(lvl, w("lvlJc")).set(w("val"), "left")
    ppr = ET.SubElement(lvl, w("pPr"))
    tabs = ET.SubElement(ppr, w("tabs"))
    tab = ET.SubElement(tabs, w("tab"))
    tab.set(w("val"), "left")
    tab.set(w("pos"), "420")
    ind = ET.SubElement(ppr, w("ind"))
    for k, v in (("left", "425"), ("leftChars", "0"), ("hanging", "425"), ("firstLineChars", "0")):
        ind.set(w(k), v)
    rpr = ET.SubElement(lvl, w("rPr"))
    rf = ET.SubElement(rpr, w("rFonts"))
    rf.set(w("hint"), "default")
    rf.set(w("ascii"), "Times New Roman")
    rf.set(w("hAnsi"), "Times New Roman")
    rf.set(w("eastAsia"), "宋体")
    return an


def ensure_numbering(zf, doc_root, num_id, abstract_id):
    """返回 (numbering_root, num_raw, created_part)。"""
    num_raw = read_part(zf, "word/numbering.xml")
    created = False
    if num_raw is None:
        nroot = ET.Element(w("numbering"))
        num_raw = b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:numbering xmlns:w="%s"/>' % W.encode()
        created = True
    else:
        nroot = parse_xml(num_raw)
    have_abstract = any(an.get(w("abstractNumId")) == str(abstract_id) for an in nroot.findall(w("abstractNum")))
    if not have_abstract:
        an = build_abstract_num(abstract_id)
        last_an = None
        for child in nroot:
            if child.tag == w("abstractNum"):
                last_an = child
        if last_an is not None:
            nroot.insert(list(nroot).index(last_an) + 1, an)
        else:
            nroot.insert(0, an)
    have_num = any(n.get(w("numId")) == str(num_id) for n in nroot.findall(w("num")))
    if not have_num:
        num = ET.Element(w("num"))
        num.set(w("numId"), str(num_id))
        ET.SubElement(num, w("abstractNumId")).set(w("val"), str(abstract_id))
        nroot.append(num)
    return nroot, num_raw, created


def add_numbering_part(zf, replacements):
    ct_raw = zf.read("[Content_Types].xml")
    ct_root = parse_xml(ct_raw)
    if not any(o.get("PartName") == "/word/numbering.xml" for o in ct_root):
        ov = ET.SubElement(ct_root, "{%s}Override" % CT_NS)
        ov.set("PartName", "/word/numbering.xml")
        ov.set("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml")
        replacements["[Content_Types].xml"] = serialize_xml(ct_root, ct_raw)
    rels_raw = zf.read("word/_rels/document.xml.rels")
    rels_root = parse_xml(rels_raw)
    if not any(rel.get("Target") == "numbering.xml" for rel in rels_root):
        ids = [int(rel.get("Id")[3:]) for rel in rels_root if rel.get("Id", "").startswith("rId")]
        rel = ET.SubElement(rels_root, "{%s}Relationship" % R_NS)
        rel.set("Id", "rId%d" % (max(ids) + 1))
        rel.set("Type", R_NS + "/numbering")
        rel.set("Target", "numbering.xml")
        replacements["word/_rels/document.xml.rels"] = serialize_xml(rels_root, rels_raw)


def apply_entry_op(p, new_text, bm_name, bm_id, num_id):
    runs = para_runs(p)
    host_rpr = rpr_of(runs[0]) if runs else None
    host_rpr = copy.deepcopy(host_rpr) if host_rpr is not None else None
    for child in list(p):
        if child.tag in (w("r"), w("bookmarkStart"), w("bookmarkEnd"), w("proofErr"), w("hyperlink")):
            p.remove(child)
    ppr = ensure_ppr(p)
    if ppr.find(w("numPr")) is None:
        numpr = ET.Element(w("numPr"))
        ET.SubElement(numpr, w("ilvl")).set(w("val"), "0")
        ET.SubElement(numpr, w("numId")).set(w("val"), str(num_id))
        ppr_insert_ordered(ppr, numpr)
    for old in ppr.findall(w("ind")):
        ppr.remove(old)
    ind = ET.Element(w("ind"))
    for k, v in (("left", "425"), ("leftChars", "0"), ("hanging", "425"), ("firstLineChars", "0")):
        ind.set(w(k), v)
    ppr_insert_ordered(ppr, ind)
    bs = ET.Element(w("bookmarkStart"))
    bs.set(w("id"), str(bm_id))
    bs.set(w("name"), bm_name)
    p.insert(list(p).index(ppr) + 1, bs)
    r = ET.SubElement(p, w("r"))
    if host_rpr is not None:
        r.append(copy.deepcopy(host_rpr))
    set_t(r, new_text)
    be = ET.SubElement(p, w("bookmarkEnd"))
    be.set(w("id"), str(bm_id))


def make_field_runs(host_rpr, bm_name, cached_number):
    sup = make_rpr_superscript(host_rpr)
    runs = []
    r1 = ET.Element(w("r"))
    r1.append(copy.deepcopy(sup))
    ET.SubElement(r1, w("fldChar")).set(w("fldCharType"), "begin")
    runs.append(r1)
    r2 = ET.Element(w("r"))
    it = ET.SubElement(r2, w("instrText"))
    it.set(XML_SPACE, "preserve")
    it.text = " REF %s \\r \\h  \\* MERGEFORMAT" % bm_name
    runs.append(r2)
    r3 = ET.Element(w("r"))
    r3.append(copy.deepcopy(sup))
    ET.SubElement(r3, w("fldChar")).set(w("fldCharType"), "separate")
    runs.append(r3)
    r4 = ET.Element(w("r"))
    r4.append(copy.deepcopy(sup))
    cached_t = set_t(r4, "[%d]" % cached_number)
    runs.append(r4)
    r5 = ET.Element(w("r"))
    r5.append(copy.deepcopy(sup))
    ET.SubElement(r5, w("fldChar")).set(w("fldCharType"), "end")
    runs.append(r5)
    return runs, cached_t


def apply_citation_op(p, op, bm_name, tracked):
    """按字符偏移定位（不依赖可能过期的 run_index），拆分宿主 run 并插入五 run 域。"""
    runs = para_runs(p)
    spans, off = [], 0
    for r in runs:
        txt = run_text(r)
        spans.append((off, off + len(txt), r))
        off += len(txt)
    a, b = op["char_start"], op["char_end"]
    affected = [(s, e, r) for s, e, r in spans if s < b and a < e]
    if not affected:
        raise RuntimeError("citation op span not found: %s" % op)
    first_s, _, first_r = affected[0]
    _, last_e, last_r = affected[-1]
    host_rpr = rpr_of(first_r)
    before_txt = run_text(first_r)[:a - first_s]
    after_txt = run_text(last_r)[b - (last_e - len(run_text(last_r))):]
    parent = p
    idx = list(parent).index(first_r)
    for _, _, r in affected:
        parent.remove(r)
    new_nodes = []
    if before_txt:
        rb = ET.Element(w("r"))
        if host_rpr is not None:
            rb.append(copy.deepcopy(host_rpr))
        set_t(rb, before_txt)
        new_nodes.append(rb)
    field_runs, cached_t = make_field_runs(host_rpr, bm_name, op["cached_number"])
    new_nodes.extend(field_runs)
    tracked.append((bm_name, cached_t))
    if after_txt:
        ra = ET.Element(w("r"))
        last_rpr = rpr_of(last_r)
        if last_rpr is not None:
            ra.append(copy.deepcopy(last_rpr))
        set_t(ra, after_txt)
        new_nodes.append(ra)
    for k, node in enumerate(new_nodes):
        parent.insert(idx + k, node)


SETTINGS_BEFORE = ["hdrShapeDefaults", "footnotePr", "endnotePr", "compat", "docVars",
                   "rsids", "mathPr", "themeFontLang", "clrSchemeMapping", "shapeDefaults",
                   "decimalSymbol", "listSeparator"]


def set_update_fields(zf, replacements):
    raw = read_part(zf, "word/settings.xml")
    if raw is None:
        return
    root = parse_xml(raw)
    if root.find(w("updateFields")) is not None:
        return
    uf = ET.Element(w("updateFields"))
    uf.set(w("val"), "true")
    pos = len(root)
    for i, child in enumerate(root):
        if child.tag.split("}")[-1] in SETTINGS_BEFORE:
            pos = i
            break
    root.insert(pos, uf)
    replacements["word/settings.xml"] = serialize_xml(root, raw)


def cmd_apply(args):
    with open(args.plan, encoding="utf-8") as f:
        plan = json.load(f)
    with zipfile.ZipFile(args.input) as zf:
        doc_raw = zf.read("word/document.xml")
        root = parse_xml(doc_raw)
        paras, parent_map = collect_paragraphs(root)
        num_id = plan["numbering"]["num_id"]
        abstract_id = plan["numbering"]["abstract_num_id"]
        nroot, num_raw, created = ensure_numbering(zf, root, num_id, abstract_id)
        replacements = {}
        if created:
            add_numbering_part(zf, replacements)

        bm_id = plan.get("max_bookmark_id", 0) + 1
        entry_by_id = {op["entry_id"]: op for op in plan["entry_ops"]}
        entry_pidx = {}
        for op in plan["entry_ops"]:
            p = paras[op["p_index"]]
            bm_name = plan["bookmarks"][op["entry_id"]]
            apply_entry_op(p, op["new_text"], bm_name, bm_id, num_id)
            entry_pidx[op["entry_id"]] = op["p_index"]
            bm_id += 1

        tracked = []
        ops_by_p = {}
        for op in plan["citation_ops"]:
            ops_by_p.setdefault(op["p_index"], []).append(op)
        for pidx in sorted(ops_by_p, reverse=True):
            p = paras[pidx]
            for op in sorted(ops_by_p[pidx], key=lambda o: o["char_start"], reverse=True):
                apply_citation_op(p, op, plan["bookmarks"][op["entry_id"]], tracked)

        if plan["options"].get("reorder_by_first_cite"):
            ordered_p = [paras[entry_pidx[eid]] for eid in plan["list_order"]]
            parents = {parent_map[p] for p in ordered_p}
            if len(parents) != 1:
                raise RuntimeError("list paragraphs have different parents; cannot reorder safely")
            parent = parents.pop()
            pos = min(list(parent).index(p) for p in ordered_p)
            for p in ordered_p:
                parent.remove(p)
            for k, p in enumerate(ordered_p):
                parent.insert(pos + k, p)
            kmap = {eid: k + 1 for k, eid in enumerate(plan["list_order"])}
            for bm_name, cached_t in tracked:
                eid = next(e for e, b in plan["bookmarks"].items() if b == bm_name)
                cached_t.text = "[%d]" % kmap[eid]

        if plan["options"].get("update_fields", True):
            set_update_fields(zf, replacements)

        replacements["word/document.xml"] = serialize_xml(root, doc_raw)
        replacements["word/numbering.xml"] = serialize_xml(nroot, num_raw)
        rewrite_zip(args.input, args.output, replacements)
    print("applied: %d entries, %d citation fields -> %s" % (
        len(plan["entry_ops"]), len(plan["citation_ops"]), args.output))


# ---------------------------------------------------------------- verify
def cmd_verify(args):
    with open(args.plan, encoding="utf-8") as f:
        plan = json.load(f)
    out_data = extract_doc(args.output)
    orig_data = extract_doc(args.orig)
    checks, fails = [], 0

    def check(name, ok, detail=""):
        nonlocal fails
        checks.append({"name": name, "ok": bool(ok), "detail": detail})
        if not ok:
            fails += 1

    with zipfile.ZipFile(args.orig) as z1, zipfile.ZipFile(args.output) as z2:
        check("root_tag_compatible",
              root_tag_compatible(z1.read("word/document.xml"), z2.read("word/document.xml")))
        changed = {"word/document.xml", "word/numbering.xml", "word/settings.xml",
                   "[Content_Types].xml", "word/_rels/document.xml.rels"}
        n1, n2 = set(z1.namelist()), set(z2.namelist())
        check("zip_parts_preserved", n1 <= n2, "missing=%s" % (n1 - n2))
        diff = [n for n in n1 & n2 if n not in changed and z1.read(n) != z2.read(n)]
        check("other_parts_byte_identical", not diff, "diff=%s" % diff)
        for tag in ("tbl", "tr", "tc"):
            r1 = parse_xml(z1.read("word/document.xml"))
            r2 = parse_xml(z2.read("word/document.xml"))
            c1 = sum(1 for _ in r1.iter(w(tag)))
            c2 = sum(1 for _ in r2.iter(w(tag)))
            check("count_%s" % tag, c1 == c2, "%d->%d" % (c1, c2))

    num_id = plan["numbering"]["num_id"]
    numbered = [pd for pd in out_data["paragraphs"]
                if pd["num_pr"] and pd["num_pr"]["num_id"] == num_id]
    check("numbered_count", len(numbered) == len(plan["entry_ops"]),
          "%d vs %d" % (len(numbered), len(plan["entry_ops"])))
    bm_pos = {}
    for k, pd in enumerate(numbered):
        for bm in pd["bookmarks"]:
            if bm.startswith("_Ref"):
                bm_pos[bm] = k + 1
    fields = [f for pd in out_data["paragraphs"] for f in pd["fields"]
              if f["instr"].startswith("REF ")]
    bad_cache = []
    for f in fields:
        m = re.match(r"REF\s+(\S+)", f["instr"])
        bm = m.group(1)
        expect = "[%d]" % bm_pos.get(bm, -1)
        if f["cached"] != expect:
            bad_cache.append((bm, f["cached"], expect))
    check("field_cache_matches_position", not bad_cache, str(bad_cache[:5]))
    check("field_count", len(fields) == len(plan["citation_ops"]),
          "%d vs %d" % (len(fields), len(plan["citation_ops"])))
    cited_bms = {re.match(r"REF\s+(\S+)", f["instr"]).group(1) for f in fields}
    missing_bm = [b for b in plan["bookmarks"].values() if b not in bm_pos]
    check("all_bookmarks_present", not missing_bm, str(missing_bm))
    uncited = [eid for eid, bm in plan["bookmarks"].items() if bm not in cited_bms]

    entry_pidx = {op["p_index"] for op in plan["entry_ops"]}
    # 无损比对剔除"引用编号"本身：原文挖掉手打 [n] 候选与旧域缓存，输出挖掉新域缓存。
    # 否则重排改变缓存编号时（[6][5]->[5][6]）会误报。
    orig_cands = {}
    for c in orig_data["citation_candidates"]:
        orig_cands.setdefault(c["p_index"], []).append(c)

    def stripped(pd, cands):
        text = pd["text"]
        mask = bytearray(len(text))
        for s, e, ri in pd["spans"]:
            if pd["runs"][ri].get("field_result"):
                mask[s:e] = b"\x01" * (e - s)
        for c in cands:
            mask[c["char_start"]:c["char_end"]] = b"\x01" * (c["char_end"] - c["char_start"])
        return "".join(ch for i, ch in enumerate(text) if not mask[i])

    orig_texts = Counter(stripped(pd, orig_cands.get(pd["p_index"], []))
                         for pd in orig_data["paragraphs"] if pd["p_index"] not in entry_pidx)
    out_texts = Counter(stripped(pd, []) for pd in out_data["paragraphs"]
                        if not (pd["num_pr"] and pd["num_pr"]["num_id"] == num_id))
    check("untouched_paragraphs_lossless", orig_texts == out_texts,
          "diff=%s" % str((orig_texts - out_texts) + (out_texts - orig_texts))[:300])

    report = {
        "output": args.output, "checks": checks, "failed": fails,
        "reorder_map": plan.get("reorder_map", {}),
        "dangling_citations": plan.get("dangling_citations", []),
        "uncited_entries": uncited,
        "numbered_entries": len(numbered), "citation_fields": len(fields),
    }
    with open(args.output_json, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=1)
    print("verify: %d checks, %d failed -> %s" % (len(checks), fails, args.output_json))
    sys.exit(1 if fails else 0)


# ---------------------------------------------------------------- report
def cmd_report(args):
    with open(args.input, encoding="utf-8") as f:
        rep = json.load(f)
    lines = ["# 参考文献整理核对报告", "",
             "- 输出: `%s`" % rep["output"],
             "- 条目数: %d，正文引用域: %d" % (rep["numbered_entries"], rep["citation_fields"]),
             "- 自动校验: %d 项检查，%d 项失败" % (len(rep["checks"]), rep["failed"]), ""]
    lines += ["## 校验明细", ""]
    for c in rep["checks"]:
        lines.append("- [%s] %s %s" % ("x" if c["ok"] else " ", c["name"], c["detail"]))
    rm = rep.get("reorder_map") or {}
    changed = {o: n for o, n in rm.items() if str(o) != str(n)}
    lines += ["", "## 重排映射（旧编号→新编号）", ""]
    lines.append("仅列出变化项：%s" % (changed if changed else "无（顺序未变）"))
    lines += ["", "## 悬空引用（正文有 [n] 但列表无对应条目）", ""]
    if rep["dangling_citations"]:
        for c in rep["dangling_citations"]:
            lines.append("- 段落 %d 偏移 %d: %s" % (c["p_index"], c["char_start"], c["raw"]))
    else:
        lines.append("无")
    lines += ["", "## 未被引用的条目", ""]
    lines.append(str(rep["uncited_entries"]) if rep["uncited_entries"] else "无")
    with open(args.output, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")
    print("report -> %s" % args.output)


# ---------------------------------------------------------------- roundtrip
def cmd_roundtrip(args):
    with zipfile.ZipFile(args.input) as zf:
        raw = zf.read("word/document.xml")
    root = parse_xml(raw)
    out = serialize_xml(root, raw)
    check_root = root_tag_compatible(raw, out)
    t1 = [t.text or "" for t in ET.fromstring(raw).iter(w("t"))]
    t2 = [t.text or "" for t in ET.fromstring(out).iter(w("t"))]
    check_text = t1 == t2
    rewrite_zip(args.input, args.output, {"word/document.xml": out})
    print("roundtrip: root_tag=%s text=%s -> %s" % (check_root, check_text, args.output))
    sys.exit(0 if (check_root and check_text) else 1)


# ---------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser(description=__doc__)
    sub = ap.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("extract")
    p.add_argument("input")
    p.add_argument("-o", "--output", required=True)
    p.set_defaults(fn=cmd_extract)

    p = sub.add_parser("render")
    p.add_argument("entries")
    p.add_argument("-o", "--output")
    p.set_defaults(fn=cmd_render)

    p = sub.add_parser("auto-plan")
    p.add_argument("document")
    p.add_argument("entries")
    p.add_argument("-o", "--output", required=True)
    p.add_argument("--keep-order", action="store_true")
    p.add_argument("--keep-doi", action="store_true")
    p.add_argument("--no-update-fields", action="store_true")
    p.set_defaults(fn=cmd_auto_plan)

    p = sub.add_parser("apply")
    p.add_argument("input")
    p.add_argument("plan")
    p.add_argument("-o", "--output", required=True)
    p.set_defaults(fn=cmd_apply)

    p = sub.add_parser("verify")
    p.add_argument("output")
    p.add_argument("--orig", required=True)
    p.add_argument("--plan", required=True)
    p.add_argument("-o", "--output-json", required=True)
    p.set_defaults(fn=cmd_verify)

    p = sub.add_parser("report")
    p.add_argument("input")
    p.add_argument("-o", "--output", required=True)
    p.set_defaults(fn=cmd_report)

    p = sub.add_parser("roundtrip")
    p.add_argument("input")
    p.add_argument("-o", "--output", required=True)
    p.set_defaults(fn=cmd_roundtrip)

    args = ap.parse_args()
    args.fn(args)


if __name__ == "__main__":
    main()