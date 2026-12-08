#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
office_tool.py - Read and edit Korean office documents with the Python standard library only.

Formats
  .hwpx                       read, replace, replace-seq, set-cell, add-para, delete-para, new
  .odt .ods .odp              read, replace
  .cell (Hancell) .xlsx       read, replace (shared strings / inline strings)
  .show (Hanshow) .pptx       read, replace
  .ozd (OZ Report)            read (best effort: text recovery only, no editing)
  .hwp (legacy binary)        not supported: ask the user to save it as .hwpx in Hangul

Usage
  python office_tool.py read FILE [--json]
  python office_tool.py replace FILE OUT --map MAP.json          # {"old": "new", ...}
  python office_tool.py replace FILE OUT --pair OLD NEW [--pair OLD NEW ...]
  python office_tool.py replace-seq FILE OUT --old TEXT --values VALUES.json   # ["v1", "v2", ...]
  python office_tool.py set-cell FILE OUT --table N --row R --col C --text TEXT
  python office_tool.py set-cell FILE OUT --cells CELLS.json     # [{"table":0,"row":1,"col":2,"text":"..."}]
  python office_tool.py add-para FILE OUT --after N --text TEXT [--section S]
  python office_tool.py delete-para FILE OUT --para N [--section S]
  python office_tool.py new OUT --text-file BODY.txt              # one paragraph per line
  python office_tool.py check FILE

Indexes printed by `read` (section, paragraph, table, row, col) are 0-based and are the
same numbers the editing commands take.

The blank document used by `new` comes from python-hwpx (Apache-2.0,
https://github.com/airmang/python-hwpx), data/Skeleton.hwpx.
"""

import argparse
import base64
import copy
import io
import json
import os
import re
import sys
import tempfile
import zipfile
import zlib
import xml.etree.ElementTree as ET

# ---------------------------------------------------------------- namespaces
NS = {
    "hp": "http://www.hancom.co.kr/hwpml/2011/paragraph",
    "hs": "http://www.hancom.co.kr/hwpml/2011/section",
    "hh": "http://www.hancom.co.kr/hwpml/2011/head",
    "hc": "http://www.hancom.co.kr/hwpml/2011/core",
    "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
    "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
    "office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    "draw": "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}


def q(prefix, local):
    return "{%s}%s" % (NS[prefix], local)


SENTINEL = "\x00"  # marks a tab, line break or object inside a paragraph; matches never cross it


class ToolError(Exception):
    pass


# ---------------------------------------------------------------- zip + xml helpers
def detect_kind(path):
    ext = os.path.splitext(path)[1].lower()
    with open(path, "rb") as f:
        head = f.read(8)
    if head.startswith(b"\xd0\xcf\x11\xe0"):
        if ext == ".ozd":
            return "ozd"
        return "ole"
    if ext == ".ozd":
        return "ozd"
    if not head.startswith(b"PK"):
        raise ToolError("ZIP 형식이 아닙니다(%s). 지원 형식: hwpx, odt/ods/odp, cell/xlsx, show/pptx, ozd" % path)
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        mime = z.read("mimetype").decode("ascii", "ignore").strip() if "mimetype" in names else ""
    if "Contents/content.hpf" in names or mime.startswith("application/hwp"):
        return "hwpx"
    if mime.startswith("application/vnd.oasis.opendocument"):
        return "odf"
    if "xl/workbook.xml" in names:
        return "xlsx"
    if "ppt/presentation.xml" in names:
        return "pptx"
    if "word/document.xml" in names:
        raise ToolError("Word(.docx) 파일입니다. 이 도구의 대상이 아닙니다.")
    raise ToolError("알 수 없는 ZIP 문서입니다: %s" % path)


class Package:
    """A ZIP package kept in memory; writes back with the original order and compression."""

    def __init__(self, path=None, raw=None):
        src = io.BytesIO(raw) if raw is not None else path
        with zipfile.ZipFile(src) as z:
            self.infos = z.infolist()
            self.comment = z.comment
            names = [i.filename for i in self.infos]
            if len(names) != len(set(names)):
                raise ToolError("ZIP 안에 같은 이름의 항목이 두 번 있습니다. 손상된 파일일 수 있어 고치지 않습니다.")
            self.data = {i.filename: z.read(i.filename) for i in self.infos}
        self.trees = {}  # name -> XmlPart

    def names(self):
        return [i.filename for i in self.infos]

    def has(self, name):
        return name in self.data

    def part(self, name):
        if name not in self.trees:
            self.trees[name] = XmlPart(self.data[name])
        return self.trees[name]

    def save(self, out):
        for name, part in self.trees.items():
            if part.dirty:
                self.data[name] = part.serialize()
        fd, tmp = tempfile.mkstemp(prefix=".office_tool_", suffix=".tmp", dir=os.path.dirname(os.path.abspath(out)))
        os.close(fd)
        try:
            with zipfile.ZipFile(tmp, "w") as z:
                z.comment = self.comment
                for info in self.infos:
                    zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                    zi.external_attr = info.external_attr
                    zi.create_system = info.create_system
                    zi.comment = info.comment
                    zi.extra = info.extra
                    if info.filename == "mimetype":
                        zi.compress_type = zipfile.ZIP_STORED
                    else:
                        zi.compress_type = info.compress_type
                    z.writestr(zi, self.data[info.filename])
            os.replace(tmp, out)
        finally:
            if os.path.exists(tmp):
                os.remove(tmp)


_DECL_RE = re.compile(rb"^\s*(<\?xml[^>]*\?>)")
_XML_NS = "http://www.w3.org/XML/1998/namespace"


def _local(tag):
    return tag.split("}")[-1] if isinstance(tag, str) else ""


def _esc_text(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _esc_attr(s):
    return (s.replace("&", "&amp;").replace("<", "&lt;").replace('"', "&quot;")
            .replace(chr(10), "&#10;").replace(chr(13), "&#13;").replace(chr(9), "&#9;"))


class XmlPart:
    """An XML part parsed with ElementTree and written back by our own serializer.

    The serializer keeps the document's own prefixes (hp:, hs:, a:, default namespace ...) and declares
    every namespace the source declared, on the root element, so prefixes used inside attribute values
    (mc:Ignorable, Requires=..., xsi:type=...) stay valid. Documents where one prefix is bound to two
    different namespaces are refused instead of being rewritten.
    """

    def __init__(self, raw):
        m = _DECL_RE.match(raw)
        self.decl = m.group(1).decode("ascii", "replace") if m else None
        decls = []
        state = {"elements": 0}

        class Target(ET.TreeBuilder):
            def start_ns(self_, prefix, uri):  # noqa: N805
                # (prefix, uri, declared on the root element?)
                decls.append((prefix or "", uri, state["elements"] == 0))

            def start(self_, tag, attrs):  # noqa: N805
                state["elements"] += 1
                return ET.TreeBuilder.start(self_, tag, attrs)

        parser = ET.XMLParser(target=Target(insert_comments=True, insert_pis=True))
        parser.feed(raw)
        self.root = parser.close()
        self.declared = {}      # prefix -> uri, every declaration of the source, written on the root
        self.elem_prefix = {}   # uri -> prefix used for element names (may be "" = default namespace)
        self.attr_prefix = {}   # uri -> non-empty prefix used for attribute names
        self.conflict = None
        for prefix, uri, on_root in decls:
            if prefix in self.declared and self.declared[prefix] != uri:
                self.conflict = prefix
                continue
            if prefix == "" and not on_root and uri != "":
                # a default namespace that starts below the root cannot be moved up safely
                # (unprefixed QName values such as xsi:type="T" on the root would change meaning)
                self.conflict = ""
                continue
            self.declared[prefix] = uri
            self.elem_prefix.setdefault(uri, prefix)
            if prefix:
                self.attr_prefix.setdefault(uri, prefix)
        self.dirty = False

    def _new_prefix(self, uri):
        k = 0
        while "ns%d" % k in self.declared:
            k += 1
        p = "ns%d" % k
        self.declared[p] = uri
        return p

    def _name(self, qn, attr=False):
        if not qn.startswith("{"):
            return qn
        uri, local = qn[1:].split("}", 1)
        if uri == _XML_NS:
            return "xml:" + local
        if attr:
            if uri not in self.attr_prefix:  # attributes never take the default namespace
                self.attr_prefix[uri] = self._new_prefix(uri)
            return self.attr_prefix[uri] + ":" + local
        if uri not in self.elem_prefix:
            self.elem_prefix[uri] = self.attr_prefix.get(uri) or self._new_prefix(uri)
            self.attr_prefix.setdefault(uri, self.elem_prefix[uri])
        p = self.elem_prefix[uri]
        return local if p == "" else p + ":" + local

    def serialize(self):
        if self.conflict is not None:
            raise ToolError("이 문서는 네임스페이스 선언이 특이해서(접두어 %s) 안전하게 저장할 수 없습니다. "
                            "원본 프로그램에서 직접 고쳐 주세요." % (self.conflict or "없는 기본 네임스페이스"))
        body = []
        for child in self.root:
            self._write(child, body)
        name = self._name(self.root.tag)
        attrs = ['%s="%s"' % (self._name(k, True), _esc_attr(v)) for k, v in self.root.attrib.items()]
        self._check_unqualified(self.root)
        ns = ['xmlns%s="%s"' % ((":" + p) if p else "", _esc_attr(u)) for p, u in self.declared.items()]
        head = " ".join([name] + ns + attrs)
        if not len(self.root) and not self.root.text:
            xml = "<%s/>" % head
        else:
            xml = "<%s>%s%s</%s>" % (head, _esc_text(self.root.text or ""), "".join(body), name)
        decl = self.decl or '<?xml version="1.0" encoding="UTF-8" standalone="yes" ?>'
        decl = re.sub(r"encoding\s*=\s*([\"'])[^\"']*\1", 'encoding="UTF-8"', decl)  # we always write UTF-8
        return (decl + xml).encode("utf-8")

    def _check_unqualified(self, e):
        if not e.tag.startswith("{") and self.declared.get("", "") != "":
            raise ToolError("기본 네임스페이스 안에 네임스페이스 없는 요소(%s)가 있어 안전하게 저장할 수 없습니다." % e.tag)

    def _write(self, e, out):
        if e.tag is ET.Comment:
            out.append("<!--%s-->" % (e.text or ""))
        elif e.tag is ET.ProcessingInstruction:
            out.append("<?%s?>" % (e.text or ""))
        else:
            self._check_unqualified(e)
            name = self._name(e.tag)
            attrs = ['%s="%s"' % (self._name(k, True), _esc_attr(v)) for k, v in e.attrib.items()]
            head = " ".join([name] + attrs)
            if not len(e) and not e.text:
                out.append("<%s/>" % head)
            else:
                out.append("<%s>" % head)
                out.append(_esc_text(e.text or ""))
                for child in e:
                    self._write(child, out)
                out.append("</%s>" % name)
        if e.tail:
            out.append(_esc_text(e.tail))


# ---------------------------------------------------------------- text slots (shared by every format)
class Slots:
    """Text pieces of one paragraph in order. Each slot is (element, 'text'|'tail')."""

    def __init__(self):
        self.items = []  # list of (elem, attr) or None for a sentinel

    def add(self, elem, attr):
        self.items.append((elem, attr))

    def sep(self):
        self.items.append(None)

    def texts(self):
        return [SENTINEL if s is None else (getattr(s[0], s[1]) or "") for s in self.items]

    def joined(self):
        return "".join(self.texts())

    def replace(self, old, new, limit=None, start=0):
        """Replace `old` by `new` across slot boundaries (never across a sentinel). Returns count.

        Searching starts at `start` and continues after each inserted value, so a value that contains
        `old` is never replaced again. `self.last_end` is the position right after the last insertion.
        """
        self.last_end = start
        if not old or SENTINEL in old:
            return 0
        count = 0
        while limit is None or count < limit:
            texts = self.texts()
            joined = "".join(texts)
            pos = joined.find(old, start)
            if pos < 0:
                break
            end = pos + len(old)
            offs = []
            o = 0
            for t in texts:
                offs.append(o)
                o += len(t)
            i = max(k for k in range(len(texts)) if offs[k] <= pos and (len(texts[k]) > 0 and offs[k] + len(texts[k]) > pos))
            j = max(k for k in range(len(texts)) if offs[k] < end and len(texts[k]) > 0)
            ei, ai = self.items[i]
            si = texts[i]
            if i == j:
                setattr(ei, ai, si[:pos - offs[i]] + new + si[end - offs[i]:])
            else:
                setattr(ei, ai, si[:pos - offs[i]] + new)
                for k in range(i + 1, j):
                    if self.items[k] is not None:
                        setattr(self.items[k][0], self.items[k][1], "")
                ej, aj = self.items[j]
                setattr(ej, aj, texts[j][end - offs[j]:])
            count += 1
            start = pos + len(new)
            self.last_end = start
        return count


# ---------------------------------------------------------------- HWPX
def hwpx_sections(pkg):
    names = [n for n in pkg.names() if re.match(r"Contents/section\d+\.xml$", n)]
    return sorted(names, key=lambda n: int(re.search(r"(\d+)", n.split("/")[-1]).group(1)))


def hwpx_para_slots(p):
    slots = Slots()
    for run in p.findall(q("hp", "run")):
        for child in run:
            if child.tag == q("hp", "t"):
                slots.add(child, "text")
                for sub in child:
                    slots.sep()
                    slots.add(sub, "tail")
            else:
                slots.sep()  # section/column settings, field begin/end, table, picture...: a boundary
    return slots


def hwpx_para_text(p):
    out = []
    for run in p.findall(q("hp", "run")):
        for t in run.findall(q("hp", "t")):
            out.append(t.text or "")
            for sub in t:
                local = _local(sub.tag)
                out.append("\t" if local == "tab" else "\n" if local == "lineBreak" else "")
                out.append(sub.tail or "")
    return "".join(out)


def hwpx_tables(pkg):
    """Tables in document order: list of (section_index, tbl_element)."""
    res = []
    for si, name in enumerate(hwpx_sections(pkg)):
        for tbl in pkg.part(name).root.iter(q("hp", "tbl")):
            res.append((si, tbl))
    return res


def hwpx_cells(tbl):
    cells = []
    for tr in tbl.findall(q("hp", "tr")):
        for tc in tr.findall(q("hp", "tc")):
            addr = tc.find(q("hp", "cellAddr"))
            span = tc.find(q("hp", "cellSpan"))
            r = int(addr.get("rowAddr", 0)) if addr is not None else 0
            c = int(addr.get("colAddr", 0)) if addr is not None else 0
            rs = int(span.get("rowSpan", 1)) if span is not None else 1
            cs = int(span.get("colSpan", 1)) if span is not None else 1
            cells.append((r, c, rs, cs, tc))
    return cells


def hwpx_cell_text(tc):
    sub = tc.find(q("hp", "subList"))
    paras = sub.findall(q("hp", "p")) if sub is not None else []
    return "\n".join(hwpx_para_text(p) for p in paras)


def _shape_paragraphs(p):
    """Paragraphs inside text boxes / shapes of paragraph p (not inside tables)."""
    out = []

    def walk(e):
        for child in e:
            if child.tag == q("hp", "tbl"):
                continue
            if child.tag == q("hp", "p"):
                out.append(child)
            walk(child)

    walk(p)
    return out


def hwpx_read(pkg):
    result = {"format": "hwpx", "sections": [], "tables": []}
    table_ids = {}
    for idx, (si, tbl) in enumerate(hwpx_tables(pkg)):
        table_ids[id(tbl)] = idx
    for si, name in enumerate(hwpx_sections(pkg)):
        root = pkg.part(name).root
        paras = []
        for pi, p in enumerate(root.findall(q("hp", "p"))):
            entry = {"para": pi, "text": hwpx_para_text(p)}
            tids = [table_ids[id(t)] for t in p.iter(q("hp", "tbl"))]
            if tids:
                entry["tables"] = tids
            boxes = [hwpx_para_text(bp) for bp in _shape_paragraphs(p)]
            boxes = [b for b in boxes if b.strip()]
            if boxes:
                entry["textboxes"] = boxes
            paras.append(entry)
        result["sections"].append({"section": si, "paragraphs": paras})
    for idx, (si, tbl) in enumerate(hwpx_tables(pkg)):
        cells = [{"row": r, "col": c, "rowSpan": rs, "colSpan": cs, "text": hwpx_cell_text(tc)}
                 for r, c, rs, cs, tc in hwpx_cells(tbl)]
        result["tables"].append({"table": idx, "section": si, "rows": int(tbl.get("rowCnt", 0) or 0),
                                 "cols": int(tbl.get("colCnt", 0) or 0), "cells": cells})
    return result


def hwpx_all_paragraphs(pkg):
    for name in hwpx_sections(pkg):
        part = pkg.part(name)
        for p in part.root.iter(q("hp", "p")):
            yield part, p


def drop_lineseg(p):
    for ls in p.findall(q("hp", "linesegarray")):
        p.remove(ls)


def hwpx_replace(pkg, pairs, limit=None):
    counts = {old: 0 for old, _ in pairs}
    for part, p in hwpx_all_paragraphs(pkg):
        slots = hwpx_para_slots(p)
        changed = False
        for old, new in pairs:
            n = slots.replace(old, new, limit)
            if n:
                counts[old] += n
                changed = True
        if changed:
            drop_lineseg(p)
            part.dirty = True
    return counts


def hwpx_replace_seq(pkg, old, values):
    vals = list(values)
    done = 0
    for part, p in hwpx_all_paragraphs(pkg):
        slots = hwpx_para_slots(p)
        changed = False
        pos = 0
        while vals and slots.replace(old, vals[0], limit=1, start=pos):
            pos = slots.last_end  # continue after the inserted value, never inside it
            vals.pop(0)
            done += 1
            changed = True
        if changed:
            drop_lineseg(p)
            part.dirty = True
        if not vals:
            break
    return done


def _set_para_text(p, text):
    """Keep the first run's character style, put `text` in it, drop the other text."""
    runs = p.findall(q("hp", "run"))
    target_t = None
    for run in runs:
        for t in run.findall(q("hp", "t")):
            if target_t is None:
                target_t = t
            else:
                run.remove(t)
    if target_t is None:
        if not runs:
            run = ET.SubElement(p, q("hp", "run"), {"charPrIDRef": "0"})
            p.remove(run)
            p.insert(0, run)
        else:
            run = runs[0]
        target_t = ET.SubElement(run, q("hp", "t"))
    for sub in list(target_t):
        target_t.remove(sub)
    lines = text.split("\n")
    target_t.text = lines[0]
    for line in lines[1:]:
        br = ET.SubElement(target_t, q("hp", "lineBreak"))
        br.tail = line
    drop_lineseg(p)


def _has_objects(p):
    """True if the paragraph holds anything besides plain text (table, picture, field, shape...)."""
    for top in p:
        if top.tag not in (q("hp", "run"), q("hp", "linesegarray")):
            return True
    for run in p.findall(q("hp", "run")):
        for child in run:
            if child.tag != q("hp", "t"):
                return True
            for sub in child:
                if sub.tag not in (q("hp", "tab"), q("hp", "lineBreak")) or len(sub):
                    return True
    return False


def hwpx_set_cell(pkg, table, row, col, text):
    tables = hwpx_tables(pkg)
    if not 0 <= table < len(tables):
        raise ToolError("표 번호 %d 가 없습니다(표 %d개)." % (table, len(tables)))
    si, tbl = tables[table]
    for r, c, rs, cs, tc in hwpx_cells(tbl):
        if r == row and c == col:
            sub = tc.find(q("hp", "subList"))
            paras = sub.findall(q("hp", "p")) if sub is not None else []
            if not paras:
                raise ToolError("표 %d 의 %d행 %d열 칸에 글 영역이 없어 채울 수 없습니다." % (table, row, col))
            if any(_has_objects(p) for p in paras):
                raise ToolError("표 %d 의 %d행 %d열 칸에 표·그림·누름틀 같은 개체가 있어 통째로 바꾸지 않습니다. "
                                "칸 안의 글자만 바꾸려면 replace 를 쓰세요." % (table, row, col))
            _set_para_text(paras[0], text)
            for extra in paras[1:]:
                sub.remove(extra)
            pkg.part(hwpx_sections(pkg)[si]).dirty = True
            return
    raise ToolError("표 %d 에 %d행 %d열 칸이 없습니다(병합된 칸이면 왼쪽 위 칸 번호를 쓰세요)." % (table, row, col))


def _section_part(pkg, section):
    names = hwpx_sections(pkg)
    if not 0 <= section < len(names):
        raise ToolError("구역 번호 %d 가 없습니다(구역 %d개)." % (section, len(names)))
    return pkg.part(names[section])


class _Ids:
    """Paragraph ids not used anywhere in the document."""

    def __init__(self, pkg):
        self.used = {0}
        for _, p in hwpx_all_paragraphs(pkg):
            v = p.get("id", "")
            if v.isdigit():
                self.used.add(int(v))
        self.next = max(self.used) + 1
        if self.next >= 2 ** 31:  # stay inside a signed 32-bit id
            self.next = 1

    def take(self):
        while self.next in self.used:
            self.next += 1
        v = self.next
        self.used.add(v)
        self.next += 1
        return str(v)


def hwpx_add_para(pkg, section, after, text):
    ids = _Ids(pkg)
    part = _section_part(pkg, section)
    paras = part.root.findall(q("hp", "p"))
    if not 0 <= after < len(paras):
        raise ToolError("문단 번호 %d 가 없습니다(문단 %d개)." % (after, len(paras)))
    base = paras[after]
    pos = list(part.root).index(base)
    for k, line in enumerate(text.split("\n")):
        newp = copy.deepcopy(base)
        newp.set("id", ids.take())
        newp.set("pageBreak", "0")
        newp.set("columnBreak", "0")
        for nested in list(newp):
            if nested.tag != q("hp", "run"):
                newp.remove(nested)  # layout cache etc.
        for run in newp.findall(q("hp", "run")):
            for child in list(run):
                if child.tag != q("hp", "t"):
                    run.remove(child)
            if not run.findall(q("hp", "t")):
                newp.remove(run)
        _set_para_text(newp, line)
        part.root.insert(pos + 1 + k, newp)
    part.dirty = True


def hwpx_delete_para(pkg, section, para):
    part = _section_part(pkg, section)
    paras = part.root.findall(q("hp", "p"))
    if not 0 <= para < len(paras):
        raise ToolError("문단 번호 %d 가 없습니다." % para)
    p = paras[para]
    if p.find(".//" + q("hp", "secPr")) is not None:
        raise ToolError("이 문단에는 쪽 설정(secPr)이 있어서 지울 수 없습니다. 글자만 지우려면 replace를 쓰세요.")
    if len(paras) == 1:
        raise ToolError("마지막 남은 문단은 지울 수 없습니다.")
    part.root.remove(p)
    part.dirty = True


def hwpx_new(out, lines):
    pkg = Package(raw=base64.b64decode(SKELETON_HWPX_B64))  # built in memory; `out` is written once at the end
    ids = _Ids(pkg)
    name = hwpx_sections(pkg)[0]
    part = pkg.part(name)
    first = part.root.findall(q("hp", "p"))[0]
    t = first.find(".//" + q("hp", "t"))
    t.text = lines[0] if lines else ""
    drop_lineseg(first)
    for k, line in enumerate(lines[1:]):
        p = ET.SubElement(part.root, q("hp", "p"), {"id": ids.take(), "paraPrIDRef": "0", "styleIDRef": "0",
                                                    "pageBreak": "0", "columnBreak": "0", "merged": "0"})
        run = ET.SubElement(p, q("hp", "run"), {"charPrIDRef": "0"})
        tt = ET.SubElement(run, q("hp", "t"))
        tt.text = line
    part.dirty = True
    pkg.save(out)


# ---------------------------------------------------------------- ODF (odt / ods / odp)
ODF_PARA = (q("text", "p"), q("text", "h"))
ODF_INLINE = (q("text", "span"), q("text", "a"))


def odf_para_slots(p):
    slots = Slots()

    def walk(e):
        slots.add(e, "text")
        for child in e:
            if child.tag in ODF_INLINE:
                walk(child)
            else:
                slots.sep()
            slots.add(child, "tail")

    walk(p)
    return slots


def odf_para_text(p):
    out = [p.text or ""]
    for child in p:
        local = _local(child.tag)
        if child.tag in ODF_INLINE:
            out.append(odf_para_text(child))
        elif local == "s":
            out.append(" " * int(child.get(q("text", "c"), "1")))
        elif local == "tab":
            out.append("\t")
        elif local == "line-break":
            out.append("\n")
        out.append(child.tail or "")
    return "".join(out)


def odf_read(pkg):
    root = pkg.part("content.xml").root
    body = root.find(q("office", "body"))
    blocks = []
    tcount = [0]

    def walk(e):
        for child in e:
            if child.tag in ODF_PARA:
                blocks.append({"type": "heading" if child.tag == q("text", "h") else "para",
                               "text": odf_para_text(child)})
            elif child.tag == q("table", "table"):
                rows = []
                for tr in child.iter(q("table", "table-row")):
                    row = []
                    for tc in tr:
                        if tc.tag not in (q("table", "table-cell"), q("table", "covered-table-cell")):
                            continue
                        rep = int(tc.get(q("table", "number-columns-repeated"), "1"))
                        txt = "\n".join(odf_para_text(p) for p in tc.iter() if p.tag in ODF_PARA)
                        row.extend([txt] * min(rep, 50))
                    while row and row[-1] == "":
                        row.pop()
                    rows.append(row)
                while rows and not rows[-1]:
                    rows.pop()
                blocks.append({"type": "table", "table": tcount[0], "name": child.get(q("table", "name")),
                               "rows": rows})
                tcount[0] += 1
            elif child.tag == q("draw", "page"):
                blocks.append({"type": "slide", "name": child.get(q("draw", "name"))})
                walk(child)
            else:
                walk(child)

    walk(body if body is not None else root)
    return {"format": "odf", "blocks": blocks}


def odf_replace(pkg, pairs, limit=None):
    counts = {old: 0 for old, _ in pairs}
    names = [n for n in ("content.xml", "styles.xml") if pkg.has(n)]
    for name in names:
        part = pkg.part(name)
        for p in list(part.root.iter()):
            if p.tag not in ODF_PARA:
                continue
            slots = odf_para_slots(p)
            for old, new in pairs:
                n = slots.replace(old, new, limit)
                if n:
                    counts[old] += n
                    part.dirty = True
    return counts


# ---------------------------------------------------------------- OOXML helpers (cell / xlsx, show / pptx)
def rels_of(pkg, part_name):
    d, f = part_name.rsplit("/", 1)
    rname = "%s/_rels/%s.rels" % (d, f)
    if not pkg.has(rname):
        return {}
    res = {}
    for rel in pkg.part(rname).root.findall(q("rel", "Relationship")):
        target = rel.get("Target")
        if rel.get("TargetMode") == "External":
            continue
        if target.startswith("/"):
            path = target[1:]
        else:
            parts = (d + "/" + target).split("/")
            stack = []
            for s in parts:
                if s == "..":
                    if stack:
                        stack.pop()
                elif s and s != ".":
                    stack.append(s)
            path = "/".join(stack)
        res[rel.get("Id")] = (rel.get("Type", "").rsplit("/", 1)[-1], path)
    return res


def col_letters(n):
    s = ""
    n += 1
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def xlsx_shared(pkg):
    if not pkg.has("xl/sharedStrings.xml"):
        return []
    out = []
    for si in pkg.part("xl/sharedStrings.xml").root.findall(q("x", "si")):
        out.append("".join(t.text or "" for t in si.iter(q("x", "t"))
                           if not any(t in rph.iter() for rph in si.findall(q("x", "rPh")))))
    return out


def xlsx_read(pkg):
    wb = pkg.part("xl/workbook.xml").root
    rels = rels_of(pkg, "xl/workbook.xml")
    shared = xlsx_shared(pkg)
    sheets = []
    sheets_el = wb.find(q("x", "sheets"))
    for sh in (sheets_el if sheets_el is not None else []):
        rid = sh.get(q("r", "id"))
        path = rels.get(rid, (None, None))[1]
        if not path or not pkg.has(path):
            continue
        root = pkg.part(path).root
        cells = []
        for c in root.iter(q("x", "c")):
            ref = c.get("r")
            t = c.get("t", "n")
            v = c.find(q("x", "v"))
            f = c.find(q("x", "f"))
            val = v.text if v is not None else None
            if t == "s" and val is not None:
                try:
                    val = shared[int(val)]
                except (ValueError, IndexError):
                    pass
            elif t == "inlineStr":
                val = "".join(x.text or "" for x in c.iter(q("x", "t")))
            elif t == "b" and val is not None:
                val = "TRUE" if val == "1" else "FALSE"
            if val is None and f is None:
                continue
            item = {"ref": ref, "value": val}
            if f is not None and f.text:
                item["formula"] = "=" + f.text
            cells.append(item)
        merges = [m.get("ref") for m in root.iter(q("x", "mergeCell"))]
        sheets.append({"sheet": sh.get("name"), "cells": cells, "merged": merges})
    return {"format": "spreadsheet", "sheets": sheets}


def xlsx_replace(pkg, pairs, limit=None):
    counts = {old: 0 for old, _ in pairs}
    targets = []
    if pkg.has("xl/sharedStrings.xml"):
        part = pkg.part("xl/sharedStrings.xml")
        targets += [(part, si) for si in part.root.findall(q("x", "si"))]
    for name in pkg.names():
        if re.match(r"xl/worksheets/sheet\d+\.xml$", name):
            part = pkg.part(name)
            targets += [(part, is_) for is_ in part.root.iter(q("x", "is"))]
    for part, container in targets:
        slots = Slots()
        # plain text and rich-text runs join into one string; phonetic hints (rPh) are left alone
        for child in container:
            if child.tag == q("x", "t"):
                slots.add(child, "text")
            elif child.tag == q("x", "r"):
                for t in child.findall(q("x", "t")):
                    slots.add(t, "text")
            else:
                slots.sep()
        for old, new in pairs:
            n = slots.replace(old, new, limit)
            if n:
                counts[old] += n
                part.dirty = True
    return counts


def pptx_slides(pkg):
    rels = rels_of(pkg, "ppt/presentation.xml")
    lst = pkg.part("ppt/presentation.xml").root.find(q("p", "sldIdLst"))
    out = []
    for sid in (lst if lst is not None else []):
        path = rels.get(sid.get(q("r", "id")), (None, None))[1]
        if path and pkg.has(path):
            out.append(path)
    return out


def pptx_para_text(p):
    out = []
    for e in p.iter():
        if e.tag == q("a", "t"):
            out.append(e.text or "")
        elif e.tag == q("a", "br"):
            out.append("\n")
    return "".join(out)


def pptx_read(pkg):
    slides = []
    for i, path in enumerate(pptx_slides(pkg)):
        root = pkg.part(path).root
        texts = []
        tables = []
        for tbl in root.iter(q("a", "tbl")):
            rows = [["\n".join(pptx_para_text(p) for p in tc.iter(q("a", "p"))) for tc in tr.findall(q("a", "tc"))]
                    for tr in tbl.findall(q("a", "tr"))]
            tables.append(rows)
        in_table = set()
        for tbl in root.iter(q("a", "tbl")):
            for p in tbl.iter(q("a", "p")):
                in_table.add(id(p))
        for p in root.iter(q("a", "p")):
            if id(p) in in_table:
                continue
            t = pptx_para_text(p)
            if t.strip():
                texts.append(t)
        notes = []
        for typ, npath in rels_of(pkg, path).values():
            if typ == "notesSlide" and pkg.has(npath):
                for p in pkg.part(npath).root.iter(q("a", "p")):
                    t = pptx_para_text(p)
                    if t.strip() and not t.strip().isdigit():
                        notes.append(t)
        slides.append({"slide": i + 1, "file": path, "texts": texts, "tables": tables, "notes": notes})
    return {"format": "presentation", "slides": slides}


def pptx_replace(pkg, pairs, limit=None):
    counts = {old: 0 for old, _ in pairs}
    for path in pptx_slides(pkg):
        part = pkg.part(path)
        for p in part.root.iter(q("a", "p")):
            slots = Slots()
            for e in p.iter():
                if e.tag == q("a", "t"):
                    slots.add(e, "text")
                elif e.tag == q("a", "br"):
                    slots.sep()
            for old, new in pairs:
                n = slots.replace(old, new, limit)
                if n:
                    counts[old] += n
                    part.dirty = True
    return counts


# ---------------------------------------------------------------- OZD (best effort)
_HANGUL = re.compile(r"[가-힣]")


def _good_run(s):
    s = s.strip()
    if len(s) < 2:
        return False
    hangul = _HANGUL.findall(s)
    if hangul:
        # Real Korean text almost only uses the 2,350 common syllables (KS X 1001); noise does not.
        common = 0
        for ch in hangul:
            try:
                if len(ch.encode("euc-kr")) == 2:  # 8 bytes = rare syllable written as a jamo sequence
                    common += 1
            except UnicodeEncodeError:
                pass
        if common < len(hangul):
            return False
        odd = sum(1 for ch in s if not (ch.isalnum() or ch.isspace() or ch in ".,:;()[]{}<>-_/~!?%&*+='\"·※□○―…@#$^|\\"))
        return odd <= len(s) * 0.2
    letters = sum(ch.isalpha() for ch in s)
    return len(s) >= 6 and letters / len(s) >= 0.4 and not re.search(r"[^\x20-\x7e\t]", s)


def _text_runs(data):
    runs = []
    # UTF-16LE runs (Hangul + ASCII)
    for m in re.finditer(rb"(?:[\x20-\x7e\t]\x00|[\x00-\xff][\xac-\xd7]){2,}", data):
        s = m.group(0).decode("utf-16-le", "ignore")
        if _good_run(s):
            runs.append((m.start(), s))
    # UTF-8 runs
    for m in re.finditer(rb"(?:[\x20-\x7e\t]|[\xe0-\xef][\x80-\xbf]{2})+", data):
        try:
            s = m.group(0).decode("utf-8")
        except UnicodeDecodeError:
            continue
        if _good_run(s):
            runs.append((m.start(), s))
    # CP949 (EUC-KR) runs
    for m in re.finditer(rb"(?:[\x20-\x7e\t]|[\xb0-\xc8][\xa1-\xfe])+", data):
        try:
            s = m.group(0).decode("cp949")
        except UnicodeDecodeError:
            continue
        if _HANGUL.search(s) and _good_run(s):
            runs.append((m.start(), s))
    runs.sort()
    seen = set()
    out = []
    for _, s in runs:
        s = s.strip()
        if s not in seen:
            seen.add(s)
            out.append(s)
    return out


def ozd_read(path):
    with open(path, "rb") as f:
        data = f.read()
    info = {"format": "ozd", "size": len(data), "magic": data[:16].hex(), "notes": [], "streams": []}
    blobs = [("원본", data)]
    if data.startswith(b"PK"):
        info["notes"].append("ZIP 구조입니다. 안의 파일을 각각 살펴봅니다.")
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            for n in z.namelist():
                blobs.append(("zip:" + n, z.read(n)))
    else:
        # zlib / raw deflate streams hidden inside the file
        found = 0
        for m in re.finditer(rb"\x78[\x01\x5e\x9c\xda]", data):
            try:
                d = zlib.decompressobj()
                out = d.decompress(data[m.start():m.start() + 50_000_000])
                if len(out) >= 16:
                    blobs.append(("zlib@%d" % m.start(), out))
                    found += 1
            except zlib.error:
                continue
            if found >= 200:
                break
        if found:
            info["notes"].append("압축(zlib) 덩어리 %d개를 풀었습니다." % found)
    texts = []
    for label, blob in blobs:
        t = _text_runs(blob)
        if t:
            info["streams"].append({"source": label, "count": len(t)})
            texts.extend(t)
    seen = set()
    uniq = []
    for t in texts:
        if t not in seen:
            seen.add(t)
            uniq.append(t)
    info["texts"] = uniq
    info["notes"].append("OZD는 공개 규격이 없는 전용 형식입니다. 글자만 건져 낸 것이며 순서·표 모양은 원본과 다를 수 있습니다. "
                         "정확한 내용이 필요하면 오즈뷰어에서 PDF·엑셀로 저장해 올려 주세요.")
    if not uniq:
        info["notes"].append("읽을 수 있는 글자를 찾지 못했습니다(암호화되었거나 다른 압축 방식일 수 있음).")
    return info


# ---------------------------------------------------------------- printing
def print_read(res):
    fmt = res["format"]
    if fmt == "hwpx":
        for sec in res["sections"]:
            print("## 구역 %d" % sec["section"])
            for p in sec["paragraphs"]:
                tag = "[문단 %d]" % p["para"]
                if p.get("tables"):
                    tag += " (표 %s 포함)" % ", ".join(str(t) for t in p["tables"])
                print(tag, p["text"].replace("\n", " / "))
                for b in p.get("textboxes", []):
                    print("    (글상자) " + b.replace("\n", " / "))
        for t in res["tables"]:
            print("\n## 표 %d (구역 %d, %d행 x %d열)" % (t["table"], t["section"], t["rows"], t["cols"]))
            for c in t["cells"]:
                span = ""
                if c["rowSpan"] > 1 or c["colSpan"] > 1:
                    span = " (병합 %dx%d)" % (c["rowSpan"], c["colSpan"])
                print("  [%d행 %d열]%s %s" % (c["row"], c["col"], span, c["text"].replace("\n", " / ")))
    elif fmt == "odf":
        for b in res["blocks"]:
            if b["type"] == "table":
                print("\n## 표 %d %s" % (b["table"], b.get("name") or ""))
                for r in b["rows"]:
                    print("  | " + " | ".join(x.replace("\n", " / ") for x in r) + " |")
            elif b["type"] == "slide":
                print("\n## 슬라이드 %s" % (b.get("name") or ""))
            else:
                print(("# " if b["type"] == "heading" else "") + b["text"])
    elif fmt == "spreadsheet":
        for sh in res["sheets"]:
            print("## 시트: %s" % sh["sheet"])
            for c in sh["cells"]:
                extra = "  (수식 %s)" % c["formula"] if c.get("formula") else ""
                print("  %s: %s%s" % (c["ref"], c["value"], extra))
            if sh["merged"]:
                print("  병합: " + ", ".join(sh["merged"]))
    elif fmt == "presentation":
        for s in res["slides"]:
            print("## 슬라이드 %d" % s["slide"])
            for t in s["texts"]:
                print("  " + t.replace("\n", " / "))
            for ti, rows in enumerate(s["tables"]):
                print("  [표 %d]" % ti)
                for r in rows:
                    print("    | " + " | ".join(x.replace("\n", " / ") for x in r) + " |")
            if s["notes"]:
                print("  [발표자 메모] " + " / ".join(s["notes"]))
    elif fmt == "ozd":
        print("## OZD 파일 (%d바이트, 머리 %s)" % (res["size"], res["magic"]))
        for n in res["notes"]:
            print("※ " + n)
        for t in res["texts"]:
            print(t)


def read_any(path):
    kind = detect_kind(path)
    if kind == "ozd":
        return ozd_read(path)
    if kind == "ole":
        raise ToolError("옛 바이너리 형식(OLE)입니다. .hwp라면 한글에서 '다른 이름으로 저장 → HWPX'로 바꿔 올려 주세요. "
                        "옛 .cell/.show(2010 이전)도 한셀·한쇼에서 .xlsx/.pptx로 저장해 주세요.")
    pkg = Package(path)
    return {"hwpx": hwpx_read, "odf": odf_read, "xlsx": xlsx_read, "pptx": pptx_read}[kind](pkg)


def replace_any(path, out, pairs, limit=None):
    kind = detect_kind(path)
    if kind in ("ozd", "ole"):
        raise ToolError("이 형식은 고칠 수 없습니다(읽기만 가능).")
    pkg = Package(path)
    fn = {"hwpx": hwpx_replace, "odf": odf_replace, "xlsx": xlsx_replace, "pptx": pptx_replace}[kind]
    counts = fn(pkg, pairs, limit)
    pkg.save(out)
    return counts


def check(path):
    problems = []
    kind = detect_kind(path)
    if kind in ("ozd", "ole"):
        print("ZIP 문서가 아니라 검사할 XML이 없습니다(%s)." % kind)
        return 0
    with zipfile.ZipFile(path) as z:
        bad = z.testzip()
        if bad:
            problems.append("깨진 ZIP 항목: " + bad)
        infos = z.infolist()
        if kind in ("hwpx", "odf"):
            if not infos or infos[0].filename != "mimetype":
                problems.append("mimetype 이 ZIP의 첫 항목이 아닙니다.")
            elif infos[0].compress_type != zipfile.ZIP_STORED:
                problems.append("mimetype 이 압축되어 있습니다(비압축이어야 함).")
        for i in infos:
            if i.filename.endswith((".xml", ".hpf", ".rels")):
                try:
                    ET.fromstring(z.read(i.filename))
                except ET.ParseError as e:
                    problems.append("%s: XML 오류 %s" % (i.filename, e))
                if kind == "hwpx" and i.filename.startswith("Contents/"):
                    if re.search(rb"<ns\d+:", z.read(i.filename)):
                        problems.append("%s: ns0: 같은 자동 접두어가 있습니다(한글에서 빈 문서로 보일 수 있음)." % i.filename)
    if problems:
        print("문제 %d개:" % len(problems))
        for p in problems:
            print(" - " + p)
        return 1
    print("구조 검사 통과: %s (%s) - ZIP·XML 구조만 본 것입니다. 실제 모양은 한글·한셀·한쇼에서 열어 확인해야 합니다."
          % (path, kind))
    return 0


# ---------------------------------------------------------------- CLI
def load_json(path):
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass
    ap =argparse.ArgumentParser(description="HWPX/ODF/한셀/한쇼/OZD 읽기·편집 도구 (표준 라이브러리만 사용)")
    sub = ap.add_subparsers(dest="cmd", required=True)

    a = sub.add_parser("read"); a.add_argument("file"); a.add_argument("--json", action="store_true")
    a = sub.add_parser("replace"); a.add_argument("file"); a.add_argument("out")
    a.add_argument("--map"); a.add_argument("--pair", nargs=2, action="append", metavar=("OLD", "NEW"))
    a.add_argument("--max", type=int, help="한 문단에서 바꿀 최대 횟수")
    a = sub.add_parser("replace-seq"); a.add_argument("file"); a.add_argument("out")
    a.add_argument("--old", required=True); a.add_argument("--values", required=True)
    a = sub.add_parser("set-cell"); a.add_argument("file"); a.add_argument("out")
    a.add_argument("--table", type=int); a.add_argument("--row", type=int); a.add_argument("--col", type=int)
    a.add_argument("--text"); a.add_argument("--cells")
    a = sub.add_parser("add-para"); a.add_argument("file"); a.add_argument("out")
    a.add_argument("--after", type=int, required=True); a.add_argument("--text", required=True)
    a.add_argument("--section", type=int, default=0)
    a = sub.add_parser("delete-para"); a.add_argument("file"); a.add_argument("out")
    a.add_argument("--para", type=int, required=True); a.add_argument("--section", type=int, default=0)
    a = sub.add_parser("new"); a.add_argument("out"); a.add_argument("--text-file"); a.add_argument("--text")
    a = sub.add_parser("check"); a.add_argument("file")

    args = ap.parse_args(argv)
    try:
        if args.cmd == "read":
            res = read_any(args.file)
            if args.json:
                print(json.dumps(res, ensure_ascii=False, indent=1))
            else:
                print_read(res)
            return 0
        if args.cmd == "replace":
            pairs = []
            if args.map:
                pairs += list(load_json(args.map).items())
            pairs += [tuple(p) for p in (args.pair or [])]
            if not pairs:
                raise ToolError("--map 또는 --pair 로 바꿀 글자를 주세요.")
            counts = replace_any(args.file, args.out, pairs, args.max)
            for old, n in counts.items():
                print("%s바꿈 %d곳: %r" % ("" if n else "※ 못 찾음 ", n, old))
            print("저장: " + args.out)
            return 0 if all(counts.values()) else 2
        if args.cmd == "replace-seq":
            if detect_kind(args.file) != "hwpx":
                raise ToolError("replace-seq 는 hwpx 전용입니다.")
            pkg = Package(args.file)
            vals = load_json(args.values) if os.path.exists(args.values) else json.loads(args.values)
            n = hwpx_replace_seq(pkg, args.old, vals)
            pkg.save(args.out)
            print("순서대로 %d곳 바꿈 (값 %d개 중). 저장: %s" % (n, len(vals), args.out))
            return 0 if n == len(vals) else 2
        if args.cmd in ("set-cell", "add-para", "delete-para"):
            if detect_kind(args.file) != "hwpx":
                raise ToolError("%s 는 hwpx 전용입니다." % args.cmd)
            pkg = Package(args.file)
            if args.cmd == "set-cell":
                cells = load_json(args.cells) if args.cells else [
                    {"table": args.table, "row": args.row, "col": args.col, "text": args.text}]
                for c in cells:
                    hwpx_set_cell(pkg, int(c["table"]), int(c["row"]), int(c["col"]), str(c["text"]))
                print("칸 %d개를 채웠습니다." % len(cells))
            elif args.cmd == "add-para":
                hwpx_add_para(pkg, args.section, args.after, args.text)
                print("문단 %d 뒤에 추가했습니다." % args.after)
            else:
                hwpx_delete_para(pkg, args.section, args.para)
                print("문단 %d 을 지웠습니다." % args.para)
            pkg.save(args.out)
            print("저장: " + args.out)
            return 0
        if args.cmd == "new":
            if args.text_file:
                with open(args.text_file, encoding="utf-8") as f:
                    lines = f.read().splitlines()
            else:
                lines = (args.text or "").split("\n")
            hwpx_new(args.out, lines)
            print("새 문서 저장: %s (문단 %d개)" % (args.out, len(lines)))
            return 0
        if args.cmd == "check":
            return check(args.file)
    except ToolError as e:
        print("오류: %s" % e, file=sys.stderr)
        return 1


# Blank HWPX (python-hwpx data/Skeleton.hwpx, Apache-2.0), base64.
SKELETON_HWPX_B64 = (
    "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"
)

if __name__ == "__main__":
    sys.exit(main())
