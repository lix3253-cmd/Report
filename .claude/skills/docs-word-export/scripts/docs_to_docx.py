#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Claude Docs 내보내기(HTML) 또는 Markdown을 사내 보고서 서식 docx로 변환.

서식 기준: ../SKILL.md 와 ../reference/서식사양.md (2026-12-15 확정본)

사용법
  python3 docs_to_docx.py 입력.(html|md|json) -o 출력.docx [--title 제목] [--no-title]

  입력
    .html / .htm  Claude Docs의 HTML 내보내기(문서 메뉴 Export → HTML) 또는 export 도구 결과를 디코딩한 파일
    .json         Claude Docs export 도구 결과를 그대로 저장한 파일(bytes_b64 필드를 디코딩해서 사용)
    .md           Claude가 문서를 읽고 옮겨 적은 Markdown(한 줄 = 한 문단, 파이프 표, ![](경로) 그림)

핵심 동작
  - 줄 머리의 번호(1. / 1) / ① / a) / i.)는 텍스트에서 지우고, 같은 단계의 [수준N] 스타일 자동 번호로 바꿈
    → 다른 워드 파일에 붙여넣을 때 번호가 글자가 아니라 스타일 번호로 따라감
  - 제목(heading) 문단 = 주제 번호 목록(보고서 전체에서 이어짐), 일반 문단 = 본문 번호 목록(주제마다 1부터)
  - [표. 1] / [그림 2] / [별첨 1] 캡션 → `[표 1]` 형식 + SEQ 필드, 본문 참조 → REF 필드
  - 단독 문단 `[가로]` / `[세로]` → 용지 방향 전환(구역 나눔)
"""
import argparse
import base64
import html as htmlmod
import json
import os
import re
import sys

from lxml import html as LH
from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.image.image import Image as DocxImage
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.text.paragraph import Paragraph
from docx.shared import Emu, Pt, RGBColor, Twips

# ─────────────────────────── 서식 상수 ───────────────────────────
BODY_FONT = "바탕"
NORMAL_FONT = "맑은 고딕"
HEADER_TEXT = "Confidential and Privileged"
HEADER_FONT = "Times New Roman"
HEADER_COLOR = "002060"
TABLE_HEAD_FILL = "DAE9F7"

EXACT_21PT = 420  # twips

# 용지·여백(twips)
PORTRAIT = dict(w=11906, h=16838, top=1021, bottom=851, left=851, right=709)
LANDSCAPE = dict(w=16838, h=11906, top=851, bottom=709, left=851, right=1021)
HEADER_DIST, FOOTER_DIST = 283, 340
MM = 36000  # EMU per mm
IMG_LIMIT_MM = {"portrait": (182.5, 240.0), "landscape": (264.0, 160.0)}

# 단계 스타일: 이름은 서식 파일과 같게. ind는 서식 파일 번호 목록의 원래 들여쓰기(mm 환산 twips)로 기록만 해 둠.
# 서식 파일에서는 스타일이 0으로 덮어써 적용되지 않으므로, 여기서는 번호 목록 자체를 0으로 정의해
# 직접 서식(덮어쓴 들여쓰기) 없이도 들여쓰기 0이 되게 함.
# 단계 스타일: 이름은 서식 파일과 글자 하나까지 같아야 붙여넣기 시 대상 스타일과 연결됨
LEVELS = [
    dict(sid="ReportLevel1", name="[수준1] 1.", fmt="decimal", text="%1.", bold=True,
         before=240, after=0, jc="both", kern=0, ind=(397, 397), numbold=True),
    dict(sid="ReportLevel2", name="[수준2] 1)", fmt="decimal", text="%2)", bold=False,
         before=200, after=0, jc="both", kern=0, ind=(539, 397), numbold=True),
    dict(sid="ReportLevel3", name="[수준3] ①", fmt="decimalEnclosedCircle", text="%3", bold=False,
         before=0, after=40, jc="left", kern=-10, ind=(567, 283), numbold=False),
    dict(sid="ReportLevel4", name="[수준4] a)", fmt="lowerLetter", text="%4)", bold=False,
         before=0, after=40, jc="left", kern=-10, ind=(737, 283), numbold=False),
    dict(sid="ReportLevel5", name="[수준5] i)", fmt="lowerRoman", text="%5.", bold=False,
         before=0, after=40, jc="left", kern=-10, ind=(1247, 397), numbold=False),
]

ABS_TOPIC, ABS_BODY = 90, 91
NUM_TOPIC, NUM_BODY = 1, 2  # NUM_BODY = 스타일에 연결된 기본 본문 목록

CAPTION_KIND = {"표": ("표", "Tbl"), "그림": ("그림", "Fig"), "별첨": ("별첨", "Att")}
RE_CAPTION = re.compile(r"^\s*\[\s*(표|그림|별첨)\s*\.?\s*(\d+)\s*\]\s*(.*)$", re.S)
RE_REF = re.compile(r"\[\s*(표|그림|별첨)\s*\.?\s*(\d+)\s*\]")

ROMANS = ["i", "ii", "iii", "iv", "v", "vi", "vii", "viii", "ix", "x",
          "xi", "xii", "xiii", "xiv", "xv", "xvi", "xvii", "xviii", "xix", "xx"]
RE_L1 = re.compile(r"^(\d{1,2})\.\s+")
RE_L2 = re.compile(r"^(\d{1,2})\)\s*")
RE_L3 = re.compile(r"^([\u2460-\u2473])\s*")
RE_L4 = re.compile(r"^([a-z])\)\s*")
RE_L5 = re.compile(r"^(x{0,1}(?:ix|iv|v?i{0,3}))[\.\)]\s*")
LEAD_WS = "\u2003\u2002\u3000\u00a0 \t"

WARN = []


def warn(msg):
    if msg not in WARN:
        WARN.append(msg)


# ─────────────────────────── 번호 판별 ───────────────────────────
class Ctx:
    """i), v), x) 같은 모호한 번호를 앞 문단 맥락으로 판별하기 위한 상태."""

    def __init__(self):
        self.last_level = None
        self.counters = [0] * 5


def detect_marker(text, ctx):
    """줄 머리 번호를 찾아 (단계 0~4, 값, 번호를 뺀 나머지 길이) 반환."""
    m = RE_L3.match(text)
    if m:
        return 2, ord(m.group(1)) - 0x2460 + 1, m.end()
    m = RE_L1.match(text)
    if m:
        return 0, int(m.group(1)), m.end()
    m = RE_L2.match(text)
    if m:
        return 1, int(m.group(1)), m.end()
    m5 = RE_L5.match(text)
    if m5 and m5.group(1):
        tok = m5.group(1)
        closer = text[len(tok)]
        if closer == "." or len(tok) > 1:
            return 4, ROMANS.index(tok) + 1, m5.end()
        # 한 글자 i) v) x): 로마자 흐름이면 5단계, 아니면 영문 4단계
        letter_val = ord(tok) - 96
        roman_val = ROMANS.index(tok) + 1
        if ctx.last_level == 4 and ctx.counters[4] + 1 == roman_val:
            return 4, roman_val, m5.end()
        if ctx.counters[3] + 1 == letter_val and ctx.last_level in (3, 4):
            return 3, letter_val, m5.end()
        if roman_val == 1:
            return 4, 1, m5.end()
        return 3, letter_val, m5.end()
    m = RE_L4.match(text)
    if m:
        return 3, ord(m.group(1)) - 96, m.end()
    return None


def marker_label(level, value):
    if level == 0:
        return f"{value}."
    if level == 1:
        return f"{value})"
    if level == 2:
        return chr(0x2460 + value - 1) if 1 <= value <= 20 else f"({value})"
    if level == 3:
        return f"{chr(96 + value)})" if 1 <= value <= 26 else f"{value})"
    return f"{ROMANS[value - 1]}." if 1 <= value <= 20 else f"{value}."


# ─────────────────────────── HTML → 블록 ───────────────────────────
# run = dict(t=텍스트, b, i, u) 또는 dict(br=True)

def inline_runs(el, fmt=None, out=None):
    fmt = fmt or dict(b=False, i=False, u=False)
    out = out if out is not None else []
    if el.text:
        out.append(dict(t=el.text, **fmt))
    for ch in el:
        if not isinstance(ch.tag, str):  # 주석
            if ch.tail:
                out.append(dict(t=ch.tail, **fmt))
            continue
        tag = ch.tag.lower()
        f = dict(fmt)
        if tag in ("strong", "b"):
            f["b"] = True
        elif tag in ("em", "i"):
            f["i"] = True
        elif tag == "u":
            f["u"] = True
        if tag == "br":
            out.append(dict(br=True))
        elif tag == "img":
            out.append(dict(img=ch.get("src", ""), alt=ch.get("alt", "")))
        elif ch.get("data-atom") == "mention":
            pass  # 작성자 표시(@아이디)는 보고서에 넣지 않음
        elif tag in ("ul", "ol", "table"):
            pass  # 블록 단계에서 처리
        else:
            inline_runs(ch, f, out)
        if ch.tail:
            out.append(dict(t=ch.tail, **fmt))
    return out


def runs_text(runs):
    return "".join(r.get("t", "") for r in runs)


def strip_lead(runs, n_chars=None):
    """앞쪽 공백(전각·em 공백 포함)과, n_chars가 있으면 그 글자 수만큼 더 지움."""
    runs = [dict(r) for r in runs]
    # 앞 공백
    while runs and "t" in runs[0]:
        s = runs[0]["t"].lstrip(LEAD_WS)
        if s:
            runs[0]["t"] = s
            break
        runs.pop(0)
    if n_chars:
        left = n_chars
        while runs and left > 0 and "t" in runs[0]:
            t = runs[0]["t"]
            if len(t) <= left:
                left -= len(t)
                runs.pop(0)
            else:
                runs[0]["t"] = t[left:]
                left = 0
        return strip_lead(runs)
    return runs


def rstrip_runs(runs):
    runs = [dict(r) for r in runs]
    while runs:
        last = runs[-1]
        if last.get("br"):
            runs.pop()
            continue
        if "t" in last:
            s = last["t"].rstrip(LEAD_WS)
            if s:
                last["t"] = s
                break
            runs.pop()
            continue
        break
    return runs


def split_lines(runs):
    lines, cur = [], []
    for r in runs:
        if r.get("br"):
            lines.append(cur)
            cur = []
        else:
            cur.append(r)
    lines.append(cur)
    return lines


class Collector:
    def __init__(self):
        self.blocks = []
        self.ctx = Ctx()
        self.title_taken = False
        self.unmarked_bullets = 0

    # 블록 추가 ------------------------------------------------------
    def add_para(self, runs, heading_tag=None, list_ctx=None):
        imgs = [r for r in runs if "img" in r]
        runs = [r for r in runs if "img" not in r]
        for im in imgs:
            self.blocks.append(dict(kind="image", src=im["img"], alt=im.get("alt", "")))
        runs = rstrip_runs(strip_lead(runs))
        if not runs_text(runs).strip():
            return
        # 줄바꿈 뒤가 번호로 시작하면 별도 문단으로 나눔
        lines = split_lines(runs)
        groups, cur = [], None
        for ln in lines:
            ln2 = strip_lead(ln)
            if cur is None:
                cur = list(ln)
            elif detect_marker(runs_text(ln2), self.ctx) is not None:
                groups.append(cur)
                cur = list(ln)
            else:
                cur = cur + [dict(br=True)] + list(ln)
        if cur is not None:
            groups.append(cur)
        for g in groups:
            self._add_single(rstrip_runs(strip_lead(g)), heading_tag, list_ctx)

    def _add_single(self, runs, heading_tag, list_ctx):
        text = runs_text(runs).strip()
        if not text:
            return
        if text in ("[가로]", "[세로]"):
            self.blocks.append(dict(kind="orient", value="landscape" if text == "[가로]" else "portrait"))
            return
        cm = RE_CAPTION.match(text)
        if cm and not heading_tag:
            label, num = cm.group(1), int(cm.group(2))
            prefix_len = cm.start(3)
            title_runs = strip_lead(runs, prefix_len - (len(runs_text(runs)) - len(runs_text(runs).lstrip(LEAD_WS))))
            for r in title_runs:
                r["b"] = False  # 캡션은 굵지 않게
            self.blocks.append(dict(kind="caption", label=label, src_num=num, runs=title_runs))
            return
        mk = detect_marker(text, self.ctx)
        if heading_tag:
            if mk and mk[0] <= 2:
                level, value, n = mk
                self.blocks.append(dict(kind="topic", level=level, value=value,
                                        runs=strip_lead(runs, n), src=text))
                self.ctx.last_level = None
                self.ctx.counters = [0] * 5
                return
            if heading_tag == "h1" and not self.title_taken and not any(
                    b["kind"] in ("topic", "body", "plain") for b in self.blocks) and not mk:
                self.title_taken = True
                self.blocks.append(dict(kind="title", runs=runs))
                return
            if not mk:
                level = {"h1": 0, "h2": 0, "h3": 1}.get(heading_tag, 2)
                warn(f"번호 없는 제목에 주제 {level + 1}단계 번호를 붙임: \"{text[:30]}\"")
                self.blocks.append(dict(kind="topic", level=level, value=None, runs=runs, src=text))
                self.ctx.last_level = None
                self.ctx.counters = [0] * 5
                return
            # 제목에 4·5단계 번호 → 본문으로 처리
        if mk:
            level, value, n = mk
            self.blocks.append(dict(kind="body", level=level, value=value,
                                    runs=strip_lead(runs, n), src=text))
            self.ctx.last_level = level
            self.ctx.counters[level] = value
            for d in range(level + 1, 5):
                self.ctx.counters[d] = 0
            return
        if list_ctx and list_ctx[0] == "ol":
            level = min(list_ctx[1], 5) - 1
            self.blocks.append(dict(kind="body", level=level, value=None, runs=runs, src=text))
            self.ctx.last_level = level
            return
        if list_ctx and list_ctx[0] == "ul":
            self.unmarked_bullets += 1
        self.blocks.append(dict(kind="plain", runs=runs))

    # 트리 순회 ------------------------------------------------------
    def walk(self, el, list_ctx=None):
        for ch in el:
            if not isinstance(ch.tag, str):
                continue
            tag = ch.tag.lower()
            if tag in ("h1", "h2", "h3", "h4", "h5", "h6"):
                self.add_para(inline_runs(ch), heading_tag=tag)
            elif tag == "p":
                if self._is_byline(ch):
                    continue
                self.add_para(inline_runs(ch), list_ctx=list_ctx)
            elif tag in ("ul", "ol"):
                depth = (list_ctx[1] if list_ctx else 0) + 1
                for li in ch:
                    if isinstance(li.tag, str) and li.tag.lower() == "li":
                        self.walk_li(li, (tag, depth))
            elif tag == "table":
                self.blocks.append(dict(kind="table", el=ch))
            elif tag == "img":
                self.blocks.append(dict(kind="image", src=ch.get("src", ""), alt=ch.get("alt", "")))
            elif tag in ("hr", "script", "style", "head", "title", "meta"):
                continue
            elif tag in ("pre",):
                for line in ch.text_content().splitlines():
                    self.add_para([dict(t=line, b=False, i=False, u=False)])
            else:
                if any(isinstance(g.tag, str) and g.tag.lower() in (
                        "p", "h1", "h2", "h3", "h4", "ul", "ol", "table", "div", "img", "blockquote", "section")
                       for g in ch):
                    self.walk(ch, list_ctx)
                else:
                    self.add_para(inline_runs(ch), list_ctx=list_ctx)

    def _is_byline(self, p):
        """날짜 칩 · 작성자 칩만 있는 줄(문서 바로 아래 줄)은 보고서에 넣지 않음."""
        has_atom = p.find(".//*[@data-atom]") is not None
        if not has_atom:
            return False
        rest = "".join(t for t in p.itertext())
        for a in p.iterfind(".//*[@data-atom]"):
            rest = rest.replace(a.text_content(), "")
        return not rest.replace("·", "").strip(" \u00a0\u2003")

    def walk_li(self, li, list_ctx):
        inline_buf = []
        for node_text, node in self._li_parts(li):
            if node is None:
                inline_buf.extend(node_text)
                continue
            if inline_buf:
                self.add_para(inline_buf, list_ctx=list_ctx)
                inline_buf = []
            self.walk_single(node, list_ctx)
        if inline_buf:
            self.add_para(inline_buf, list_ctx=list_ctx)

    def _li_parts(self, li):
        fmt = dict(b=False, i=False, u=False)
        if li.text and li.text.strip():
            yield [dict(t=li.text, **fmt)], None
        for ch in li:
            if not isinstance(ch.tag, str):
                continue
            tag = ch.tag.lower()
            if tag in ("p", "ul", "ol", "table", "div", "h1", "h2", "h3", "h4", "img", "blockquote"):
                yield None, ch
            else:
                wrapper = LH.fromstring("<span></span>")
                wrapper.append(ch.__copy__())
                yield inline_runs(wrapper), None
            if ch.tail and ch.tail.strip():
                yield [dict(t=ch.tail, **fmt)], None

    def walk_single(self, node, list_ctx):
        holder = LH.fromstring("<div></div>")
        holder.append(node.__copy__())
        self.walk(holder, list_ctx)


# ─────────────────────────── Markdown → HTML ───────────────────────────

def md_inline(s):
    s = s.replace("&emsp;", "\u2003").replace("&nbsp;", "\u00a0").replace("&ensp;", "\u2002")
    s = re.sub(r"\\([~*_\[\]\\`|#])", lambda m: "\x00%d\x00" % ord(m.group(1)), s)
    s = htmlmod.escape(s, quote=False)
    s = s.replace("&lt;br&gt;", "<br>").replace("&lt;br/&gt;", "<br>").replace("&lt;br /&gt;", "<br>")
    s = re.sub(r"!\[([^\]]*)\]\(([^)\s]+)[^)]*\)", r'<img alt="\1" src="\2">', s)
    s = re.sub(r"\[([^\]]+)\]\(([^)]+)\)", r"\1", s)
    s = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", s)
    s = re.sub(r"__(.+?)__", r"<strong>\1</strong>", s)
    s = re.sub(r"(?<![\w*])\*(?!\s)(.+?)(?<!\s)\*(?!\w)", r"<em>\1</em>", s)
    s = re.sub(r"<u>(.+?)</u>", r"<u>\1</u>", s)
    s = re.sub(r"`([^`]+)`", r"\1", s)
    s = re.sub(r"\x00(\d+)\x00", lambda m: htmlmod.escape(chr(int(m.group(1)))), s)
    return s


def md_to_html(md):
    out = []
    lines = md.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        if line.rstrip().endswith("\\"):
            line = line.rstrip()[:-1]
        st = line.strip()
        if not st or re.fullmatch(r"-{3,}|\*{3,}", st):
            i += 1
            continue
        if st.startswith("|") and i + 1 < len(lines) and re.fullmatch(r"\|?\s*:?-{2,}.*", lines[i + 1].strip()):
            rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                rows.append(lines[i].strip())
                i += 1
            cells = [[c.strip() for c in re.split(r"(?<!\\)\|", r.strip("|"))] for r in rows]
            head, body = cells[0], cells[2:]
            h = "<table><thead><tr>" + "".join(f"<th>{md_inline(c)}</th>" for c in head) + "</tr></thead><tbody>"
            for r in body:
                h += "<tr>" + "".join(f"<td>{md_inline(c)}</td>" for c in r) + "</tr>"
            out.append(h + "</tbody></table>")
            continue
        m = re.match(r"^(#{1,6})\s+(.*)$", st)
        if m:
            n = len(m.group(1))
            out.append(f"<h{n}>{md_inline(m.group(2))}</h{n}>")
        else:
            st2 = re.sub(r"^\s*(?:[-*+]\s+|>\s*)", "", line)
            out.append(f"<p>{md_inline(st2)}</p>")
        i += 1
    return "\n".join(out)


# ─────────────────────────── docx 기반 서식 ───────────────────────────

def W(xml):
    return parse_xml(xml)


def fonts_xml(name):
    return f'<w:rFonts w:ascii="{name}" w:hAnsi="{name}" w:eastAsia="{name}" w:cs="{name}"/>'


def setup_styles(doc):
    styles = doc.styles.element
    # 문서 기본값: 테마 글꼴이 맑은 고딕보다 앞서지 않도록 직접 지정
    rpr_def = styles.find(qn("w:docDefaults") + "/" + qn("w:rPrDefault") + "/" + qn("w:rPr"))
    if rpr_def is not None:
        for old in rpr_def.findall(qn("w:rFonts")):
            rpr_def.remove(old)
        rpr_def.insert(0, W(f"<w:rFonts {nsdecls('w')} w:ascii=\"{NORMAL_FONT}\" w:hAnsi=\"{NORMAL_FONT}\" "
                            f"w:eastAsia=\"{NORMAL_FONT}\" w:cs=\"{NORMAL_FONT}\"/>"))
        for lang in rpr_def.findall(qn("w:lang")):
            lang.set(qn("w:eastAsia"), "ko-KR")

    normal = doc.styles["Normal"].element
    for tag in ("w:pPr", "w:rPr"):
        for old in normal.findall(qn(tag)):
            normal.remove(old)
    normal.append(W(
        f"<w:pPr {nsdecls('w')}><w:widowControl w:val=\"0\"/><w:wordWrap w:val=\"0\"/>"
        "<w:autoSpaceDE w:val=\"0\"/><w:autoSpaceDN w:val=\"0\"/>"
        "<w:spacing w:before=\"0\" w:after=\"160\" w:line=\"259\" w:lineRule=\"auto\"/><w:jc w:val=\"both\"/></w:pPr>"))
    normal.append(W(f"<w:rPr {nsdecls('w')}>{fonts_xml(NORMAL_FONT)}<w:sz w:val=\"20\"/><w:szCs w:val=\"20\"/>"
                    "<w:lang w:eastAsia=\"ko-KR\"/></w:rPr>"))

    for i, lv in enumerate(LEVELS):
        ilvl = f'<w:ilvl w:val="{i}"/>' if i else ""
        kern = f'<w:spacing w:val="{lv["kern"]}"/>' if lv["kern"] else ""
        bold = "<w:b/><w:bCs/>" if lv["bold"] else ""
        styles.append(W(
            f"<w:style {nsdecls('w')} w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"{lv['sid']}\">"
            f"<w:name w:val=\"{lv['name']}\"/><w:basedOn w:val=\"Normal\"/><w:qFormat/>"
            "<w:pPr><w:widowControl/>"
            f"<w:numPr>{ilvl}<w:numId w:val=\"{NUM_BODY}\"/></w:numPr>"
            "<w:wordWrap/><w:autoSpaceDE/><w:autoSpaceDN/>"
            f"<w:spacing w:before=\"{lv['before']}\" w:after=\"{lv['after']}\" w:line=\"{EXACT_21PT}\" w:lineRule=\"exact\"/>"
            "<w:ind w:left=\"0\" w:firstLine=\"0\"/>"
            f"<w:jc w:val=\"{lv['jc']}\"/></w:pPr>"
            f"<w:rPr>{fonts_xml(BODY_FONT)}{bold}{kern}<w:sz w:val=\"24\"/><w:szCs w:val=\"24\"/></w:rPr>"
            "</w:style>"))

    # 캡션: 워드 기본 캡션 스타일(caption)을 사양 값으로 다시 정의
    cap = doc.styles["Caption"].element
    for tag in ("w:pPr", "w:rPr"):
        for old in cap.findall(qn(tag)):
            cap.remove(old)
    cap.append(W(f"<w:pPr {nsdecls('w')}><w:keepNext/>"
                 f"<w:spacing w:before=\"120\" w:after=\"40\" w:line=\"{EXACT_21PT}\" w:lineRule=\"exact\"/>"
                 "<w:jc w:val=\"left\"/></w:pPr>"))
    cap.append(W(f"<w:rPr {nsdecls('w')}>{fonts_xml(BODY_FONT)}<w:b w:val=\"0\"/><w:bCs w:val=\"0\"/>"
                 "<w:i w:val=\"0\"/><w:iCs w:val=\"0\"/><w:color w:val=\"auto\"/>"
                 "<w:sz w:val=\"22\"/><w:szCs w:val=\"22\"/></w:rPr>"))


def lvl_xml(i, lv, with_style, start=1):
    pstyle = f'<w:pStyle w:val="{lv["sid"]}"/>' if with_style else ""
    nb = "<w:b/><w:bCs/>" if lv["numbold"] else "<w:b w:val=\"0\"/><w:bCs w:val=\"0\"/>"
    return (f"<w:lvl w:ilvl=\"{i}\"><w:start w:val=\"{start}\"/><w:numFmt w:val=\"{lv['fmt']}\"/>{pstyle}"
            f"<w:suff w:val=\"space\"/><w:lvlText w:val=\"{lv['text']}\"/><w:lvlJc w:val=\"left\"/>"
            "<w:pPr><w:ind w:left=\"0\" w:firstLine=\"0\"/></w:pPr>"
            f"<w:rPr>{nb}</w:rPr></w:lvl>")


class Numbering:
    def __init__(self, doc):
        self.root = doc.part.numbering_part.element
        for ch in list(self.root):
            self.root.remove(ch)
        self.next_id = 3
        for aid, with_style, nsid in ((ABS_TOPIC, False, "5A1E7A01"), (ABS_BODY, True, "5A1E7A02")):
            lvls = "".join(lvl_xml(i, lv, with_style) for i, lv in enumerate(LEVELS))
            self.root.append(W(f"<w:abstractNum {nsdecls('w')} w:abstractNumId=\"{aid}\">"
                               f"<w:nsid w:val=\"{nsid}\"/><w:multiLevelType w:val=\"multilevel\"/>"
                               f"{lvls}</w:abstractNum>"))
        self.topic_num = self._num(NUM_TOPIC, ABS_TOPIC, {})
        self._num(NUM_BODY, ABS_BODY, {})

    def _num(self, nid, aid, starts):
        ovr = "".join(f"<w:lvlOverride w:ilvl=\"{k}\"><w:startOverride w:val=\"{v}\"/></w:lvlOverride>"
                      for k, v in sorted(starts.items()))
        el = W(f"<w:num {nsdecls('w')} w:numId=\"{nid}\"><w:abstractNumId w:val=\"{aid}\"/>{ovr}</w:num>")
        self.root.append(el)
        return el

    def set_topic_starts(self, starts):
        for k, v in sorted(starts.items()):
            self.topic_num.append(W(f"<w:lvlOverride {nsdecls('w')} w:ilvl=\"{k}\">"
                                    f"<w:startOverride w:val=\"{v}\"/></w:lvlOverride>"))

    def new_body_list(self):
        nid = self.next_id
        self.next_id += 1
        self._num(nid, ABS_BODY, {k: 1 for k in range(5)})
        return nid


def set_numpr(p, ilvl, num_id):
    ppr = p._p.get_or_add_pPr()
    numpr = ppr.get_or_add_numPr()
    numpr.get_or_add_ilvl().val = ilvl
    numpr.get_or_add_numId().val = num_id


def apply_section(sec, orient):
    g = PORTRAIT if orient == "portrait" else LANDSCAPE
    sec.orientation = WD_ORIENT.PORTRAIT if orient == "portrait" else WD_ORIENT.LANDSCAPE
    sec.page_width, sec.page_height = Twips(g["w"]), Twips(g["h"])
    sec.top_margin, sec.bottom_margin = Twips(g["top"]), Twips(g["bottom"])
    sec.left_margin, sec.right_margin = Twips(g["left"]), Twips(g["right"])
    sec.header_distance, sec.footer_distance = Twips(HEADER_DIST), Twips(FOOTER_DIST)
    sec.gutter = Twips(0)
    sec.different_first_page_header_footer = False


def body_width_twips(orient):
    g = PORTRAIT if orient == "portrait" else LANDSCAPE
    return g["w"] - g["left"] - g["right"]


def run_fmt(run, font=None, size=None, bold=None, italic=None, underline=None, kern=None, color=None):
    rpr = run._r.get_or_add_rPr()
    if font:
        rf = rpr.get_or_add_rFonts()
        for a in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
            rf.set(qn(a), font)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if underline is not None:
        run.underline = underline
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    if size:
        run.font.size = Pt(size)
    if kern:
        sp = OxmlElement("w:spacing")
        sp.set(qn("w:val"), str(kern))
        after = ("w:w", "w:kern", "w:position", "w:sz", "w:szCs", "w:highlight", "w:u", "w:effect",
                 "w:bdr", "w:shd", "w:fitText", "w:vertAlign", "w:rtl", "w:cs", "w:em", "w:lang",
                 "w:eastAsianLayout", "w:specVanish", "w:oMath")
        nxt = next((c for c in rpr if c.tag in [qn(a) for a in after]), None)
        if nxt is not None:
            nxt.addprevious(sp)
        else:
            rpr.append(sp)


def mark_fmt(p, font=None, size=None, bold=False):
    """문단 기호(빈 줄 높이)에도 글자 서식을 줌."""
    ppr = p._p.get_or_add_pPr()
    rpr = ppr.find(qn("w:rPr"))
    if rpr is None:
        rpr = OxmlElement("w:rPr")
        ppr.append(rpr)
    if font:
        rf = OxmlElement("w:rFonts")
        for a in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
            rf.set(qn(a), font)
        rpr.append(rf)
    if bold:
        rpr.append(OxmlElement("w:b"))
    if size:
        for t in ("w:sz", "w:szCs"):
            e = OxmlElement(t)
            e.set(qn("w:val"), str(int(size * 2)))
            rpr.append(e)


def add_field(p, instr, result, fmt):
    def mk(kind=None, text=None, instr_text=None):
        r = p.add_run()
        fmt(r)
        if kind:
            fc = OxmlElement("w:fldChar")
            fc.set(qn("w:fldCharType"), kind)
            r._r.append(fc)
        if instr_text is not None:
            it = OxmlElement("w:instrText")
            it.set(qn("xml:space"), "preserve")
            it.text = instr_text
            r._r.append(it)
        if text is not None:
            r.text = text
        return r
    mk(kind="begin")
    mk(instr_text=f" {instr} ")
    mk(kind="separate")
    mk(text=result)
    mk(kind="end")


def bookmark(p, name, bid, start=True):
    el = OxmlElement("w:bookmarkStart" if start else "w:bookmarkEnd")
    el.set(qn("w:id"), str(bid))
    if start:
        el.set(qn("w:name"), name)
    p._p.append(el)


def setup_header_footer(sec):
    hp = sec.header.paragraphs[0]
    hp.text = ""
    pf = hp.paragraph_format
    hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf.space_before, pf.space_after, pf.line_spacing = Pt(12), Pt(0), 1.0
    r = hp.add_run(HEADER_TEXT)
    run_fmt(r, font=HEADER_FONT, size=10, bold=True, color=HEADER_COLOR)

    fp = sec.footer.paragraphs[0]
    fp.text = ""
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_field(fp, "PAGE", "1", lambda r: run_fmt(r, font=BODY_FONT, size=11))


# ─────────────────────────── 문서 작성 ───────────────────────────
class Writer:
    def __init__(self, blocks, base_dir):
        self.blocks = blocks
        self.base_dir = base_dir
        self.doc = Document()
        zoom = self.doc.settings.element.find(qn("w:zoom"))
        if zoom is not None and zoom.get(qn("w:percent")) is None:
            zoom.set(qn("w:percent"), "100")  # 기본 서식 파일의 스키마 오류 보정
        setup_styles(self.doc)
        self.num = Numbering(self.doc)
        self.orient = "portrait"
        sec = self.doc.sections[0]
        apply_section(sec, "portrait")
        setup_header_footer(sec)
        # 기본 빈 문단 제거
        body = self.doc.element.body
        for p in body.findall(qn("w:p")):
            body.remove(p)
        self.bm_id = 100
        self.cap_map = {}     # (label, 원문 번호) → 새 번호
        self.cap_count = {"표": 0, "그림": 0, "별첨": 0}
        self.style_by_level = [self.doc.styles[lv["name"]] for lv in LEVELS]

    # 캡션 번호 미리 매김(본문 참조가 앞에 나와도 맞게)
    def plan_captions(self):
        cnt = {"표": 0, "그림": 0, "별첨": 0}
        for b in self.blocks:
            if b["kind"] == "caption":
                cnt[b["label"]] += 1
                b["seq"] = cnt[b["label"]]
                key = (b["label"], b["src_num"])
                if key in self.cap_map:
                    warn(f"캡션 번호 중복: [{b['label']} {b['src_num']}] → 본문 참조는 처음 것에 연결")
                else:
                    self.cap_map[key] = b["seq"]
                if b["src_num"] != b["seq"]:
                    warn(f"캡션 번호 재정렬: [{b['label']}. {b['src_num']}] → [{b['label']} {b['seq']}]")

    def ref_name(self, label, seq):
        return f"_Ref{CAPTION_KIND[label][1]}{seq}"

    # 글자 넣기(본문 참조는 REF 필드로)
    def put_runs(self, p, runs, font=None, size=None, refs=True, kill_bold=False):
        for r in runs:
            if r.get("br"):
                p.add_run().add_break(WD_BREAK.LINE)
                continue
            text = r.get("t", "")
            if not text:
                continue
            pos = 0
            for m in (RE_REF.finditer(text) if refs else []):
                if m.start() > pos:
                    self._run(p, text[pos:m.start()], r, font, size, kill_bold)
                label, n = m.group(1), int(m.group(2))
                seq = self.cap_map.get((label, n))
                if seq is None:
                    warn(f"본문 참조 [{label} {n}]에 해당하는 캡션이 없어 글자로 둠")
                    self._run(p, f"[{label} {n}]", r, font, size, kill_bold)
                else:
                    add_field(p, f"REF {self.ref_name(label, seq)} \\h", f"[{label} {seq}]",
                              lambda rr: run_fmt(rr, font=font, size=size, bold=False if not r.get("b") else True,
                                                 italic=r.get("i") or None))
                pos = m.end()
            if pos < len(text):
                self._run(p, text[pos:], r, font, size, kill_bold)

    def _run(self, p, text, r, font, size, kill_bold):
        run = p.add_run(text)
        run_fmt(run, font=font, size=size,
                bold=(False if kill_bold else (True if r.get("b") else None)),
                italic=True if r.get("i") else None,
                underline=True if r.get("u") else None)

    def build(self):
        self.reorder_captions()
        self.plan_captions()
        self.check_numbers()
        body_list = None  # None = 스타일 기본 목록
        for b in self.blocks:
            k = b["kind"]
            if k == "orient":
                if b["value"] != self.orient:
                    self.orient = b["value"]
                    sec = self.doc.add_section(WD_SECTION.NEW_PAGE)
                    apply_section(sec, self.orient)
                continue
            if k == "title":
                self.title(b["runs"])
            elif k == "topic":
                p = self.doc.add_paragraph(style=self.style_by_level[b["level"]])
                set_numpr(p, b["level"], NUM_TOPIC)
                p.paragraph_format.keep_with_next = True
                self.put_runs(p, b["runs"])
                body_list = self.num.new_body_list()
            elif k == "body":
                p = self.doc.add_paragraph(style=self.style_by_level[b["level"]])
                if body_list is not None:
                    set_numpr(p, b["level"], body_list)
                elif b["level"]:
                    set_numpr(p, b["level"], NUM_BODY)
                self.put_runs(p, b["runs"])
            elif k == "plain":
                p = self.doc.add_paragraph(style=self.style_by_level[3])
                set_numpr(p, 0, 0)  # [수준4]에서 번호만 끔
                self.put_runs(p, b["runs"])
            elif k == "caption":
                self.caption(b)
            elif k == "table":
                self.table(b["el"])
            elif k == "image":
                self.image(b)
        return self.doc

    def title(self, runs):
        if not runs_text(runs).strip():
            return
        p = self.doc.add_paragraph()
        pf = p.paragraph_format
        pf.space_before, pf.space_after = Pt(6), Pt(12)
        sp = p._p.get_or_add_pPr().find(qn("w:spacing"))
        sp.set(qn("w:line"), str(EXACT_21PT))
        sp.set(qn("w:lineRule"), "exact")
        mark_fmt(p, BODY_FONT, 14, bold=True)
        for r in runs:
            if r.get("br"):
                p.add_run().add_break(WD_BREAK.LINE)
                continue
            run = p.add_run(r.get("t", ""))
            run_fmt(run, font=BODY_FONT, size=14, bold=True, underline=True, kern=-8,
                    italic=True if r.get("i") else None)

    def caption(self, b):
        p = self.doc.add_paragraph(style=self.doc.styles["Caption"])
        label, seq = b["label"], b["seq"]
        name = self.ref_name(label, seq)
        self.bm_id += 1
        bookmark(p, name, self.bm_id, True)
        p.add_run(f"[{label} ")
        add_field(p, f"SEQ {CAPTION_KIND[label][0]} \\* ARABIC", str(seq), lambda r: None)
        p.add_run("]")
        bookmark(p, name, self.bm_id, False)
        if b["runs"]:
            p.add_run(" ")
            self.put_runs(p, b["runs"], kill_bold=True)

    def reorder_captions(self):
        """표·그림 바로 아래에 있는 캡션은 바로 위로 옮김."""
        bl = self.blocks
        i = 1
        while i < len(bl):
            b = bl[i]
            prev = bl[i - 1]
            if b["kind"] == "caption" and prev["kind"] in ("table", "image"):
                before = bl[i - 2] if i >= 2 else None
                if not (before and before["kind"] == "caption"):
                    bl[i - 1], bl[i] = bl[i], bl[i - 1]
            i += 1

    def check_numbers(self):
        """원문에 적힌 번호와 자동 번호가 다르면 알림. 주제 시작 번호는 원문을 따름."""
        topic = [0] * 5
        starts = {}
        seen_higher = [False] * 5
        body = [0] * 5
        for b in self.blocks:
            if b["kind"] == "topic":
                L = b["level"]
                if b["value"] is not None and L not in starts and not any(seen_higher[:L]) \
                        and topic[L] == 0 and b["value"] != 1:
                    starts[L] = b["value"]
                    topic[L] = b["value"] - 1
                topic[L] += 1
                for d in range(L + 1, 5):
                    topic[d] = 0
                seen_higher[L] = True
                if b["value"] is not None and b["value"] != topic[L]:
                    warn(f"주제 번호 차이: 원문 {marker_label(L, b['value'])} → 자동 {marker_label(L, topic[L])} "
                         f"\"{b['src'][:30]}\"")
                body = [0] * 5
            elif b["kind"] == "body":
                L = b["level"]
                body[L] += 1
                for d in range(L + 1, 5):
                    body[d] = 0
                if b["value"] is not None and b["value"] != body[L]:
                    warn(f"본문 번호 차이: 원문 {marker_label(L, b['value'])} → 자동 {marker_label(L, body[L])} "
                         f"\"{b['src'][:30]}\"")
        if starts:
            self.num.set_topic_starts(starts)

    # 표 ----------------------------------------------------------------
    def table(self, tel):
        rows = []
        for tr in tel.iter():
            if isinstance(tr.tag, str) and tr.tag.lower() == "tr":
                in_head = any(isinstance(a.tag, str) and a.tag.lower() == "thead" for a in tr.iterancestors())
                cells = [c for c in tr if isinstance(c.tag, str) and c.tag.lower() in ("td", "th")]
                rows.append((in_head, cells))
        if not rows:
            return
        # 격자 계산(병합 반영)
        occupied = {}
        layout = []  # (r, c, rs, cs, el)
        ncols = 0
        for r, (_, cells) in enumerate(rows):
            c = 0
            for el in cells:
                while occupied.get((r, c)):
                    c += 1
                rs = max(1, int(el.get("rowspan", "1") or 1))
                cs = max(1, int(el.get("colspan", "1") or 1))
                for dr in range(rs):
                    for dc in range(cs):
                        occupied[(r + dr, c + dc)] = True
                layout.append((r, c, rs, cs, el))
                c += cs
                ncols = max(ncols, c)
        nrows = len(rows)
        t = self.doc.add_table(rows=nrows, cols=ncols)
        tw = body_width_twips(self.orient)
        colw = tw // ncols
        tbl = t._tbl
        tblPr = tbl.tblPr
        for tag in ("w:tblStyle", "w:tblW", "w:jc", "w:tblBorders", "w:tblLayout", "w:tblCellMar", "w:tblLook"):
            for old in tblPr.findall(qn(tag)):
                tblPr.remove(old)
        for x in (W(f"<w:tblW {nsdecls('w')} w:w=\"5000\" w:type=\"pct\"/>"),
                  W(f"<w:jc {nsdecls('w')} w:val=\"center\"/>"),
                  W(f"<w:tblBorders {nsdecls('w')}>" + "".join(
                      f"<w:{s} w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"000000\"/>"
                      for s in ("top", "left", "bottom", "right", "insideH", "insideV")) + "</w:tblBorders>"),
                  W(f"<w:tblLayout {nsdecls('w')} w:type=\"autofit\"/>"),
                  W(f"<w:tblCellMar {nsdecls('w')}><w:top w:w=\"35\" w:type=\"dxa\"/>"
                    "<w:left w:w=\"70\" w:type=\"dxa\"/><w:bottom w:w=\"35\" w:type=\"dxa\"/>"
                    "<w:right w:w=\"70\" w:type=\"dxa\"/></w:tblCellMar>")):
            tblPr.append(x)
        grid = tbl.tblGrid
        for gc in grid.findall(qn("w:gridCol")):
            gc.set(qn("w:w"), str(colw))
        for r, (in_head, cells) in enumerate(rows):
            tr = t.rows[r]._tr
            trPr = tr.get_or_add_trPr()
            trPr.append(OxmlElement("w:cantSplit"))
            all_th = cells and all(c.tag.lower() == "th" for c in cells)
            if in_head or (r == 0 and all_th):
                trPr.append(OxmlElement("w:tblHeader"))
        for r in range(nrows):
            for c in range(ncols):
                t.cell(r, c).width = Twips(colw)
        for (r, c, rs, cs, el) in layout:
            cell = t.cell(r, c)
            if rs > 1 or cs > 1:
                cell = cell.merge(t.cell(min(r + rs, nrows) - 1, min(c + cs, ncols) - 1))
            head = el.tag.lower() == "th" or rows[r][0]
            self.fill_cell(cell, el, head)
        # 병합으로 생긴 칸 포함 모든 칸 세로 가운데
        for tc in tbl.iter(qn("w:tc")):
            tcPr = tc.get_or_add_tcPr()
            if tcPr.find(qn("w:vAlign")) is None:
                tcPr.append(W(f"<w:vAlign {nsdecls('w')} w:val=\"center\"/>"))
            for p in tc.findall(qn("w:p")):
                self._cell_para_fmt(p)

    def _cell_para_fmt(self, p_el):
        pf = Paragraph(p_el, None).paragraph_format
        pf.space_before, pf.space_after, pf.line_spacing = Pt(0), Pt(0), 1.0

    def fill_cell(self, cell, el, head):
        bg = el.get("data-bg") or ""
        m = re.search(r"background(?:-color)?\s*:\s*(#[0-9a-fA-F]{6})", el.get("style", "") or "")
        if m:
            bg = m.group(1)
        fill = TABLE_HEAD_FILL if head and not bg else bg.lstrip("#").upper()
        tcPr = cell._tc.get_or_add_tcPr()
        if fill:
            tcPr.append(W(f"<w:shd {nsdecls('w')} w:val=\"clear\" w:color=\"auto\" w:fill=\"{fill}\"/>"))
        # 칸 안 문단 모으기
        holder = LH.fromstring("<div></div>")
        has_block = any(isinstance(g.tag, str) and g.tag.lower() in ("p", "ul", "ol", "div") for g in el)
        if has_block:
            for g in el:
                holder.append(g.__copy__())
            paras = []
            for g in holder:
                if not isinstance(g.tag, str):
                    continue
                if g.tag.lower() in ("ul", "ol"):
                    for li in g.iter("li"):
                        paras.append(inline_runs(li))
                else:
                    paras.append(inline_runs(g))
        else:
            paras = [inline_runs(el)]
        first = True
        for runs in paras:
            runs = rstrip_runs(strip_lead([r for r in runs if "img" not in r]))
            p = cell.paragraphs[0] if first else cell.add_paragraph()
            first = False
            if head:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            mark_fmt(p, BODY_FONT, 11, bold=head)
            self.put_runs(p, [dict(r, b=True) if head and "t" in r else r for r in runs],
                          font=BODY_FONT, size=11)
        if first:
            mark_fmt(cell.paragraphs[0], BODY_FONT, 11, bold=head)
            if head:
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

    # 그림 --------------------------------------------------------------
    def image(self, b):
        src = b["src"]
        blob = None
        if src.startswith("data:"):
            m = re.match(r"data:image/(png|jpe?g|gif);base64,(.*)$", src, re.S | re.I)
            if m:
                blob = base64.b64decode(m.group(2))
            else:
                warn("PNG/JPEG/GIF가 아닌 그림은 넣지 않음")
                return
        else:
            path = src if os.path.isabs(src) else os.path.join(self.base_dir, src)
            if os.path.exists(path):
                if not re.search(r"\.(png|jpe?g|gif)$", path, re.I):
                    warn(f"PNG/JPEG/GIF가 아닌 그림은 넣지 않음: {src}")
                    return
                with open(path, "rb") as f:
                    blob = f.read()
            else:
                warn(f"그림 파일을 찾지 못해 넣지 않음(웹 주소 그림은 파일로 받아 경로를 지정): {src[:60]}")
                p = self.doc.add_paragraph(style=self.style_by_level[3])
                set_numpr(p, 0, 0)
                p.add_run(f"[그림 누락: {b.get('alt') or os.path.basename(src)[:40]}]")
                return
        import io
        info = DocxImage.from_blob(blob)
        w_mm = info.px_width / (info.horz_dpi or 96) * 25.4
        h_mm = info.px_height / (info.vert_dpi or 96) * 25.4
        max_w, max_h = IMG_LIMIT_MM[self.orient]
        scale = min(1.0, max_w / w_mm, max_h / h_mm)  # 확대 안 함
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf = p.paragraph_format
        pf.space_before, pf.space_after, pf.line_spacing = Pt(6), Pt(2), 1.0
        p.add_run().add_picture(io.BytesIO(blob), width=Emu(int(w_mm * scale * MM)),
                                height=Emu(int(h_mm * scale * MM)))


# ─────────────────────────── 실행 ───────────────────────────

def load_html(path):
    ext = os.path.splitext(path)[1].lower()
    with open(path, "rb") as f:
        raw = f.read()
    if ext == ".json":
        obj = json.loads(raw.decode("utf-8"))
        b64 = (obj.get("data") or {}).get("bytes_b64") or obj.get("bytes_b64")
        if not b64:
            sys.exit("JSON 안에 bytes_b64가 없습니다.")
        return base64.b64decode(b64).decode("utf-8")
    text = raw.decode("utf-8-sig")
    if ext in (".md", ".markdown", ".txt"):
        return md_to_html(text)
    return text


def main():
    ap = argparse.ArgumentParser(description="Claude Docs/Markdown → 사내 보고서 서식 docx")
    ap.add_argument("input")
    ap.add_argument("-o", "--output", required=True)
    ap.add_argument("--title", help="보고서 제목(지정 시 문서의 첫 제목 대신 사용)")
    ap.add_argument("--no-title", action="store_true", help="보고서 제목 문단을 만들지 않음")
    args = ap.parse_args()

    src_html = load_html(args.input)
    root = LH.fromstring(f"<div>{src_html}</div>") if "<html" not in src_html.lower() else LH.fromstring(src_html)
    body = root.find(".//body")
    col = Collector()
    col.walk(body if body is not None else root)
    blocks = col.blocks
    if col.unmarked_bullets:
        warn(f"번호 없는 글머리표 {col.unmarked_bullets}개는 번호 없는 본문 문단으로 넣음")
    blocks = [b for b in blocks if not (args.no_title and b["kind"] == "title")]
    if args.title is not None and not args.no_title:
        blocks = [b for b in blocks if b["kind"] != "title"]
        if args.title.strip():
            blocks.insert(0, dict(kind="title", runs=[dict(t=args.title.strip(), b=False, i=False, u=False)]))

    base_dir = os.path.dirname(os.path.abspath(args.input))
    doc = Writer(blocks, base_dir).build()
    doc.save(args.output)

    counts = {}
    for b in blocks:
        counts[b["kind"]] = counts.get(b["kind"], 0) + 1
    print(f"저장: {args.output}")
    print("구성: " + ", ".join(f"{k} {v}" for k, v in counts.items()))
    if WARN:
        print("확인 필요:")
        for w in WARN:
            print("  - " + w)


if __name__ == "__main__":
    main()
