# -*- coding: utf-8 -*-
"""check_card.py — 会员经理速查卡 AC 校验器（fail-closed，任一 FAIL 即 exit 1）。

AC1：L1–L4 对照表 4 数据行 × 两列「能独立做什么」「怎么获得」（查 PPTX 源文件表格结构）
AC2：背面 4 条生命周期时限 + 4 个企业微信用法（查 PPTX 背面页与 PDF 第 2 页文本）
AC3：源文件全部文本 run 字号 ≥ 9pt（查 PPTX 每个 run 的显式字号）
附加：副驾复核队列句恰好出现 1 次；AI 不计算金额句出现；电话号码/人名尊称扫描零命中；
     PDF 两页、页面=裁切+3mm 出血、TrimBox=210×297mm（锚 spec 声明值，E269 口径）。
输出：stdout 逐项 PASS/FAIL + evidence/check_card_log.txt
"""
from __future__ import annotations

import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tools"))
sys.stdout.reconfigure(encoding="utf-8", errors="replace")

import content as C

RESULTS: list[tuple[str, bool, str]] = []

def check(name: str, ok: bool, detail: str = ""):
    RESULTS.append((name, bool(ok), detail))

# ---------------------------------------------------------------- PPTX 源检查
from pptx import Presentation
from pptx.util import Pt

prs = Presentation(str(ROOT / "manager_card.pptx"))
slides = list(prs.slides)
check("pptx.slides == 2", len(slides) == 2, f"got {len(slides)}")

# 保密红线：元数据不得残留作者人名（python-pptx 默认 last_modified_by 清除）
cp = prs.core_properties
check("pptx metadata author empty", not (cp.author or "").strip(), f"author={cp.author!r}")
check("pptx metadata last_modified_by empty", not (cp.last_modified_by or "").strip(),
      f"last_modified_by={cp.last_modified_by!r}")

def slide_texts(slide) -> list[str]:
    out = []
    for sh in slide.shapes:
        if sh.has_text_frame:
            for p in sh.text_frame.paragraphs:
                t = "".join(r.text for r in p.runs)
                if t.strip():
                    out.append(t)
        if getattr(sh, "has_table", False) and sh.has_table:
            for row in sh.table.rows:
                for cell in row.cells:
                    for p in cell.text_frame.paragraphs:
                        t = "".join(r.text for r in p.runs)
                        if t.strip():
                            out.append(t)
    return out

def all_runs(slide):
    for sh in slide.shapes:
        if sh.has_text_frame:
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    yield r
        if getattr(sh, "has_table", False) and sh.has_table:
            for row in sh.table.rows:
                for cell in row.cells:
                    for p in cell.text_frame.paragraphs:
                        for r in p.runs:
                            yield r

# AC3：全部 run 显式字号 >= 9pt
bad_sizes = []
for si, s in enumerate(slides, 1):
    for r in all_runs(s):
        sz = r.font.size
        if sz is None or sz < Pt(C.MIN_PT):
            bad_sizes.append((si, r.text[:20], None if sz is None else sz.pt))
check("AC3 all runs >= 9pt (source file)", not bad_sizes,
      f"violations={bad_sizes[:5]}" if bad_sizes else f"min checked={C.MIN_PT}pt, all runs explicit")

# AC1：表格结构（4 数据行 × 两列命名列）
tables = [sh.table for sh in slides[0].shapes if sh.has_table]
check("front has exactly 1 table", len(tables) == 1, f"got {len(tables)}")
if tables:
    tb = tables[0]
    hdr = [tb.cell(0, j).text.strip() for j in range(len(tb.columns))]
    check("AC1 header has 能独立做什么", C.TABLE_HEADERS[1] in hdr, f"header={hdr}")
    check("AC1 header has 怎么获得", C.TABLE_HEADERS[2] in hdr, f"header={hdr}")
    data_rows = len(tb.rows) - 1
    check("AC1 table has 4 data rows", data_rows == 4, f"got {data_rows}")
    labels = [tb.cell(i, 0).text.strip() for i in range(1, len(tb.rows))]
    for lvl in ("L1", "L2", "L3", "L4"):
        hit = any(lvl in lb for lb in labels)
        check(f"AC1 row label {lvl}", hit, f"labels={labels}")
    filled = all(
        tb.cell(i, 1).text.strip() and tb.cell(i, 2).text.strip()
        for i in range(1, len(tb.rows))
    )
    check("AC1 both named columns filled in all 4 rows", filled)
    for kw in ("能接待", "能维护", "能撮合", "能带教"):
        check(f"AC1 level name {kw} verbatim", any(kw in lb for lb in labels), f"labels={labels}")

# AC2：背面 4 时限 + 4 企微用法（PPTX 背面页；计数口径=段落精确匹配，子串存在另测）
back_txt = "\n".join(slide_texts(slides[1])) if len(slides) > 1 else ""
back_paras = [t.strip() for t in slide_texts(slides[1])]
for lead, _ in C.TIME_LIMITS:
    n = sum(1 for t in back_paras if t == lead)
    check(f"AC2 time limit lead-entry x1: {lead}", n == 1, f"para-exact={n}")
    check(f"AC2 time limit verbatim present: {lead}", lead in back_txt)
for name, _ in C.WECOM_CASES:
    n = sum(1 for t in back_paras if t == name)
    check(f"AC2 WeCom case entry x1: {name}", n == 1, f"para-exact={n}")
    check(f"AC2 WeCom case verbatim present: {name}", name in back_txt)

# 正面 4 问逐字
front_txt = "\n".join(slide_texts(slides[0])) if slides else ""
for q, _ in C.QUESTIONS:
    check(f"front question verbatim: {q}", q in front_txt)

# 副驾句恰好 1 次（全文两页）
full_txt = front_txt + "\n" + back_txt
n_cop = full_txt.count(C.COPILOT_SENTENCE)
check("copilot review-queue sentence appears once", n_cop == 1, f"count={n_cop}")
check("AI-does-not-compute-amounts rule present", "AI 不计算金额" in full_txt, f"count={full_txt.count('AI 不计算金额')}")

# 保密扫描：电话号码 / 人名尊称 零命中（扫描器不引用命中原文，M5 口径）
phone_pat = re.compile(r"1[3-9]\d{9}|0\d{2,3}-\d{7,8}")
name_pat = re.compile(r"[张王李赵刘陈杨黄周吴徐孙马朱胡郭何高林宋郑韩唐冯于董萧程曹袁邓许傅沈曾彭吕卢蒋蔡贾薛叶阎余潘杜戴夏钟汪田任姜范方石姚谭廖邹熊金陆郝孔白崔康毛邱秦江史顾侯邵孟龙万段雷钱汤尹黎易常武乔贺赖龚文](?=(先生|女士|老师|总|经理|主管))")
for label, pat in (("phone number", phone_pat), ("person name + honorific", name_pat)):
    check(f"scan zero {label} (pptx incl. table cells)", not pat.search(full_txt))

# ---------------------------------------------------------------- PDF 检查
import pymupdf

doc = pymupdf.open(ROOT / "assets" / "print" / "manager_card_print.pdf")
check("pdf.pages == 2", doc.page_count == 2, f"got {doc.page_count}")
MM = 72.0 / 25.4
pdf_full_txt = ""
for i, page in enumerate(doc, 1):
    w_mm = (page.rect.width) / MM
    h_mm = (page.rect.height) / MM
    check(f"pdf page{i} MediaBox == 216x303mm (trim+3mm bleed)",
          abs(w_mm - 216.0) < 0.1 and abs(h_mm - 303.0) < 0.1, f"{w_mm:.2f}x{h_mm:.2f}mm")
    tb = page.trimbox
    tw_mm = (tb[2] - tb[0]) / MM
    th_mm = (tb[3] - tb[1]) / MM
    check(f"pdf page{i} TrimBox == declared 210x297mm",
          abs(tw_mm - 210.0) < 0.1 and abs(th_mm - 297.0) < 0.1, f"{tw_mm:.2f}x{th_mm:.2f}mm")
    check(f"pdf page{i} TrimBox position centered (3mm offsets)",
          abs(tb[0] - 3 * MM) < 0.1 * MM and abs(tb[1] - 3 * MM) < 0.1 * MM
          and abs((page.rect.width - tb[2]) - 3 * MM) < 0.1 * MM
          and abs((page.rect.height - tb[3]) - 3 * MM) < 0.1 * MM,
          f"offsets=({tb[0] / MM:.2f},{tb[1] / MM:.2f},{(page.rect.width - tb[2]) / MM:.2f},{(page.rect.height - tb[3]) / MM:.2f})mm")
    bb = page.bleedbox
    check(f"pdf page{i} BleedBox == MediaBox",
          abs((bb[2] - bb[0]) / MM - 216.0) < 0.1 and abs((bb[3] - bb[1]) / MM - 303.0) < 0.1)
    txt = page.get_text()
    pdf_full_txt += txt
    check(f"pdf page{i} carries card title", "会员经理速查卡" in txt)

for label, pat in (("phone number", phone_pat), ("person name + honorific", name_pat)):
    check(f"scan zero {label} (pdf text)", not pat.search(pdf_full_txt))

# AC2 在 PDF 第 2 页复核
if doc.page_count >= 2:
    p2 = doc[1].get_text()
    for lead, _ in C.TIME_LIMITS:
        check(f"AC2 pdf back side has: {lead}", lead in p2)
    for name, _ in C.WECOM_CASES:
        check(f"AC2 pdf back side has: {name}", name in p2)

# 颜色空间：印刷 PDF 应 CMYK（rgb 算子=0，k 算子>0）
content_stream = b"".join(doc[i].read_contents() for i in range(doc.page_count))
rgb_ops = content_stream.count(b" rg") + content_stream.count(b" RG")
k_ops = content_stream.count(b" k ") + content_stream.count(b"\nk") + content_stream.count(b" k\n")
check("print PDF color ops: rgb==0", rgb_ops == 0, f"rgb_ops={rgb_ops}")
check("print PDF color ops: cmyk(k/fill)>0", k_ops > 0, f"k_ops={k_ops}")

# 字体嵌入：资源表无未嵌入 Helvetica
fonts_found = set()
for i in range(doc.page_count):
    for f in doc[i].get_fonts():
        fonts_found.add(f[3])
check("no unembedded Helvetica in resources", not any("Helvetica" in f for f in fonts_found),
      f"fonts={sorted(fonts_found)}")
doc.close()

# ---------------------------------------------------------------- 汇总
lines = []
fails = 0
for name, ok, detail in RESULTS:
    mark = "PASS" if ok else "FAIL"
    if not ok:
        fails += 1
    lines.append(f"[{mark}] {name}" + (f" | {detail}" if detail else ""))
lines.append(f"\nTOTAL {len(RESULTS)} checks, {fails} FAIL")
report = "\n".join(lines)
print(report)
log = ROOT / "evidence" / "check_card_log.txt"
log.write_text(report, encoding="utf-8")
sys.exit(1 if fails else 0)
