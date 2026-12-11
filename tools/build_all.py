# -*- coding: utf-8 -*-
"""build_all.py — 会员经理速查卡 全量构建：SVG 母版 + 印刷 PDF(CMYK) + 屏幕 PDF(RGB) + PPTX 可编辑源 + 印前截图。

单一元素模型（layout 函数）→ 三个发射器（SVG / reportlab / python-pptx），内容同源 content.py。
运行环境：D:/tmp/delivery-venvs/2715（reportlab+pymupdf+PIL+python-pptx）。
页面框：TrimBox=210×297mm（标称 A4 成品），MediaBox=BleedBox=216×303mm（四边 3mm 出血）；
布局以 Trim 原点设计，PDF 渲染时整体平移 +bleed（E269 正解）。
"""
from __future__ import annotations

import html
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tools"))
sys.stdout.reconfigure(encoding="utf-8", errors="replace")

from content import *  # noqa: F401,F403
import content as C

from reportlab.lib.colors import CMYKColor, Color
from reportlab.pdfgen import canvas as rl_canvas

MMPT = 72.0 / 25.4

# ---------------------------------------------------------------- text helpers
def wrap_cjk(s: str, max_units: float) -> list[str]:
    lines, cur, cur_w = [], "", 0.0
    for ch in s:
        w = 0.5 if ord(ch) < 0x2E80 else 1.0
        if cur_w + w > max_units and cur:
            lines.append(cur); cur, cur_w = ch, w
        else:
            cur += ch; cur_w += w
    if cur:
        lines.append(cur)
    return lines

def baseline_y(y_top: float, size_pt: float) -> float:
    return y_top + size_pt * 0.82 * C.PT

# ---------------------------------------------------------------- element model
def el_rect(x, y, w, h, fill=None, tint=None, stroke=None, sw=0.0, r=0.0):
    return {"t": "rect", "x": x, "y": y, "w": w, "h": h, "fill": fill, "tint": tint,
            "stroke": stroke, "sw": sw, "r": r}

def el_line(x1, y1, x2, y2, color="navy", sw=0.4):
    return {"t": "line", "x1": x1, "y1": y1, "x2": x2, "y2": y2, "color": color, "sw": sw}

def el_text(x, y, s, size=10.0, weight=400, color="ink", align="l"):
    return {"t": "text", "x": x, "y": y, "s": s, "size": size, "weight": weight,
            "color": color, "align": align}

def el_dot(x, y, r=1.4, fill="accent"):
    return {"t": "dot", "x": x, "y": y, "r": r, "fill": fill}

def visual_hex(color_key: str, tint_k: float | None) -> str:
    base = C.PALETTE[color_key]["hex"] if color_key in C.PALETTE else color_key
    if not tint_k:
        return base
    rgb = [int(base[i:i + 2], 16) for i in (1, 3, 5)]
    return "#" + "".join(f"{round(v + (255 - v) * (1 - tint_k)):02X}" for v in rgb)

def color_fill_svg(e):
    if e.get("tint") is not None:
        return visual_hex(e["fill"], e["tint"])
    if e.get("fill"):
        key = e["fill"]
        if key in C.TINTS:
            return C.TINTS[key][2]
        return C.PALETTE[key]["hex"]
    return "none"

# ---------------------------------------------------------------- layout constants
CW, CH, M = C.CARD_W, C.CARD_H, C.M
CONTENT_W = CW - 2 * M
COL_L, COL_M, COL_R = 30.0, 80.0, 76.0     # 表列宽（合计=186=CONTENT_W）

def header_band(els, subtitle, side_label):
    els.append(el_rect(-3, -3, CW + 6, 29, fill="navy"))
    els.append(el_rect(-3, 26, CW + 6, 1.4, fill="accent"))
    els.append(el_text(M, 8.5, C.LABEL, size=9.5, weight=500, color="cream"))
    els.append(el_text(M, 17, "会员经理速查卡", size=18, weight=700, color="paper"))
    els.append(el_text(CW - M, 12.5, subtitle, size=9.5, weight=500, color="cream", align="r"))
    els.append(el_text(CW - M, 21.5, side_label, size=9, weight=400, color="cream_t25" if "cream_t25" in C.TINTS else "navy", align="r"))
    # 侧标在深底上需浅色：直接用 cream 50% tint
    els.pop()
    els.append(el_text(CW - M, 21.5, side_label, size=9, weight=400, color="cream", align="r"))

def section_title(els, y, s):
    els.append(el_rect(M, y + 1.4, 2.6, 2.6, fill="accent"))
    els.append(el_text(M + 5.5, y, s, size=13, weight=700, color="navy"))
    return y + 8

def footer_bar(els, text):
    els.append(el_rect(-3, CH - 10, CW + 6, 13, fill="cream_t50"))
    els.append(el_line(M, CH - 10, CW - M, CH - 10, color="navy_t25", sw=0.3))
    els.append(el_text(M, CH - 5.6, text, size=9, weight=400, color="navy"))

# ---------------------------------------------------------------- 正面
def table_row_heights():
    """按 10pt 正文动态计算行高：行高=行数×5.4+4.6。"""
    hs = []
    for _, b, c in C.TABLE_ROWS:
        n = max(len(wrap_cjk(b, (COL_M - 6) / (C.BODY_PT * C.PT))),
                len(wrap_cjk(c, (COL_R - 6) / (C.BODY_PT * C.PT))))
        hs.append(n * 5.4 + 4.6)
    return hs

def front_elements():
    els = []
    els.append(el_rect(-3, -3, CW + 6, CH + 6, fill="paper"))
    header_band(els, C.SUBTITLE_FRONT, "正面")
    y = section_title(els, 34, "认证等级 L1–L4 对照表")
    # 表格
    hs = table_row_heights()
    hh = 8.0
    yy = y + 1
    els.append(el_rect(M, yy, CONTENT_W, hh, fill="navy"))
    for cx, cw_, htxt in ((M + 3, COL_L, C.TABLE_HEADERS[0]),
                          (M + COL_L + 3, COL_M, C.TABLE_HEADERS[1]),
                          (M + COL_L + COL_M + 3, COL_R, C.TABLE_HEADERS[2])):
        els.append(el_text(cx, yy + 2.3, htxt, size=10, weight=700, color="paper"))
    ry = yy + hh
    for i, ((lvl, b, c), rh) in enumerate(zip(C.TABLE_ROWS, hs)):
        if i % 2 == 1:
            els.append(el_rect(M, ry, CONTENT_W, rh, fill="cream_t50"))
        els.append(el_line(M, ry + rh, CW - M, ry + rh, color="navy_t25", sw=0.3))
        els.append(el_text(M + 3, ry + 2.6, lvl, size=10, weight=700, color="navy"))
        for j, ln in enumerate(wrap_cjk(b, (COL_M - 6) / (C.BODY_PT * C.PT))):
            els.append(el_text(M + COL_L + 3, ry + 2.6 + j * 5.4, ln, size=C.BODY_PT, weight=400, color="ink"))
        for j, ln in enumerate(wrap_cjk(c, (COL_R - 6) / (C.BODY_PT * C.PT))):
            els.append(el_text(M + COL_L + COL_M + 3, ry + 2.6 + j * 5.4, ln, size=C.BODY_PT, weight=400, color="ink"))
        ry += rh
    els.append(el_line(M, yy, CW - M, yy, color="navy", sw=0.5))
    y = ry + 8
    # 对外发送前 4 问
    y = section_title(els, y, "对外发送前 4 问")
    for i, (q, note) in enumerate(C.QUESTIONS):
        els.append(el_dot(M + 2.2, y + 1.4, 1.8, "accent"))
        els.append(el_text(M + 7, y, f"{i + 1}. {q}", size=10.5, weight=700, color="navy"))
        els.append(el_text(M + 7, y + 5.6, note, size=C.NOTE_PT, weight=400, color="ink"))
        y += 16
    y += 8
    # 副驾使用规则
    y = section_title(els, y, "副驾使用规则")
    box_h = 26
    els.append(el_rect(M, y + 1, CONTENT_W, box_h, fill="accent_t10"))
    els.append(el_line(M, y + 1 + box_h, CW - M, y + 1 + box_h, color="accent", sw=0.4))
    yy2 = y + 5.5
    for rule in C.COPILOT_RULES:
        for j, ln in enumerate(wrap_cjk(rule, (CONTENT_W - 10) / (C.BODY_PT * C.PT))):
            els.append(el_text(M + 5, yy2 + j * 5.6, ln, size=C.BODY_PT, weight=500, color="ink"))
        yy2 += 5.6 * len(wrap_cjk(rule, (CONTENT_W - 10) / (C.BODY_PT * C.PT))) + 4
    els.append(el_text(M, CH - 16, C.USAGE_NOTE, size=C.NOTE_PT, weight=400, color="navy"))
    footer_bar(els, C.FOOTER_FRONT)
    return els

# ---------------------------------------------------------------- 背面
def back_elements():
    els = []
    els.append(el_rect(-3, -3, CW + 6, CH + 6, fill="paper"))
    header_band(els, C.SUBTITLE_BACK, "背面")
    y = section_title(els, 34, "会员生命周期关键时限")
    for i, (lead, note) in enumerate(C.TIME_LIMITS):
        els.append(el_rect(M, y, 4.2, 4.2, fill="navy" if i % 2 == 0 else "accent"))
        els.append(el_text(M + 7, y - 0.4, lead, size=10.5, weight=700, color="navy"))
        els.append(el_text(M + 7, y + 5.6, note, size=C.NOTE_PT, weight=400, color="ink"))
        y += 19
    # 生命周期时间轴（视觉强化，不承载新文案）
    ty = y + 8
    xs = [M + 14, M + CONTENT_W / 3, M + CONTENT_W * 2 / 3, CW - M - 14]
    els.append(el_line(M + 14, ty, CW - M - 14, ty, color="navy_t25", sw=0.8))
    for i, (x, (lead, _)) in enumerate(zip(xs, C.TIME_LIMITS)):
        els.append(el_dot(x, ty, 2.2, "navy" if i % 2 == 0 else "accent"))
    y = ty + 14
    # 企业微信 4 个用法
    y = section_title(els, y, "企业微信 4 个用法")
    for name, point in C.WECOM_CASES:
        chip_w = 26
        els.append(el_rect(M, y - 1, chip_w, 7.4, fill="navy"))
        els.append(el_text(M + chip_w / 2, y + 0.9, name, size=10, weight=700, color="paper", align="c"))
        for j, ln in enumerate(wrap_cjk(point, (CONTENT_W - chip_w - 9) / (C.NOTE_PT * C.PT))):
            els.append(el_text(M + chip_w + 6, y + j * 5.4, ln, size=C.NOTE_PT, weight=400, color="ink"))
        y += 7.4 + 5.4 * max(1, len(wrap_cjk(point, (CONTENT_W - chip_w - 9) / (C.NOTE_PT * C.PT)))) + 12
    # 关键提醒面板（锚定页脚上方）
    box_h = 20
    y = CH - 10 - 6 - box_h
    els.append(el_rect(M, y + 1, CONTENT_W, box_h, fill="accent_t10"))
    els.append(el_line(M, y + 1 + box_h, CW - M, y + 1 + box_h, color="accent", sw=0.4))
    els.append(el_text(M + 5, y + 5, "关键提醒", size=10, weight=700, color="accent"))
    for j, ln in enumerate(wrap_cjk(C.WARN_NOTE, (CONTENT_W - 10) / (C.BODY_PT * C.PT))):
        els.append(el_text(M + 5, y + 11 + j * 5.6, ln, size=C.BODY_PT, weight=500, color="ink"))
    footer_bar(els, C.FOOTER_BACK)
    return els

# ---------------------------------------------------------------- SVG emitter
def emit_svg(elements, w, h, path):
    parts = [f'<svg xmlns="http://www.w3.org/2000/svg" width="{w}mm" height="{h}mm" '
             f'viewBox="-4 -4 {w + 8} {h + 8}" font-family="{C.FONT_FAMILY}">']
    for e in elements:
        t = e["t"]
        if t == "rect":
            fill = color_fill_svg(e)
            stroke = C.PALETTE[e["stroke"]]["hex"] if e.get("stroke") else "none"
            parts.append(f'<rect x="{e["x"]}" y="{e["y"]}" width="{e["w"]}" height="{e["h"]}" rx="{e["r"]}" '
                         f'fill="{fill}" stroke="{stroke}" stroke-width="{e["sw"]}"/>')
        elif t == "line":
            lkey = e["color"]
            lhex = C.PALETTE[lkey]["hex"] if lkey in C.PALETTE else visual_hex(C.TINTS[lkey][0], C.TINTS[lkey][1])
            parts.append(f'<line x1="{e["x1"]}" y1="{e["y1"]}" x2="{e["x2"]}" y2="{e["y2"]}" '
                         f'stroke="{lhex}" stroke-width="{e["sw"]}"/>')
        elif t == "text":
            ckey = e["color"]
            if ckey in C.PALETTE:
                fill = C.PALETTE[ckey]["hex"]
            elif ckey in C.TINTS:
                fill = visual_hex(*C.TINTS[ckey])
            else:
                fill = ckey
            anchor = {"l": "start", "c": "middle", "r": "end"}[e["align"]]
            by = baseline_y(e["y"], e["size"])
            parts.append(f'<text x="{e["x"]}" y="{by}" font-size="{e["size"] * C.PT:.3f}" font-weight="{e["weight"]}" '
                         f'fill="{fill}" text-anchor="{anchor}">{html.escape(e["s"])}</text>')
        elif t == "dot":
            fill = C.PALETTE[e["fill"]]["hex"] if e["fill"] in C.PALETTE else visual_hex(*C.TINTS[e["fill"]])
            parts.append(f'<circle cx="{e["x"]}" cy="{e["y"] + 1.6}" r="{e["r"]}" fill="{fill}"/>')
    parts.append("</svg>")
    Path(path).write_text("\n".join(parts), encoding="utf-8")

# ---------------------------------------------------------------- reportlab emitter
FONTS = {}

def register_fonts():
    from reportlab import rl_config
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    for w, rel in C.FONT_FILES.items():
        name = f"NotoSC{w}"
        if name not in FONTS:
            pdfmetrics.registerFont(TTFont(name, str(ROOT / rel)))
            FONTS[name] = True
    rl_config.canvas_basefontname = "NotoSC400"

def rl_color(e, mode):
    if e.get("tint") is not None:
        key = e.get("fill") or e.get("stroke") or e.get("color")
        k = e["tint"][1] if isinstance(e["tint"], tuple) else e["tint"]
    else:
        key = e.get("fill") or e.get("stroke") or e.get("color")
        if key in C.TINTS:
            key, k = C.TINTS[key][0], C.TINTS[key][1]
        else:
            k = 1.0
    if key == "paper" and k == 1.0:
        return Color(1, 1, 1) if mode == "rgb" else CMYKColor(0, 0, 0, 0)
    c, m, y, kk = C.tint_cmyk(key, k)
    if mode == "rgb":
        r = 255 - round(255 * min(1, c * 0.9 + kk))
        g = 255 - round(255 * min(1, m * 0.8 + kk))
        b = 255 - round(255 * min(1, y * 0.9 + kk))
        return Color(r / 255, g / 255, b / 255)
    return CMYKColor(c, m, y, kk)

def _shift_elements(elements, off):
    out = []
    for e in elements:
        e = dict(e)
        t = e["t"]
        if t == "rect":
            e["x"] += off; e["y"] += off
        elif t == "line":
            e["x1"] += off; e["y1"] += off; e["x2"] += off; e["y2"] += off
        elif t in ("text", "dot"):
            e["x"] += off; e["y"] += off
        out.append(e)
    return out

def emit_pdf(elements, w_mm, h_mm, path, mode="cmyk", register=True, bleed_mm=0.0):
    if bleed_mm:
        elements = _shift_elements(elements, bleed_mm)
        w_mm += 2 * bleed_mm
        h_mm += 2 * bleed_mm
    if register:
        register_fonts()
    c = rl_canvas.Canvas(str(path), pagesize=(w_mm * MMPT, h_mm * MMPT), pageCompression=1)
    for e in elements:
        t = e["t"]
        if t == "rect":
            c.saveState()
            if e.get("fill"):
                c.setFillColor(rl_color(e, mode))
            if e.get("stroke"):
                c.setStrokeColor(rl_color({**e, "fill": None, "tint": None, "stroke": e["stroke"]}, mode))
                c.setLineWidth(e["sw"] * MMPT)
            if e.get("fill") and e.get("stroke"):
                c.roundRect(e["x"] * MMPT, (h_mm - e["y"] - e["h"]) * MMPT, e["w"] * MMPT, e["h"] * MMPT, e["r"] * MMPT, stroke=1, fill=1)
            elif e.get("fill"):
                c.roundRect(e["x"] * MMPT, (h_mm - e["y"] - e["h"]) * MMPT, e["w"] * MMPT, e["h"] * MMPT, e["r"] * MMPT, stroke=0, fill=1)
            elif e.get("stroke"):
                c.roundRect(e["x"] * MMPT, (h_mm - e["y"] - e["h"]) * MMPT, e["w"] * MMPT, e["h"] * MMPT, e["r"] * MMPT, stroke=1, fill=0)
            c.restoreState()
        elif t == "line":
            c.saveState()
            c.setStrokeColor(rl_color({"color": e["color"]}, mode)); c.setLineWidth(e["sw"] * MMPT)
            p = c.beginPath()
            p.moveTo(e["x1"] * MMPT, (h_mm - e["y1"]) * MMPT); p.lineTo(e["x2"] * MMPT, (h_mm - e["y2"]) * MMPT)
            c.drawPath(p, stroke=1, fill=0)
            c.restoreState()
        elif t == "text":
            key = e["color"]
            if key in C.PALETTE:
                col_e = {"color": key}
            elif key in C.TINTS:
                col_e = {"color": C.TINTS[key][0], "tint": C.TINTS[key][1]}
            else:
                col_e = {"color": "navy"}
            c.setFillColor(rl_color(col_e, mode))
            c.setFont(f"NotoSC{e['weight']}", e["size"])
            size = e["size"]
            by = baseline_y(e["y"], size)
            if e["align"] == "l":
                c.drawString(e["x"] * MMPT, (h_mm - by) * MMPT, e["s"])
            elif e["align"] == "c":
                c.drawCentredString(e["x"] * MMPT, (h_mm - by) * MMPT, e["s"])
            else:
                c.drawRightString(e["x"] * MMPT, (h_mm - by) * MMPT, e["s"])
        elif t == "dot":
            c.saveState()
            key = e["fill"]
            col_e = {"color": key} if key in C.PALETTE else {"color": C.TINTS[key][0], "tint": C.TINTS[key][1]}
            c.setFillColor(rl_color(col_e, mode))
            c.circle(e["x"] * MMPT, (h_mm - e["y"] - 1.6) * MMPT, e["r"] * MMPT, stroke=0, fill=1)
            c.restoreState()
    c.showPage()
    c.save()

def merge_pdf(files, out):
    import pymupdf
    doc = pymupdf.open()
    for f in files:
        src = pymupdf.open(f)
        doc.insert_pdf(src)
        src.close()
    doc.save(str(out), garbage=4, deflate=True)
    doc.close()

def postprocess(path, trim_w, trim_h):
    """设置 TrimBox/BleedBox + SWOP CMYK OutputIntent（印刷 PDF）。"""
    import pymupdf
    doc = pymupdf.open(path)
    bleed = 3 * MMPT
    for page in doc:
        w, h = page.rect.width, page.rect.height
        doc.xref_set_key(page.xref, "TrimBox", f"[{bleed:.2f} {bleed:.2f} {w - bleed:.2f} {h - bleed:.2f}]")
        doc.xref_set_key(page.xref, "BleedBox", f"[0 0 {w:.2f} {h:.2f}]")
    icc = Path("C:/Windows/System32/spool/drivers/color/RSWOP.icm").read_bytes()
    x = doc.get_new_xref()
    doc.update_object(x, "<< /N 4 >>")
    doc.update_stream(x, icc)
    intent = (f"<< /Type /OutputIntent /S /GTS_PDFX /OutputConditionIdentifier (US Web Coated SWOP) "
              f"/Info (US Web Coated SWOP CMYK) /RegistryName (http://www.color.org) /DestOutputProfile {x} 0 R >>")
    doc.xref_set_key(doc.pdf_catalog(), "OutputIntents", f"[{intent}]")
    doc.saveIncr()
    doc.close()

# ---------------------------------------------------------------- PPTX emitter（可编辑源文件）
def set_run(run, text, size, weight, color_hex):
    from pptx.dml.color import RGBColor
    from pptx.oxml.ns import qn
    from pptx.util import Pt
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = weight >= 700
    run.font.name = C.FONT_FAMILY
    run.font.color.rgb = RGBColor.from_string(color_hex.lstrip("#"))
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = rPr.makeelement(qn("a:ea"), {})
        rPr.append(ea)
    ea.set("typeface", C.FONT_FAMILY)

def add_tb(slide, x, y, w, h, lines):
    """lines: [(text, size, weight, color_key, align)] 每项一段。坐标 mm（Trim 原点）。"""
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Mm
    tb = slide.shapes.add_textbox(Mm(x), Mm(y), Mm(w), Mm(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    aligns = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}
    for i, (text, size, weight, ckey, align) in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = aligns[align]
        if ckey in C.PALETTE:
            hexv = C.PALETTE[ckey]["hex"]
        elif ckey in C.TINTS:
            hexv = C.TINTS[ckey][2]
        else:
            hexv = ckey
        set_run(p.add_run(), text, size, weight, hexv)
    return tb

def add_rect(slide, x, y, w, h, fill_key=None, tint=None):
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Mm
    sp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Mm(x), Mm(y), Mm(w), Mm(h))
    sp.shadow.inherit = False
    if fill_key is None:
        sp.fill.background()
        sp.line.fill.background()
        return sp
    if fill_key in C.TINTS:
        base, k, hexv = C.TINTS[fill_key]
    elif tint is not None:
        base, k, hexv = fill_key, tint, visual_hex(fill_key, tint)
    else:
        base, k, hexv = fill_key, 1.0, C.PALETTE[fill_key]["hex"]
    sp.fill.solid()
    from pptx.dml.color import RGBColor
    sp.fill.fore_color.rgb = RGBColor.from_string(hexv.lstrip("#"))
    sp.line.fill.background()
    return sp

def add_line(slide, x1, y1, x2, y2, color_key="navy_t25", sw=0.4):
    from pptx.enum.shapes import MSO_CONNECTOR
    from pptx.util import Mm, Pt as PtU
    from pptx.dml.color import RGBColor
    ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Mm(x1), Mm(y1), Mm(x2), Mm(y2))
    ln.line.width = PtU(sw * 2.834645)
    hexv = C.PALETTE[color_key]["hex"] if color_key in C.PALETTE else C.TINTS[color_key][2]
    ln.line.color.rgb = RGBColor.from_string(hexv.lstrip("#"))
    ln.shadow.inherit = False
    return ln

def build_pptx(path):
    from pptx import Presentation
    from pptx.util import Mm
    prs = Presentation()
    prs.slide_width = Mm(C.CARD_W)
    prs.slide_height = Mm(C.CARD_H)
    # 保密红线：清除 python-pptx 模板默认作者元数据（审查 MAJOR-1）
    cp = prs.core_properties
    cp.author = ""
    cp.last_modified_by = ""
    cp.title = "Member Manager Quick Reference Card"
    cp.comments = ""
    blank = prs.slide_layouts[6]

    # --- 正面 ---
    s1 = prs.slides.add_slide(blank)
    add_rect(s1, -3, -3, CW + 6, CH + 6, "paper")
    add_rect(s1, -3, -3, CW + 6, 29, "navy")
    add_rect(s1, -3, 26, CW + 6, 1.4, "accent")
    add_tb(s1, M, 7.5, 90, 6, [(C.LABEL, 9.5, 500, "cream", "l")])
    add_tb(s1, M, 15, 120, 9, [("会员经理速查卡", 18, 700, "paper", "l")])
    add_tb(s1, CW - M - 90, 11.5, 90, 6, [(C.SUBTITLE_FRONT, 9.5, 500, "cream", "r")])
    add_tb(s1, CW - M - 90, 20.5, 90, 6, [("正面", 9, 400, "cream", "r")])

    y = 34
    add_rect(s1, M, y + 1.4, 2.6, 2.6, "accent")
    add_tb(s1, M + 5.5, y - 0.5, 120, 8, [("认证等级 L1–L4 对照表", 13, 700, "navy", "l")])
    y += 9
    # 真表格对象（AC1：4 数据行 × 两列命名列，源文件可解析）
    hs = table_row_heights()
    hh = 8.0
    from pptx.enum.text import MSO_ANCHOR
    n_rows = 1 + len(C.TABLE_ROWS)
    gf = s1.shapes.add_table(n_rows, 3, Mm(M), Mm(y), Mm(CONTENT_W), Mm(hh + sum(hs)))
    tbl = gf.table
    tbl.first_row = False
    tbl.horz_banding = False
    tbl.columns[0].width = Mm(COL_L)
    tbl.columns[1].width = Mm(COL_M)
    tbl.columns[2].width = Mm(COL_R)
    tbl.rows[0].height = Mm(hh)
    for i, rh in enumerate(hs):
        tbl.rows[i + 1].height = Mm(rh)

    def fill_cell(cell, fill_key, text, size, weight, color_key):
        from pptx.dml.color import RGBColor
        hexv = C.PALETTE[fill_key]["hex"] if fill_key in C.PALETTE else C.TINTS[fill_key][2]
        cell.fill.solid()
        cell.fill.fore_color.rgb = RGBColor.from_string(hexv.lstrip("#"))
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Mm(3)
        cell.margin_right = Mm(3)
        cell.margin_top = Mm(1)
        cell.margin_bottom = Mm(1)
        tf = cell.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        chex = C.PALETTE[color_key]["hex"] if color_key in C.PALETTE else C.TINTS[color_key][2]
        set_run(p.add_run(), text, size, weight, chex)

    for j, htxt in enumerate(C.TABLE_HEADERS):
        fill_cell(tbl.cell(0, j), "navy", htxt, 10, 700, "paper")
    for i, (lvl, b, c) in enumerate(C.TABLE_ROWS):
        band = "cream_t50" if i % 2 == 1 else "paper"
        fill_cell(tbl.cell(i + 1, 0), band, lvl, 10, 700, "navy")
        fill_cell(tbl.cell(i + 1, 1), band, b, C.BODY_PT, 400, "ink")
        fill_cell(tbl.cell(i + 1, 2), band, c, C.BODY_PT, 400, "ink")
    y = y + hh + sum(hs) + 8
    add_rect(s1, M, y + 1.4, 2.6, 2.6, "accent")
    add_tb(s1, M + 5.5, y - 0.5, 120, 8, [("对外发送前 4 问", 13, 700, "navy", "l")])
    y += 9
    for i, (q, note) in enumerate(C.QUESTIONS):
        add_tb(s1, M + 2, y - 1.5, 5, 5, [("●", 9, 400, "accent", "l")])
        add_tb(s1, M + 7, y - 0.8, CONTENT_W - 8, 6, [(f"{i + 1}. {q}", 10.5, 700, "navy", "l")])
        add_tb(s1, M + 7, y + 4.6, CONTENT_W - 8, 6, [(note, C.NOTE_PT, 400, "ink", "l")])
        y += 16
    y += 8
    add_rect(s1, M, y + 1.4, 2.6, 2.6, "accent")
    add_tb(s1, M + 5.5, y - 0.5, 120, 8, [("副驾使用规则", 13, 700, "navy", "l")])
    y += 9
    box_h = 26
    add_rect(s1, M, y, CONTENT_W, box_h, "accent_t10")
    add_line(s1, M, y + box_h, CW - M, y + box_h, "accent", 0.4)
    yy2 = y + 4.5
    for rule in C.COPILOT_RULES:
        n = len(wrap_cjk(rule, (CONTENT_W - 10) / (C.BODY_PT * C.PT)))
        add_tb(s1, M + 5, yy2, CONTENT_W - 10, n * 5.6 + 2, [(rule, C.BODY_PT, 500, "ink", "l")])
        yy2 += n * 5.6 + 4
    add_tb(s1, M, CH - 16.6, CONTENT_W, 6, [(C.USAGE_NOTE, C.NOTE_PT, 400, "navy", "l")])
    add_rect(s1, -3, CH - 10, CW + 6, 13, "cream_t50")
    add_line(s1, M, CH - 10, CW - M, CH - 10)
    add_tb(s1, M, CH - 6.4, CONTENT_W, 5, [(C.FOOTER_FRONT, 9, 400, "navy", "l")])

    # --- 背面 ---
    s2 = prs.slides.add_slide(blank)
    add_rect(s2, -3, -3, CW + 6, CH + 6, "paper")
    add_rect(s2, -3, -3, CW + 6, 29, "navy")
    add_rect(s2, -3, 26, CW + 6, 1.4, "accent")
    add_tb(s2, M, 7.5, 90, 6, [(C.LABEL, 9.5, 500, "cream", "l")])
    add_tb(s2, M, 15, 120, 9, [("会员经理速查卡", 18, 700, "paper", "l")])
    add_tb(s2, CW - M - 90, 11.5, 90, 6, [(C.SUBTITLE_BACK, 9.5, 500, "cream", "r")])
    add_tb(s2, CW - M - 90, 20.5, 90, 6, [("背面", 9, 400, "cream", "r")])

    y = 34
    add_rect(s2, M, y + 1.4, 2.6, 2.6, "accent")
    add_tb(s2, M + 5.5, y - 0.5, 120, 8, [("会员生命周期关键时限", 13, 700, "navy", "l")])
    y += 9
    for i, (lead, note) in enumerate(C.TIME_LIMITS):
        add_rect(s2, M, y, 4.2, 4.2, "navy" if i % 2 == 0 else "accent")
        add_tb(s2, M + 7, y - 1.0, CONTENT_W - 8, 6, [(lead, 10.5, 700, "navy", "l")])
        add_tb(s2, M + 7, y + 4.8, CONTENT_W - 8, 6, [(note, C.NOTE_PT, 400, "ink", "l")])
        y += 19
    ty = y + 7
    add_line(s2, M + 14, ty, CW - M - 14, ty, "navy_t25", 0.8)
    for i, x in enumerate([M + 14, M + CONTENT_W / 3, M + CONTENT_W * 2 / 3, CW - M - 14]):
        add_rect(s2, x - 1.1, ty - 1.1, 2.2, 2.2, "navy" if i % 2 == 0 else "accent")
    y = ty + 13
    add_rect(s2, M, y + 1.4, 2.6, 2.6, "accent")
    add_tb(s2, M + 5.5, y - 0.5, 120, 8, [("企业微信 4 个用法", 13, 700, "navy", "l")])
    y += 9
    chip_w = 26
    for name, point in C.WECOM_CASES:
        add_rect(s2, M, y - 1, chip_w, 7.4, "navy")
        add_tb(s2, M, y + 0.2, chip_w, 5.5, [(name, 10, 700, "paper", "c")])
        n = max(1, len(wrap_cjk(point, (CONTENT_W - chip_w - 9) / (C.NOTE_PT * C.PT))))
        add_tb(s2, M + chip_w + 6, y - 0.4, CONTENT_W - chip_w - 6, n * 5.4 + 2,
               [(point, C.NOTE_PT, 400, "ink", "l")])
        y += 7.4 + 5.4 * n + 12
    box_h = 20
    y = CH - 10 - 6 - box_h
    add_rect(s2, M, y, CONTENT_W, box_h, "accent_t10")
    add_line(s2, M, y + box_h, CW - M, y + box_h, "accent", 0.4)
    add_tb(s2, M + 5, y + 3.4, CONTENT_W - 10, 6, [("关键提醒", 10, 700, "accent", "l")])
    add_tb(s2, M + 5, y + 9.6, CONTENT_W - 10, 10, [(C.WARN_NOTE, C.BODY_PT, 500, "ink", "l")])
    add_rect(s2, -3, CH - 10, CW + 6, 13, "cream_t50")
    add_line(s2, M, CH - 10, CW - M, CH - 10)
    add_tb(s2, M, CH - 6.4, CONTENT_W, 5, [(C.FOOTER_BACK, 9, 400, "navy", "l")])

    prs.save(str(path))

# ---------------------------------------------------------------- build
def main():
    svg = ROOT / "assets" / "svg"
    prn = ROOT / "assets" / "print"
    scr = ROOT / "assets" / "screen"
    pre = ROOT / "assets" / "prepress"
    for p in (svg, prn, scr, pre):
        p.mkdir(parents=True, exist_ok=True)

    # SVG 母版（可编辑矢量源）
    emit_svg(front_elements(), CW, CH, svg / "card_front.svg")
    emit_svg(back_elements(), CW, CH, svg / "card_back.svg")

    # 印刷 PDF（DeviceCMYK，页面=裁切+3mm 出血，2 页=正面+背面）
    f1 = prn / "_card_f.pdf"; f2 = prn / "_card_b.pdf"
    emit_pdf(front_elements(), CW, CH, f1, "cmyk", bleed_mm=C.BLEED)
    emit_pdf(back_elements(), CW, CH, f2, "cmyk", bleed_mm=C.BLEED)
    merge_pdf([f1, f2], prn / "manager_card_print.pdf")
    f1.unlink(); f2.unlink()

    # 屏幕 PDF（sRGB，裁切尺寸，无出血）
    g1 = scr / "_card_f.pdf"; g2 = scr / "_card_b.pdf"
    emit_pdf(front_elements(), CW, CH, g1, "rgb")
    emit_pdf(back_elements(), CW, CH, g2, "rgb")
    merge_pdf([g1, g2], scr / "manager_card_screen.pdf")
    g1.unlink(); g2.unlink()

    # PDF 后处理：TrimBox/BleedBox + OutputIntent
    postprocess(prn / "manager_card_print.pdf", CW, CH)

    # PPTX 可编辑源
    build_pptx(ROOT / "manager_card.pptx")

    # 印前截图 300dpi
    dpi = 300
    from PIL import Image as PILImage
    import pymupdf
    doc = pymupdf.open(prn / "manager_card_print.pdf")
    for i, page in enumerate(doc):
        pix = page.get_pixmap(matrix=pymupdf.Matrix(dpi / 72, dpi / 72))
        out = pre / f"manager_card_p{i + 1}_300dpi.png"
        img = PILImage.frombytes("RGB", (pix.width, pix.height), pix.samples)
        img.save(str(out), dpi=(dpi, dpi))
    doc.close()
    print("BUILD OK")

if __name__ == "__main__":
    main()
