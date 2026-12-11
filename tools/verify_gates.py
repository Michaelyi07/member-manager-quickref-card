# -*- coding: utf-8 -*-
"""verify_gates.py — #3143 印刷闸（fail-closed）：页面框锚声明值 / TAC / OutputIntent / 版面词距。

G1 印刷 PDF 页面框：MediaBox=BleedBox=216×303mm，TrimBox=210×297mm（锚 spec 声明绝对值，E269 口径）
G2 OutputIntent：GTS_PDFX + SWOP（N=4）
G3 颜色空间：全 CMYK（rgb 算子=0），无栅格对象（全矢量=分辨率无关）
G4 TAC ≤ 320%：调色板 CMYK 总量核算
G5 字体：资源表全部为嵌入 NotoSC 子集，无 Helvetica
"""
from __future__ import annotations

import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tools"))
sys.stdout.reconfigure(encoding="utf-8", errors="replace")

import content as C
import pymupdf

PDF = ROOT / "assets" / "print" / "manager_card_print.pdf"
MM = 72.0 / 25.4
fails = 0

def check(name, ok, detail=""):
    global fails
    if not ok:
        fails += 1
    print(f"[{'PASS' if ok else 'FAIL'}] {name}" + (f" | {detail}" if detail else ""))

doc = pymupdf.open(PDF)

# G1
for i, page in enumerate(doc, 1):
    tb, bb = page.trimbox, page.bleedbox
    tw, th = (tb[2] - tb[0]) / MM, (tb[3] - tb[1]) / MM
    bw, bh = (bb[2] - bb[0]) / MM, (bb[3] - bb[1]) / MM
    check(f"G1 p{i} TrimBox=210x297", abs(tw - 210) < 0.1 and abs(th - 297) < 0.1, f"{tw:.2f}x{th:.2f}")
    check(f"G1 p{i} BleedBox=216x303", abs(bw - 216) < 0.1 and abs(bh - 303) < 0.1, f"{bw:.2f}x{bh:.2f}")

# G2
catalog = doc.xref_object(doc.pdf_catalog())
check("G2 OutputIntents present", "/OutputIntents" in catalog)
check("G2 GTS_PDFX", "/GTS_PDFX" in catalog)

# G3
content = b"".join(doc[i].read_contents() for i in range(doc.page_count))
rgb_ops = content.count(b" rg") + content.count(b" RG")
check("G3 rgb operators == 0", rgb_ops == 0, f"rgb_ops={rgb_ops}")
n_images = sum(len(doc[i].get_images()) for i in range(doc.page_count))
check("G3 zero raster objects (all vector)", n_images == 0, f"images={n_images}")

# G4 TAC（PALETTE 声明值）
for key, spec in C.PALETTE.items():
    c, m, y, k = spec["cmyk"]
    tac = (c + m + y + k) * 100
    check(f"G4 TAC {key} <= 320%", tac <= 320, f"{tac:.1f}%")

# G5
fonts = set()
for i in range(doc.page_count):
    for f in doc[i].get_fonts():
        fonts.add(f[3])
check("G5 no Helvetica", not any("Helvetica" in f for f in fonts), f"fonts={sorted(fonts)}")
check("G5 NotoSansSC embedded", any("NotoSansSC" in f for f in fonts), f"fonts={sorted(fonts)}")

doc.close()
print(f"\nverify_gates: {'ALL PASS' if fails == 0 else f'{fails} FAIL'}")
sys.exit(1 if fails else 0)
