# -*- coding: utf-8 -*-
"""make_fonts.py — 实例化 Noto Sans SC VF → 400/500/700 静态 TTF（手工改名表防 Thin 停留）→ 按卡面字符集子集化。"""
import subprocess
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "tools"))
sys.stdout.reconfigure(encoding="utf-8", errors="replace")
from content import all_text

from fontTools.ttLib import TTFont as FTFont
from fontTools.varLib.instancer import instantiateVariableFont

VF = "C:/Windows/Fonts/NotoSansSC-VF.ttf"
STYLES = {
    400: ("", "Regular", "NotoSansSC-Regular"),
    500: (" Medium", "Medium", "NotoSansSC-Medium"),
    700: ("", "Bold", "NotoSansSC-Bold"),
}

def main():
    root = Path(__file__).resolve().parent.parent
    cs_file = root / "_charset.txt"
    cs_file.write_text(all_text(), encoding="utf-8")
    for w, (fam_suffix, style_name, ps_name) in STYLES.items():
        f = FTFont(VF)
        instantiateVariableFont(f, {"wght": w})  # 不用 updateFontNames，手工改名表防停留 Thin
        name = f["name"]
        family = "Noto Sans SC" + fam_suffix
        for nid, val in ((1, family), (2, style_name), (3, ps_name), (4, family), (6, ps_name),
                         (16, "Noto Sans SC"), (17, style_name)):
            name.setName(val, nid, 3, 1, 0x409)
            name.setName(val, nid, 1, 0, 0)
        tmp = root / f"_inst_{w}.ttf"
        f.save(tmp)
        out = root / "assets" / "fonts" / f"NotoSansSC-{w}.ttf"
        subprocess.run(["pyftsubset", str(tmp), f"--text-file={cs_file}", f"--output-file={out}",
                        "--layout-features=*", "--name-IDs=*"], check=True)
        tmp.unlink()
        chk = FTFont(str(out))
        print(w, chk["name"].getDebugName(6), out.stat().st_size, "bytes")
    cs_file.unlink()
    print("FONTS OK")

if __name__ == "__main__":
    main()
