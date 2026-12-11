# Member Manager Quick Reference Card (A4 double-sided)

A4 双面速查卡：正面「认证等级 L1–L4 对照表 + 对外发送前 4 问 + 副驾使用规则」，背面「会员生命周期关键时限 + 企业微信 4 个用法」。全部内容为虚构示例，不含任何真实个人信息、企业信息或客户名称。

## Deliverables

| File | Purpose |
|---|---|
| `assets/print/manager_card_print.pdf` | PDF 打印稿：2 页 A4，DeviceCMYK，MediaBox=BleedBox=216×303mm（四边 3mm 出血），TrimBox=210×297mm（成品），SWOP OutputIntent，全矢量无栅格 |
| `assets/screen/manager_card_screen.pdf` | 屏幕预览 PDF（sRGB，裁切尺寸，无出血） |
| `manager_card.pptx` | 可编辑源文件（PPTX，2 页 A4 画布；正面含真表格对象，全部文本 run 显式字号） |
| `assets/svg/card_front.svg` / `card_back.svg` | 矢量母版（可编辑设计源） |
| `assets/prepress/manager_card_p1_300dpi.png` / `p2` | 印前截图（300dpi 元数据） |
| `tools/content.py` | 内容单一正源（色板/文案/表格数据） |
| `tools/build_all.py` | 构建管线：content → SVG + 印刷 PDF + 屏幕 PDF + PPTX + 印前截图 |
| `tools/check_card.py` | AC 校验器（TOTAL 59 checks fail-closed 参见 evidence/；示例 检查） |
| `tools/verify_gates.py` | 印刷闸（页面框锚声明值 / OutputIntent / CMYK / TAC / 字体嵌入） |
| `tools/make_fonts.py` | 字体实例化 + 按卡面字符集子集化 |
| `assets/fonts/NotoSansSC-400.ttf`、`NotoSansSC-500.ttf`、`NotoSansSC-700.ttf` | 子集化字体（SIL OFL 1.1，可商用；源字体 Noto Sans SC） |
| `evidence/` | 校验器真实运行日志 |

## How to run and test

Environment used for the verification record below: Windows (bash), Python 3.13.14, venv packages: `reportlab 5.1.3`, `pymupdf 2.2`, `python-pptx 1.0.2`, `Pillow 13.0.0`, `fonttools 4.69.1`.

```bash
# 1) AC 校验（59 项：表格结构/背面条目/字号下限/保密扫描/页面框/颜色空间）
python tools/check_card.py        # 末行: TOTAL 59 checks, 0 FAIL；exit 0

# 2) 印刷闸（TrimBox/BleedBox 锚 210×297/216×303mm、OutputIntent、rgb=0、TAC、嵌入字体）
python tools/verify_gates.py      # 期望末行: verify_gates: ALL PASS；exit 0

# 3) 全量重建（可选；需系统字体 NotoSansSC-VF.ttf 或改 make_fonts.py 路径）
python tools/make_fonts.py && python tools/build_all.py   # 末行: BUILD OK
```

Fresh-run results (actual outputs, see `evidence/check_card_log.txt` and `evidence/verify_gates_log.txt`):

```
$ python tools/check_card.py
...
TOTAL 59 checks, 0 FAIL

$ python tools/verify_gates.py
...
verify_gates: ALL PASS
```

## Acceptance criteria mapping

1. **L1–L4 对照表 4 行 × 两列「能独立做什么」「怎么获得」** — `manager_card.pptx` 正面为真表格对象（1 表头行 + 4 数据行 L1/L2/L3/L4，两列列头即订单原文）；`tools/check_card.py` 解析 PPTX 表格断言行列与列头字符串。等级名（能接待/能维护/能撮合/能带教）逐字保留。
2. **背面 4 条生命周期时限 + 4 个企业微信用法** — 背面时限区 4 条（3 个工作日/30 天/每季度/90 天，订单原文逐字）+ 企微区 4 条（客户联系/离职继承/侧边栏/会话存档须单独取得同意）；`check_card.py` 按段落精确匹配计数 = 每条 1 次，并在印刷 PDF 第 2 页文本复核。
3. **正文字号 ≥ 9pt（查源文件）** — 源文件 `manager_card.pptx` 全部文本 run 显式字号 ≥ 9pt（正文 10pt / 辅注 9pt / 无任何例外）；`check_card.py` 逐 run 断言，违规即 FAIL。

## Page geometry (print PDF)

- TrimBox = 210×297mm（标称成品 A4）；MediaBox = BleedBox = 216×303mm（四边 3mm 出血）
- 布局以 Trim 原点设计，渲染整体平移 +bleed；`check_card.py` 断言锚 spec 声明绝对值（±0.1mm）
- DeviceCMYK + SWOP OutputIntent（N=4）；无栅格对象（分辨率无关，印前截图元数据 300dpi）

## Confidentiality

- 全部文案虚构（会员/企业/考核/时限均为订单定义的虚构规则）；无电话号码、无人名（校验器含正则扫描零命中断言）；无客户名称；字体 SIL OFL 1.1。
