# -*- coding: utf-8 -*-
"""
pptx_beautify — 通用 PPTX 簡報美化工具
======================================
把任意 .pptx 簡報自動套用統一美化風格：
  - 紋理背景（可自訂底色與紋路色）
  - 字體統一（自訂替換表）
  - 照片：每頁套圖片格式（三種預設輪換）
  - 圖形：每頁套陰影預設（三種預設輪換）
  - 表格：統一套用指定樣式
  - 章節頁重做（深色面板 + 大字 + 滿版照片）
  - 大綱頁重做（白底圓角卡片 + 縮圖）
  - 圓餅圖 → 甜甜圈（選用）

使用方式（CLI）:
    uv run pptx-beautify input.pptx -o output.pptx
    uv run pptx-beautify input.pptx --config beautify.json

或直接執行:
    uv run python pptx_beautify.py input.pptx -o output.pptx
"""

import os
import re
import io
import json
import zipfile
import math
import argparse
import sys

from PIL import Image, ImageDraw, ImageFilter


# ============================================================
#  預設參數（可透過 CLI 或 JSON config 覆蓋）
# ============================================================

DEFAULT_CONFIG = {
    # 設計色彩（6位 hex，不含 #）
    "primary_color": "1E4D2B",       # 主色（標題、章節面板）
    "accent_color": "C9A24B",        # 強調色（數字、細線）
    "light_accent": "AEC9A4",        # 淡色裝飾

    # 背景紋理色
    "bg_base_rgb": [238, 228, 206],   # 米白底色
    "bg_line_rgba": [205, 185, 150],  # 紋路線色

    # 框架頁（這些頁只換背景，不做內容處理）
    "cover_slides": [1],
    "closing_slides": [],

    # 大綱頁（SmartArt 清單頁碼），null 可關閉
    "toc_slide": None,

    # 章節頁   { "頁碼": ["大數字", "標題", ["子標題1", ...]] }
    "dividers": {},

    # 圓餅→甜甜圈  { "頁碼": ["圓餅圖檔名", [數值], ["色碼"], 起始角度] }
    "donuts": {},

    # 色帶移除（用於偵測並移除特定漸層色帶）
    # 若來源簡報有固定色帶，填入其漸層色碼以自動移除
    "strip_band_colors": [],          # e.g. ["336600", "00B050", "28781D"]
    "strip_line_color": "",           # e.g. "CC6600" — 移除此色的細橫線

    # 標題偵測
    "title_max_y": 1150000,           # 標題區域最大 Y 座標
    "title_min_font_size": 2400,      # 標題最小字號 (hundredths of pt)

    # 字體替換表  { "原字體": "目標字體" }
    "font_map": {
        "굴림": "微軟正黑體",
        "-봄IIL": "微軟正黑體",
        "新細明體": "微軟正黑體",
        "標楷體": "微軟正黑體",
        "文鼎中行書": "微軟正黑體",
        "Microsoft JhengHei": "微軟正黑體",
        "Century Gothic": "Arial",
        "Quattrocento Sans": "Arial",
        "Cordia New": "Arial",
        "Times New Roman": "Arial",
    },

    # 表格樣式 GUID
    "table_style": "{93296810-A885-4BE3-A3E7-6D5BEEA58F35}",

    # 標題文字是否強制改成 primary_color
    "force_title_color": True,

    # 章節頁中文數字序（用於大綱頁排序）
    "cjk_number_order": "壹貳參肆伍陸柒捌玖拾",

    # 字體設定（用於章節頁/大綱頁重做時的字體）
    "cjk_font": "微軟正黑體",
    "latin_font": "Arial",
}


# ============================================================
#  圖形陰影預設
# ============================================================

PRESET = {
    # 預設2：位移陰影
    "P2": '<a:effectLst><a:outerShdw blurRad="50800" dist="38100" dir="2700000" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw></a:effectLst>',
    # 預設4：柔和陰影
    "P4": '<a:effectLst><a:outerShdw blurRad="190500" dist="228600" dir="2700000" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="30000"/></a:srgbClr></a:outerShdw></a:effectLst>',
    # 預設5：斜角立體 + 陰影
    "P5": '<a:effectLst><a:outerShdw blurRad="40000" dist="20000" dir="5400000" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="38000"/></a:srgbClr></a:outerShdw></a:effectLst><a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d><a:sp3d><a:bevelT w="57150" h="25400"/></a:sp3d>',
}
SHAPE_PRESET_ORDER = ["P2", "P4", "P5"]

# 圖片格式
PICSTYLE = {
    # 簡易框架：白框 + 柔和陰影
    "A": '<a:ln w="63500"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln><a:effectLst><a:outerShdw blurRad="45000" dist="25000" dir="5400000" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="38000"/></a:srgbClr></a:outerShdw></a:effectLst>',
    # 斜角霧面：白框 + 斜角 + 陰影
    "B": '<a:ln w="50800"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln><a:effectLst><a:outerShdw blurRad="55000" dist="20000" dir="5400000" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="42000"/></a:srgbClr></a:outerShdw></a:effectLst><a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d><a:sp3d><a:bevelT w="82550" h="50800"/></a:sp3d>',
    # 延伸引影矩形
    "C": '<a:effectLst><a:outerShdw blurRad="292100" dist="139700" dir="2700000" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="65000"/></a:srgbClr></a:outerShdw></a:effectLst>',
}
PICSTYLE_ORDER = ["A", "B", "C"]


# ============================================================
#  工具函式
# ============================================================

def sld_num(name):
    """從 slide XML 路徑取出頁碼"""
    m = re.search(r'slide(\d+)\.xml$', name)
    return int(m.group(1)) if m else None


def make_texture(cfg):
    """產生紋理背景圖"""
    W, H = 1920, 1080
    br, bg_val, bb = cfg["bg_base_rgb"]
    img = Image.new("RGB", (W, H), (br, bg_val, bb))
    ov = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    d = ImageDraw.Draw(ov)
    lr, lg, lb = cfg["bg_line_rgba"][:3]
    for cx, cy in [(330, 260), (1560, 820), (980, 520)]:
        for r in range(50, 1350, 42):
            pts = []
            for a in range(0, 361, 5):
                rad = math.radians(a)
                wob = math.sin(a / 20.0 + cx) * 15 + math.cos(a / 12.0 + cy) * 11
                pts.append((cx + (r + wob) * math.cos(rad), cy + (r * 0.8 + wob) * math.sin(rad)))
            d.line(pts, fill=(lr, lg, lb, 255), width=2)
    ov = ov.filter(ImageFilter.GaussianBlur(0.5))
    ov.putalpha(ov.getchannel("A").point(lambda a: int(a * 0.42)))
    out = io.BytesIO()
    Image.alpha_composite(img.convert("RGBA"), ov).convert("RGB").save(out, "PNG")
    return out.getvalue()


def make_donut(values, colors, start):
    """產生甜甜圈圖"""
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    fig, ax = plt.subplots(figsize=(8, 4.8), dpi=130)
    ax.pie(values, colors=["#" + c for c in colors], startangle=start, counterclock=False,
           wedgeprops=dict(width=0.42, edgecolor="white", linewidth=3))
    ax.set(aspect="equal")
    fig.patch.set_alpha(0)
    out = io.BytesIO()
    plt.savefig(out, format="png", transparent=True, bbox_inches="tight", pad_inches=0.05)
    plt.close(fig)
    return out.getvalue()


def is_photo(data):
    """判斷圖片是否為真實照片（非透明線稿/小圖示）"""
    try:
        im = Image.open(io.BytesIO(data))
        if min(im.size) < 180:
            return False
        if im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info):
            if im.convert("RGBA").getchannel("A").getextrema()[0] < 250:
                return False
    except Exception:
        return False
    return True


def strip_fx(sppr):
    """移除 spPr 中的線條、效果、3D 設定"""
    for pat in [
        r'<a:ln[ >].*?</a:ln>', r'<a:ln/>', r'<a:effectLst>.*?</a:effectLst>',
        r'<a:effectLst/>', r'<a:scene3d>.*?</a:scene3d>', r'<a:sp3d[ >].*?</a:sp3d>', r'<a:sp3d/>',
    ]:
        sppr = re.sub(pat, '', sppr, flags=re.S)
    return sppr


def insert_fx(sppr, snip):
    """在 spPr 中插入效果片段"""
    s = strip_fx(sppr)
    if '<a:extLst>' in s:
        return s.replace('<a:extLst>', snip + '<a:extLst>', 1)
    return re.sub(r'</p:spPr>', snip + '</p:spPr>', s, count=1)


def force_color(txbody, color):
    """將文字區塊中所有文字色彩強制改為指定色"""
    g = '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % color
    txbody = re.sub(r'<a:rPr([^>]*)/>', lambda m: '<a:rPr%s>%s</a:rPr>' % (m.group(1), g), txbody)

    def pair(m):
        open_t, inner = m.group(1), m.group(2)
        if '<a:solidFill>' in inner:
            inner = re.sub(r'<a:solidFill>.*?</a:solidFill>', g, inner, count=1, flags=re.S)
        elif '</a:ln>' in inner:
            inner = inner.replace('</a:ln>', '</a:ln>' + g, 1)
        else:
            inner = g + inner
        return open_t + inner + '</a:rPr>'

    return re.sub(r'(<a:rPr[^>]*?>)((?:(?!</a:rPr>).)*?)</a:rPr>', pair, txbody, flags=re.S)


def title_size(t):
    """根據標題長度決定字號"""
    return "5400" if len(t) <= 5 else ("4800" if len(t) <= 6 else "4200")


def make_run(text, sz, color, b="1", cjk_font="微軟正黑體"):
    """產生一個 <a:r> 文字 run XML"""
    return (
        '<a:r><a:rPr lang="zh-TW" altLang="en-US" sz="%s" b="%s" dirty="0">'
        '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>'
        '<a:latin typeface="%s" pitchFamily="34" charset="-120"/>'
        '<a:ea typeface="%s" pitchFamily="34" charset="-120"/></a:rPr>'
        '<a:t>%s</a:t></a:r>'
    ) % (sz, b, color, cjk_font, cjk_font, text)


# ============================================================
#  章節頁 XML 生成
# ============================================================

def divider_xml(photo_rid, srcrect, number, title, sublist, cfg):
    """生成完整的章節頁 slide XML"""
    primary = cfg["primary_color"]
    accent = cfg["accent_color"]
    cjk_font = cfg["cjk_font"]

    photo = (
        '<p:pic><p:nvPicPr><p:cNvPr id="6" name="photo"/><p:cNvPicPr>'
        '<a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
        '<p:blipFill><a:blip r:embed="%s"/><a:srcRect l="%d" r="%d"/>'
        '<a:stretch><a:fillRect/></a:stretch></p:blipFill>'
        '<p:spPr><a:xfrm><a:off x="5943600" y="0"/><a:ext cx="6248400" cy="6858000"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
    ) % (photo_rid, srcrect, srcrect)

    def rect(idn, x, y, cx, cy, color):
        return (
            '<p:sp><p:nvSpPr><p:cNvPr id="%d" name="r%d"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="%s"/></a:solidFill>'
            '<a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>'
            '<a:p><a:endParaRPr lang="zh-TW"/></a:p></p:txBody></p:sp>'
        ) % (idn, idn, x, y, cx, cy, color)

    def tb(idn, x, y, cx, cy, paras, anchor="ctr", algn="ctr"):
        body = ''.join('<a:p><a:pPr algn="%s"/>%s</a:p>' % (algn, p) for p in paras)
        return (
            '<p:sp><p:nvSpPr><p:cNvPr id="%d" name="t%d"/><p:cNvSpPr txBox="1"/>'
            '<p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="%d" y="%d"/>'
            '<a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/>'
            '</a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr anchor="%s" wrap="square"/>'
            '<a:lstStyle/>%s</p:txBody></p:sp>'
        ) % (idn, idn, x, y, cx, cy, anchor, body)

    panel = rect(10, 0, 0, 5943600, 6858000, primary)
    numbox = tb(11, 1371600, 820000, 3200400, 1828800, [make_run(number, "10000", accent, cjk_font=cjk_font)])
    rule = rect(12, 1828800, 2840000, 2286000, 32004, accent)
    titlebox = tb(13, 300000, 3140000, 5343600, 1500000, [make_run(title, title_size(title), "FFFFFF", cjk_font=cjk_font)])
    extra = tb(14, 520000, 4390000, 4900000, 1700000,
               [make_run(s, "2000", "FFFFFF", "0", cjk_font=cjk_font) for s in sublist], "t", "l") if sublist else ""

    grp = (
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
        '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
    )

    return (
        '<?xml version="1.0" encoding="utf-8"?>\n'
        '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
        ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
        ' xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" showMasterSp="0">'
        '<p:cSld><p:spTree>' + grp + photo + panel + numbox + rule + titlebox + extra + '</p:spTree></p:cSld>'
        '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>'
    )


# ============================================================
#  大綱頁重做
# ============================================================

def rebuild_toc(files, slide, cfg):
    """重建大綱頁為白底圓角卡片樣式"""
    primary = cfg["primary_color"]
    accent = cfg["accent_color"]
    light = cfg["light_accent"]
    cjk_font = cfg["cjk_font"]
    order = cfg["cjk_number_order"]

    name = "ppt/slides/slide%d.xml" % slide
    relname = "ppt/slides/_rels/slide%d.xml.rels" % slide
    if name not in files:
        return
    x = files[name].decode("utf-8")
    rels = files[relname].decode("utf-8")

    dm = re.search(r'Target="\.\./diagrams/(data\d+)\.xml"', rels)
    if not dm:
        print("大綱頁非 SmartArt，略過重做")
        return

    d = files["ppt/diagrams/%s.xml" % dm.group(1)].decode("utf-8")
    drel = files["ppt/diagrams/_rels/%s.xml.rels" % dm.group(1)].decode("utf-8")
    relmap = dict(re.findall(r'Id="(rId\d+)"[^>]*Target="\.\./media/([^"]+)"', drel))
    embeds = [relmap.get(e) for e in re.findall(r'r:embed="(rId\d+)"', d)]
    texts = [t for t in re.findall(r'<a:t>([^<]*)</a:t>', d) if t.strip()]
    pairs = list(zip(texts, embeds))
    pairs.sort(key=lambda p: order.index(p[0][0]) if p[0] and p[0][0] in order else 99)

    rids = [int(m) for m in re.findall(r'Id="rId(\d+)"', rels)]
    nid = max(rids)
    add = ""
    cardmap = []
    for txt, img in pairs:
        nid += 1
        add += '<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/%s"/>' % (nid, img)
        cardmap.append(("rId%d" % nid, txt))
    files[relname] = rels.replace("</Relationships>", add + "</Relationships>").encode("utf-8")

    x = re.sub(r'<p:graphicFrame>.*?</p:graphicFrame>', '', x, flags=re.S)
    # 替換舊色碼
    x = x.replace('val="000066"', 'val="%s"' % primary)
    x = re.sub(r'<a:schemeClr val="accent6"\s*/>', '<a:srgbClr val="%s"/>' % light, x)
    x = re.sub(r'<a:schemeClr val="accent6">(.*?)</a:schemeClr>',
               r'<a:srgbClr val="%s">\1</a:srgbClr>' % light, x, flags=re.S)

    EMU = 914400
    cx = int(1.85 * EMU)
    cw = int(9.5 * EMU)
    ch = int(0.70 * EMU)
    pitch = int(0.83 * EMU)
    y0 = int(1.80 * EMU)
    tw = int(1.45 * EMU)
    th = int(0.56 * EMU)
    sid = 200
    cards = ""
    for i, (rid, txt) in enumerate(cardmap):
        cy = y0 + i * pitch
        tx = cx + int(0.09 * EMU)
        ty = cy + int(0.07 * EMU)
        txt_x = cx + int(1.75 * EMU)
        txt_w = cw - int(1.95 * EMU)
        sid += 3
        num = txt[0]
        rest = txt[1:]
        cards += (
            '<p:sp><p:nvSpPr><p:cNvPr id="%d" name="card%d"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
            '<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 22000"/></a:avLst></a:prstGeom>'
            '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="E5D9BE"/></a:solidFill></a:ln>'
            '<a:effectLst><a:outerShdw blurRad="50000" dist="20000" dir="5400000" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="22000"/></a:srgbClr></a:outerShdw></a:effectLst></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="zh-TW"/></a:p></p:txBody></p:sp>'
            '<p:pic><p:nvPicPr><p:cNvPr id="%d" name="th%d"/><p:cNvPicPr><a:picLocks noChangeAspect="0"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
            '<p:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
            '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 14000"/></a:avLst></a:prstGeom></p:spPr></p:pic>'
            '<p:sp><p:nvSpPr><p:cNvPr id="%d" name="tx%d"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
            '<p:txBody><a:bodyPr anchor="ctr" lIns="0"/><a:lstStyle/><a:p><a:pPr algn="l"/>'
            '<a:r><a:rPr lang="zh-TW" sz="2200" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/><a:ea typeface="%s"/></a:rPr><a:t>%s</a:t></a:r>'
            '<a:r><a:rPr lang="zh-TW" sz="2200" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="%s"/><a:ea typeface="%s"/></a:rPr><a:t>%s</a:t></a:r>'
            '</a:p></p:txBody></p:sp>'
        ) % (
            sid, i, cx, cy, cw, ch,
            sid + 1, i, rid, tx, ty, tw, th,
            sid + 2, i, txt_x, cy, txt_w, ch,
            accent, cjk_font, cjk_font, num,
            primary, cjk_font, cjk_font, rest,
        )
    x = x.replace("</p:spTree>", cards + "</p:spTree>")
    files[name] = x.encode("utf-8")


# ============================================================
#  主處理流程
# ============================================================

def process(input_pptx, output_pptx, cfg):
    """執行美化流程"""
    if not os.path.exists(input_pptx):
        print("找不到來源檔:", input_pptx)
        return False

    primary = cfg["primary_color"]
    font_map = cfg["font_map"]
    table_style = cfg["table_style"]
    strip_colors = cfg["strip_band_colors"]
    strip_line = cfg["strip_line_color"]
    title_max_y = cfg["title_max_y"]
    title_min_sz = cfg["title_min_font_size"]

    # 解析 dividers: JSON keys 是字串，轉回 int
    dividers = {int(k): v for k, v in cfg["dividers"].items()} if cfg["dividers"] else {}
    donuts = {int(k): v for k, v in cfg["donuts"].items()} if cfg["donuts"] else {}
    cover = set(cfg["cover_slides"])
    closing = set(cfg["closing_slides"])
    toc_slide = cfg["toc_slide"]

    framing = cover | closing | set(dividers) | ({toc_slide} if toc_slide else set())

    zin = zipfile.ZipFile(input_pptx, "r")
    files = {n: zin.read(n) for n in zin.namelist()}
    zin.close()

    # ---- 0. 母片背景：紋理 ----
    print("正在產生紋理背景...")
    files["ppt/media/texture_bg.png"] = make_texture(cfg)
    mrel = "ppt/slideMasters/_rels/slideMaster1.xml.rels"
    if mrel in files:
        r = files[mrel].decode("utf-8")
        nid = max(int(m) for m in re.findall(r'Id="rId(\d+)"', r)) + 1
        r = r.replace(
            "</Relationships>",
            '<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/texture_bg.png"/></Relationships>' % nid,
        )
        files[mrel] = r.encode("utf-8")
        mp = "ppt/slideMasters/slideMaster1.xml"
        m = files[mp].decode("utf-8")
        bg = '<p:bg><p:bgPr><a:blipFill><a:blip r:embed="rId%d"/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>' % nid
        if "<p:bg>" in m:
            m = re.sub(r'<p:bg>.*?</p:bg>', bg, m, count=1, flags=re.S)
        else:
            m = re.sub(r'(<p:cSld>)', r'\1' + bg, m, count=1)
        files[mp] = m.encode("utf-8")
    else:
        print("警告：找不到 slideMaster1 的 rels，背景可能無法套用")

    # ---- 1. 全域處理（內容頁） ----
    slide_names = [n for n in files if n.startswith("ppt/slides/slide") and n.endswith(".xml")]
    total = len(slide_names)
    for idx, name in enumerate(sorted(slide_names), 1):
        n = sld_num(name)
        if n is None:
            continue
        print(f"\r處理頁面 {n} ({idx}/{total})...", end="", flush=True)
        x = files[name].decode("utf-8")

        # 字體替換
        for a, b in font_map.items():
            x = x.replace('typeface="%s"' % a, 'typeface="%s"' % b)

        relname = "ppt/slides/_rels/slide%d.xml.rels" % n
        relmap = (
            dict(re.findall(r'Id="(rId\d+)"[^>]*Target="\.\./media/([^"]+)"', files.get(relname, b"").decode("utf-8")))
            if relname in files else {}
        )

        if n not in framing:
            # 移除色帶（如果有設定）
            if strip_colors:
                def band(mm):
                    sp = mm.group(0)
                    g = re.search(r'<a:gradFill[^>]*>.*?</a:gradFill>', sp, re.S)
                    if g:
                        grad_text = g.group(0)
                        if all(c in grad_text for c in strip_colors[:1]) and any(c in grad_text for c in strip_colors[1:]):
                            sp = sp.replace(grad_text, "<a:noFill/>").replace('val="FFFFFF"', 'val="%s"' % primary)
                    if strip_line and ('val="%s"' % strip_line) in sp:
                        ext = re.search(r'<a:ext cx="\d+" cy="(\d+)"/>', sp)
                        if ext and int(ext.group(1)) < 400000:
                            return ""
                    return sp
                x = re.sub(r'<p:sp>.*?</p:sp>', band, x, flags=re.S)

            # 標題色彩
            if cfg["force_title_color"]:
                def title_handler(mm):
                    sp = mm.group(0)
                    off = re.search(r'<a:off x="-?\d+" y="(-?\d+)"/>', sp)
                    if not off or int(off.group(1)) >= title_max_y or "<a:t>" not in sp:
                        return sp
                    if not re.search(r'sz="(%d|[%d-9]\d\d\d)"' % (title_min_sz, title_min_sz // 1000), sp):
                        # 更精確的判斷
                        sz_match = re.search(r'sz="(\d+)"', sp)
                        if not sz_match or int(sz_match.group(1)) < title_min_sz:
                            return sp
                    tbm = re.search(r'<p:txBody>.*?</p:txBody>', sp, re.S)
                    return sp.replace(tbm.group(0), force_color(tbm.group(0), primary)) if tbm else sp
                x = re.sub(r'<p:sp>.*?</p:sp>', title_handler, x, flags=re.S)

            # 圖片效果
            pk = PICSTYLE[PICSTYLE_ORDER[n % 3]]
            def fixpic(mm):
                pic = mm.group(0)
                rid = re.search(r'r:embed="(rId\d+)"', pic)
                if not rid:
                    return pic
                data = files.get("ppt/media/" + relmap.get(rid.group(1), ""), b"")
                if not is_photo(data):
                    return pic
                sp = re.search(r'<p:spPr[^>]*>.*?</p:spPr>', pic, re.S)
                return pic.replace(sp.group(0), insert_fx(sp.group(0), pk)) if sp else pic
            x = re.sub(r'<p:pic>.*?</p:pic>', fixpic, x, flags=re.S)

            # 圖形陰影
            sk = PRESET[SHAPE_PRESET_ORDER[n % 3]]
            def fixsp(mm):
                shp = mm.group(0)
                sp = re.search(r'<p:spPr[^>]*>.*?</p:spPr>', shp, re.S)
                if not sp:
                    return shp
                spc = sp.group(0)
                head = spc.split("<a:ln", 1)[0]
                if not ("<a:solidFill>" in head or "<a:gradFill" in head):
                    return shp
                ext = re.search(r'<a:ext cx="(\d+)" cy="(\d+)"', spc)
                if ext and (int(ext.group(1)) > 10515600 or int(ext.group(2)) > 5943600):
                    return shp
                return shp.replace(spc, insert_fx(spc, sk))
            x = re.sub(r'<p:sp>.*?</p:sp>', fixsp, x, flags=re.S)

        # 表格（所有頁）
        if "<a:tbl>" in x:
            def tbl(mm):
                t = mm.group(0)
                def tp(p):
                    pr = p.group(0)
                    if "firstRow=" not in pr:
                        pr = pr.replace("<a:tblPr", '<a:tblPr firstRow="1"', 1)
                    if "bandRow=" not in pr:
                        pr = pr.replace("<a:tblPr", '<a:tblPr bandRow="1"', 1)
                    return pr
                t = re.sub(r'<a:tblPr[^>]*?(?=>|/>)', tp, t, count=1)
                if "<a:tableStyleId>" in t:
                    t = re.sub(r'<a:tableStyleId>[^<]*</a:tableStyleId>',
                               '<a:tableStyleId>%s</a:tableStyleId>' % table_style, t)
                else:
                    t = re.sub(r'<a:tblPr([^>]*)/>',
                               r'<a:tblPr\1><a:tableStyleId>' + table_style + r'</a:tableStyleId></a:tblPr>', t, count=1)
                    if "<a:tableStyleId>" not in t:
                        t = re.sub(r'(<a:tblPr[^>]*>)',
                                   r'\1<a:tableStyleId>' + table_style + r'</a:tableStyleId>', t, count=1)
                t = re.sub(r'<a:solidFill>(?:(?!</a:solidFill>).)*?</a:solidFill>(\s*</a:tcPr>)', r'\1', t, flags=re.S)
                t = re.sub(r'<a:gradFill[ >](?:(?!</a:gradFill>).)*?</a:gradFill>(\s*</a:tcPr>)', r'\1', t, flags=re.S)
                t = re.sub(r'<a:solidFill>\s*<a:srgbClr val="FFFFFF"\s*/>\s*</a:solidFill>', '', t)
                t = re.sub(r'<a:solidFill>\s*<a:schemeClr val="(bg1|lt1)"\s*/>\s*</a:solidFill>', '', t)
                return t
            x = re.sub(r'<a:tbl>.*?</a:tbl>', tbl, x, flags=re.S)

        files[name] = x.encode("utf-8")

    print()  # 換行

    # ---- 2. 章節頁重做 ----
    if dividers:
        print("正在重建章節頁...")
        for n, div_cfg in dividers.items():
            number, title_text, sub = div_cfg[0], div_cfg[1], div_cfg[2] if len(div_cfg) > 2 else []
            name = "ppt/slides/slide%d.xml" % n
            if name not in files:
                continue
            rels = files["ppt/slides/_rels/slide%d.xml.rels" % n].decode("utf-8")
            relmap = dict(re.findall(r'Id="(rId\d+)"[^>]*Target="\.\./media/([^"]+)"', rels))
            cands = []
            for rid, img in relmap.items():
                try:
                    data = files["ppt/media/" + img]
                    im = Image.open(io.BytesIO(data))
                    if not is_photo(data):
                        continue
                    is_jpg = img.lower().endswith((".jpg", ".jpeg"))
                    cands.append((rid, im.size[0] / im.size[1], im.size[0] * im.size[1], is_jpg))
                except Exception:
                    pass
            cands.sort(key=lambda c: (c[3], c[2]), reverse=True)
            if not cands:
                print("  章節頁 %d 找不到照片，略過" % n)
                continue
            rid, ar = cands[0][0], cands[0][1]
            sr = max(0, int((1 - 0.911 / ar) / 2 * 100000))
            files[name] = divider_xml(rid, sr, number, title_text, sub, cfg).encode("utf-8")

    # ---- 3. 大綱頁重做 ----
    if toc_slide:
        print("正在重建大綱頁...")
        rebuild_toc(files, toc_slide, cfg)

    # ---- 4. 圓餅→甜甜圈 ----
    if donuts:
        print("正在處理甜甜圈圖...")
        for n, donut_cfg in donuts.items():
            img, vals, cols, start = donut_cfg
            try:
                files["ppt/media/" + img] = make_donut(vals, cols, start)
                sn = "ppt/slides/slide%d.xml" % n
                if sn in files:
                    x = files[sn].decode("utf-8")
                    rels = files["ppt/slides/_rels/slide%d.xml.rels" % n].decode("utf-8")
                    rid = dict(
                        (v, k) for k, v in re.findall(r'Id="(rId\d+)"[^>]*Target="\.\./media/([^"]+)"', rels)
                    ).get(img)
                    if rid:
                        for mm in re.finditer(r'<p:pic>.*?</p:pic>', x, re.S):
                            if 'r:embed="%s"' % rid in mm.group(0):
                                off = re.search(r'<a:off x="(-?\d+)" y="(-?\d+)"', mm.group(0))
                                ext = re.search(r'<a:ext cx="(\d+)" cy="(\d+)"', mm.group(0))
                                ox, oy = int(off.group(1)), int(off.group(2))
                                cx, cy = int(ext.group(1)), int(ext.group(2))
                                side = max(cx, cy)
                                x = x.replace(
                                    '<a:off x="%d" y="%d"' % (ox, oy),
                                    '<a:off x="%d" y="%d"' % (ox + (cx - side) // 2, oy + (cy - side) // 2),
                                ).replace(
                                    '<a:ext cx="%d" cy="%d"' % (cx, cy),
                                    '<a:ext cx="%d" cy="%d"' % (side, side),
                                )
                                break
                        files[sn] = x.encode("utf-8")
            except ImportError:
                print("（未安裝 matplotlib，略過甜甜圈；uv add matplotlib 後可啟用）")
                break

    # ---- 寫出新檔 ----
    print("正在寫出新檔...")
    with zipfile.ZipFile(output_pptx, "w", zipfile.ZIP_DEFLATED) as zo:
        for name, data in files.items():
            zo.writestr(name, data)
    print("✅ 完成 →", output_pptx)
    return True


# ============================================================
#  CLI
# ============================================================

def build_parser():
    parser = argparse.ArgumentParser(
        prog="pptx-beautify",
        description="通用 PPTX 簡報美化工具 — 自動套用紋理背景、統一字體、圖片/圖形特效、表格樣式",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
範例:
  # 最簡用法（只指定來源檔，自動產生 *-美化版.pptx）
  uv run pptx-beautify 簡報.pptx

  # 指定輸出檔名
  uv run pptx-beautify 簡報.pptx -o 簡報-美化版.pptx

  # 自訂色彩
  uv run pptx-beautify 簡報.pptx --primary 2B4C7E --accent D4A843

  # 使用 JSON 設定檔（完整控制章節頁/甜甜圈/字體等）
  uv run pptx-beautify 簡報.pptx --config beautify.json

  # 產生範例設定檔
  uv run pptx-beautify --dump-config > beautify.json
""",
    )
    parser.add_argument("input", nargs="?", help="來源 .pptx 檔案路徑")
    parser.add_argument("-o", "--output", help="輸出檔案路徑（預設: <來源檔>-美化版.pptx）")
    parser.add_argument("-c", "--config", help="JSON 設定檔路徑（覆蓋所有預設值）")
    parser.add_argument("--primary", help="主色 hex（6碼，例如 1E4D2B）")
    parser.add_argument("--accent", help="強調色 hex（6碼，例如 C9A24B）")
    parser.add_argument("--cover", type=int, nargs="*", help="封面頁碼（空格分隔，例如 1）")
    parser.add_argument("--closing", type=int, nargs="*", help="結束頁碼（空格分隔）")
    parser.add_argument("--toc", type=int, default=None, help="大綱頁碼（SmartArt），0=關閉")
    parser.add_argument("--no-texture", action="store_true", help="不套用紋理背景")
    parser.add_argument("--no-title-color", action="store_true", help="不強制標題色彩")
    parser.add_argument("--dump-config", action="store_true", help="輸出預設 JSON 設定至 stdout 後離開")
    return parser


def main():
    parser = build_parser()
    args = parser.parse_args()

    # dump config
    if args.dump_config:
        print(json.dumps(DEFAULT_CONFIG, indent=2, ensure_ascii=False))
        return

    if not args.input:
        parser.print_help()
        sys.exit(1)

    # 建立最終 config
    cfg = dict(DEFAULT_CONFIG)

    # 讀取 JSON config
    if args.config:
        if not os.path.exists(args.config):
            print("找不到設定檔:", args.config)
            sys.exit(1)
        with open(args.config, "r", encoding="utf-8") as f:
            user_cfg = json.load(f)
        # 合併（一層 merge，font_map 做 update）
        for k, v in user_cfg.items():
            if k == "font_map" and isinstance(v, dict):
                cfg["font_map"].update(v)
            else:
                cfg[k] = v

    # CLI 參數覆蓋
    if args.primary:
        cfg["primary_color"] = args.primary.lstrip("#")
    if args.accent:
        cfg["accent_color"] = args.accent.lstrip("#")
    if args.cover is not None:
        cfg["cover_slides"] = args.cover
    if args.closing is not None:
        cfg["closing_slides"] = args.closing
    if args.toc is not None:
        cfg["toc_slide"] = args.toc if args.toc != 0 else None
    if args.no_title_color:
        cfg["force_title_color"] = False

    # 輸出路徑
    input_pptx = args.input
    if args.output:
        output_pptx = args.output
    else:
        base, ext = os.path.splitext(input_pptx)
        output_pptx = base + "-美化版" + ext

    print(f"來源: {input_pptx}")
    print(f"輸出: {output_pptx}")
    print(f"主色: #{cfg['primary_color']}  強調色: #{cfg['accent_color']}")
    print()

    process(input_pptx, output_pptx, cfg)


if __name__ == "__main__":
    main()
