# -*- coding: utf-8 -*-
"""
金檔獎簡報「精緻版」自動美化工具
================================
把一份採用「綠色色帶 + 章節頁」版型的簡報,自動套用 NotebookLM 風格:
  - 米白地形紋理底
  - 字體統一(中文→微軟正黑體、英數→Arial)
  - 拿掉綠色色帶與橘色橫線 → 標題改深綠置中
  - 照片:每頁套相同圖片格式(簡易框架 / 斜角霧面 / 延伸引影矩形,依頁碼輪換)
  - 圖形:每頁套相同陰影預設(預設2 / 預設4 / 預設5,依頁碼輪換)
  - 所有表格 → 綠色「中等深淺樣式2-輔色6」
  - 章節頁重做(深綠面板 + 金色數字 + 白標題 + 滿版照片)
  - 大綱頁重做(白底圓角卡片 + 金色數字 + 縮圖)
  - 圓餅圖 → 綠金甜甜圈(選用,需 matplotlib)

需求:Python 3.8+  與  Pillow 套件   (pip install pillow)
      圓餅轉甜甜圈另需 matplotlib    (pip install matplotlib),沒裝會自動略過。

使用:1) 編輯下方「設定區 CONFIG」。 2) 執行：  python 金檔簡報美化.py
原始檔不會被改動,輸出為新檔。
"""

import os, re, io, zipfile, shutil, math

# ============================================================
#  設定區 CONFIG  ← 換檔案時主要改這裡
# ============================================================
INPUT_PPTX  = "1150622 第24屆金檔獎考評簡報_slenderized_85.pptx"   # 來源檔
OUTPUT_PPTX = "1150622 第24屆金檔獎考評簡報-精緻版.pptx"            # 輸出檔

# 框架頁(這些頁「不」套用去色帶/標題/圖片/圖形處理,因為會另外重做或維持原樣)
COVER_SLIDES   = [1]            # 封面
CLOSING_SLIDES = [64]           # 結束頁
TOC_SLIDE      = 2             # 大綱頁(SmartArt 清單),設 None 可關閉重做

# 章節頁:  頁碼 -> (大數字, 標題, [子標題清單])
DIVIDERS = {
    3:  ("壹", "本處簡介", []),
    6:  ("貳", "檔案管理業務現況", []),
    10: ("參", "檔案績效重點", []),
    51: ("肆", "檔案特殊績效", ["一、檔案管理特殊績效", "二、檔案管理創新作為", "三、跨機關資源整合共享情形"]),
    58: ("伍", "檢討與建議", []),
    61: ("陸", "未來努力方向", []),
}

# 圓餅→甜甜圈:  頁碼 -> (圓餅圖檔名, 數值清單, 顏色清單, 起始角度)
DONUTS = {
    8: ("image25.png", [12, 88], ["1E4D2B", "C9A24B"], 78),
}

# 設計色彩
DEEP_GREEN = "1E4D2B"   # 深森林綠(標題、章節面板)
GOLD       = "C9A24B"   # 金銅(數字、細線)
SAGE       = "AEC9A4"   # 淡綠(裝飾)

# 圖形陰影預設參數(可依 PowerPoint「圖案效果→預設」截圖微調)
#   數值換算:pt × 12700 = EMU ; 角度° × 60000 ; 不透明度 = 100 − 透明度%
PRESET = {
    # 預設2:位移陰影
    "P2": '<a:effectLst><a:outerShdw blurRad="50800" dist="38100" dir="2700000" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw></a:effectLst>',
    # 預設4:透明度70% 模糊15pt 角度45° 距離18pt（依你的截圖）
    "P4": '<a:effectLst><a:outerShdw blurRad="190500" dist="228600" dir="2700000" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="30000"/></a:srgbClr></a:outerShdw></a:effectLst>',
    # 預設5:斜角立體 + 陰影
    "P5": '<a:effectLst><a:outerShdw blurRad="40000" dist="20000" dir="5400000" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="38000"/></a:srgbClr></a:outerShdw></a:effectLst><a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d><a:sp3d><a:bevelT w="57150" h="25400"/></a:sp3d>',
}
SHAPE_PRESET_ORDER = ["P2", "P4", "P5"]   # 依頁碼 %3 指派

# 圖片格式（依頁碼 %3 指派）
PICSTYLE = {
    # 簡易框架:白框 + 柔和陰影
    "A": '<a:ln w="63500"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln><a:effectLst><a:outerShdw blurRad="45000" dist="25000" dir="5400000" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="38000"/></a:srgbClr></a:outerShdw></a:effectLst>',
    # 斜角霧面:白框 + 斜角 + 陰影
    "B": '<a:ln w="50800"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln><a:effectLst><a:outerShdw blurRad="55000" dist="20000" dir="5400000" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="42000"/></a:srgbClr></a:outerShdw></a:effectLst><a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d><a:sp3d><a:bevelT w="82550" h="50800"/></a:sp3d>',
    # 延伸引影矩形:透明度35% 模糊23pt 角度45° 距離11pt（依你的截圖）
    "C": '<a:effectLst><a:outerShdw blurRad="292100" dist="139700" dir="2700000" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="65000"/></a:srgbClr></a:outerShdw></a:effectLst>',
}
PICSTYLE_ORDER = ["A", "B", "C"]          # 依頁碼 %3 指派

GREEN_TABLE_STYLE = "{93296810-A885-4BE3-A3E7-6D5BEEA58F35}"  # 中等深淺樣式2-輔色6

FONT_MAP = {  # 雜亂字體 → 統一字體
    "굴림": "微軟正黑體", "-봄IIL": "微軟正黑體", "新細明體": "微軟正黑體",
    "標楷體": "微軟正黑體", "文鼎中行書": "微軟正黑體", "Microsoft JhengHei": "微軟正黑體",
    "Century Gothic": "Arial", "Quattrocento Sans": "Arial", "Cordia New": "Arial",
    "Times New Roman": "Arial",
}
# ============================================================
#  以下為程式邏輯(一般不需修改)
# ============================================================
from PIL import Image, ImageDraw, ImageFilter

def sld_num(name):
    m = re.search(r'slide(\d+)\.xml$', name); return int(m.group(1)) if m else None

def make_texture():
    W, H = 1920, 1080
    img = Image.new("RGB", (W, H), (238, 228, 206))
    ov = Image.new("RGBA", (W, H), (0, 0, 0, 0)); d = ImageDraw.Draw(ov)
    for cx, cy in [(330, 260), (1560, 820), (980, 520)]:
        for r in range(50, 1350, 42):
            pts = []
            for a in range(0, 361, 5):
                rad = math.radians(a); wob = math.sin(a/20.0+cx)*15 + math.cos(a/12.0+cy)*11
                pts.append((cx+(r+wob)*math.cos(rad), cy+(r*0.8+wob)*math.sin(rad)))
            d.line(pts, fill=(205, 185, 150, 255), width=2)
    ov = ov.filter(ImageFilter.GaussianBlur(0.5))
    ov.putalpha(ov.getchannel("A").point(lambda a: int(a*0.42)))
    out = io.BytesIO()
    Image.alpha_composite(img.convert("RGBA"), ov).convert("RGB").save(out, "PNG")
    return out.getvalue()

def make_donut(values, colors, start):
    import matplotlib; matplotlib.use("Agg"); import matplotlib.pyplot as plt
    fig, ax = plt.subplots(figsize=(8, 4.8), dpi=130)
    ax.pie(values, colors=["#"+c for c in colors], startangle=start, counterclock=False,
           wedgeprops=dict(width=0.42, edgecolor="white", linewidth=3))
    ax.set(aspect="equal"); fig.patch.set_alpha(0)
    out = io.BytesIO(); plt.savefig(out, format="png", transparent=True, bbox_inches="tight", pad_inches=0.05)
    plt.close(fig); return out.getvalue()

def is_photo(data):
    try:
        im = Image.open(io.BytesIO(data))
        if min(im.size) < 180: return False
        if im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info):
            if im.convert("RGBA").getchannel("A").getextrema()[0] < 250: return False
    except Exception:
        return False
    return True

def strip_fx(sppr):
    for pat in [r'<a:ln[ >].*?</a:ln>', r'<a:ln/>', r'<a:effectLst>.*?</a:effectLst>',
                r'<a:effectLst/>', r'<a:scene3d>.*?</a:scene3d>', r'<a:sp3d[ >].*?</a:sp3d>', r'<a:sp3d/>']:
        sppr = re.sub(pat, '', sppr, flags=re.S)
    return sppr

def insert_fx(sppr, snip):
    s = strip_fx(sppr)
    return (s.replace('<a:extLst>', snip+'<a:extLst>', 1) if '<a:extLst>' in s
            else re.sub(r'</p:spPr>', snip+'</p:spPr>', s, count=1))

def force_green(txbody):
    g = '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % DEEP_GREEN
    txbody = re.sub(r'<a:rPr([^>]*)/>', lambda m: '<a:rPr%s>%s</a:rPr>' % (m.group(1), g), txbody)
    def pair(m):
        open_t, inner = m.group(1), m.group(2)
        if '<a:solidFill>' in inner:
            inner = re.sub(r'<a:solidFill>.*?</a:solidFill>', g, inner, count=1, flags=re.S)
        elif '</a:ln>' in inner:
            inner = inner.replace('</a:ln>', '</a:ln>'+g, 1)
        else:
            inner = g + inner
        return open_t + inner + '</a:rPr>'
    return re.sub(r'(<a:rPr[^>]*?>)((?:(?!</a:rPr>).)*?)</a:rPr>', pair, txbody, flags=re.S)

def title_size(t):
    return "5400" if len(t) <= 5 else ("4800" if len(t) <= 6 else "4200")

def run(text, sz, color, b="1"):
    return ('<a:r><a:rPr lang="zh-TW" altLang="en-US" sz="%s" b="%s" dirty="0">'
            '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>'
            '<a:latin typeface="微軟正黑體" pitchFamily="34" charset="-120"/>'
            '<a:ea typeface="微軟正黑體" pitchFamily="34" charset="-120"/></a:rPr>'
            '<a:t>%s</a:t></a:r>') % (sz, b, color, text)

def divider_xml(photo_rid, srcrect, number, title, sublist):
    photo = ('<p:pic><p:nvPicPr><p:cNvPr id="6" name="photo"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
             '<p:blipFill><a:blip r:embed="%s"/><a:srcRect l="%d" r="%d"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
             '<p:spPr><a:xfrm><a:off x="5943600" y="0"/><a:ext cx="6248400" cy="6858000"/></a:xfrm>'
             '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>') % (photo_rid, srcrect, srcrect)
    def rect(idn, x, y, cx, cy, color):
        return ('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="r%d"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
                '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="%s"/></a:solidFill>'
                '<a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="zh-TW"/></a:p></p:txBody></p:sp>') % (idn, idn, x, y, cx, cy, color)
    def tb(idn, x, y, cx, cy, paras, anchor="ctr", algn="ctr"):
        body = ''.join('<a:p><a:pPr algn="%s"/>%s</a:p>' % (algn, p) for p in paras)
        return ('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="t%d"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
                '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
                '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
                '<p:txBody><a:bodyPr anchor="%s" wrap="square"/><a:lstStyle/>%s</p:txBody></p:sp>') % (idn, idn, x, y, cx, cy, anchor, body)
    panel = rect(10, 0, 0, 5943600, 6858000, DEEP_GREEN)
    numbox = tb(11, 1371600, 820000, 3200400, 1828800, [run(number, "10000", GOLD)])
    rule = rect(12, 1828800, 2840000, 2286000, 32004, GOLD)
    titlebox = tb(13, 300000, 3140000, 5343600, 1500000, [run(title, title_size(title), "FFFFFF")])
    extra = tb(14, 520000, 4390000, 4900000, 1700000, [run(s, "2000", "FFFFFF", "0") for s in sublist], "t", "l") if sublist else ""
    grp = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
    return ('<?xml version="1.0" encoding="utf-8"?>\n'
            '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" showMasterSp="0">'
            '<p:cSld><p:spTree>'+grp+photo+panel+numbox+rule+titlebox+extra+'</p:spTree></p:cSld>'
            '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>')


def main():
    if not os.path.exists(INPUT_PPTX):
        print("找不到來源檔:", INPUT_PPTX); return
    zin = zipfile.ZipFile(INPUT_PPTX, "r")
    files = {n: zin.read(n) for n in zin.namelist()}
    zin.close()

    framing = set(COVER_SLIDES) | set(CLOSING_SLIDES) | set(DIVIDERS) | ({TOC_SLIDE} if TOC_SLIDE else set())

    # ---- 0. 母片背景:米白紋理 ----
    files["ppt/media/texture_bg.png"] = make_texture()
    mrel = "ppt/slideMasters/_rels/slideMaster1.xml.rels"
    r = files[mrel].decode("utf-8")
    nid = max(int(m) for m in re.findall(r'Id="rId(\d+)"', r)) + 1
    r = r.replace("</Relationships>", '<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/texture_bg.png"/></Relationships>' % nid)
    files[mrel] = r.encode("utf-8")
    mp = "ppt/slideMasters/slideMaster1.xml"; m = files[mp].decode("utf-8")
    bg = '<p:bg><p:bgPr><a:blipFill><a:blip r:embed="rId%d"/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>' % nid
    m = re.sub(r'<p:bg>.*?</p:bg>', bg, m, count=1, flags=re.S) if "<p:bg>" in m else re.sub(r'(<p:cSld>)', r'\1'+bg, m, count=1)
    files[mp] = m.encode("utf-8")

    # ---- 1. 全域處理(內容頁) ----
    for name in list(files):
        n = sld_num(name)
        if n is None or not name.startswith("ppt/slides/slide"): continue
        x = files[name].decode("utf-8")
        for a, b in FONT_MAP.items():
            x = x.replace('typeface="%s"' % a, 'typeface="%s"' % b)
        relname = "ppt/slides/_rels/slide%d.xml.rels" % n
        relmap = dict(re.findall(r'Id="(rId\d+)"[^>]*Target="\.\./media/([^"]+)"', files.get(relname, b"").decode("utf-8"))) if relname in files else {}
        if n not in framing:
            def band(mm):
                sp = mm.group(0)
                g = re.search(r'<a:gradFill[^>]*>.*?</a:gradFill>', sp, re.S)
                if g and "336600" in g.group(0) and ("00B050" in g.group(0) or "28781D" in g.group(0)):
                    sp = sp.replace(g.group(0), "<a:noFill/>").replace('val="FFFFFF"', 'val="%s"' % DEEP_GREEN)
                if 'val="CC6600"' in sp:
                    ext = re.search(r'<a:ext cx="\d+" cy="(\d+)"/>', sp)
                    if ext and int(ext.group(1)) < 400000: return ""
                return sp
            x = re.sub(r'<p:sp>.*?</p:sp>', band, x, flags=re.S)
            def title(mm):
                sp = mm.group(0); off = re.search(r'<a:off x="-?\d+" y="(-?\d+)"/>', sp)
                if not off or int(off.group(1)) >= 1150000 or "<a:t>" not in sp: return sp
                if not re.search(r'sz="(2[4-9]\d\d|[3-9]\d\d\d)"', sp): return sp
                tbm = re.search(r'<p:txBody>.*?</p:txBody>', sp, re.S)
                return sp.replace(tbm.group(0), force_green(tbm.group(0))) if tbm else sp
            x = re.sub(r'<p:sp>.*?</p:sp>', title, x, flags=re.S)
            pk = PICSTYLE[PICSTYLE_ORDER[n % 3]]
            def fixpic(mm):
                pic = mm.group(0); rid = re.search(r'r:embed="(rId\d+)"', pic)
                if not rid: return pic
                data = files.get("ppt/media/"+relmap.get(rid.group(1), ""), b"")
                if not is_photo(data): return pic
                sp = re.search(r'<p:spPr[^>]*>.*?</p:spPr>', pic, re.S)
                return pic.replace(sp.group(0), insert_fx(sp.group(0), pk)) if sp else pic
            x = re.sub(r'<p:pic>.*?</p:pic>', fixpic, x, flags=re.S)
            sk = PRESET[SHAPE_PRESET_ORDER[n % 3]]
            def fixsp(mm):
                shp = mm.group(0); sp = re.search(r'<p:spPr[^>]*>.*?</p:spPr>', shp, re.S)
                if not sp: return shp
                spc = sp.group(0); head = spc.split("<a:ln", 1)[0]
                if not ("<a:solidFill>" in head or "<a:gradFill" in head): return shp
                ext = re.search(r'<a:ext cx="(\d+)" cy="(\d+)"', spc)
                if ext and (int(ext.group(1)) > 10515600 or int(ext.group(2)) > 5943600): return shp
                return shp.replace(spc, insert_fx(spc, sk))
            x = re.sub(r'<p:sp>.*?</p:sp>', fixsp, x, flags=re.S)
        # 表格(所有頁)
        if "<a:tbl>" in x:
            def tbl(mm):
                t = mm.group(0)
                def tp(p):
                    pr = p.group(0)
                    if "firstRow=" not in pr: pr = pr.replace("<a:tblPr", '<a:tblPr firstRow="1"', 1)
                    if "bandRow=" not in pr: pr = pr.replace("<a:tblPr", '<a:tblPr bandRow="1"', 1)
                    return pr
                t = re.sub(r'<a:tblPr[^>]*?(?=>|/>)', tp, t, count=1)
                if "<a:tableStyleId>" in t:
                    t = re.sub(r'<a:tableStyleId>[^<]*</a:tableStyleId>', '<a:tableStyleId>%s</a:tableStyleId>' % GREEN_TABLE_STYLE, t)
                else:  # 自閉合 tblPr 要把 styleId 包進去,不能浮在外面
                    t = re.sub(r'<a:tblPr([^>]*)/>', r'<a:tblPr\1><a:tableStyleId>'+GREEN_TABLE_STYLE+r'</a:tableStyleId></a:tblPr>', t, count=1)
                    if "<a:tableStyleId>" not in t:
                        t = re.sub(r'(<a:tblPr[^>]*>)', r'\1<a:tableStyleId>'+GREEN_TABLE_STYLE+r'</a:tableStyleId>', t, count=1)
                t = re.sub(r'<a:solidFill>(?:(?!</a:solidFill>).)*?</a:solidFill>(\s*</a:tcPr>)', r'\1', t, flags=re.S)
                t = re.sub(r'<a:gradFill[ >](?:(?!</a:gradFill>).)*?</a:gradFill>(\s*</a:tcPr>)', r'\1', t, flags=re.S)
                t = re.sub(r'<a:solidFill>\s*<a:srgbClr val="FFFFFF"\s*/>\s*</a:solidFill>', '', t)
                t = re.sub(r'<a:solidFill>\s*<a:schemeClr val="(bg1|lt1)"\s*/>\s*</a:solidFill>', '', t)
                return t
            x = re.sub(r'<a:tbl>.*?</a:tbl>', tbl, x, flags=re.S)
        files[name] = x.encode("utf-8")

    # ---- 2. 章節頁重做 ----
    for n, (number, title, sub) in DIVIDERS.items():
        name = "ppt/slides/slide%d.xml" % n
        if name not in files: continue
        rels = files["ppt/slides/_rels/slide%d.xml.rels" % n].decode("utf-8")
        relmap = dict(re.findall(r'Id="(rId\d+)"[^>]*Target="\.\./media/([^"]+)"', rels))
        # 挑出主照片:優先 JPG 真實照片(排除透明/線稿裝飾的 PNG),再取面積最大者
        cands = []
        for rid, img in relmap.items():
            try:
                data = files["ppt/media/"+img]; im = Image.open(io.BytesIO(data))
                if not is_photo(data): continue
                is_jpg = img.lower().endswith((".jpg", ".jpeg"))
                cands.append((rid, im.size[0]/im.size[1], im.size[0]*im.size[1], is_jpg))
            except Exception: pass
        cands.sort(key=lambda c: (c[3], c[2]), reverse=True)   # 先看是否 JPG,再看面積
        if not cands: print("章節頁 %d 找不到照片,略過" % n); continue
        rid, ar = cands[0][0], cands[0][1]
        sr = max(0, int((1 - 0.911/ar)/2 * 100000))   # 裁成直幅滿版
        files[name] = divider_xml(rid, sr, number, title, sub).encode("utf-8")

    # ---- 3. 大綱頁重做(白卡) ----
    if TOC_SLIDE:
        rebuild_toc(files, TOC_SLIDE)

    # ---- 4. 圓餅→甜甜圈 ----
    for n, (img, vals, cols, start) in DONUTS.items():
        try:
            files["ppt/media/"+img] = make_donut(vals, cols, start)
            sn = "ppt/slides/slide%d.xml" % n
            if sn in files:  # 把該圖框改成正方形(避免甜甜圈被拉扁)
                x = files[sn].decode("utf-8"); rels = files["ppt/slides/_rels/slide%d.xml.rels" % n].decode("utf-8")
                rid = dict((v, k) for k, v in re.findall(r'Id="(rId\d+)"[^>]*Target="\.\./media/([^"]+)"', rels)).get(img)
                if rid:
                    for mm in re.finditer(r'<p:pic>.*?</p:pic>', x, re.S):
                        if 'r:embed="%s"' % rid in mm.group(0):
                            off = re.search(r'<a:off x="(-?\d+)" y="(-?\d+)"', mm.group(0)); ext = re.search(r'<a:ext cx="(\d+)" cy="(\d+)"', mm.group(0))
                            ox, oy, cx, cy = int(off.group(1)), int(off.group(2)), int(ext.group(1)), int(ext.group(2))
                            side = max(cx, cy)
                            x = x.replace('<a:off x="%d" y="%d"' % (ox, oy), '<a:off x="%d" y="%d"' % (ox+(cx-side)//2, oy+(cy-side)//2)).replace('<a:ext cx="%d" cy="%d"' % (cx, cy), '<a:ext cx="%d" cy="%d"' % (side, side))
                            break
                    files[sn] = x.encode("utf-8")
        except ImportError:
            print("（未安裝 matplotlib,略過甜甜圈;pip install matplotlib 後可啟用）")
            break

    # ---- 寫出新檔 ----
    with zipfile.ZipFile(OUTPUT_PPTX, "w", zipfile.ZIP_DEFLATED) as zo:
        for name, data in files.items():
            zo.writestr(name, data)
    print("完成 →", OUTPUT_PPTX)


def rebuild_toc(files, slide):
    name = "ppt/slides/slide%d.xml" % slide
    relname = "ppt/slides/_rels/slide%d.xml.rels" % slide
    if name not in files: return
    x = files[name].decode("utf-8"); rels = files[relname].decode("utf-8")
    dm = re.search(r'Target="\.\./diagrams/(data\d+)\.xml"', rels)
    if not dm:
        print("大綱頁非 SmartArt,略過重做"); return
    d = files["ppt/diagrams/%s.xml" % dm.group(1)].decode("utf-8")
    drel = files["ppt/diagrams/_rels/%s.xml.rels" % dm.group(1)].decode("utf-8")
    relmap = dict(re.findall(r'Id="(rId\d+)"[^>]*Target="\.\./media/([^"]+)"', drel))
    embeds = [relmap.get(e) for e in re.findall(r'r:embed="(rId\d+)"', d)]
    texts = [t for t in re.findall(r'<a:t>([^<]*)</a:t>', d) if t.strip()]
    pairs = list(zip(texts, embeds))
    order = "壹貳參肆伍陸柒捌玖拾"
    pairs.sort(key=lambda p: order.index(p[0][0]) if p[0] and p[0][0] in order else 99)
    rids = [int(m) for m in re.findall(r'Id="rId(\d+)"', rels)]; nid = max(rids); add = ""; cardmap = []
    for txt, img in pairs:
        nid += 1; add += '<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/%s"/>' % (nid, img)
        cardmap.append(("rId%d" % nid, txt))
    files[relname] = rels.replace("</Relationships>", add+"</Relationships>").encode("utf-8")
    x = re.sub(r'<p:graphicFrame>.*?</p:graphicFrame>', '', x, flags=re.S)
    x = x.replace('val="000066"', 'val="%s"' % DEEP_GREEN)
    x = re.sub(r'<a:schemeClr val="accent6"\s*/>', '<a:srgbClr val="%s"/>' % SAGE, x)
    x = re.sub(r'<a:schemeClr val="accent6">(.*?)</a:schemeClr>', r'<a:srgbClr val="%s">\1</a:srgbClr>' % SAGE, x, flags=re.S)
    EMU = 914400; cx = int(1.85*EMU); cw = int(9.5*EMU); ch = int(0.70*EMU); pitch = int(0.83*EMU); y0 = int(1.80*EMU)
    tw = int(1.45*EMU); th = int(0.56*EMU); sid = 200; cards = ""
    for i, (rid, txt) in enumerate(cardmap):
        cy = y0 + i*pitch; tx = cx+int(0.09*EMU); ty = cy+int(0.07*EMU)
        txt_x = cx+int(1.75*EMU); txt_w = cw-int(1.95*EMU); sid += 3
        num = txt[0]; rest = txt[1:]
        cards += ('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="card%d"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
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
            '<a:r><a:rPr lang="zh-TW" sz="2200" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="微軟正黑體"/><a:ea typeface="微軟正黑體"/></a:rPr><a:t>%s</a:t></a:r>'
            '<a:r><a:rPr lang="zh-TW" sz="2200" b="1"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="微軟正黑體"/><a:ea typeface="微軟正黑體"/></a:rPr><a:t>%s</a:t></a:r>'
            '</a:p></p:txBody></p:sp>') % (sid, i, cx, cy, cw, ch, sid+1, i, rid, tx, ty, tw, th, sid+2, i, txt_x, cy, txt_w, ch, GOLD, num, DEEP_GREEN, rest)
    x = x.replace("</p:spTree>", cards+"</p:spTree>")
    files[name] = x.encode("utf-8")


if __name__ == "__main__":
    main()
