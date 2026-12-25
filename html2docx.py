# -*- coding: utf-8 -*-
"""html2docx.py — 把 v4 简历 HTML 转成 .docx（纯 OOXML 手写，无第三方库）

为什么不用 python-docx / LibreOffice / Word COM：
  · 本机无 python-docx、无 LibreOffice，pip 也无网络；
  · PowerShell 的 COM 调用被安全策略拦截。
  所以直接按 ECMA-376 拼 document.xml + styles.xml，用 zipfile 打包。

为什么从 HTML 反向解析，而不是另写一份 Word 内容：
  两版（PDF / Word）必须逐字一致。任何"另写一份"都会分叉，而分叉在面试
  对质时最致命。所以内容只有一个来源：v4 的 HTML。

排版策略（为稳过一页）：
  · 正文 8.5pt / 固定行距 13pt，页边距上下 11/9mm、左右 12mm；
  · 标签列用制表位 + 悬挂缩进（420 twips = 7.4mm），换行自动对齐；
  · 项目标题行用右对齐制表位放日期；
  · 章节标题用段落下边框（pBdr）替代色块，黑白打印同样清晰。
"""
import sys as _sys
# Windows 控制台默认 GBK，打印 ✓ / 中文会 UnicodeEncodeError；强制 UTF-8 输出
for _s in (_sys.stdout, _sys.stderr):
    if hasattr(_s, "reconfigure"):
        _s.reconfigure(encoding="utf-8", errors="replace")
import os
import re
import shutil
import zipfile
from html import unescape

HERE = os.path.dirname(os.path.abspath(__file__))
PHOTO = os.path.join(HERE, "assets", "photo.jpg")

# 版面常量（twips，1mm ≈ 56.7）
PAGE_W, PAGE_H = 11906, 16838
M_TOP, M_BOT, M_LR = 624, 510, 680          # 11mm / 9mm / 12mm
TEXT_W = PAGE_W - 2 * M_LR                   # 10546
LABEL_TAB = 900         # 5 字标签 @ 8pt = 800 twips，留 100 余量
BODY_SZ = 16                                 # 8pt（半磅），与 PDF 的 11px 等值
LEAD = 262                                   # 13.1pt 固定行距

C_INK, C_SUB, C_MUTED = "1E2A35", "48586A", "8593A0"
C_ACCENT, C_GREEN, C_NUM = "1A4F7A", "2F7A52", "C3CCD5"
FONT = "微软雅黑"

TAG = re.compile(r"<[^>]+>")


def strip_tags(s):
    return unescape(TAG.sub("", s or "")).strip()


def runs_from(text, color=C_SUB, size=BODY_SZ, bold=False):
    """把含 <b> 的片段拆成 run 列表；<b> 内文字用墨色加粗（对应 HTML 里"数字加深"）"""
    out = []
    for part in re.split(r"(<b>.*?</b>)", text or ""):
        if not part:
            continue
        is_b = part.startswith("<b>")
        t = strip_tags(part)
        if not t:
            continue
        out.append(run(t, color=C_INK if is_b else color, size=size, bold=(bold or is_b)))
    return out


def esc(t):
    return (t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))


def run(text, color=C_INK, size=BODY_SZ, bold=False, italic=False):
    rpr = ['<w:rFonts w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s" w:cs="%s"/>' % (FONT, FONT, FONT, FONT)]
    if bold:
        rpr.append("<w:b/><w:bCs/>")
    if italic:
        rpr.append("<w:i/>")
    rpr.append('<w:color w:val="%s"/>' % color)
    rpr.append('<w:spacing w:val="0"/>')
    rpr.append('<w:sz w:val="%d"/><w:szCs w:val="%d"/>' % (size, size))
    return ('<w:r><w:rPr>%s</w:rPr><w:t xml:space="preserve">%s</w:t></w:r>'
            % ("".join(rpr), esc(text)))


def para(runs, before=0, after=0, lead=LEAD, border=False, tabs=None, ind=None,
         keep_next=False, shade=None):
    p = ['<w:p><w:pPr>']
    if keep_next:
        p.append("<w:keepNext/>")
    if border:
        p.append('<w:pBdr><w:bottom w:val="single" w:sz="4" w:space="2" w:color="E2E8EE"/></w:pBdr>')
    if tabs:
        p.append("<w:tabs>%s</w:tabs>" % "".join(
            '<w:tab w:val="%s" w:pos="%d"/>' % (v, pos) for v, pos in tabs))
    if ind:
        p.append('<w:ind w:left="%d" w:hanging="%d"/>' % ind)
    if shade:
        p.append('<w:shd w:val="clear" w:color="auto" w:fill="%s"/>' % shade)
    p.append('<w:spacing w:before="%d" w:after="%d" w:line="%d" w:lineRule="exact"/>'
             % (before, after, lead))
    p.append('<w:jc w:val="both"/></w:pPr>')
    p.extend(runs)
    p.append("</w:p>")
    return "".join(p)


def sec_head(no, cn, en):
    rs = [run(no + "  ", color=C_NUM, size=16, bold=True),
          run(cn, color=C_ACCENT, size=22, bold=True),
          run("   " + en, color=C_MUTED, size=14)]
    return para(rs, before=150, after=30, border=True, keep_next=True)


# ------------------------------------------------------------------ 解析 HTML
def parse_v6(s):
    """v6 版式（参考件风格）：.nm/.pos/.meta grid/.sec-t/.it + p.ln / p.sk / .edu-h"""
    d = {}
    d["name"] = strip_tags(re.search(r'<div class="nm">(.*?)</div>', s, re.S).group(1))
    d["pos"] = strip_tags(re.search(r'<div class="pos">(.*?)</div>', s, re.S).group(1))
    m_photo = re.search(r'<img class="photo" src="([^"]+)"', s)
    d["photo"] = m_photo.group(1) if m_photo else None

    meta = []
    for m in re.finditer(r'<b>(.*?)</b>\s*<span>(.*?)</span>', s, re.S):
        k, v = strip_tags(m.group(1)).strip(), strip_tags(m.group(2)).strip()
        if k and v:
            meta.append(k + v)
    d["meta"] = [x.replace("　", "  ") for x in meta]

    idx = [m.start() for m in re.finditer(r'<div class="sec">', s)]
    d["secs"] = []
    for i, st in enumerate(idx):
        en = idx[i + 1] if i + 1 < len(idx) else len(s)
        blk = s[st:en]
        cn = strip_tags(re.search(r'<div class="sec-t">(.*?)</div>', blk, re.S).group(1))
        sec = {"no": "", "cn": cn, "en": "", "items": []}

        its = [m.start() for m in re.finditer(r'<div class="it">', blk)]
        if its:
            for j, a in enumerate(its):
                b = its[j + 1] if j + 1 < len(its) else len(blk)
                sec["items"].append(parse_item_v6(blk[a:b]))
        else:
            sec["items"].append(parse_item_v6(blk))
        d["secs"].append(sec)
    return d


def parse_item_v6(blk):
    it = {"kind": "item", "title": None, "role": None, "date": None, "rows": [], "edu": None}
    eh = re.search(r'<div class="edu-h">(.*?)</div>', blk, re.S)
    if eh:
        segs = [strip_tags(x) for x in re.findall(r'<span[^>]*>(.*?)</span>', eh.group(1), re.S)]
        segs = [x for x in segs if x]
        date = segs[-1] if segs and re.search(r"\d{4}", segs[-1]) else ""
        body = " · ".join(x for x in segs if x != date)
        rows = [{"cls": "row", "k": strip_tags(m.group(1)),
                 "v": m.group(2)}
                for m in re.finditer(r'<p class="ln[^"]*"><b>(.*?)</b>(.*?)</p>', blk, re.S)]
        it["edu"] = {"l1": (body + ("　" + date if date else "")), "l2": "", "honor": ""}
        if len(rows) >= 1:
            k0 = rows[0]["k"] if rows[0]["k"].endswith("：") else rows[0]["k"] + "："
            it["edu"]["l2"] = "<b>%s</b>%s" % (k0, rows[0]["v"])
        if len(rows) >= 2:
            k1 = rows[1]["k"] if rows[1]["k"].endswith("：") else rows[1]["k"] + "："
            it["edu"]["honor"] = "<b>%s</b>%s" % (k1, rows[1]["v"])
        return it

    m = re.search(r'<span class="n">(.*?)</span>(?:<span class="r">(.*?)</span>)?'
                  r'<span class="d">(.*?)</span>', blk, re.S)
    if m:
        it["title"] = strip_tags(m.group(1))
        it["role"] = strip_tags(m.group(2) or "")
        it["date"] = strip_tags(m.group(3))
    # v8：p.ln（项目描述/解决方案首行/结果）、p.sol（硬件｜软件｜优化 续行）、p.wk（①②③ 工作条）
    for m in re.finditer(r'<p class="(ln[^"]*|sk|sol|wk|st)">(.*?)</p>', blk, re.S):
        cls, inner = m.group(1), m.group(2)
        if cls == "sol":
            sb = re.search(r'<span class="sb">(.*?)</span>', inner, re.S)
            k = strip_tags(sb.group(1)) if sb else ""
            v = re.sub(r'^<span class="sb">.*?</span>', "", inner, flags=re.S)
        elif cls == "wk":
            no = re.search(r'<span class="no">(.*?)</span>', inner, re.S)
            ld = re.search(r'<span class="ld">(.*?)</span>', inner, re.S)
            k = (strip_tags(no.group(1)) if no else "") + (strip_tags(ld.group(1)) if ld else "")
            v = re.sub(r'^(<span class="no">.*?</span>)?(<span class="ld">.*?</span>)?', "", inner, flags=re.S)
        else:
            b = re.search(r'<b>(.*?)</b>', inner, re.S)
            k = strip_tags(b.group(1)) if b else ""
            v = re.sub(r'^<b>.*?</b>', "", inner, flags=re.S)
        it["rows"].append({"cls": "row res" if "res" in cls else "row", "k": k, "v": v})
    return it


def parse_html(path):
    s = open(path, encoding="utf-8").read()
    if '<div class="nm">' in s:
        return parse_v6(s)
    d = {}
    d["name"] = strip_tags(re.search(r"<h1>(.*?)</h1>", s, re.S).group(1))
    d["pos"] = strip_tags(re.search(r'<div class="pos">(.*?)</div>', s, re.S).group(1))
    meta = re.search(r'<div class="meta">(.*?)</div>\s*</div>', s, re.S).group(1)
    meta = re.sub(r"<br\s*/?>", "\n", meta)
    lines = [strip_tags(x) for x in meta.split("\n")]
    d["meta"] = [x for x in lines if x]
    m_photo = re.search(r'<img src="([^"]+)"', s)
    d["photo"] = m_photo.group(1) if m_photo else None

    # 按 sec 切块
    idx = [m.start() for m in re.finditer(r'<div class="sec">', s)]
    d["secs"] = []
    for i, st in enumerate(idx):
        en = idx[i + 1] if i + 1 < len(idx) else len(s)
        blk = s[st:en]
        h = re.search(r'<span class="no">(\d+)</span><span class="cn">(.*?)</span>\s*'
                      r'<span class="en">(.*?)</span>', blk, re.S)
        sec = {"no": h.group(1), "cn": strip_tags(h.group(2)), "en": strip_tags(h.group(3)),
               "items": []}
        # 条目：以 <div class="it 开头切
        its = [m.start() for m in re.finditer(r'<div class="it', blk)]
        if its:
            for j, a in enumerate(its):
                b = its[j + 1] if j + 1 < len(its) else len(blk)
                sec["items"].append(parse_item(blk[a:b]))
        else:
            sec["items"].append(parse_item(blk))
        d["secs"].append(sec)
    return d


def parse_item(blk):
    it = {"kind": "item", "title": None, "role": None, "date": None, "rows": [], "edu": None}
    m = re.search(r'<span class="n">(.*?)</span><span class="r">(.*?)</span></span>'
                  r'<span class="d">(.*?)</span>', blk, re.S)
    if m:
        it["title"] = strip_tags(m.group(1))
        it["role"] = strip_tags(m.group(2))
        it["date"] = strip_tags(m.group(3))
    # edu 块
    e1 = re.search(r'<div class="l1">(.*?)</div>', blk, re.S)
    if e1:
        it["edu"] = {"l1": e1.group(1)}
        m2 = re.search(r'<div class="l2">(.*?)</div>', blk, re.S)
        it["edu"]["l2"] = m2.group(1) if m2 else ""
        m3 = re.search(r'<div class="honor">(.*?)</div>', blk, re.S)
        it["edu"]["honor"] = m3.group(1) if m3 else ""
        return it
    # 行：row（问题/做法/结果）与 sk（技能）
    for m in re.finditer(r'<div class="(row[^"]*|sk)"><span class="k">(.*?)</span>'
                         r'<span class="v">(.*?)</span></div>', blk, re.S):
        cls, k, v = m.group(1), strip_tags(m.group(2)), m.group(3)
        it["rows"].append({"cls": cls, "k": k, "v": v})
    return it


# ------------------------------------------------------------------ 生成 docx
def build_docx(data, out_path, photo_path=None):
    photo_path = photo_path or PHOTO
    has_photo = bool(photo_path and os.path.exists(photo_path))
    body = []

    # 页眉：左文字 + 右照片（1 行 2 列表格，无边框）
    left = [para([run(data["name"], color=C_INK, size=44, bold=True)], before=0, after=20, lead=500)]
    left.append(para([run(data["pos"], color=C_ACCENT, size=19, bold=True)], after=20, lead=280))
    for ln in data["meta"]:
        # 保留 <b> 于电话（HTML 里电话是 <b>）
        left.append(para(runs_from(ln, color=C_SUB, size=16), after=0, lead=240))

    img_rel = '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' \
              '<wp:extent cx="720000" cy="1080000"/><wp:docPr id="1" name="photo"/>' \
              '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' \
              '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' \
              '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' \
              '<pic:nvPicPr><pic:cNvPr id="1" name="photo"/><pic:cNvPicPr/></pic:nvPicPr>' \
              '<pic:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' \
              '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="720000" cy="1080000"/></a:xfrm>' \
              '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>' \
              '</a:graphicData></a:graphic></wp:inline></w:drawing>'
    if has_photo:
        right = ('<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="%d" '
                 'w:lineRule="exact"/><w:jc w:val="right"/></w:pPr>'
                 '<w:r><w:rPr><w:sz w:val="8"/></w:rPr>%s</w:r></w:p>' % (LEAD * 4, img_rel))
    else:
        right = '<w:p/>'

    body.append(
        '<w:tbl><w:tblPr><w:tblW w:w="%d" w:type="dxa"/><w:tblLayout w:type="fixed"/>'
        '<w:tblBorders><w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>'
        '<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/></w:tblBorders>'
        '<w:tblCellMar><w:top w:w="0"/><w:left w:w="0"/><w:bottom w:w="0"/><w:right w:w="0"/>'
        '</w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="%d"/><w:gridCol w:w="%d"/></w:tblGrid>'
        '<w:tr><w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/></w:tcPr>%s</w:tc>'
        '<w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/></w:tcPr>%s</w:tc></w:tr></w:tbl>'
        % (TEXT_W, TEXT_W - 1300, 1300, TEXT_W - 1300, "".join(left), 1300, right)
    )
    # 顶部主色细线
    body.append('<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="12" w:space="1" '
                'w:color="%s"/></w:pBdr><w:spacing w:before="0" w:after="60" w:line="40" '
                'w:lineRule="exact"/></w:pPr></w:p>' % C_ACCENT)

    for sec in data["secs"]:
        body.append(sec_head(sec["no"], sec["cn"], sec["en"]))
        for it in sec["items"]:
            if it["edu"]:
                l1 = it["edu"]["l1"]
                m = re.match(r"(.*?)<span>(.*?)</span>", l1, re.S)
                head = strip_tags(m.group(1)) if m else strip_tags(l1)
                tail = strip_tags(m.group(2)) if m else ""
                rr = [run(head, size=21, bold=True)]
                if tail:
                    rr.append(run("　" + tail, color=C_SUB, size=16))
                body.append(para(rr, before=40, after=10, lead=LEAD))
                if it["edu"]["l2"]:
                    body.append(para(runs_from(it["edu"]["l2"], color=C_SUB, size=16),
                                     after=10, lead=LEAD))
                if it["edu"]["honor"]:
                    body.append(para(runs_from(it["edu"]["honor"], color=C_SUB, size=15),
                                     after=0, lead=LEAD))
                continue

            if it["title"]:
                rr = [run(it["title"], size=21, bold=True)]
                if it["role"]:
                    rr.append(run("　" + it["role"], color=C_SUB, size=16))
                rr.append('<w:r><w:rPr><w:sz w:val="16"/></w:rPr><w:tab/></w:r>')
                rr.append(run(it["date"] or "", color=C_MUTED, size=15))
                body.append(para(rr, before=70, after=0, lead=LEAD,
                                 tabs=[("right", TEXT_W)]))

            for row in it["rows"]:
                is_res = "res" in row["cls"]
                is_q = re.search(r"\bq\b", row["cls"]) is not None
                kcolor = C_GREEN if is_res else (C_MUTED if is_q else C_ACCENT)
                vcolor = C_INK if is_res else (C_MUTED if is_q else C_SUB)
                rr = [run(row["k"], color=kcolor, size=16, bold=True),
                      '<w:r><w:rPr><w:sz w:val="16"/></w:rPr><w:tab/></w:r>']
                rr += runs_from(row["v"], color=vcolor, size=BODY_SZ)
                body.append(para(rr, after=0, lead=LEAD, ind=(LABEL_TAB, LABEL_TAB),
                                 tabs=[("left", LABEL_TAB)]))

    sect = ('<w:sectPr><w:pgSz w:w="%d" w:h="%d"/>'
            '<w:pgMar w:top="%d" w:right="%d" w:bottom="%d" w:left="%d" '
            'w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>'
            % (PAGE_W, PAGE_H, M_TOP, M_LR, M_BOT, M_LR))

    doc = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
           'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
           'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
           '<w:body>%s%s</w:body></w:document>' % ("".join(body), sect))

    styles = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
              '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
              '<w:docDefaults><w:rPrDefault><w:rPr>'
              '<w:rFonts w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s" w:cs="%s"/>'
              '<w:color w:val="%s"/><w:sz w:val="%d"/><w:szCs w:val="%d"/>'
              '</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>'
              '<w:spacing w:before="0" w:after="0" w:line="%d" w:lineRule="exact"/>'
              '</w:pPr></w:pPrDefault></w:docDefaults>'
              '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
              '<w:name w:val="Normal"/><w:qFormat/></w:style></w:styles>'
              % (FONT, FONT, FONT, FONT, C_INK, BODY_SZ, BODY_SZ, LEAD))

    ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Default Extension="jpg" ContentType="image/jpeg"/>'
          '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
          '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
          '</Types>')

    rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
            '</Relationships>')

    img_rel_xml = ('<Relationship Id="rIdImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/photo.jpg"/>'
                   if has_photo else '')
    drels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
             '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
             '<Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
             + img_rel_xml +
             '</Relationships>')

    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ct)
        z.writestr("_rels/.rels", rels)
        z.writestr("word/document.xml", doc)
        z.writestr("word/styles.xml", styles)
        z.writestr("word/_rels/document.xml.rels", drels)
        if has_photo:
            z.write(photo_path, "word/media/photo.jpg")
    return out_path


def main():
    import argparse
    ap = argparse.ArgumentParser(description="把简历 HTML 转为 .docx（纯标准库 OOXML，无第三方依赖）")
    ap.add_argument("input", help="输入 HTML 路径")
    ap.add_argument("output", help="输出 DOCX 路径")
    ap.add_argument("--photo", default=None, help="可选：证件照图片路径（默认使用同目录 assets/photo.jpg）")
    args = ap.parse_args()
    data = parse_html(args.input)
    out = build_docx(data, args.output, args.photo)
    n_items = sum(len(x["items"]) for x in data["secs"])
    print("✓ %-38s %d 节 / %d 条目 / %d KB"
          % (os.path.basename(out), len(data["secs"]), n_items, os.path.getsize(out) // 1024))


if __name__ == "__main__":
    main()
