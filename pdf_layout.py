# -*- coding: utf-8 -*-
"""重建 PDF 版面（WPS 导出型）：按 BT 块提取「行」，输出 y / x / 实际字号 / 颜色 / 文本"""
import re
import sys
import zlib
from collections import defaultdict


def load_objs(data):
    objs = {}
    for m in re.finditer(rb"(\d+)\s+(\d+)\s+obj(.*?)endobj", data, re.S):
        objs[int(m.group(1))] = m.group(3)
    return objs


def stream_of(body):
    if b"stream" not in body:
        return None
    head, _, rest = body.partition(b"stream")
    rest = rest.lstrip(b"\r\n")
    rest = re.sub(rb"\r?\n?endstream.*\Z", b"", rest, flags=re.S)
    if b"FlateDecode" in head:
        try:
            return zlib.decompress(rest)
        except Exception:
            try:
                return zlib.decompressobj().decompress(rest)
            except Exception:
                return None
    return rest


def parse_tounicode(cmap):
    m = {}
    t = cmap.decode("latin-1", "ignore")
    for blk in re.findall(r"beginbfchar(.*?)endbfchar", t, re.S):
        for a, b in re.findall(r"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>", blk):
            try:
                m[int(a, 16)] = bytes.fromhex(b).decode("utf-16-be", "ignore")
            except Exception:
                pass
    for blk in re.findall(r"beginbfrange(.*?)endbfrange", t, re.S):
        for a, b, c in re.findall(r"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>", blk):
            lo, hi, base = int(a, 16), int(b, 16), int(c, 16)
            for i in range(min(hi - lo + 1, 1024)):
                try:
                    m[lo + i] = chr(base + i)
                except Exception:
                    pass
    return m


def main(path):
    data = open(path, "rb").read()
    objs = load_objs(data)

    # 字体名 /FT9 -> cid map
    name2map = {}
    for num, body in objs.items():
        if b"/ToUnicode" not in body:
            continue
        tu = re.search(rb"/ToUnicode\s+(\d+)\s+\d+\s+R", body)
        base = re.search(rb"/BaseFont\s*/([#\w+-]+)", body)
        if not tu:
            continue
        s = stream_of(objs.get(int(tu.group(1)), b""))
        if s:
            name2map[num] = parse_tounicode(s)

    # 资源表 /FT9 -> obj
    res_refs = {}
    for body in objs.values():
        for m in re.finditer(rb"/(FT\d+)\s+(\d+)\s+\d+\s+R", body):
            res_refs.setdefault(m.group(1).decode(), int(m.group(2)))

    lines = []
    for num, body in objs.items():
        c = stream_of(body)
        if not c or b"BT" not in c:
            continue
        txt = c.decode("latin-1", "ignore")
        for blk in re.findall(r"BT(.*?)ET", txt, re.S):
            tm = re.search(r"([-\d.]+)\s+([-\d.]+)\s+([-\d.]+)\s+([-\d.]+)\s+([-\d.]+)\s+([-\d.]+)\s+Tm", blk)
            tf = re.search(r"/(FT\d+)\s+([\d.]+)\s+Tf", blk)
            rg = re.search(r"([\d.]+)\s+([\d.]+)\s+([\d.]+)\s+rg", blk)
            if not tm:
                continue
            sx = float(tm.group(1))
            x = float(tm.group(5))
            y = float(tm.group(6))
            size = float(tf.group(2)) * abs(sx) if tf else 0
            col = tuple(float(rg.group(i)) for i in (1, 2, 3)) if rg else (0, 0, 0)
            fmap = name2map.get(res_refs.get(tf.group(1) if tf else "", -1))
            chars = []
            for h in re.findall(r"<([0-9A-Fa-f]+)>\s*Tj", blk):
                raw = bytes.fromhex(h)
                if fmap:
                    for i in range(0, len(raw) - 1, 2):
                        chars.append(fmap.get((raw[i] << 8) | raw[i + 1], ""))
                else:
                    chars.append(raw.decode("utf-16-be", "ignore"))
            t = "".join(chars).strip()
            if t:
                lines.append((y, x, size, col, t))

    # 横线
    rules = []
    for num, body in objs.items():
        c = stream_of(body)
        if not c:
            continue
        txt = c.decode("latin-1", "ignore")
        for m in re.finditer(r"([\d.]+)\s+([\d.]+)\s+([\d.]+)\s+(RG|rg)\s*q?.*?([\d.]+)\s+([\d.]+)\s+m\s*([\d.]+)\s+([\d.]+)\s+l", txt, re.S):
            pass
        for m in re.finditer(r"([\d.]+)\s+([\d.]+)\s+m\s*([\d.]+)\s+([\d.]+)\s+l\s*S", txt):
            x1, y1, x2, y2 = (float(m.group(i)) for i in range(1, 5))
            if abs(y1 - y2) < 1 and abs(x2 - x1) > 50:
                rules.append((y1, x1, x2))

    lines.sort(key=lambda r: (r[0], r[1]))
    print("页面物件：%d 行文字，%d 条横线\n" % (len(lines), len(rules)))
    print("%-7s %-6s %-6s %-7s %s" % ("y", "x", "字号", "颜色", "文本"))
    print("-" * 96)
    rule_ys = sorted({round(r[0]) for r in rules})
    for y, x, sz, col, t in lines:
        mark = "┄" if any(abs(y - ry) < 4 for ry in rule_ys) else " "
        c = "#%02X%02X%02X" % tuple(int(v * 255) for v in col)
        print("%-7.1f %-6.1f %-6.2f %-7s %s %s" % (y, x, sz, c, mark, t[:70]))

    print("\n横线位置：", ["y=%.0f (%.1f↔%.1f)" % (r[0], r[1], r[2]) for r in sorted(rules)][:12])


if __name__ == "__main__":
    main(sys.argv[1])
