import os, struct, zlib
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

def get_folder(name):
    p = os.path.join(os.getcwd(), "templates", name)
    if not os.path.isdir(p):
        raise FileNotFoundError(f"Blocked: {p} does not exist.")
    return p

def make_photo_png(path, bg_rgb=(30, 41, 59), fg_rgb=(148, 163, 184)):
    w, h = 180, 180
    rows = []
    for y in range(h):
        row = bytearray([0])
        for x in range(w):
            dx, dy = x - 90, y - 64
            in_head = (dx*dx + dy*dy) <= 31*31
            bx, by = x - 90, y - 165
            in_body = (bx*bx)/(60*60) + (by*by)/(52*52) <= 1.0 and y >= 108
            row.extend(fg_rgb if (in_head or in_body) else bg_rgb)
        rows.append(bytes(row))
    raw = b"".join(rows)
    def chunk(tag, data):
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xffffffff)
    png = b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0)) + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b"")
    with open(path, "wb") as f: f.write(png)

def bg(cell, hex_col):
    cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_col}"/>'))

def pad(cell, t=120, b=120, l=160, r=160):
    tcPr = cell._tc.get_or_add_tcPr(); m = OxmlElement('w:tcMar')
    for k, v in [('top',t),('bottom',b),('left',l),('right',r)]:
        n = OxmlElement(f'w:{k}'); n.set(qn('w:w'), str(v)); n.set(qn('w:type'), 'dxa'); m.append(n)
    tcPr.append(m)

def nob(tbl):
    tbl._tbl.tblPr.append(parse_xml(f'<w:tblBorders {nsdecls("w")}><w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/></w:tblBorders>'))

def box_border(cell, col="CBD5E1", sz="8", sides=("top","left","bottom","right")):
    xml = "".join([f'<w:{s} w:val="single" w:sz="{sz}" w:space="0" w:color="{col}"/>' for s in sides])
    cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:tcBorders {nsdecls("w")}>{xml}</w:tcBorders>'))

def rule(p, col="1E293B", sz="12", style="single"):
    p._p.get_or_add_pPr().append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="{style}" w:sz="{sz}" w:space="4" w:color="{col}"/></w:pBdr>'))

def txt(p, s, fn="Segoe UI", sz=10, b=False, it=False, col="1E293B"):
    r = p.add_run(s)
    r.font.name, r.font.size, r.bold, r.italic = fn, Pt(sz), b, it
    r.font.color.rgb = RGBColor.from_string(col)
    return r

def new_doc(margin=0.45):
    d = Document()
    for s in d.sections:
        s.top_margin = s.bottom_margin = s.left_margin = s.right_margin = Inches(margin)
    return d
