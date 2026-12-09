import os
from docx.shared import Inches, Pt
from layout_engine import get_folder, make_photo_png, bg, pad, nob, rule, txt, new_doc

OUT = get_folder("cover_pages")
img_box = os.path.join(OUT, "_cover_img.png")
make_photo_png(img_box, (30, 58, 138), (147, 197, 253))

# Modern 1: Crimson Architectural Left Pillar
d = new_doc(0.45); t = d.add_table(1,2); nob(t); bar, cnt = t.cell(0,0), t.cell(0,1); bar.width, cnt.width = Inches(0.8), Inches(6.8)
bg(bar,"991B1B"); pad(cnt,1600,1200,450,200); p = cnt.paragraphs[0]
txt(p,"CORPORATE STRATEGY\n","Segoe UI",11,True,False,"991B1B"); txt(p,"ANNUAL OPERATIONS &\nGROWTH REPORT\n\n","Segoe UI",30,True,False,"0F172A")
txt(p,"Fiscal Year 2026 Performance Audit & 2027 Roadmap\n\n\n\n\n","Segoe UI",13,False,False,"475569")
txt(p,"PREPARED BY: Office of Strategy  |  DATE: December 2026","Segoe UI",10,True,False,"1E293B")
d.save(os.path.join(OUT,"CoverPage_Modern_01_Crimson_Pillar.docx"))

# Modern 2: Full-Width Midnight Navy Hero Banner
d = new_doc(0.4); bn = d.add_table(1,1); nob(bn); c = bn.cell(0,0); c.width = Inches(7.7); bg(c,"0F172A"); pad(c,1400,1400,500,500)
bp = c.paragraphs[0]; txt(bp,"TECHNICAL SPECIFICATION  •  V2.4\n\n","Arial",10.5,True,False,"38BDF8")
txt(bp,"CLOUD INFRASTRUCTURE\n& ZERO-TRUST SECURITY\n\n","Arial",26,True,False,"FFFFFF"); txt(bp,"Enterprise Hybrid Kubernetes Deployment Blueprint","Arial",12,False,False,"CBD5E1")
d.add_paragraph().paragraph_format.space_before = Pt(140)
meta = d.add_table(1,2); nob(meta); m1, m2 = meta.cell(0,0), meta.cell(0,1); m1.width, m2.width = Inches(3.85), Inches(3.85)
bg(m1,"F1F5F9"); bg(m2,"F1F5F9"); pad(m1,160,160,200,200); pad(m2,160,160,200,200)
txt(m1.paragraphs[0],"PREPARED FOR:\nGlobal Tech Partners Inc.","Arial",9.5,True,False,"0F172A"); txt(m2.paragraphs[0],"AUTHORED BY:\nPrincipal Solutions Team • Dec 2026","Arial",9.5,True,False,"334155")
d.save(os.path.join(OUT,"CoverPage_Modern_02_Midnight_Hero.docx"))

# Modern 3: Teal Top Strip + Embedded Photo Placeholder
d = new_doc(0.5); top = d.add_table(1,1); nob(top); tc = top.cell(0,0); tc.width = Inches(7.5); bg(tc,"0F766E"); pad(tc,120,120,200,200)
txt(tc.paragraphs[0],"PRODUCT LAUNCH BRIEF  •  Q1 2027","Segoe UI",10,True,False,"FFFFFF")
p = d.add_paragraph(); p.paragraph_format.space_before = Pt(28); txt(p,"NEXT-GEN MOBILE EXPERIENCE\n","Segoe UI",28,True,False,"134E4A")
txt(p,"User Research, Interface Architecture & Go-To-Market Plan\n","Segoe UI",12,False,False,"475569")
ip = d.add_paragraph(); ip.paragraph_format.space_before = Pt(20); ip.add_run().add_picture(img_box, width=Inches(2.4))
fp = d.add_paragraph(); fp.paragraph_format.space_before = Pt(60); txt(fp,"Lead Product Team  •  Confidential Internal Draft","Segoe UI",9.5,True,False,"0F766E")
d.save(os.path.join(OUT,"CoverPage_Modern_03_Teal_Photo_Brief.docx"))

# Modern 4: Swiss High-Contrast Black & Amber Grid
d = new_doc(0.5); p = d.add_paragraph(); txt(p,"01 // PROJECT DOSSIER\n\n","Arial",11,True,False,"D97706")
txt(p,"AUTONOMOUS FLEET\nTELEMETRY PLATFORM\n","Arial",32,True,False,"000000"); rule(p,"000000","24")
p2 = d.add_paragraph(); p2.paragraph_format.space_before = Pt(18); txt(p2,"SYSTEM DESIGN, EDGE HARDWARE & CLOUD INGESTION PIPELINE","Arial",12,True,False,"52525B")
p3 = d.add_paragraph(); p3.paragraph_format.space_before = Pt(220); txt(p3,"CLIENT: VoltDrive Mobility   |   VERSION: 3.0   |   DECEMBER 2026","Arial",9.5,True,False,"000000")
d.save(os.path.join(OUT,"CoverPage_Modern_04_Swiss_Amber.docx"))

# Modern 5: Deep Indigo Full-Bleed Executive Card
d = new_doc(0.4); box = d.add_table(1,1); nob(box); c = box.cell(0,0); c.width = Inches(7.7); bg(c,"1E1B4B"); pad(c,1800,1800,500,500)
cp = c.paragraphs[0]; txt(cp,"EXECUTIVE INVESTMENT MEMO\n\n","Calibri",11,True,False,"818CF8")
txt(cp,"SERIES B GROWTH EQUITY\n& MARKET EXPANSION\n\n","Calibri",28,True,False,"FFFFFF")
txt(cp,"Prepared exclusively for the Investment Committee  •  December 2026","Calibri",11,False,False,"C7D2FE")
d.save(os.path.join(OUT,"CoverPage_Modern_05_Indigo_Dark_Card.docx"))
if os.path.exists(img_box): os.remove(img_box)
print("Created 5 Modern Cover Pages!")
