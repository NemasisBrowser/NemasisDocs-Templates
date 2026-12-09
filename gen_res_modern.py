import os
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from layout_engine import get_folder, make_photo_png, bg, pad, nob, box_border, rule, txt, new_doc

OUT = get_folder("resumes_and_cv")
av1, av2 = os.path.join(OUT, "_av1.png"), os.path.join(OUT, "_av2.png")
make_photo_png(av1, (30, 41, 59), (148, 163, 184))
make_photo_png(av2, (17, 94, 89), (153, 246, 228))

# 1. Navy Sidebar + Photo
d = new_doc(0.35); t = d.add_table(1,2); nob(t); l, r = t.cell(0,0), t.cell(0,1); l.width, r.width = Inches(2.5), Inches(5.3)
bg(l,"0F172A"); pad(l,240,320,180,180); pad(r,240,240,220,180)
l.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER; l.paragraphs[0].add_run().add_picture(av1, width=Inches(1.2))
p = l.add_paragraph(); p.paragraph_format.space_before = Pt(12); txt(p,"CONTACT\n","Segoe UI",9.5,True,False,"38BDF8"); txt(p,"jordan.taylor@email.com\n(555) 234-5678\nAustin, TX\n\nSKILLS\n","Segoe UI",8.5,False,False,"E2E8F0"); txt(p,"• Lean Operations\n• P&L Ownership ($4.2M)\n• ERP Automation","Segoe UI",8.5,False,False,"E2E8F0")
txt(r.paragraphs[0],"JORDAN TAYLOR\n","Segoe UI",23,True,False,"0F172A"); txt(r.paragraphs[0],"DIRECTOR OF OPERATIONS","Segoe UI",10.5,True,False,"0284C7")
for h, b in [("SUMMARY","Operations executive with 10+ years scaling multi-site logistics teams."),("EXPERIENCE","Director of Operations | Apex Logistics (2021–Present)\n• Automated ERP workflows, cutting fulfillment time by 34%."),("EDUCATION","B.S. Supply Chain Management — UT Austin")]:
    hp = r.add_paragraph(); hp.paragraph_format.space_before = Pt(12); txt(hp,h,"Segoe UI",10.5,True); rule(hp,"0284C7","10"); txt(r.add_paragraph(),b,"Segoe UI",9)
d.save(os.path.join(OUT,"Resume_Modern_01_Navy_Sidebar_Photo.docx"))

# 2. Teal Hero Banner + Photo + Skill Card
d = new_doc(0.4); bn = d.add_table(1,2); nob(bn); bl, br = bn.cell(0,0), bn.cell(0,1); bl.width, br.width = Inches(1.6), Inches(6.1)
bg(bl,"0F766E"); bg(br,"0F766E"); pad(bl,160,160,160,80); pad(br,180,160,100,180)
bl.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER; bl.paragraphs[0].add_run().add_picture(av2, width=Inches(1.1))
txt(br.paragraphs[0],"MAYA LIN\n","Arial",22,True,False,"FFFFFF"); txt(br.paragraphs[0],"PRINCIPAL PRODUCT DESIGNER\nmaya.lin@designstudio.io • San Francisco, CA","Arial",9.5,False,False,"99F6E4")
d.add_paragraph().paragraph_format.space_after = Pt(2)
cols = d.add_table(1,2); nob(cols); c1, c2 = cols.cell(0,0), cols.cell(0,1); c1.width, c2.width = Inches(4.9), Inches(2.8)
pad(c1,80,80,40,160); pad(c2,140,140,160,160); bg(c2,"F8FAFC"); box_border(c2,"CBD5E1","6")
txt(c1.paragraphs[0],"EXPERIENCE\n","Arial",11,True,False,"0F766E"); txt(c1.paragraphs[0],"Principal Designer — CloudWave (2022–Present)\n• Built Figma design system used by 28 designers.\n• Lifted mobile checkout conversion by 24%.","Arial",9)
txt(c2.paragraphs[0],"TOOLKIT\n• Figma & FigJam\n• Design Tokens\n• WCAG / React\n\nEDUCATION\nB.F.A. Interaction Design","Arial",9)
d.save(os.path.join(OUT,"Resume_Modern_02_Teal_Hero_Photo.docx"))

# 3. Indigo KPI Strip + Photo
d = new_doc(0.4); top = d.add_table(1,2); nob(top); c0, c1 = top.cell(0,0), top.cell(0,1); c0.width, c1.width = Inches(1.5), Inches(6.2)
bg(c0,"EEF2FF"); bg(c1,"EEF2FF"); pad(c0,140,140,140,60); pad(c1,160,140,80,160)
c0.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER; c0.paragraphs[0].add_run().add_picture(av2, width=Inches(1.1))
txt(c1.paragraphs[0],"PRIYA PATEL\n","Segoe UI",21,True,False,"312E81"); txt(c1.paragraphs[0],"HEAD OF GROWTH MARKETING • priya@growthloop.io • Seattle, WA","Segoe UI",9.5,True,False,"4F46E5")
d.add_paragraph().paragraph_format.space_after = Pt(2); kpi = d.add_table(1,3); nob(kpi)
for idx, (num, lbl) in enumerate([("3.4x","Pipeline Growth"),("-38%","CAC Reduction"),("1.2M","Active Users")]):
    kc = kpi.cell(0,idx); kc.width = Inches(2.56); bg(kc,"312E81"); pad(kc,100,100,100,100); kp = kc.paragraphs[0]; kp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    txt(kp,num+"\n","Segoe UI",14,True,False,"FFFFFF"); txt(kp,lbl,"Segoe UI",8.5,False,False,"C7D2FE")
bp = d.add_paragraph(); bp.paragraph_format.space_before = Pt(10); txt(bp,"EXPERIENCE\n","Segoe UI",10.5,True,False,"312E81"); txt(bp,"Head of Growth — LaunchPad SaaS (2021–Present)\n• Built self-serve PLG funnel driving $9.5M net-new ARR.\n\nEDUCATION\nB.A. Economics — University of Washington","Segoe UI",9.5)
d.save(os.path.join(OUT,"Resume_Modern_03_Indigo_KPI_Photo.docx"))

# 4. Charcoal Header + Rose Left-Border Cards + Photo
d = new_doc(0.4); hdr = d.add_table(1,2); nob(hdr); h1, h2 = hdr.cell(0,0), hdr.cell(0,1); h1.width, h2.width = Inches(6.1), Inches(1.6)
bg(h1,"18181B"); bg(h2,"18181B"); pad(h1,180,180,200,100); pad(h2,140,140,80,140)
txt(h1.paragraphs[0],"SOPHIA MARTINEZ\n","Segoe UI",22,True,False,"FFFFFF"); txt(h1.paragraphs[0],"CREATIVE DIRECTOR • Los Angeles, CA • sophia@martinezstudio.com","Segoe UI",9.5,True,False,"F43F5E")
h2.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER; h2.paragraphs[0].add_run().add_picture(av1, width=Inches(1.1))
for role, desc in [("Executive Creative Director — Studio Noir (2022–Present)","Led global rebrands for 12 consumer lifestyle brands, winning 4 Clio Awards."),("Associate Creative Director — Pixel & Press (2018–2022)","Managed 16 art directors and copywriters across digital product launches."),("Education — B.F.A. Graphic Design, ArtCenter College of Design","Honors Portfolio Distinction")]:
    d.add_paragraph().paragraph_format.space_after = Pt(2); card = d.add_table(1,1); nob(card); cc = card.cell(0,0); cc.width = Inches(7.7); bg(cc,"FAFAFA"); box_border(cc,"F43F5E","16",("left",)); pad(cc,120,120,180,160)
    txt(cc.paragraphs[0],role+"\n","Segoe UI",10,True,False,"18181B"); txt(cc.paragraphs[0],desc,"Segoe UI",9,False,False,"3F3F46")
d.save(os.path.join(OUT,"Resume_Modern_04_Charcoal_Cards_Photo.docx"))

# 5. Swiss High-Contrast Minimalist Grid
d = new_doc(0.45); txt(d.add_paragraph(),"DAVID KOWALSKI","Arial",26,True,False,"000000")
p = d.add_paragraph(); txt(p,"INDUSTRIAL ARCHITECT  |  DETROIT, MI  |  (555) 219-0043  |  david@kowalski.io","Arial",8.5,True,False,"52525B"); rule(p,"000000","24")
for sec, body in [("01 / PROFILE","Mechanical and EV powertrain architect with 9 years taking battery enclosures from CAD prototype to production."),("02 / EXPERIENCE","Lead Powertrain Architect — VoltDrive Motors (2021–Present)\n• Reduced battery pack mass by 14% while passing 100% of thermal certifications."),("03 / EDUCATION","M.S. Mechanical Engineering — University of Michigan")]:
    hp = d.add_paragraph(); hp.paragraph_format.space_before = Pt(12); txt(hp,sec,"Arial",10,True,False,"000000"); txt(d.add_paragraph(),body,"Arial",9.5)
d.save(os.path.join(OUT,"Resume_Modern_05_Swiss_Grid.docx"))
for tmp in (av1, av2):
    if os.path.exists(tmp): os.remove(tmp)
print("Created 5 Modern Resumes!")
