import os
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from layout_engine import get_folder, make_photo_png, bg, pad, nob, rule, txt, new_doc

OUT = get_folder("letters_and_memos")
av = os.path.join(OUT, "_av.png")
make_photo_png(av, (30, 41, 59), (148, 163, 184))

# Modern 1: Navy Sidebar + Embedded Photo
d = new_doc(0.4); t = d.add_table(1,2); nob(t); l, r = t.cell(0,0), t.cell(0,1); l.width, r.width = Inches(2.2), Inches(5.5)
bg(l,"0F172A"); pad(l,220,220,160,160); pad(r,220,220,220,120)
l.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER; l.paragraphs[0].add_run().add_picture(av, width=Inches(1.0))
lp = l.add_paragraph(); lp.paragraph_format.space_before = Pt(12); txt(lp,"JORDAN TAYLOR\n","Segoe UI",11.5,True,False,"FFFFFF")
txt(lp,"Director of Operations\n\n(555) 234-5678\njordan@email.com\nAustin, TX","Segoe UI",8.5,False,False,"CBD5E1")
txt(r.paragraphs[0],"December 9, 2026\n\nDear Hiring Committee,\n\nI am excited to apply for the VP of Operations role at Acme Logistics. Over the past 10 years, I have led multi-site supply chain teams and automated ERP workflows to cut fulfillment times by 34%.\n\nI welcome the chance to discuss how I can help scale your regional operations.\n\nSincerely,\nJordan Taylor","Segoe UI",10)
d.save(os.path.join(OUT,"Letter_Modern_01_Navy_Sidebar_Photo.docx"))

# Modern 2: Full-Width Indigo Header Banner
d = new_doc(0.45); bn = d.add_table(1,1); nob(bn); c = bn.cell(0,0); c.width = Inches(7.6); bg(c,"312E81"); pad(c,200,200,240,240)
txt(c.paragraphs[0],"PRIYA PATEL\n","Segoe UI",18,True,False,"FFFFFF"); txt(c.paragraphs[0],"Head of Growth Marketing  •  priya@growthloop.io  •  (555) 409-2218  •  Seattle, WA","Segoe UI",9,False,False,"C7D2FE")
b = d.add_paragraph(); b.paragraph_format.space_before = Pt(16)
txt(b,"December 9, 2026\n\nVP of Marketing, LaunchPad Cloud\n\nDear Hiring Team,\n\nPlease accept this letter as my application for the Senior Director of Growth role. Having scaled self-serve PLG acquisition to $9.5M ARR while cutting CAC by 38%, I thrive on building repeatable growth engines.\n\nBest regards,\nPriya Patel","Segoe UI",10.5)
d.save(os.path.join(OUT,"Letter_Modern_02_Indigo_Banner.docx"))

# Modern 3: Teal Top Accent Bar + Executive Memo Grid
d = new_doc(0.45); top = d.add_table(1,1); nob(top); tc = top.cell(0,0); tc.width = Inches(7.6); bg(tc,"0F766E"); pad(tc,120,120,180,180)
txt(tc.paragraphs[0],"INTERNAL EXECUTIVE MEMORANDUM","Arial",12,True,False,"FFFFFF")
m = d.add_table(2,2); nob(m)
for r_i, (k1, v1) in enumerate([("TO: All Department Heads","FROM: Office of the COO"),("DATE: December 9, 2026","SUBJECT: Q1 2027 Product Launch Readiness")]):
    m.cell(r_i,0).width = m.cell(r_i,1).width = Inches(3.8); bg(m.cell(r_i,0),"F0FDFA"); bg(m.cell(r_i,1),"F0FDFA"); pad(m.cell(r_i,0),80,80,120,120); pad(m.cell(r_i,1),80,80,120,120)
    txt(m.cell(r_i,0).paragraphs[0],k1,"Arial",9.5,True,False,"134E4A"); txt(m.cell(r_i,1).paragraphs[0],v1,"Arial",9.5,True,False,"134E4A")
bp = d.add_paragraph(); bp.paragraph_format.space_before = Pt(14); txt(bp,"EXECUTIVE SUMMARY\n","Arial",10.5,True,False,"0F766E"); txt(bp,"Effective January 4, 2027, engineering and product marketing will transition to unified bi-weekly release milestones. Please submit resource forecasts by Friday at 5:00 PM.","Arial",10)
d.save(os.path.join(OUT,"Memo_Modern_03_Teal_Grid.docx"))

# Modern 4: Left Rose Stripe + Creative Director Application
d = new_doc(0.45); t = d.add_table(1,2); nob(t); bar, cnt = t.cell(0,0), t.cell(0,1); bar.width, cnt.width = Inches(0.18), Inches(7.42)
bg(bar,"E11D48"); pad(cnt,100,100,200,100)
txt(cnt.paragraphs[0],"SOPHIA MARTINEZ\n","Segoe UI",19,True,False,"18181B"); txt(cnt.paragraphs[0],"Creative Director  •  Los Angeles, CA  •  sophia@martinezstudio.com\n\n","Segoe UI",9,True,False,"E11D48")
txt(cnt.paragraphs[0],"December 9, 2026\n\nDear Brand Leadership Team,\n\nI am thrilled to submit my portfolio and application for Executive Creative Director. Over the last eight years, I have directed global rebrands and multi-channel campaigns recognized with four Clio Awards.\n\nWarmly,\nSophia Martinez","Segoe UI",10)
d.save(os.path.join(OUT,"Letter_Modern_04_Rose_Stripe.docx"))

# Modern 5: Swiss Minimalist High-Contrast Memo
d = new_doc(0.5); p = d.add_paragraph(); txt(p,"MEMORANDUM // 2026-12\n","Arial",20,True,False,"000000"); rule(p,"000000","20")
p2 = d.add_paragraph(); p2.paragraph_format.space_before = Pt(10); txt(p2,"TO: Engineering & Security Leads   |   FROM: VP Infrastructure   |   DATE: Dec 9, 2026\nSUBJECT: Zero-Trust Migration Schedule","Arial",9,True,False,"52525B")
p3 = d.add_paragraph(); p3.paragraph_format.space_before = Pt(14); txt(p3,"All production Kubernetes clusters will enforce hardware-backed mTLS authentication starting next Monday. Runbooks are linked in the internal wiki.","Arial",10)
d.save(os.path.join(OUT,"Memo_Modern_05_Swiss_Black.docx"))
if os.path.exists(av): os.remove(av)
print("Created 5 Modern Letters & Memos!")
