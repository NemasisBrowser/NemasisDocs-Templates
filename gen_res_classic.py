import os
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from layout_engine import get_folder, pad, nob, box_border, rule, txt, new_doc

OUT = get_folder("resumes_and_cv")

# 1. Wall Street Executive Double-Rule Serif
d = new_doc(0.5); hdr = d.add_table(1,2); nob(hdr); c1, c2 = hdr.cell(0,0), hdr.cell(0,1); c1.width, c2.width = Inches(4.5), Inches(3.0)
txt(c1.paragraphs[0],"ALEXANDER REED, CFA\n","Georgia",20,True,False,"111827"); txt(c1.paragraphs[0],"Managing Director, Corporate Finance & M&A","Georgia",10.5,False,True,"4B5563")
p2 = c2.paragraphs[0]; p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT; txt(p2,"1200 Avenue of the Americas, NY\nalex.reed@sterlingcap.com\n(555) 890-1234","Georgia",9)
rule(d.add_paragraph(),"111827","18","double")
for sec, tx in [("EXECUTIVE SUMMARY","Strategic finance executive with 12+ years advising boards on capital allocation and cross-border acquisitions exceeding $1.8B."),("EXPERIENCE","Managing Director — Sterling Capital (2020–Present)\n• Led valuation and due diligence for 9 middle-market buyouts.\n• Structured $220M credit facility, lowering cost of capital by 115 bps."),("EDUCATION","M.B.A. Finance — Wharton School  |  B.S. Economics — Cornell University")]:
    hp = d.add_paragraph(); hp.paragraph_format.space_before = Pt(10); txt(hp,sec,"Georgia",10.5,True); rule(hp,"9CA3AF","6"); txt(d.add_paragraph(),tx,"Georgia",9.5)
d.save(os.path.join(OUT,"Resume_Classic_01_Executive_DoubleRule.docx"))

# 2. Left-Date Editorial Timeline
d = new_doc(0.45); h = d.add_paragraph()
txt(h,"ELENA ROSTOVA\n","Georgia",22,True,False,"111827"); txt(h,"Senior Corporate Counsel  •  New York, NY  •  elena.rostova@lawmail.com  •  (555) 612-8890","Georgia",9.5,False,True,"4B5563"); rule(h,"7F1D1D","16")
rows = [("2021 – PRESENT","Associate General Counsel | Meridian Global","• Structured $650M in commercial SaaS licensing and strategic vendor agreements.\n• Led privacy compliance readiness across US and EU operating entities."),("2017 – 2021","Corporate Associate | Vance & Sterling LLP","• Advised technology boards on M&A governance and Series B–D financings."),("EDUCATION","J.D. — Columbia Law School  |  B.A. Political Economy — UC Berkeley","Admitted to the New York State Bar")]
tbl = d.add_table(len(rows),2); nob(tbl)
for idx, (left, title, desc) in enumerate(rows):
    c0, c1 = tbl.cell(idx,0), tbl.cell(idx,1); c0.width, c1.width = Inches(1.8), Inches(5.8); pad(c0,110,110,40,120); pad(c1,110,110,140,40); box_border(c1,"D1D5DB","6",("left",))
    txt(c0.paragraphs[0],left,"Georgia",8.5,True,False,"7F1D1D"); txt(c1.paragraphs[0],title+"\n","Georgia",10.5,True); txt(c1.paragraphs[0],desc,"Georgia",9)
d.save(os.path.join(OUT,"Resume_Classic_02_Timeline_Legal.docx"))

# 3. Traditional Centered Single-Column
d = new_doc(0.5); h = d.add_paragraph(); h.alignment = WD_ALIGN_PARAGRAPH.CENTER
txt(h,"SAMUEL CARTER\n","Times New Roman",20,True,False,"000000"); txt(h,"Chicago, IL  •  (555) 987-6543  •  sam.carter@devmail.io","Times New Roman",10.5); rule(h,"000000","12")
for sec, body in [("PROFESSIONAL SUMMARY","Principal systems engineer with 11 years building fault-tolerant banking and cloud infrastructure."),("EXPERIENCE","Staff Backend Engineer — DataStream Cloud (2021–Present)\n• Architected multi-region event pipeline processing 45,000 events/sec.\n• Reduced annual cloud compute costs by $420,000."),("EDUCATION","B.S. in Computer Science — Illinois Institute of Technology (GPA: 3.91)")]:
    hp = d.add_paragraph(); hp.paragraph_format.space_before = Pt(11); txt(hp,sec,"Times New Roman",11,True); rule(hp,"6B7280","6"); txt(d.add_paragraph(),body,"Times New Roman",10.5)
d.save(os.path.join(OUT,"Resume_Classic_03_Traditional_Centered.docx"))

# 4. Academic & Research Curriculum Vitae
d = new_doc(0.5); h = d.add_paragraph()
txt(h,"DR. HANNAH BROOKS, PH.D.\n","Georgia",19,True,False,"1E3A8A"); txt(h,"Department of Biostatistics • Harvard T.H. Chan School of Public Health • Boston, MA","Georgia",9.5,False,True,"374151"); rule(h,"1E3A8A","12")
for sec, body in [("ACADEMIC APPOINTMENTS","Associate Professor of Biostatistics — Harvard University (2020–Present)\nAssistant Professor — Johns Hopkins Bloomberg School of Public Health (2016–2020)"),("SELECTED PUBLICATIONS","1. Brooks, H. et al. (2025). Adaptive Phase III Oncology Trial Designs. New England Journal of Medicine.\n2. Brooks, H. & Chen, L. (2023). Bayesian Survival Modeling in Rare Diseases. Biometrika."),("GRANTS & HONORS","NIH R01 Principal Investigator ($2.4M Award, 2022–2027)  •  ASA Fellow")]:
    hp = d.add_paragraph(); hp.paragraph_format.space_before = Pt(10); txt(hp,sec,"Georgia",10,True,False,"1E3A8A"); txt(d.add_paragraph(),body,"Georgia",9.5)
d.save(os.path.join(OUT,"Resume_Classic_04_Academic_CV.docx"))

# 5. Timeless Ivy League Clean Grid
d = new_doc(0.5); h = d.add_paragraph(); h.alignment = WD_ALIGN_PARAGRAPH.CENTER
txt(h,"CLAIRE BENNETT\n","Garamond",22,True,False,"111827"); txt(h,"450 Park Avenue, New York, NY 10022  |  (555) 319-7741  |  cbennett@ivyadvisory.com","Garamond",10.5); rule(h,"111827","8")
for sec, body in [("EDUCATION","Yale University — B.A. in History & Economics, Summa Cum Laude (Phi Beta Kappa)"),("EXPERIENCE","Senior Engagement Manager — McKinsey & Company (2019–Present)\n• Led 12 post-merger integration engagements for Fortune 100 healthcare and retail clients.\n• Identified $85M in recurring procurement synergies across North American supply chains."),("SKILLS & LANGUAGES","Financial Modeling, Corporate Strategy, Fluent French & Conversational Mandarin")]:
    hp = d.add_paragraph(); hp.paragraph_format.space_before = Pt(10); txt(hp,sec,"Garamond",11.5,True); rule(hp,"111827","4"); txt(d.add_paragraph(),body,"Garamond",10.5)
d.save(os.path.join(OUT,"Resume_Classic_05_Ivy_League.docx"))
print("Created 5 Classic Resumes!")
