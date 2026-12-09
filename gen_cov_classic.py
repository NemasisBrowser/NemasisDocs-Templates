import os
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from layout_engine import get_folder, bg, pad, box_border, rule, txt, new_doc

OUT = get_folder("cover_pages")

# Classic 1: Bordered Ivory Monograph Frame
d = new_doc(0.5); box = d.add_table(1,1); box.alignment = WD_TABLE_ALIGNMENT.CENTER
c = box.cell(0,0); c.width = Inches(6.4); bg(c,"FAFAF9"); box_border(c,"1E293B","16"); pad(c,1800,1800,450,450)
cp = c.paragraphs[0]; cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
txt(cp,"RESEARCH & ADVISORY MONOGRAPH\n\n\n","Georgia",10.5,True,False,"64748B")
txt(cp,"NORTH AMERICAN\nMARKET EXPANSION\nFEASIBILITY STUDY\n\n","Georgia",24,True,False,"111827")
txt(cp,"Competitive Landscape & Entry Strategy\n\n\n\n\n","Georgia",11,False,True,"4B5563")
txt(cp,"Submitted to the Executive Steering Committee  •  Winter 2026","Georgia",10,True,False,"1E293B")
d.save(os.path.join(OUT,"CoverPage_Classic_01_Framed_Monograph.docx"))

# Classic 2: Double-Rule Executive Serif
d = new_doc(0.6); p = d.add_paragraph(); p.paragraph_format.space_before = Pt(80)
txt(p,"STERLING CAPITAL PARTNERS\n","Georgia",11,True,False,"7F1D1D"); rule(p,"111827","18","double")
p2 = d.add_paragraph(); p2.paragraph_format.space_before = Pt(36)
txt(p2,"ANNUAL SHAREHOLDER\nREVIEW & OUTLOOK\n\n","Georgia",28,True,False,"111827")
txt(p2,"Audited Financial Statements & Portfolio Performance","Georgia",13,False,True,"374151")
p3 = d.add_paragraph(); p3.paragraph_format.space_before = Pt(200); rule(p3,"9CA3AF","8")
txt(p3,"New York  •  London  •  Singapore   |   Fiscal Year 2026","Georgia",9.5,True,False,"4B5563")
d.save(os.path.join(OUT,"CoverPage_Classic_02_DoubleRule_Executive.docx"))

# Classic 3: University / Academic Thesis Title Page
d = new_doc(0.65); p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_before = Pt(60)
txt(p,"DEPARTMENT OF COMPUTER SCIENCE & ENGINEERING\n\n\n\n","Times New Roman",12,True,False,"1E3A8A")
txt(p,"Distributed Consensus Algorithms in\nLow-Latency Edge Networks\n\n\n","Times New Roman",22,True,False,"000000")
txt(p,"A Dissertation Submitted in Partial Fulfillment of the Requirements\nfor the Degree of Doctor of Philosophy\n\n\n\n\n","Times New Roman",11.5,False,True,"374151")
txt(p,"By Samuel Carter\nDecember 2026","Times New Roman",12,True,False,"000000")
d.save(os.path.join(OUT,"CoverPage_Classic_03_Academic_Thesis.docx"))

# Classic 4: Forest Green Heritage Institutional Report
d = new_doc(0.55); p = d.add_paragraph(); p.paragraph_format.space_before = Pt(70)
txt(p,"ENVIRONMENTAL & SUSTAINABILITY AUDIT\n","Garamond",12,True,False,"065F46"); rule(p,"065F46","14")
p2 = d.add_paragraph(); p2.paragraph_format.space_before = Pt(30)
txt(p2,"2026 Carbon Neutrality &\nSupply Chain Stewardship Report\n\n","Garamond",28,True,False,"064E3B")
txt(p2,"Prepared for the Board of Directors & External Auditors\n\n\n\n\n\n","Garamond",12.5,False,True,"374151")
txt(p2,"Vanguard Energy & Resources Group  •  December 2026","Garamond",11,True,False,"065F46")
d.save(os.path.join(OUT,"CoverPage_Classic_04_Forest_Heritage.docx"))

# Classic 5: Formal Legal & Regulatory Binder Cover
d = new_doc(0.6); box = d.add_table(1,1); box.alignment = WD_TABLE_ALIGNMENT.CENTER
c = box.cell(0,0); c.width = Inches(6.2); box_border(c,"000000","12",("top","bottom")); pad(c,600,600,200,200)
cp = c.paragraphs[0]; cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
txt(cp,"CONFIDENTIAL LEGAL MEMORANDUM\n\n","Times New Roman",12,True,False,"000000")
txt(cp,"REGULATORY COMPLIANCE &\nMERGER CLEARANCE BRIEFING\n\n","Times New Roman",20,True,False,"000000")
txt(cp,"Prepared by Vance & Sterling LLP  •  New York, NY","Times New Roman",11,False,True,"1F2937")
d.save(os.path.join(OUT,"CoverPage_Classic_05_Legal_Binder.docx"))
print("Created 5 Classic Cover Pages!")
