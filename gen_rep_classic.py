import os
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from layout_engine import get_folder, bg, pad, nob, box_border, rule, txt, new_doc

OUT = get_folder("reports_and_proposals")

# Classic 1: Double-Rule Executive Advisory Proposal
d = new_doc(0.55); h = d.add_paragraph(); txt(h,"STERLING CAPITAL ADVISORY\n","Georgia",11,True,False,"7F1D1D"); txt(h,"STRATEGIC M&A ADVISORY PROPOSAL","Georgia",20,True,False,"111827"); rule(h,"111827","16","double")
for sec, body in [("1. ENGAGEMENT MANDATE","Sterling Capital proposes to act as exclusive financial advisor to Meridian Holdings in connection with its planned acquisition of CloudScale Systems."),("2. WORKSTREAMS & TIMELINE","• Weeks 1–3: Quality of Earnings & Synergy Valuation\n• Weeks 4–6: Definitive Agreement Structuring & Board Fairness Opinion"),("3. FEE STRUCTURE","Monthly Advisory Retainer: $25,000  |  Success Fee: 1.25% of Transaction Value")]:
    hp = d.add_paragraph(); hp.paragraph_format.space_before = Pt(11); txt(hp,sec,"Georgia",10.5,True); txt(d.add_paragraph(),body,"Georgia",9.5)
d.save(os.path.join(OUT,"Proposal_Classic_01_Executive_DoubleRule.docx"))

# Classic 2: Bordered Research Grant Proposal
d = new_doc(0.55); box = d.add_table(1,1); nob(box); c = box.cell(0,0); c.width = Inches(7.4); bg(c,"FAFAF9"); box_border(c,"1E3A8A","12"); pad(c,180,180,200,200)
txt(c.paragraphs[0],"SCIENTIFIC RESEARCH GRANT PROPOSAL\n","Georgia",15,True,False,"1E3A8A"); txt(c.paragraphs[0],"Principal Investigator: Dr. Hannah Brooks, Ph.D.  •  Requested Award: $850,000 (3 Years)","Georgia",9.5,False,True)
p = d.add_paragraph(); p.paragraph_format.space_before = Pt(12); txt(p,"SPECIFIC AIMS\n","Georgia",10.5,True,False,"1E3A8A"); txt(p,"Aim 1: Validate adaptive Bayesian biomarkers across 600 oncology trial participants.\nAim 2: Publish open-source statistical software for multi-center clinical endpoints.","Georgia",9.5)
d.save(os.path.join(OUT,"Proposal_Classic_02_Academic_Grant.docx"))

# Classic 3: Forest Green Annual Audit & Financial Report
d = new_doc(0.55); h = d.add_paragraph(); txt(h,"ANNUAL FINANCIAL & STEWARDSHIP REPORT\n","Garamond",20,True,False,"064E3B"); txt(h,"Vanguard Energy & Resources Group  •  Fiscal Year 2026","Garamond",10.5,False,True,"065F46"); rule(h,"065F46","12")
t = d.add_table(3,3); t.style = "Table Grid"; w = [Inches(3.8), Inches(1.8), Inches(1.8)]
for i, col in enumerate(["Financial Metric","FY 2025","FY 2026"]):
    t.cell(0,i).width = w[i]; bg(t.cell(0,i),"ECFDF5"); txt(t.cell(0,i).paragraphs[0],col,"Garamond",10,True,False,"064E3B")
t.cell(1,0).paragraphs[0].add_run("Consolidated Revenue"); t.cell(1,1).paragraphs[0].add_run("$142.0M"); t.cell(1,2).paragraphs[0].add_run("$168.4M")
t.cell(2,0).paragraphs[0].add_run("Operating EBITDA"); t.cell(2,1).paragraphs[0].add_run("$31.5M"); t.cell(2,2).paragraphs[0].add_run("$41.2M")
d.save(os.path.join(OUT,"Report_Classic_03_Forest_Financial.docx"))

# Classic 4: Formal Legal Due Diligence Report
d = new_doc(0.6); h = d.add_paragraph(); h.alignment = WD_ALIGN_PARAGRAPH.CENTER
txt(h,"CONFIDENTIAL DUE DILIGENCE REPORT\n","Times New Roman",16,True,False,"000000"); txt(h,"Prepared by Vance & Sterling LLP  •  December 9, 2026","Times New Roman",10,False,True); rule(h,"000000","12")
b = d.add_paragraph(); b.paragraph_format.space_before = Pt(14)
txt(b,"I. CORPORATE ORGANIZATION & GOOD STANDING\nTarget entity is duly incorporated under the laws of the State of Delaware and in good standing.\n\nII. INTELLECTUAL PROPERTY & LICENSING\nAll 14 core patents and open-source software dependencies have been audited with zero material encumbrances.","Times New Roman",10.5)
d.save(os.path.join(OUT,"Report_Classic_04_Legal_Diligence.docx"))

# Classic 5: Timeless Consulting Engagement Scope of Work (SOW)
d = new_doc(0.55); h = d.add_paragraph(); txt(h,"STATEMENT OF WORK (SOW) #2026-19\n","Georgia",18,True,False,"111827"); txt(h,"Client: Harborview Healthcare  •  Consultant: Summit Strategy Group","Georgia",9.5); rule(h,"6B7280","10")
b = d.add_paragraph(); b.paragraph_format.space_before = Pt(12)
txt(b,"1. SERVICES PERFORMED\nConsultant will conduct a 4-week operational workflow assessment across 3 outpatient clinics.\n\n2. ACCEPTANCE & SIGN-OFF\nClient Signature: _______________________     Date: _______________","Georgia",10)
d.save(os.path.join(OUT,"Proposal_Classic_05_Consulting_SOW.docx"))
print("Created 5 Classic Reports & Proposals!")
