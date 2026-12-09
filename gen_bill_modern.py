import os
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from layout_engine import get_folder, bg, pad, nob, rule, txt, new_doc

OUT = get_folder("billing_and_forms")

# Modern 1: Dark Navy Header + Zebra-Striped Rate Table
d = new_doc(0.45); top = d.add_table(1,2); nob(top); c1, c2 = top.cell(0,0), top.cell(0,1); c1.width, c2.width = Inches(4.5), Inches(3.1)
bg(c1,"0F172A"); bg(c2,"0F172A"); pad(c1,200,200,200,200); pad(c2,200,200,200,200)
txt(c1.paragraphs[0],"INVOICE\n","Segoe UI",20,True,False,"38BDF8"); txt(c1.paragraphs[0],"Studio North Creative LLC • Austin, TX","Segoe UI",9,False,False,"E2E8F0")
p2 = c2.paragraphs[0]; p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT; txt(p2,"INV-2026-084\nIssued: Dec 9, 2026\nDue: Jan 8, 2027","Segoe UI",9,False,False,"F8FAFC")
d.add_paragraph("BILL TO: Acme Enterprise Corp  |  500 Commerce Blvd, Dallas, TX")
it = d.add_table(4,4); it.style = "Table Grid"; w = [Inches(3.8), Inches(1.0), Inches(1.4), Inches(1.4)]
for i, h in enumerate(["Description","Hours","Rate","Amount"]):
    cell = it.cell(0,i); cell.width = w[i]; bg(cell,"1E293B"); pad(cell,90,90,90,90); txt(cell.paragraphs[0],h,"Segoe UI",9,True,False,"FFFFFF")
for r_i, row in enumerate([("UX/UI System Architecture","24","$150.00","$3,600.00"),("Frontend Accessibility Audit","12","$125.00","$1,500.00"),("","","TOTAL DUE:","$5,100.00")], start=1):
    for c_i, val in enumerate(row):
        cell = it.cell(r_i,c_i); cell.width = w[c_i]; pad(cell,80,80,90,90)
        if r_i == 3: bg(cell,"EFF6FF")
        txt(cell.paragraphs[0],val,"Segoe UI",9,r_i==3)
d.save(os.path.join(OUT,"Invoice_Modern_01_Navy_Zebra.docx"))

# Modern 2: Teal Left Accent Bar + Clean SaaS Billing Statement
d = new_doc(0.45); t = d.add_table(1,2); nob(t); bar, cnt = t.cell(0,0), t.cell(0,1); bar.width, cnt.width = Inches(0.25), Inches(7.35)
bg(bar,"0F766E"); pad(cnt,120,120,200,120)
txt(cnt.paragraphs[0],"STATEMENT OF ACCOUNT // #4092\n","Arial",18,True,False,"0F766E"); txt(cnt.paragraphs[0],"CloudWave Systems Inc.  •  billing@cloudwave.io  •  Net 15 Terms\n\n","Arial",9.5,False,False,"475569")
tbl = cnt.add_table(3,2); tbl.style = "Table Grid"; tbl.cell(0,0).width, tbl.cell(0,1).width = Inches(5.2), Inches(1.8)
bg(tbl.cell(0,0),"F0FDFA"); bg(tbl.cell(0,1),"F0FDFA"); txt(tbl.cell(0,0).paragraphs[0],"Subscription / Service","Arial",9.5,True); txt(tbl.cell(0,1).paragraphs[0],"Total","Arial",9.5,True)
txt(tbl.cell(1,0).paragraphs[0],"Enterprise Cloud Cluster (Annual License)","Arial",9.5); txt(tbl.cell(1,1).paragraphs[0],"$12,000.00","Arial",9.5)
txt(tbl.cell(2,0).paragraphs[0],"AMOUNT DUE","Arial",10,True); txt(tbl.cell(2,1).paragraphs[0],"$12,000.00","Arial",10,True,False,"0F766E")
d.save(os.path.join(OUT,"Invoice_Modern_02_Teal_Statement.docx"))

# Modern 3: Indigo KPI Total Callout + Split Cards
d = new_doc(0.45); top = d.add_table(1,2); nob(top); c0, c1 = top.cell(0,0), top.cell(0,1); c0.width, c1.width = Inches(4.8), Inches(2.8)
bg(c0,"EEF2FF"); bg(c1,"312E81"); pad(c0,160,160,180,180); pad(c1,160,160,180,180)
txt(c0.paragraphs[0],"INVOICE #7721\n","Segoe UI",16,True,False,"312E81"); txt(c0.paragraphs[0],"From: GrowthLoop Agency\nTo: Meridian Retail Group","Segoe UI",9.5)
p2 = c1.paragraphs[0]; p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT; txt(p2,"BALANCE DUE\n","Segoe UI",9,True,False,"C7D2FE"); txt(p2,"$8,450.00","Segoe UI",20,True,False,"FFFFFF")
d.add_paragraph(); g = d.add_table(2,2); g.style = "Table Grid"; g.cell(0,0).width, g.cell(0,1).width = Inches(5.8), Inches(1.8)
txt(g.cell(0,0).paragraphs[0],"Q4 Omnichannel Performance Campaign & Analytics","Segoe UI",10); txt(g.cell(0,1).paragraphs[0],"$8,450.00","Segoe UI",10)
txt(g.cell(1,0).paragraphs[0],"Payment Method: ACH Wire Transfer (Due Dec 24, 2026)","Segoe UI",9,True); txt(g.cell(1,1).paragraphs[0],"PAID: $0.00","Segoe UI",9,True)
d.save(os.path.join(OUT,"Invoice_Modern_03_Indigo_Callout.docx"))

# Modern 4: Swiss Black & White Minimalist Expense Claim Form
d = new_doc(0.45); h = d.add_paragraph(); txt(h,"EXPENSE REIMBURSEMENT FORM // EXP-2026","Arial",18,True,False,"000000"); rule(h,"000000","20")
d.add_paragraph("Employee: Samuel Carter   |   Department: Platform Engineering   |   Manager Approval: _______________")
t = d.add_table(4,4); t.style = "Table Grid"; w = [Inches(1.4), Inches(3.4), Inches(1.4), Inches(1.4)]
for i, col in enumerate(["Date","Expense Description","Category","Amount"]):
    c = t.cell(0,i); c.width = w[i]; bg(c,"18181B"); txt(c.paragraphs[0],col,"Arial",9,True,False,"FFFFFF")
for r_i, r_d in enumerate([("12/02/2026","AWS re:Invent Flight & Lodging","Travel","$1,140.00"),("12/04/2026","Client Architecture Dinner","Meals","$185.00"),("","","TOTAL CLAIM:","$1,325.00")], start=1):
    for c_i, v in enumerate(r_d): t.cell(r_i,c_i).width = w[c_i]; txt(t.cell(r_i,c_i).paragraphs[0],v,"Arial",9,r_i==3)
d.save(os.path.join(OUT,"Form_Modern_04_Swiss_Expense.docx"))

# Modern 5: Charcoal & Rose Purchase Order Form
d = new_doc(0.45); bn = d.add_table(1,1); nob(bn); c = bn.cell(0,0); c.width = Inches(7.6); bg(c,"18181B"); pad(c,160,160,200,200)
txt(c.paragraphs[0],"PURCHASE ORDER  #PO-9941\n","Segoe UI",17,True,False,"F43F5E"); txt(c.paragraphs[0],"Vendor: VoltDrive Hardware Supply  •  Ship To: Detroit R&D Lab  •  Date: Dec 9, 2026","Segoe UI",9,False,False,"E4E4E7")
d.add_paragraph(); pt = d.add_table(3,3); pt.style = "Table Grid"; w = [Inches(4.6), Inches(1.2), Inches(1.8)]
for i, col in enumerate(["Item / Part Number","Qty","Line Total"]):
    cell = pt.cell(0,i); cell.width = w[i]; bg(cell,"FFF1F2"); txt(cell.paragraphs[0],col,"Segoe UI",9.5,True,False,"9F1239")
pt.cell(1,0).paragraphs[0].add_run("CAN-Bus Telemetry Logger Module (Rev C)"); pt.cell(1,1).paragraphs[0].add_run("10"); pt.cell(1,2).paragraphs[0].add_run("$4,200.00")
pt.cell(2,1).paragraphs[0].add_run("PO TOTAL:"); pt.cell(2,2).paragraphs[0].add_run("$4,200.00")
d.save(os.path.join(OUT,"Form_Modern_05_Charcoal_PO.docx"))
print("Created 5 Modern Invoices & Forms!")
