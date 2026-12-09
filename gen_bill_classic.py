import os
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from layout_engine import get_folder, bg, pad, nob, box_border, rule, txt, new_doc

OUT = get_folder("billing_and_forms")

# Classic 1: Forest Green Ledger Invoice
d = new_doc(0.55); p = d.add_paragraph()
txt(p,"INVOICE #1042\n","Georgia",22,True,False,"065F46"); txt(p,"Summit Strategy Consulting  •  billing@summitconsult.com  •  (555) 412-9900","Georgia",9.5); rule(p,"065F46","14")
d.add_paragraph("Billed To: Harborview Healthcare Group  |  Date: December 9, 2026  |  Terms: Net 15")
t = d.add_table(3,2); t.style = "Table Grid"; t.cell(0,0).width, t.cell(0,1).width = Inches(5.6), Inches(1.8)
bg(t.cell(0,0),"ECFDF5"); bg(t.cell(0,1),"ECFDF5"); txt(t.cell(0,0).paragraphs[0],"Consulting Service","Georgia",10,True,False,"064E3B"); txt(t.cell(0,1).paragraphs[0],"Fee","Georgia",10,True,False,"064E3B")
txt(t.cell(1,0).paragraphs[0],"Q4 Operational Efficiency Audit & Executive Readout","Georgia",10); txt(t.cell(1,1).paragraphs[0],"$4,500.00","Georgia",10)
txt(t.cell(2,0).paragraphs[0],"TOTAL BALANCE DUE","Georgia",10,True); txt(t.cell(2,1).paragraphs[0],"$4,500.00","Georgia",10,True,False,"065F46")
d.save(os.path.join(OUT,"Invoice_Classic_01_Forest_Ledger.docx"))

# Classic 2: Law Firm / Advisory Retainer Statement (Double Rule)
d = new_doc(0.6); h = d.add_paragraph(); h.alignment = WD_ALIGN_PARAGRAPH.CENTER
txt(h,"VANCE & STERLING LLP\n","Times New Roman",18,True,False,"111827"); txt(h,"ATTORNEYS AT LAW  •  STATEMENT OF PROFESSIONAL SERVICES","Times New Roman",9.5); rule(h,"111827","14","double")
d.add_paragraph("Client: Meridian Global Inc.   |   Matter: Corporate Governance Advisory   |   Invoice #: VS-8820")
t = d.add_table(3,2); t.style = "Table Grid"; t.cell(0,0).width, t.cell(0,1).width = Inches(5.5), Inches(1.8)
txt(t.cell(0,0).paragraphs[0],"Legal Services Rendered (November 2026)","Times New Roman",10.5,True); txt(t.cell(0,1).paragraphs[0],"Amount","Times New Roman",10.5,True)
txt(t.cell(1,0).paragraphs[0],"Contract Review, Regulatory Filings & Board Counsel (18.5 hrs)","Times New Roman",10.5); txt(t.cell(1,1).paragraphs[0],"$9,250.00","Times New Roman",10.5)
txt(t.cell(2,0).paragraphs[0],"TOTAL DUE UPON RECEIPT","Times New Roman",10.5,True); txt(t.cell(2,1).paragraphs[0],"$9,250.00","Times New Roman",10.5,True)
d.save(os.path.join(OUT,"Invoice_Classic_02_Legal_Retainer.docx"))

# Classic 3: Traditional Two-Column Remittance Receipt
d = new_doc(0.55); hdr = d.add_table(1,2); nob(hdr); hdr.cell(0,0).width, hdr.cell(0,1).width = Inches(3.7), Inches(3.7)
txt(hdr.cell(0,0).paragraphs[0],"PAYEE:\nSterling Capital Advisory\n1200 Avenue of the Americas, NY","Georgia",9.5)
pr = hdr.cell(0,1).paragraphs[0]; pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT; txt(pr,"RECEIPT #3309\nDATE: December 9, 2026\nSTATUS: PAID IN FULL","Georgia",9.5,True,False,"1E3A8A")
d.add_paragraph(); t = d.add_table(2,2); t.style = "Table Grid"; t.cell(0,0).width, t.cell(0,1).width = Inches(5.6), Inches(1.8)
txt(t.cell(0,0).paragraphs[0],"M&A Valuation & Fairness Opinion Retainer","Georgia",10); txt(t.cell(0,1).paragraphs[0],"$15,000.00","Georgia",10)
txt(t.cell(1,0).paragraphs[0],"AMOUNT RECEIVED (WIRE)","Georgia",10,True); txt(t.cell(1,1).paragraphs[0],"$15,000.00","Georgia",10,True)
d.save(os.path.join(OUT,"Receipt_Classic_03_Advisory_Remittance.docx"))

# Classic 4: Bordered Client Intake & Authorization Form
d = new_doc(0.55); box = d.add_table(1,1); nob(box); c = box.cell(0,0); c.width = Inches(7.4); box_border(c,"1E293B","12"); pad(c,180,180,200,200)
txt(c.paragraphs[0],"CLIENT ONBOARDING & SERVICE AUTHORIZATION FORM\n","Georgia",14,True,False,"111827")
txt(c.paragraphs[0],"Full Legal Name: ___________________________________   Date: ___________________\nCompany / Organization: ____________________________   Phone: __________________\nBilling Email: _____________________________________   Tax ID / EIN: _____________\n\nAuthorization Signature: ____________________________   Title: ____________________","Georgia",10)
d.save(os.path.join(OUT,"Form_Classic_04_Client_Intake.docx"))

# Classic 5: Garamond Editorial Royalty & Licensing Statement
d = new_doc(0.6); h = d.add_paragraph(); txt(h,"ROYALTY & LICENSING STATEMENT\n","Garamond",19,True,False,"7F1D1D"); txt(h,"Alden Press Publishing Group  •  Q4 2026 Distribution Period","Garamond",10.5,False,True); rule(h,"7F1D1D","10")
t = d.add_table(3,3); t.style = "Table Grid"; w = [Inches(4.1), Inches(1.6), Inches(1.6)]
for i, col in enumerate(["Publication Title","Units Sold","Net Royalty"]):
    t.cell(0,i).width = w[i]; txt(t.cell(0,i).paragraphs[0],col,"Garamond",10.5,True)
t.cell(1,0).paragraphs[0].add_run("Modern Systems Architecture (Hardcover & Digital)"); t.cell(1,1).paragraphs[0].add_run("4,820"); t.cell(1,2).paragraphs[0].add_run("$6,748.00")
t.cell(2,1).paragraphs[0].add_run("TOTAL PAYOUT:"); t.cell(2,2).paragraphs[0].add_run("$6,748.00")
d.save(os.path.join(OUT,"Statement_Classic_05_Royalty_Garamond.docx"))
print("Created 5 Classic Invoices & Forms!")
