import os
from docx.shared import Inches, Pt
from layout_engine import get_folder, bg, pad, nob, box_border, rule, txt, new_doc

OUT = get_folder("reports_and_proposals")

# Modern 1: Blue Executive Callout Box Proposal
d = new_doc(0.45); h = d.add_paragraph(); txt(h,"PROJECT PROPOSAL: ENTERPRISE PORTAL REDESIGN\n","Segoe UI",18,True,False,"1E3A8A"); txt(h,"Prepared for NorthStar Financial  •  December 9, 2026","Segoe UI",9.5,False,False,"64748B")
box = d.add_table(1,1); nob(box); c = box.cell(0,0); c.width = Inches(7.6); bg(c,"EFF6FF"); box_border(c,"2563EB","16",("left",)); pad(c,160,160,200,200)
txt(c.paragraphs[0],"EXECUTIVE SUMMARY\n","Segoe UI",10.5,True,False,"1E3A8A"); txt(c.paragraphs[0],"A 6-week digital transformation initiative to modernize NorthStar's client portal, streamline onboarding, and improve page load speed by 45%.","Segoe UI",9.5)
p2 = d.add_paragraph(); p2.paragraph_format.space_before = Pt(12); txt(p2,"SCOPE & INVESTMENT\n","Segoe UI",11,True); txt(p2,"• Discovery & UX Architecture\n• Responsive Frontend & WCAG AA Compliance\n• Total Fixed Investment: $18,500","Segoe UI",9.5)
d.save(os.path.join(OUT,"Proposal_Modern_01_Blue_Callout.docx"))

# Modern 2: Teal Phased Milestone & Pricing Table
d = new_doc(0.45); t = d.add_paragraph(); txt(t,"TECHNICAL IMPLEMENTATION PROPOSAL\n","Arial",18,True,False,"0F766E"); rule(t,"0F766E","14")
d.add_paragraph("Objective: Deploy real-time warehouse inventory tracking across 4 regional hubs.")
g = d.add_table(4,4); g.style = "Table Grid"; w = [Inches(1.2), Inches(3.6), Inches(1.4), Inches(1.4)]
for i, col in enumerate(["Phase","Deliverable","Duration","Cost"]):
    cell = g.cell(0,i); cell.width = w[i]; bg(cell,"0F766E"); pad(cell,90,90,90,90); txt(cell.paragraphs[0],col,"Arial",9,True,False,"FFFFFF")
for r_i, row in enumerate([("Phase 1","Database Schema & REST API","2 Weeks","$4,500"),("Phase 2","Mobile Barcode App & Sync","3 Weeks","$7,500"),("Phase 3","Load Testing & Rollout","1 Week","$3,000")], start=1):
    for c_i, val in enumerate(row): cell = g.cell(r_i,c_i); cell.width = w[c_i]; pad(cell,80,80,90,90); txt(cell.paragraphs[0],val,"Arial",9)
d.save(os.path.join(OUT,"Proposal_Modern_02_Teal_Milestones.docx"))

# Modern 3: Dark Navy Left Snapshot Sidebar Proposal
d = new_doc(0.4); t = d.add_table(1,2); nob(t); l, r = t.cell(0,0), t.cell(0,1); l.width, r.width = Inches(2.2), Inches(5.5)
bg(l,"0F172A"); pad(l,220,220,160,160); pad(r,220,220,220,120)
txt(l.paragraphs[0],"PROPOSAL\nSNAPSHOT\n\n","Segoe UI",13,True,False,"38BDF8"); txt(l.paragraphs[0],"CLIENT:\nApex Retail Group\n\nTIMELINE:\n8 Weeks\n\nBUDGET:\n$24,000","Segoe UI",9.5,False,False,"E2E8F0")
txt(r.paragraphs[0],"OMNICHANNEL BRAND REFRESH\n\n","Segoe UI",16,True,False,"0F172A"); txt(r.paragraphs[0],"We will unify Apex Retail's visual identity across web, packaging, and retail displays.\n\nDELIVERABLES:\n• Brand Style Guide\n• E-Commerce Storefront Redesign\n• 90-Day Launch Playbook","Segoe UI",10)
d.save(os.path.join(OUT,"Proposal_Modern_03_Navy_Sidebar.docx"))

# Modern 4: Indigo 3-Column KPI Quarterly Performance Report
d = new_doc(0.45); bn = d.add_table(1,1); nob(bn); c = bn.cell(0,0); c.width = Inches(7.6); bg(c,"312E81"); pad(c,180,180,200,200)
txt(c.paragraphs[0],"Q4 2026 GROWTH & REVENUE REPORT\n","Segoe UI",18,True,False,"FFFFFF"); txt(c.paragraphs[0],"Prepared by Product & Growth Analytics  •  December 2026","Segoe UI",9.5,False,False,"C7D2FE")
d.add_paragraph(); kpi = d.add_table(1,3); nob(kpi)
for i, (m, lbl) in enumerate([("+42%","YoY ARR Growth"),("96.4%","Net Retention"),("$1.8M","Q4 Net New ARR")]):
    kc = kpi.cell(0,i); kc.width = Inches(2.53); bg(kc,"EEF2FF"); pad(kc,120,120,100,100); txt(kc.paragraphs[0],m+"\n","Segoe UI",16,True,False,"312E81"); txt(kc.paragraphs[0],lbl,"Segoe UI",9)
p = d.add_paragraph(); p.paragraph_format.space_before = Pt(12); txt(p,"KEY HIGHLIGHTS\n","Segoe UI",10.5,True,False,"312E81"); txt(p,"Enterprise expansion accounts drove 68% of Q4 net-new bookings following the release of automated SSO and audit logging.","Segoe UI",9.5)
d.save(os.path.join(OUT,"Report_Modern_04_Indigo_KPI.docx"))

# Modern 5: Swiss Black & Amber Engineering Incident Postmortem Report
d = new_doc(0.45); h = d.add_paragraph(); txt(h,"INCIDENT POSTMORTEM // SEV-2 #418\n","Arial",18,True,False,"000000"); txt(h,"Date: Dec 9, 2026  •  Duration: 22 Minutes  •  Status: Resolved","Arial",9,True,False,"D97706"); rule(h,"000000","18")
for sec, body in [("ROOT CAUSE","An unindexed database query triggered connection pool saturation during peak EU traffic."),("REMEDIATION & ACTION ITEMS","• Added composite index and rolled out query timeout circuit breakers.\n• Scheduled automated load-testing gate in CI/CD pipeline.")]:
    hp = d.add_paragraph(); hp.paragraph_format.space_before = Pt(10); txt(hp,sec,"Arial",10,True); txt(d.add_paragraph(),body,"Arial",9.5)
d.save(os.path.join(OUT,"Report_Modern_05_Swiss_Postmortem.docx"))
print("Created 5 Modern Reports & Proposals!")
