import os
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

OUT = os.path.join(os.getcwd(), 'templates')
def bg(c, h): c._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{h}"/>'))
def pad(c, t=100, b=100, l=150, r=150):
    tcPr = c._tc.get_or_add_tcPr(); m = OxmlElement('w:tcMar')
    for k, v in [('top',t),('bottom',b),('left',l),('right',r)]:
        n = OxmlElement(f'w:{k}'); n.set(qn('w:w'), str(v)); n.set(qn('w:type'), 'dxa'); m.append(n)
    tcPr.append(m)
def nob(t): t._tbl.tblPr.append(parse_xml(f'<w:tblBorders {nsdecls("w")}><w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/></w:tblBorders>'))
def line(p, c='2B547E', s='12'): p._p.get_or_add_pPr().append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="{s}" w:space="4" w:color="{c}"/></w:pBdr>'))
def photo(box, b='E2E8F0', fg='475569'):
    t = box.add_table(1,1); t.alignment = WD_TABLE_ALIGNMENT.CENTER; c = t.cell(0,0); c.width = Inches(1.4); bg(c,b); pad(c,450,450,100,100)
    p = c.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run('[ INSERT PHOTO ]'); r.font.size, r.font.bold, r.font.color.rgb = Pt(9), True, RGBColor.from_string(fg)
def txt(p, s, fn='Calibri', sz=10.5, b=False, it=False, col='1E293B'):
    r = p.add_run(s); r.font.name, r.font.size, r.bold, r.italic, r.font.color.rgb = fn, Pt(sz), b, it, RGBColor.from_string(col)

def resumes(f):
    d = Document()
    for s in d.sections: s.top_margin = s.bottom_margin = s.left_margin = s.right_margin = Inches(0.4)
    t = d.add_table(1,2); nob(t); l, r = t.cell(0,0), t.cell(0,1); l.width, r.width = Inches(2.4), Inches(5.3)
    bg(l,'1E293B'); pad(l,250,250,200,200); pad(r,250,250,250,200); photo(l,'334155','F8FAFC')
    p = l.add_paragraph(); p.paragraph_format.space_before = Pt(14); txt(p,'CONTACT\n','Segoe UI',10,True,False,'38BDF8')
    txt(p,'email@example.com\n(555) 234-5678\nCity, State\n\n','Segoe UI',9,False,False,'E2E8F0')
    txt(p,'SKILLS\n','Segoe UI',10,True,False,'38BDF8'); txt(p,'• Project Management\n• Strategic Planning\n• Team Leadership','Segoe UI',9,False,False,'E2E8F0')
    txt(r.paragraphs[0],'JORDAN TAYLOR\n','Segoe UI',22,True,False,'0F172A'); txt(r.paragraphs[0],'SENIOR OPERATIONS MANAGER','Segoe UI',11,True,False,'0284C7')
    for h, b in [('SUMMARY','Operations leader with 8+ years scaling teams.'),('EXPERIENCE','Operations Lead | Acme Corp (2021–Present)\n• Reduced bottlenecks by 32%.'),('EDUCATION','B.S. Business Administration')]:
        hp = r.add_paragraph(); hp.paragraph_format.space_before = Pt(12); txt(hp,h,'Segoe UI',11,True); line(hp,'CBD5E1','6'); txt(r.add_paragraph(),b,'Segoe UI',10)
    d.save(os.path.join(f,'Resume_Sidebar_Photo.docx'))

    d = Document(); t = d.add_table(1,2); nob(t); c1, c2 = t.cell(0,0), t.cell(0,1); c1.width, c2.width = Inches(4.0), Inches(2.5)
    txt(c1.paragraphs[0],'ALEXANDER REED\n','Georgia',20,True,False,'111827'); txt(c1.paragraphs[0],'Financial Analyst & Strategist','Georgia',11,False,True,'4B5563')
    p2 = c2.paragraphs[0]; p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT; txt(p2,'New York, NY\nalex.reed@example.com\n(555) 890-1234','Georgia',9.5)
    line(d.add_paragraph(),'111827','16')
    for h, b in [('PROFILE','Financial analyst specializing in forecasting and M&A.'),('EXPERIENCE','Senior Analyst — Sterling Capital (2020–Present)\n• Built 5-year revenue models.'),('EDUCATION','M.B.A. Finance | CFA')]:
        hp = d.add_paragraph(); hp.paragraph_format.space_before = Pt(10); txt(hp,h,'Georgia',11,True); txt(d.add_paragraph(),b,'Georgia',10)
    d.save(os.path.join(f,'Resume_Executive_TopRight.docx'))

    d = Document(); bn = d.add_table(1,2); nob(bn); bl, br = bn.cell(0,0), bn.cell(0,1); bl.width, br.width = Inches(1.8), Inches(4.7)
    bg(bl,'F1F5F9'); bg(br,'F1F5F9'); pad(bl,150,150,150,100); pad(br,150,150,100,150); photo(bl,'CBD5E1','1E293B')
    txt(br.paragraphs[0],'MAYA LIN\n','Arial',20,True,False,'0F766E'); txt(br.paragraphs[0],'UX / Product Designer\n','Arial',11,True); txt(br.paragraphs[0],'maya.lin@example.com | (555) 345-6789','Arial',9)
    d.add_paragraph(); cols = d.add_table(1,2); nob(cols); c1, c2 = cols.cell(0,0), cols.cell(0,1); c1.width, c2.width = Inches(4.2), Inches(2.3)
    txt(c1.paragraphs[0],'WORK HISTORY\n','Arial',11,True,False,'0F766E'); txt(c1.paragraphs[0],'Lead Designer — CloudWave (2022–Present)\nLifted user activation by 24%.','Arial',9.5)
    txt(c2.paragraphs[0],'SKILLS\n• Figma\n• Design Systems\n\nEDUCATION\nB.F.A. Interaction Design','Arial',9.5)
    d.save(os.path.join(f,'Resume_Banner_Photo_TwoCol.docx'))

    d = Document(); h = d.add_paragraph(); h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    txt(h,'SAMUEL CARTER\n','Calibri',18,True); txt(h,'Chicago, IL • (555) 987-6543 • sam.carter@example.com','Calibri',10); line(h,'9CA3AF','8')
    for s, b in [('SUMMARY','Backend engineer focused on distributed cloud APIs.'),('EXPERIENCE','Backend Engineer — DataStream (2021–Present)\n• Built pipelines processing 15k req/sec.'),('EDUCATION','B.S. Computer Science')]:
        hp = d.add_paragraph(); hp.paragraph_format.space_before = Pt(10); txt(hp,s,'Calibri',11,True); txt(d.add_paragraph(),b,'Calibri',10)
    d.save(os.path.join(f,'Resume_Classic_Centered.docx'))
def covers(f):
    d = Document(); t = d.add_table(1,2); nob(t); bar, cnt = t.cell(0,0), t.cell(0,1); bar.width, cnt.width = Inches(0.6), Inches(5.9)
    bg(bar,'1D4ED8'); pad(cnt,1800,1200,400,200); p = cnt.paragraphs[0]
    txt(p,'ANNUAL STRATEGY\n& OPERATIONS REPORT\n\n','Segoe UI',28,True); txt(p,'Fiscal Year Review & Roadmap\n\n\n\n\n','Segoe UI',13); txt(p,'Prepared By: Strategy Team | Dec 2026','Segoe UI',10.5,True)
    d.save(os.path.join(f,'CoverPage_Vertical_Accent.docx'))

    d = Document(); bn = d.add_table(1,1); nob(bn); c = bn.cell(0,0); c.width = Inches(6.5); bg(c,'0F172A'); pad(c,1200,1200,500,500)
    bp = c.paragraphs[0]; txt(bp,'PROJECT DELIVERABLE\n','Arial',11,True,False,'38BDF8'); txt(bp,'SYSTEM ARCHITECTURE\n& SECURITY SPEC\n','Arial',26,True,False,'FFFFFF'); txt(bp,'Version 2.0 | Enterprise','Arial',12,False,False,'CBD5E1')
    m = d.add_paragraph(); m.paragraph_format.space_before = Pt(180); txt(m,'CLIENT: Global Tech Partners\nAUTHOR: Lead Architect\nDATE: December 2026','Arial',10.5,True)
    d.save(os.path.join(f,'CoverPage_Dark_Banner.docx'))

    d = Document(); box = d.add_table(1,1); box.alignment = WD_TABLE_ALIGNMENT.CENTER; c = box.cell(0,0); c.width = Inches(6.0); bg(c,'F8FAFC'); pad(c,1600,1600,400,400)
    cp = c.paragraphs[0]; cp.alignment = WD_ALIGN_PARAGRAPH.CENTER; txt(cp,'RESEARCH & ANALYSIS\n\n','Georgia',11,True); txt(cp,'MARKET EXPANSION\nFEASIBILITY STUDY\n\n','Georgia',24,True); txt(cp,'Prepared for the Executive Board • 2026','Georgia',10)
    d.save(os.path.join(f,'CoverPage_Formal_Centered.docx'))

def letters(f):
    d = Document(); t = d.add_table(1,2); nob(t); l, r = t.cell(0,0), t.cell(0,1); l.width, r.width = Inches(2.1), Inches(4.4)
    bg(l,'F1F5F9'); pad(l,200,200,150,150); pad(r,200,200,200,100)
    txt(l.paragraphs[0],'JORDAN TAYLOR\nOperations Manager\n\n(555) 234-5678\nemail@example.com','Segoe UI',9.5,True)
    txt(r.paragraphs[0],'December 9, 2026\n\nDear Hiring Manager,\n\nI am writing to apply for the Operations Manager role.\n\nSincerely,\nJordan Taylor','Segoe UI',10)
    d.save(os.path.join(f,'CoverLetter_Left_Sidebar.docx'))

    d = Document(); bn = d.add_table(1,1); nob(bn); c = bn.cell(0,0); c.width = Inches(6.5); bg(c,'1E3A8A'); pad(c,200,200,250,250)
    txt(c.paragraphs[0],'ALEXANDER REED\n','Calibri',18,True,False,'FFFFFF'); txt(c.paragraphs[0],'alex.reed@example.com | (555) 890-1234','Calibri',9.5,False,False,'DBEAFE')
    b = d.add_paragraph(); b.paragraph_format.space_before = Pt(18); txt(b,'December 9, 2026\n\nDear Director of Finance,\n\nPlease accept this letter as my application for Senior Financial Analyst.\n\nSincerely,\nAlexander Reed','Calibri',10.5)
    d.save(os.path.join(f,'CoverLetter_Top_Banner.docx'))

    d = Document(); p = d.add_paragraph(); txt(p,'Samuel Carter • Chicago, IL • sam.carter@example.com\n','Georgia',10.5,True); line(p,'111827','8')
    b = d.add_paragraph(); b.paragraph_format.space_before = Pt(14); txt(b,'December 9, 2026\n\nDear Hiring Team,\n\nI am excited to apply for the Senior Backend Engineer position.\n\nBest regards,\nSamuel Carter','Georgia',10.5)
    d.save(os.path.join(f,'CoverLetter_Classic_Traditional.docx'))
def invoices(f):
    d = Document(); top = d.add_table(1,2); nob(top); c1, c2 = top.cell(0,0), top.cell(0,1); c1.width, c2.width = Inches(4.0), Inches(2.5)
    bg(c1,'0F172A'); bg(c2,'0F172A'); pad(c1,200,200,200,200); pad(c2,200,200,200,200); txt(c1.paragraphs[0],'INVOICE\nStudio North LLC','Arial',16,True,False,'FFFFFF')
    p2 = c2.paragraphs[0]; p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT; txt(p2,'Invoice #: INV-2026-084\nDate: Dec 9, 2026','Arial',9.5,False,False,'E2E8F0')
    d.add_paragraph('BILL TO: Acme Client Corp')
    it = d.add_table(3,3); it.style = 'Table Grid'
    for i, h in enumerate(['Description','Qty','Total']): bg(it.cell(0,i),'E2E8F0'); txt(it.cell(0,i).paragraphs[0],h,'Arial',9.5,True)
    it.cell(1,0).paragraphs[0].add_run('UI Design'); it.cell(1,1).paragraphs[0].add_run('1'); it.cell(1,2).paragraphs[0].add_run('$2,400.00')
    it.cell(2,1).paragraphs[0].add_run('TOTAL DUE:'); it.cell(2,2).paragraphs[0].add_run('$2,400.00')
    d.save(os.path.join(f,'Invoice_Dark_Header.docx'))

    d = Document(); p = d.add_paragraph(); txt(p,'INVOICE #1042\n','Calibri',22,True,False,'047857'); txt(p,'Issued: Dec 9, 2026 | Terms: Net 15','Calibri',10); line(p,'047857','12')
    d.add_paragraph(); t = d.add_table(2,2); t.style = 'Table Grid'
    t.cell(0,0).paragraphs[0].add_run('Strategic Advisory'); t.cell(0,1).paragraphs[0].add_run('$3,000.00')
    t.cell(1,0).paragraphs[0].add_run('BALANCE DUE'); t.cell(1,1).paragraphs[0].add_run('$3,000.00')
    d.save(os.path.join(f,'Invoice_Minimalist_Green.docx'))

    d = Document(); hdr = d.add_table(1,2); nob(hdr); txt(hdr.cell(0,0).paragraphs[0],'FROM:\nApex IT Solutions','Segoe UI',9.5)
    pr = hdr.cell(0,1).paragraphs[0]; pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT; txt(pr,'INVOICE #8891\nBILL TO:\nBlueSky Logistics','Segoe UI',9.5)
    d.add_paragraph(); tbl = d.add_table(2,2); tbl.style = 'Table Grid'
    tbl.cell(0,0).paragraphs[0].add_run('Cloud Migration'); tbl.cell(0,1).paragraphs[0].add_run('$1,750.00')
    tbl.cell(1,0).paragraphs[0].add_run('TOTAL DUE'); tbl.cell(1,1).paragraphs[0].add_run('$1,750.00')
    d.save(os.path.join(f,'Invoice_TwoColumn_Split.docx'))

def proposals(f):
    d = Document(); txt(d.add_paragraph(),'PROJECT PROPOSAL: WEBSITE REDESIGN\n','Segoe UI',18,True,False,'1E3A8A')
    box = d.add_table(1,1); c = box.cell(0,0); bg(c,'EFF6FF'); pad(c,150,150,200,200); txt(c.paragraphs[0],'EXECUTIVE SUMMARY\n6-week initiative to modernize customer portal.','Segoe UI',10)
    d.add_paragraph('SCOPE: Discovery, Frontend, QA & Launch.\nINVESTMENT: $12,500')
    d.save(os.path.join(f,'Proposal_Executive_Callout.docx'))

    d = Document(); t = d.add_paragraph(); txt(t,'TECHNICAL IMPLEMENTATION PROPOSAL\n','Arial',18,True,False,'0F766E'); line(t,'0F766E','12')
    d.add_paragraph('1. Objectives: Deploy automated inventory tracking.\n2. Milestones:')
    g = d.add_table(3,3); g.style = 'Table Grid'
    for i, col in enumerate(['Phase','Deliverable','Cost']): bg(g.cell(0,i),'CCFBF1'); txt(g.cell(0,i).paragraphs[0],col,'Arial',9.5,True)
    g.cell(1,0).paragraphs[0].add_run('Phase 1'); g.cell(1,1).paragraphs[0].add_run('API & Schema'); g.cell(1,2).paragraphs[0].add_run('$4,000')
    g.cell(2,0).paragraphs[0].add_run('Phase 2'); g.cell(2,1).paragraphs[0].add_run('Integration & Launch'); g.cell(2,2).paragraphs[0].add_run('$8,500')
    d.save(os.path.join(f,'Proposal_Milestone_Grid.docx'))

    d = Document(); t = d.add_table(1,2); nob(t); l, r = t.cell(0,0), t.cell(0,1); l.width, r.width = Inches(2.0), Inches(4.5)
    bg(l,'1E293B'); pad(l,200,200,150,150); pad(r,200,200,200,100)
    txt(l.paragraphs[0],'PROPOSAL\nSNAPSHOT\n\nClient: Apex Retail\nTimeline: 8 Weeks\nBudget: $18,000','Calibri',10,True,False,'38BDF8')
    txt(r.paragraphs[0],'BRAND REFRESH & CAMPAIGN\n\nUnified visual identity guide and 90-day rollout.','Calibri',12,True,False,'0F172A')
    d.save(os.path.join(f,'Proposal_Sidebar_Snapshot.docx'))

os.makedirs(OUT, exist_ok=True)
for cat, fn in [('resumes',resumes),('cover_pages',covers),('cover_letters',letters),('invoices',invoices),('project_proposals',proposals)]:
    p = os.path.join(OUT, cat); os.makedirs(p, exist_ok=True); fn(p); print('Created:', cat)
