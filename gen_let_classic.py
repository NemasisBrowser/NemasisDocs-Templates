import os
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from layout_engine import get_folder, pad, nob, box_border, rule, txt, new_doc

OUT = get_folder("letters_and_memos")

# Classic 1: Centered Double-Rule Letterhead
d = new_doc(0.55); h = d.add_paragraph(); h.alignment = WD_ALIGN_PARAGRAPH.CENTER
txt(h,"ALEXANDER REED, CFA\n","Georgia",17,True,False,"111827"); txt(h,"1200 Avenue of the Americas, New York, NY  •  (555) 890-1234  •  alex.reed@sterlingcap.com","Georgia",9.5); rule(h,"111827","14","double")
b = d.add_paragraph(); b.paragraph_format.space_before = Pt(16)
txt(b,"December 9, 2026\n\nManaging Director, Investment Banking\nMeridian Capital Group\nNew York, NY\n\nDear Managing Director,\n\nPlease accept this letter as my application for Senior Vice President of M&A. With 12 years structuring cross-border transactions exceeding $1.8B, I bring deep valuation rigor and board-level advisory experience.\n\nSincerely,\nAlexander Reed","Georgia",10.5)
d.save(os.path.join(OUT,"Letter_Classic_01_DoubleRule_Serif.docx"))

# Classic 2: Left-Aligned Legal / Formal Business Letter
d = new_doc(0.6); p = d.add_paragraph()
txt(p,"ELENA ROSTOVA, ESQ.\n","Times New Roman",14,True,False,"7F1D1D"); txt(p,"450 Lexington Avenue, Suite 1800, New York, NY 10017  |  (555) 612-8890","Times New Roman",9.5); rule(p,"7F1D1D","10")
b = d.add_paragraph(); b.paragraph_format.space_before = Pt(16)
txt(b,"December 9, 2026\n\nGeneral Counsel\nVanguard Global Holdings\n\nDear General Counsel,\n\nI am writing to express my interest in the Deputy General Counsel role. My practice focuses on enterprise SaaS licensing, international data privacy compliance, and corporate governance.\n\nVery truly yours,\nElena Rostova","Times New Roman",11)
d.save(os.path.join(OUT,"Letter_Classic_02_Burgundy_Formal.docx"))

# Classic 3: Traditional Institutional Memo Header
d = new_doc(0.6); h = d.add_paragraph(); txt(h,"MEMORANDUM","Georgia",18,True,False,"1E3A8A"); rule(h,"1E3A8A","16")
b = d.add_paragraph(); b.paragraph_format.space_before = Pt(12)
txt(b,"TO:          Board of Trustees & Audit Committee\nFROM:     Office of the Chief Financial Officer\nDATE:      December 9, 2026\nSUBJECT: FY 2027 Endowment & Capital Reserve Allocation\n","Georgia",10,True,False,"1E293B"); rule(b,"9CA3AF","8")
b2 = d.add_paragraph(); b2.paragraph_format.space_before = Pt(12); txt(b2,"Attached for your review is the proposed FY 2027 capital reserve schedule reflecting a 4.2% operating surplus and updated fixed-income yield projections.","Georgia",10.5)
d.save(os.path.join(OUT,"Memo_Classic_03_Navy_Institutional.docx"))

# Classic 4: Garamond Executive Recommendation Letter
d = new_doc(0.6); h = d.add_paragraph(); h.alignment = WD_ALIGN_PARAGRAPH.RIGHT
txt(h,"CLAIRE BENNETT\nPartner, Strategy Practice\nNew York, NY  •  (555) 319-7741","Garamond",10,False,True,"374151")
b = d.add_paragraph(); b.paragraph_format.space_before = Pt(18)
txt(b,"December 9, 2026\n\nAdmissions Committee\nHarvard Business School\nBoston, MA\n\nTo the Members of the Committee:\n\nIt is my privilege to recommend Samuel Carter for admission to the MBA program. During his three years on my engagement teams, Samuel consistently demonstrated exceptional analytical clarity and calm leadership under pressure.\n\nRespectfully submitted,\nClaire Bennett","Garamond",11.5)
d.save(os.path.join(OUT,"Letter_Classic_04_Garamond_RightHeader.docx"))

# Classic 5: Forest Green Bordered Academic Letterhead
d = new_doc(0.55); box = d.add_table(1,1); nob(box); c = box.cell(0,0); c.width = Inches(7.4); box_border(c,"065F46","12",("top","bottom")); pad(c,120,120,100,100)
cp = c.paragraphs[0]; cp.alignment = WD_ALIGN_PARAGRAPH.CENTER; txt(cp,"HARVARD BIOMEDICAL RESEARCH CONSORTIUM\n","Georgia",13,True,False,"064E3B"); txt(cp,"Office of Clinical Trials  •  Boston, Massachusetts  •  www.hbrc-research.org","Georgia",9,False,True,"065F46")
b = d.add_paragraph(); b.paragraph_format.space_before = Pt(16)
txt(b,"December 9, 2026\n\nDr. Marcus Vance\nDirector of Clinical Partnerships\n\nDear Dr. Vance,\n\nWe are pleased to confirm approval of your multi-center protocol submission for the upcoming Phase III clinical study. Our regulatory coordinator will contact your team this week.\n\nSincerely,\nDr. Hannah Brooks, Ph.D.","Georgia",10.5)
d.save(os.path.join(OUT,"Letter_Classic_05_Forest_Letterhead.docx"))
print("Created 5 Classic Letters & Memos!")
