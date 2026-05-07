"""
Generate Executive Summary as Word document (.docx)
Includes text + key figures. Target: ~150 words.
"""

import subprocess
subprocess.run(['pip', 'install', 'python-docx', '-q'])

from docx import Document
from docx.shared import Inches, Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
import os

OUTPUT_DIR = r'c:\Users\11194009\long\new\output'

doc = Document()

# Set narrow margins
for section in doc.sections:
    section.top_margin = Cm(1.5)
    section.bottom_margin = Cm(1.5)
    section.left_margin = Cm(2)
    section.right_margin = Cm(2)

# Title
title = doc.add_heading('Executive Summary: Risk and Return of Global Markets (2019-2025)', level=1)
title.alignment = WD_ALIGN_PARAGRAPH.CENTER

# Module info
info = doc.add_paragraph()
info.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = info.add_run('ELEC7082 Artificial Intelligence in Finance, 2025-26')
run.font.size = Pt(10)
run.italic = True

doc.add_paragraph()

# Main Finding
doc.add_heading('Main Finding', level=2)
p = doc.add_paragraph()
run = p.add_run('Gold achieves the best risk-adjusted return (Sharpe 0.88) among 17 global markets, with the lowest DC-based tail risk (DC-CVaR: -10.02% vs equity average -13.5%) and near-zero equity correlation (avg 0.06).')
run.bold = True
run.font.size = Pt(10)

# Key Evidence
doc.add_heading('Key Evidence', level=2)

p = doc.add_paragraph(style='List Number')
p.add_run('Gold: 12.0% return, 13.6% volatility, smallest max drawdown (-23.5%). Nasdaq leads absolute return (13.6%) but with much higher risk.')
p.paragraph_format.space_after = Pt(4)
for r in p.runs:
    r.font.size = Pt(10)

p = doc.add_paragraph(style='List Number')
p.add_run('DC Analysis (\u03b8=2%): Gold DC-CVaR (-10.02%) is 24% lower than SP500 (-13.21%), revealing trend-level risk asymmetry missed by daily VaR.')
p.paragraph_format.space_after = Pt(4)
for r in p.runs:
    r.font.size = Pt(10)

p = doc.add_paragraph(style='List Number')
p.add_run('Post-2024: Gold surged to Sharpe 1.68; Brent turned negative. European markets outperformed US.')
p.paragraph_format.space_after = Pt(4)
for r in p.runs:
    r.font.size = Pt(10)

p = doc.add_paragraph(style='List Number')
p.add_run('All 17 markets show significant volatility clustering (Ljung-Box p<0.001).')
p.paragraph_format.space_after = Pt(4)
for r in p.runs:
    r.font.size = Pt(10)

# Recommendation
doc.add_heading('Recommendation', level=2)
p = doc.add_paragraph()
p.add_run('Optimal allocation: ~50% Gold, 25% high-growth equity (Nasdaq/SENSEX), 25% European equities. This maximises Sharpe ratio while limiting DC-based tail risk.')
for r in p.runs:
    r.font.size = Pt(10)

# Figure 1
doc.add_heading('Key Figures', level=2)
fig_path1 = os.path.join(OUTPUT_DIR, 'risk_return_scatter.png')
if os.path.exists(fig_path1):
    doc.add_picture(fig_path1, width=Inches(5.5))
    cap = doc.add_paragraph('Figure 1: Risk-Return scatter of 17 markets (2019-2025)')
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.runs[0].font.size = Pt(8)
    cap.runs[0].italic = True

# Figure 2
fig_path2 = os.path.join(OUTPUT_DIR, 'gold_vs_sp500_dc_scatter.png')
if os.path.exists(fig_path2):
    doc.add_picture(fig_path2, width=Inches(5.5))
    cap = doc.add_paragraph('Figure 2: Gold vs SP500 DC trend analysis (original finding)')
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.runs[0].font.size = Pt(8)
    cap.runs[0].italic = True

# Save
output_path = os.path.join(OUTPUT_DIR, 'Executive_Summary_v2.docx')
doc.save(output_path)
print(f"Word document saved to: {output_path}")

# Word count check
text_content = "Gold achieves the best risk-adjusted return Sharpe 0.88 among 17 global markets with the lowest DC-based tail risk DC-CVaR -10.02% vs equity average -13.5% and near-zero equity correlation avg 0.06 Gold 12.0% return 13.6% volatility smallest max drawdown -23.5% Nasdaq leads absolute return 13.6% but with much higher risk DC Analysis theta=2% Gold DC-CVaR -10.02% is 24% lower than SP500 -13.21% revealing trend-level risk asymmetry missed by daily VaR Post-2024 Gold surged to Sharpe 1.68 Brent turned negative European markets outperformed US All 17 markets show significant volatility clustering Ljung-Box p<0.001 Optimal allocation ~50% Gold 25% high-growth equity Nasdaq/SENSEX 25% European equities This maximises Sharpe ratio while limiting DC-based tail risk"
word_count = len(text_content.split())
print(f"Approximate word count: {word_count}")