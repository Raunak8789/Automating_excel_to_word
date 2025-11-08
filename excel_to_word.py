import pandas as pd
from docx import Document
from docx.shared import Pt

# === STEP 1: Read Excel ===
excel_file = "controls.xlsx"
df = pd.read_excel(excel_file)

# === STEP 2: Clean column names and text ===
df.columns = df.columns.str.strip()
df = df.fillna('')

# Normalize text fields
df['Compliance Status'] = df['Compliance Status'].astype(str).str.strip().str.lower()
df['Domain'] = df['Domain'].astype(str).str.strip()

# === STEP 3: Separate compliant and non-compliant data ===
compliant_df = df[df['Compliance Status'] == 'compliant']
non_compliant_df = df[df['Compliance Status'] == 'non compliant']

# === STEP 4: Create Word Document ===
doc = Document()

# ---------- COMPLIANT SECTION ----------
doc.add_heading("Compliant Observations", level=1)

grouped = compliant_df.groupby('Domain')

for domain, group in grouped:
    # Domain title in bold
    para = doc.add_paragraph()
    run = para.add_run(domain)
    run.bold = True
    para.paragraph_format.space_after = Pt(6)

    # Add each PwC Response
    group = group.sort_values(by="Control No.")
    for response in group["PwC Response"]:
        if isinstance(response, str) and response.strip():
            p = doc.add_paragraph(response.strip())
            p.paragraph_format.space_after = Pt(12)
    doc.add_paragraph()  # spacing between domains

# ---------- NON-COMPLIANT SECTION ----------
if not non_compliant_df.empty:
    doc.add_heading("Non-Compliant Observations", level=1)
    doc.add_paragraph()  # spacing

    # Create table header
    table = doc.add_table(rows=1, cols=5)
    table.style = 'Table Grid'
    hdr_cells = table.rows[0].cells
    headers = ["Domain", "Observation", "Severity", "Impact", "Recommendation"]

    for i, header in enumerate(headers):
        hdr_cells[i].text = header

    # Add rows for each Non-Compliant record
    for _, row in non_compliant_df.iterrows():
        new_row = table.add_row().cells
        new_row[0].text = str(row["Domain"])
        new_row[1].text = str(row.get("Observation", ""))
        new_row[2].text = str(row.get("Severity", ""))
        new_row[3].text = str(row.get("Impact", ""))
        new_row[4].text = str(row.get("Recommendation", ""))

# === STEP 5: Save Word File ===
output_file = "Compliance_Report.docx"
doc.save(output_file)
print(f"✅ Word report generated successfully: {output_file}")
