import pandas as pd
import re
from pathlib import Path

# Paths
excel_path = Path("SULZONE PUBLISHED BRAND STUDIES.xlsx")
out_html = Path("sulzone_brand_studies.html")
out_csv = Path("sulzone_expected_files.csv")
out_bat = Path("open_sulzone.bat")
pdfs_dir = Path("pdfs")
pdfs_dir.mkdir(exist_ok=True)

# Load Excel (headers in row 2 → index 1)
df = pd.read_excel(excel_path, header=1, usecols="B:E")
df.columns = ["Article Title", "Authors", "Journal", "Year"]
df = df[df["Article Title"].notna()].copy()

# Enhanced cleaning: Remove \n, \r\n, and replace with space, then strip extra spaces
for col in ["Article Title", "Authors", "Journal", "Year"]:
    df[col] = df[col].astype(str)
    # Replace newlines and carriage returns with a space
    df[col] = df[col].str.replace(r'[\n\r]+', ' ', regex=True)
    # Strip leading/trailing spaces
    df[col] = df[col].str.strip()

# Debug: Print first few rows to verify cleaning
print("Sample data after cleaning:")
print(df.head())

# Create filenames
def make_filename(title):
    s = str(title).lower()
    s = re.sub(r'[^a-z0-9]+', '_', s)
    s = re.sub(r'_+', '_', s).strip('_')
    return s + ".pdf"

df["expected_filename"] = df["Article Title"].apply(make_filename)

# Save CSV list for renaming (now clean, with spaces where needed)
df[["Article Title", "expected_filename"]].to_csv(out_csv, index=False, encoding="utf-8")

# Build HTML rows with escaping for all fields
html_rows = ""
for _, row in df.iterrows():
    title = str(row["Article Title"]).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    authors = "" if pd.isna(row["Authors"]) else str(row["Authors"]).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    journal = "" if pd.isna(row["Journal"]) else str(row["Journal"]).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    year = "" if pd.isna(row["Year"]) else str(row["Year"]).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    fname = row["expected_filename"]

    html_rows += f"""
        <tr>
          <td><a href="pdfs/{fname}" target="_blank" class="article-link">{title}</a></td>
          <td>{authors}</td>
          <td>{journal}</td>
          <td>{year}</td>
        </tr>
    """

# Full HTML
html = f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <title>Sulzone Brand Studies - Biocare</title>
  <link rel="stylesheet" href="https://cdn.datatables.net/1.13.6/css/jquery.dataTables.min.css">
  <script src="https://code.jquery.com/jquery-3.7.1.min.js"></script>
  <script src="https://cdn.datatables.net/1.13.6/js/jquery.dataTables.min.js"></script>
  <style>
    body {{
      font-family: Arial, sans-serif;
      margin: 0;
      background: linear-gradient(135deg, #001a33, #004080, #0066cc);
      min-height: 100vh;
      display: flex;
      flex-direction: column;
    }}
    header {{
      display: flex;
      align-items: center;
      justify-content: center;
      background: rgba(0, 34, 68, 0.95);
      padding: 20px;
      color: white;
      box-shadow: 0 4px 10px rgba(0,0,0,0.3);
      gap: 15px;
    }}
    header img {{
      height: 60px;
      cursor: pointer;
      background: white;
      padding: 6px;
      border-radius: 8px;
      box-shadow: 0 2px 6px rgba(0,0,0,0.2);
      transition: transform 0.3s ease;
    }}
    header img:hover {{ transform: scale(1.1); }}
    header h1 {{
      text-align: center;
      font-size: 42px;
      margin: 0;
      text-transform: uppercase;
      letter-spacing: 2px;
      font-weight: bold;
    }}
    footer {{
      margin-top: auto;
      padding: 14px;
      background: rgba(0, 34, 68, 0.95);
      color: white;
      text-align: center;
      font-weight: bold;
      font-size: 14px;
      display: flex;
      align-items: center;
      justify-content: center;
      gap: 10px;
      box-shadow: 0 -4px 10px rgba(0,0,0,0.3);
    }}
    footer img {{ height: 20px; background: white; padding: 3px; border-radius: 4px; }}
    table.dataTable thead th {{ background-color: #003366; color: white; text-align: center; }}
    table.dataTable tbody tr:nth-child(even) {{ background-color: #f2f6fc; }}
    table.dataTable tbody tr {{ transition: transform 0.2s ease, box-shadow 0.2s ease; }}
    table.dataTable tbody tr:hover {{
      background-color: #dce8f7;
      transform: translateY(-3px);
      box-shadow: 0 4px 8px rgba(0,0,0,0.15);
    }}
    .dataTables_wrapper .dataTables_length, .dataTables_wrapper .dataTables_info {{ display: none; }}
    #studiesTable_filter {{ display: none; }}
    .card {{
      background: white;
      padding: 20px;
      border-radius: 12px;
      box-shadow: 0 6px 16px rgba(0,0,0,0.25);
      margin: 40px auto;
      width: 95%;
      max-width: 1400px;
      opacity: 0;
      transform: translateY(20px);
      animation: fadeInUp 1s ease forwards;
    }}
    .card:hover {{ transform: translateY(-5px); box-shadow: 0 10px 20px rgba(0,0,0,0.3); }}
    .article-link {{
      font-weight: bold;
      color: #003366;
      text-decoration: none;
      transition: color 0.2s ease;
    }}
    .article-link:hover {{ text-decoration: underline; color: #0055aa; }}
    @keyframes fadeInUp {{
      from {{ opacity: 0; transform: translateY(20px); }}
      to {{ opacity: 1; transform: translateY(0); }}
    }}
  </style>
</head>
<body>

  <header>
    <img src="logo.png" alt="Biocare Logo" onclick="window.open('https://www.biocare.com.pk','_blank')">
    <h1>Sulzone Brand Studies Database</h1>
  </header>

  <div class="card">
    <table id="studiesTable" class="display" style="width:100%">
      <thead>
        <tr>
          <th>Article Title</th>
          <th>Authors</th>
          <th>Journal</th>
          <th>Year</th>
        </tr>
      </thead>
      <tbody>
{html_rows}
      </tbody>
    </table>
  </div>

  <footer>
    <span>BIOCARE MARKETING DEPARTMENT</span>
    <img src="logo.png" alt="Biocare Logo">
  </footer>

  <script>
    $(document).ready(function() {{
      $('#studiesTable').DataTable({{
        pageLength: 10,
        lengthChange: false,
        searching: false,
        paging: true,
        info: false,
        autoWidth: false
      }});
    }});
  </script>

</body>
</html>
"""

# Save HTML
out_html.write_text(html, encoding="utf-8")

# Make launcher .bat
bat_text = r'@echo off' + "\n" + r'start "" "sulzone_brand_studies.html"' + "\n" + "exit\n"
out_bat.write_text(bat_text, encoding="utf-8")

print(f"✅ Done! Generated {len(df)} rows, HTML at {out_html}, CSV at {out_csv}, BAT at {out_bat}")