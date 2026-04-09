import pdfplumber
import pandas as pd
import re
from pathlib import Path

INPUT_DIR = Path("powerbi_data")
OUTPUT_FILE = "traffic_data.csv"

all_data = []

for pdf_file in sorted(INPUT_DIR.glob("*.pdf")):
    year_match = re.search(r"(\d{4})", pdf_file.name)
    if not year_match:
        continue
    
    year = int(year_match.group(1))
    
    with pdfplumber.open(pdf_file) as pdf:
        page = pdf.pages[0]
        table = page.extract_table()
        
        if not table:
            continue
        
        crossings = [
            "All Crossings", "George Washington Bridge", "Lincoln Tunnel",
            "Holland Tunnel", "Goethals Bridge", "Outerbridge Crossing", "Bayonne Bridge"
        ]
        
        for row_idx, crossing in enumerate(crossings):
            table_row_idx = row_idx * 2 + 3
            if table_row_idx >= len(table):
                continue
            
            row_data = table[table_row_idx]
            if not row_data:
                continue
            
            row_text = " ".join(str(cell) for cell in row_data if cell)
            
            types = ["Automobiles", "Buses", "Trucks", "Total Vehicles", "E-ZPass Usage (%)"]
            
            for t in types:
                if t in row_text:
                    parts = row_text.split(t)
                    if len(parts) < 2:
                        continue
                    
                    numbers_str = parts[1].strip()
                    numbers = re.findall(r"[\d,]+\.?\d*%?", numbers_str)
                    
                    if t == "E-ZPass Usage (%)":
                        numbers = [n.replace("%", "") for n in numbers]
                    
                    for month_idx, val_str in enumerate(numbers[:12], 1):
                        try:
                            clean_val = val_str.replace(",", "").replace("%", "")
                            val = float(clean_val)
                            all_data.append({
                                "year": year,
                                "month": month_idx,
                                "crossing": crossing,
                                "vehicle_type": t,
                                "volume": val
                            })
                        except:
                            continue

df = pd.DataFrame(all_data)
df = df.drop_duplicates()
df.to_csv(OUTPUT_FILE, index=False, encoding="utf-8-sig")