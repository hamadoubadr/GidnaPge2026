import pandas as pd
import re

NOM_FICHIER_XLS = "alysse.xls"
RE_CODE_ARTICLE = r'^([a-zA-Z][-.\s]?\d{1,2}|\d+(?:\.\d+)*)$'

def audit():
    xls = pd.ExcelFile(NOM_FICHIER_XLS)
    df = pd.read_excel(xls, sheet_name=xls.sheet_names[0], header=None)
    
    found_codes = []
    suspicious_rows = []
    
    for i, row in df.iterrows():
        cells = [str(c).strip() for c in row if str(c).strip() not in ('', 'nan')]
        code_found = False
        for cell in cells:
            if re.fullmatch(RE_CODE_ARTICLE, cell):
                found_codes.append(cell)
                code_found = True
                break
        
        if not code_found:
            # Check if row looks like a product (has a description, but no code)
            for cell in cells:
                if len(cell) > 20 and not any(x in cell.lower() for x in ["total", "bordereau", "page", "projet"]):
                    suspicious_rows.append((i, cell))
                    break
                    
    print(f"Total codes found: {len(set(found_codes))}")
    print(f"Suspicious rows (long text without code): {len(suspicious_rows)}")
    for idx, text in suspicious_rows[:10]:
        print(f"Row {idx}: {text[:100]}...")

if __name__ == "__main__": audit()
