"""Check non-Lazar rows for richer keyword data."""
import sys, openpyxl
sys.stdout.reconfigure(encoding='utf-8')

wb = openpyxl.load_workbook('Blog Keyword List for Chat4Data & Octoparse.xlsx')

for sheet_name in ['Octoparse Blog Keywords', 'Chat4Data Blog Keywords']:
    ws = wb[sheet_name]
    print(f"\n{'='*70}")
    print(f"SHEET: {sheet_name} — Rows with MULTI keyword groups or Semrush data")
    print(f"{'='*70}")
    
    count = 0
    for r in range(3, min(ws.max_row + 1, 200)):
        kg = ws.cell(row=r, column=3).value or ''
        semrush = ws.cell(row=r, column=15).value or ''
        kg_str = str(kg).strip()
        semrush_str = str(semrush).strip()
        
        has_multi_kg = kg_str and kg_str not in ('', '/', '-', '(see the guidelines)') and (
            '\n' in kg_str or ',' in kg_str or len(kg_str) > 50
        )
        has_semrush = semrush_str and semrush_str not in ('', '/', '-')
        
        if has_multi_kg or has_semrush:
            pk = ws.cell(row=r, column=2).value or ''
            print(f"\n  Row {r}: {pk}")
            print(f"    Keyword Group: {kg_str[:200]}")
            if has_semrush:
                print(f"    Semrush KW:    {semrush_str[:200]}")
            count += 1
            if count >= 10:
                break
    
    if count == 0:
        print("  (No rows found with multi-keyword or semrush data in first 200 rows)")
