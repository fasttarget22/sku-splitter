"""4-5 SKU Automation — Split Excel by Town (LHR/KHI/ISL/PSH/HYD)"""
import sys
from openpyxl import load_workbook, Workbook
from pathlib import Path

def split_sku_by_town(input_file):
    """Read Excel with Town column, split by town, output city-wise files."""
    wb = load_workbook(input_file, data_only=True)
    ws = wb.active
    
    headers = []
    town_col = None
    for col_idx, cell in enumerate(ws[1], 1):
        headers.append(cell.value)
        if cell.value and 'town' in str(cell.value).lower():
            town_col = col_idx
    
    if not town_col:
        print("❌ Error: 'Town' column not found")
        return
    
    print(f"✅ Found {len(headers)} columns, Town at column {town_col}")
    
    town_map = {
        'LHR': 'Lahore', 'lhr': 'Lahore',
        'KHI': 'Karachi', 'KLI': 'Karachi', 'khi': 'Karachi', 'kli': 'Karachi',
        'ISL': 'ISB-RWP', 'ISB': 'ISB-RWP', 'isl': 'ISB-RWP', 'isb': 'ISB-RWP',
        'PSH': 'Peshawar', 'psh': 'Peshawar',
        'HYD': 'Hyderabad', 'hyd': 'Hyderabad'
    }
    
    town_data = {}
    for row_idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), 2):
        town_code = row[town_col - 1]
        if not town_code:
            continue
        town_name = town_map.get(str(town_code).strip(), None)
        if town_name:
            if town_name not in town_data:
                town_data[town_name] = []
            town_data[town_name].append(row)
    
    output_files = []
    for town_name in sorted(town_data.keys()):
        out_wb = Workbook()
        out_ws = out_wb.active
        safe_sheet_name = town_name.replace('/', '-')
        out_ws.title = safe_sheet_name
        
        for col_idx, header in enumerate(headers, 1):
            out_ws.cell(1, col_idx, header)
        
        for row_idx, row in enumerate(town_data[town_name], 2):
            for col_idx, val in enumerate(row, 1):
                out_ws.cell(row_idx, col_idx, val)
        
        safe_filename = town_name.replace('/', '-')
        out_file = f"{safe_filename}_SKU_Report.xlsx"
        out_wb.save(out_file)
        output_files.append(out_file)
        print(f"✅ {town_name}: {len(town_data[town_name])} stores → {out_file}")
    
    return output_files

if __name__ == '__main__':
    if len(sys.argv) < 2:
        print("Usage: python sku_split.py <input_excel_file>")
        sys.exit(1)
    
    input_file = sys.argv[1]
    if not Path(input_file).exists():
        print(f"❌ File not found: {input_file}")
        sys.exit(1)
    
    print(f"📂 Processing: {input_file}")
    files = split_sku_by_town(input_file)
    if files:
        print(f"\n🎉 Done! Created {len(files)} files:")
        for f in files:
            print(f"   ✅ {f}")
