from pathlib import Path
from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter

INPUT_DIR = "полученные данные"
OUTPUT_DIR = Path("обработанные данные")

def detect_file_type(file_path):
    wb = load_workbook(file_path, data_only=True)
    ws = wb.active
    
    for row in range(1, min(20, ws.max_row + 1)):
        for col in range(1, 10):
            val = ws.cell(row=row, column=col).value
            if val:
                val_str = str(val).lower()
                if "отчет о поступлении товаров" in val_str:
                    return "stock"
                if "анализ продаж" in val_str:
                    return "sales"
    return "unknown"

def process_stock_file(file_path):
    wb = load_workbook(file_path, data_only=True)
    ws = wb.active
    
    data_rows = []
    current_nomen = None
    
    for row in range(10, ws.max_row + 1):
        nomen = ws.cell(row=row, column=2).value
        supplier = ws.cell(row=row, column=3).value
        
        if nomen and "код продукта" in str(nomen):
            current_nomen = str(nomen).replace("\n", " ")
            if supplier and supplier != "Всего":
                for addr_idx in range(3):
                    qty_col = 4 + addr_idx * 2
                    qty = ws.cell(row=row, column=qty_col).value
                    if qty is None:
                        qty = "-"
                    data_rows.append({
                        "Номенклатура": current_nomen,
                        "Поставщик": supplier,
                        "Производитель": "Производитель 1",
                        "Количество остатков": qty,
                        "Адрес": f"Адрес {addr_idx + 1}"
                    })
            continue
        
        if current_nomen and supplier and supplier != "Всего" and "код продукта" not in str(nomen):
            for addr_idx in range(3):
                qty_col = 4 + addr_idx * 2
                qty = ws.cell(row=row, column=qty_col).value
                if qty is None:
                    qty = "-"
                data_rows.append({
                    "Номенклатура": current_nomen,
                    "Поставщик": supplier,
                    "Производитель": "Производитель 1",
                    "Количество остатков": qty,
                    "Адрес": f"Адрес {addr_idx + 1}"
                })
        
        if supplier and "Всего" in str(supplier):
            current_nomen = None
    
    return data_rows

def process_sales_file(file_path):
    wb = load_workbook(file_path, data_only=True)
    all_data = []
    
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        manufacturer = sheet_name
        
        current_product = None
        current_supplier = None
        
        for row in range(10, ws.max_row + 1):
            col1 = ws.cell(row=row, column=1).value
            col2 = ws.cell(row=row, column=2).value
            col5 = ws.cell(row=row, column=5).value
            col6 = ws.cell(row=row, column=6).value
            
            if not col1:
                continue
            
            if "Продукт" in str(col1):
                current_product = str(col1).replace("\n", " ")
                continue
            
            if "Поставщик" in str(col1) and "г." in str(col1):
                current_supplier = col1
                continue
            
            if "Итог" in str(col1):
                continue
            
            if "/" in str(col1) and "номер накладной" in str(col1):
                parts = str(col1).split("номер накладной")
                date_str = parts[0].strip()
                invoice = parts[1].strip() if len(parts) > 1 else "-"
                
                all_data.append({
                    "Номенклатура": current_product if current_product else "-",
                    "Поставщик": current_supplier if current_supplier else "-",
                    "Производитель": manufacturer,
                    "Количество продажи": col2 if col2 is not None else "-",
                    "Сумма продажи": col6 if col6 is not None else "-",
                    "Цена продажи": col5 if col5 is not None else "-",
                    "Адрес": "-",
                    "Номер накладной": invoice,
                    "Дата накладной": date_str
                })
    
    return all_data

def save_to_excel(data_rows, output_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Плоская форма"
    
    if not data_rows:
        return
    
    headers = list(data_rows[0].keys())
    for col_idx, header in enumerate(headers, 1):
        ws.cell(row=1, column=col_idx, value=header)
    
    for row_idx, row_data in enumerate(data_rows, 2):
        for col_idx, header in enumerate(headers, 1):
            value = row_data.get(header, "-")
            if value is None or value == "":
                value = "-"
            ws.cell(row=row_idx, column=col_idx, value=value)
    
    for col_idx, header in enumerate(headers, 1):
        max_length = len(str(header))
        for row_idx in range(2, len(data_rows) + 2):
            cell_value = ws.cell(row=row_idx, column=col_idx).value
            if cell_value:
                max_length = max(max_length, len(str(cell_value)))
        adjusted_width = min(max_length + 2, 50)
        ws.column_dimensions[get_column_letter(col_idx)].width = adjusted_width
    
    wb.save(output_path)

OUTPUT_DIR.mkdir(exist_ok=True)

files = list(Path(INPUT_DIR).glob("*.xlsx"))

for file_path in files:
    try:
        file_type = detect_file_type(file_path)
        
        if file_type == "stock":
            result = process_stock_file(file_path)
            output_file = OUTPUT_DIR / f"{file_path.stem} обработанное.xlsx"
            save_to_excel(result, output_file)
        
        elif file_type == "sales":
            result = process_sales_file(file_path)
            output_file = OUTPUT_DIR / f"{file_path.stem} обработанное.xlsx"
            save_to_excel(result, output_file)
        
        else:
            print(f"Пропущен (неизвестный тип): {file_path.name}")
    
    except Exception as e:
        print(f"Ошибка в файле {file_path.name}: {e}")
        continue