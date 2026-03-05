import openpyxl
import sys

# Hỏi user đường dẫn file Excel
excel_file = input("Nhập đường dẫn file Excel: ").strip()

try:
    # Load 2 cách
    wb_data = openpyxl.load_workbook(excel_file, data_only=True)
    wb_format = openpyxl.load_workbook(excel_file, data_only=False)
    
    # Chọn sheet
    print("\nSheets trong file:")
    for i, sheet_name in enumerate(wb_data.sheetnames):
        print(f"  {i}: {sheet_name}")
    
    sheet_idx = int(input("Chọn sheet (số): "))
    sheet_name = wb_data.sheetnames[sheet_idx]
    
    ws_data = wb_data[sheet_name]
    ws_format = wb_format[sheet_name]
    
    # Hỏi cell cần check
    cell_addr = input("Nhập địa chỉ cell (ví dụ: A1): ").strip()
    
    cell_data = ws_data[cell_addr]
    cell_format = ws_format[cell_addr]
    
    print(f"\n=== Cell {cell_addr} ===")
    print(f"data_only=True (display value):")
    print(f"  value type: {type(cell_data.value)}")
    print(f"  value: {repr(cell_data.value)}")
    print(f"  str: {str(cell_data.value)}")
    
    print(f"\ndata_only=False (formula):")
    print(f"  value type: {type(cell_format.value)}")
    print(f"  value: {repr(cell_format.value)}")
    print(f"  str: {str(cell_format.value)}")
    
    # Check if CellRichText
    try:
        from openpyxl.cell.rich_text import CellRichText
        if isinstance(cell_data.value, CellRichText):
            print(f"\n⚠️  data_only cell là CellRichText!")
            print(f"  Pieces: {list(cell_data.value)}")
        if isinstance(cell_format.value, CellRichText):
            print(f"\n⚠️  format cell là CellRichText!")
            print(f"  Pieces: {list(cell_format.value)}")
    except:
        pass
    
    # Check word wrap, alignment
    print(f"\nFormatting info:")
    print(f"  number_format: {cell_format.number_format}")
    print(f"  font: {cell_format.font}")
    print(f"  alignment: {cell_format.alignment}")
    
except FileNotFoundError:
    print(f"❌ Không tìm thấy file: {excel_file}")
except Exception as e:
    print(f"❌ Error: {e}")
    import traceback
    traceback.print_exc()
