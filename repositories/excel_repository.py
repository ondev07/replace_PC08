"""Repository for reading Excel files"""
import os
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Border, Alignment
from models import ReplaceItem, TableData, CellData, CellFormat


class ExcelRepository:
    """Handles reading data from Excel files"""
    
    @staticmethod
    def _format_cell_value(cell, cell_format=None):
        """
        Get cell value as Excel displays it, without modifying it.
        Just fix floating point artifacts, nothing else.
        
        Args:
            cell: openpyxl Cell object (from data_only=True workbook)
            cell_format: openpyxl Cell object (from data_only=False workbook) - unused, kept for compatibility
            
        Returns:
            String value exactly as cached in Excel
        """
        import re
        v = cell.value
        if v is None:
            return ""
        
        # For floats, clean up floating point errors like 197.82000000000002 → 197.82
        if isinstance(v, float):
            # Detect decimal places to know how many to round
            decimal_places = 10
            if cell_format and hasattr(cell_format, 'number_format'):
                fmt = cell_format.number_format or ""
                m = re.search(r"\.([0#]+)", fmt)
                if m:
                    decimal_places = len(m.group(1))
            
            # Round to remove floating point artifacts
            v_rounded = round(v, decimal_places)
            s = str(v_rounded)
            
            # Remove trailing zeros
            if '.' in s:
                s = s.rstrip('0').rstrip('.')
            return s
        
        # For everything else (text, int, etc): return as-is without any modification
        # This preserves "m^2", "m²", and any other special characters/formatting
        return str(v)
    
    @staticmethod
    def _format_rich_text(rich_text_obj):
        """
        Format CellRichText preserving superscript/subscript using unicode characters
        Only applies to ACTUAL rich text formatting from Excel, not text strings like "m^2"
        
        Args:
            rich_text_obj: CellRichText object with runs
            
        Returns:
            Formatted string with unicode superscript/subscript where applicable
        """
        try:
            # CellRichText is iterable of (font_spec, text) tuples
            result = []
            for item in rich_text_obj:
                # CellRichText structure varies - could be tuple or direct text
                if isinstance(item, tuple) and len(item) == 2:
                    font_spec, text = item
                    if font_spec and hasattr(font_spec, 'vertAlign'):
                        vert_align = font_spec.vertAlign
                        if vert_align == 'superscript':
                            # Convert digits to unicode superscript
                            text = ExcelRepository._to_superscript(text)
                        elif vert_align == 'subscript':
                            # Convert digits to unicode subscript
                            text = ExcelRepository._to_subscript(text)
                    result.append(text)
                else:
                    result.append(str(item))
            return ''.join(result)
        except Exception:
            # If parsing fails, just return string representation
            return str(rich_text_obj)
    
    @staticmethod
    def _to_superscript(text):
        """Convert digits to unicode superscript"""
        superscript_map = {
            '0': '⁰', '1': '¹', '2': '²', '3': '³', '4': '⁴',
            '5': '⁵', '6': '⁶', '7': '⁷', '8': '⁸', '9': '⁹'
        }
        return ''.join(superscript_map.get(c, c) for c in text)
    
    @staticmethod
    def _to_subscript(text):
        """Convert digits to unicode subscript"""
        subscript_map = {
            '0': '₀', '1': '₁', '2': '₂', '3': '₃', '4': '₄',
            '5': '₅', '6': '₆', '7': '₇', '8': '₈', '9': '₉'
        }
        return ''.join(subscript_map.get(c, c) for c in text)
    
    @staticmethod
    def read_replace_items(excel_path: str) -> list:
        """
        Read replacement items from Excel file
        
        Args:
            excel_path: Path to Excel file
            
        Returns:
            List of ReplaceItem objects
            
        Raises:
            FileNotFoundError: If file doesn't exist
            Exception: If Excel file is invalid or sheet not found
        """
        if not os.path.exists(excel_path):
            raise FileNotFoundError(f"Excel file not found: {excel_path}")
        
        try:
            # Load both workbooks: data_only for cached values, normal for formatting
            workbook_data = load_workbook(excel_path, data_only=True)
            workbook_format = load_workbook(excel_path, data_only=False)
            
            sheet_data = workbook_data["Thông tin"]
            sheet_format = workbook_format["Thông tin"]
            
            replace_items = []
            
            # Read from row 2 onwards (row 1 is header)
            for row in range(2, sheet_data.max_row + 1):
                key_cell = sheet_data[f'B{row}']
                val_cell = sheet_data[f'C{row}']
                val_cell_format = sheet_format[f'C{row}']
                col_b_value = key_cell.value
                
                # Skip if keyword is empty
                if col_b_value is None or str(col_b_value).strip() == "":
                    continue
                
                # Format value, checking both data and format workbooks
                value = ExcelRepository._format_cell_value(val_cell, val_cell_format)
                
                item = ReplaceItem(
                    keyword=str(col_b_value).strip(),
                    value=value
                )
                replace_items.append(item)
            
            workbook_data.close()
            workbook_format.close()
            return replace_items
            
        except KeyError:
            raise Exception("Sheet 'Thông tin' not found in Excel file")
        except Exception as e:
            raise Exception(f"Error reading Excel file: {str(e)}")
    
    @staticmethod
    def validate_replace_items(replace_items: list) -> tuple:
        """
        Validate replacement items for empty values
        
        Args:
            replace_items: List of ReplaceItem objects
            
        Returns:
            Tuple of (is_valid, list_of_empty_keywords)
        """
        empty_items = []
        
        for item in replace_items:
            if item.value == "" or item.value is None:
                empty_items.append(item.keyword)
        
        return len(empty_items) == 0, empty_items
    
    @staticmethod
    def read_table_data(excel_path: str, sheet_name: str, start_row: int = 1, start_col: int = 1) -> TableData:
        """
        Read table data with formatting from Excel sheet
        
        Args:
            excel_path: Path to Excel file
            sheet_name: Name of sheet to read
            start_row: Starting row (1-based, default: 1)
            start_col: Starting column (1-based, default: 1)
            
        Returns:
            TableData object with cells and formatting
            
        Raises:
            FileNotFoundError: If file doesn't exist
            Exception: If sheet not found or read error
        """
        if not os.path.exists(excel_path):
            raise FileNotFoundError(f"Excel file not found: {excel_path}")
        
        try:
            # Load both workbooks: data_only for values, normal for formatting
            workbook_data = load_workbook(excel_path, data_only=True)
            workbook_format = load_workbook(excel_path, data_only=False)
            
            sheet_data = workbook_data[sheet_name]
            sheet_format = workbook_format[sheet_name]
            
            table_data = TableData()
            
            # Find max row and col with actual data
            max_row = sheet_data.max_row
            max_col = sheet_data.max_column
            
            # Read data and formatting
            for row_idx in range(start_row, max_row + 1):
                row_data = []
                is_empty_row = True
                
                for col_idx in range(start_col, max_col + 1):
                    cell_data = sheet_data.cell(row=row_idx, column=col_idx)
                    cell_format = sheet_format.cell(row=row_idx, column=col_idx)
                    
                    # Get cell value with formatting preserved (numbers, dates, superscript, etc.)
                    value_str = ExcelRepository._format_cell_value(cell_data, cell_format)
                    
                    if value_str and value_str.strip():
                        is_empty_row = False
                    
                    # Get cell formatting (colors, borders, alignment)
                    cell_fmt = ExcelRepository._extract_cell_format(cell_data)
                    
                    cell_data = CellData(value=value_str, cell_format=cell_fmt)
                    row_data.append(cell_data)
                
                # Skip completely empty rows at the end
                if not is_empty_row or len(table_data.cells) > 0:
                    table_data.add_row(row_data)
            
            # Extract merged cells
            for merged_range in sheet_data.merged_cells.ranges:
                # Convert to 0-based indices relative to start position
                start_row_rel = merged_range.min_row - start_row
                start_col_rel = merged_range.min_col - start_col
                end_row_rel = merged_range.max_row - start_row
                end_col_rel = merged_range.max_col - start_col
                
                if start_row_rel >= 0 and start_col_rel >= 0:
                    table_data.add_merge_range(
                        start_row_rel, start_col_rel,
                        end_row_rel, end_col_rel
                    )
            
            workbook_data.close()
            workbook_format.close()
            return table_data
            
        except KeyError:
            raise Exception(f"Sheet '{sheet_name}' not found in Excel file")
        except Exception as e:
            raise Exception(f"Error reading table data from Excel: {str(e)}")
    
    @staticmethod
    def _extract_cell_format(cell) -> CellFormat:
        """
        Extract formatting information from Excel cell
        
        Args:
            cell: openpyxl Cell object
            
        Returns:
            CellFormat object
        """
        cell_format = CellFormat()
        
        # Font properties
        if cell.font:
            cell_format.font_name = cell.font.name
            cell_format.font_size = cell.font.size
            cell_format.font_bold = cell.font.bold or False
            cell_format.font_italic = cell.font.italic or False
            
            # Font color
            if cell.font.color and cell.font.color.rgb:
                # RGB format can be AARRGGBB or RGBColor object
                rgb = cell.font.color.rgb
                # Convert RGBColor object to string if needed
                rgb_str = str(rgb) if not isinstance(rgb, str) else rgb
                # Remove alpha channel if present
                if len(rgb_str) == 8:
                    cell_format.font_color = rgb_str[2:]  # Remove alpha
                else:
                    cell_format.font_color = rgb_str
        
        # Background color
        if cell.fill and cell.fill.start_color:
            if cell.fill.start_color.rgb:
                rgb = cell.fill.start_color.rgb
                rgb_str = str(rgb) if not isinstance(rgb, str) else rgb
                if len(rgb_str) == 8 and rgb_str != '00000000':  # Not default/no fill
                    cell_format.bg_color = rgb_str[2:]  # Remove alpha
        
        # Alignment
        if cell.alignment:
            cell_format.alignment_horizontal = cell.alignment.horizontal
            cell_format.alignment_vertical = cell.alignment.vertical
        
        # Borders
        if cell.border:
            if cell.border.top and cell.border.top.style:
                cell_format.border_top = {
                    'style': cell.border.top.style,
                    'color': ExcelRepository._get_border_color(cell.border.top)
                }
            if cell.border.bottom and cell.border.bottom.style:
                cell_format.border_bottom = {
                    'style': cell.border.bottom.style,
                    'color': ExcelRepository._get_border_color(cell.border.bottom)
                }
            if cell.border.left and cell.border.left.style:
                cell_format.border_left = {
                    'style': cell.border.left.style,
                    'color': ExcelRepository._get_border_color(cell.border.left)
                }
            if cell.border.right and cell.border.right.style:
                cell_format.border_right = {
                    'style': cell.border.right.style,
                    'color': ExcelRepository._get_border_color(cell.border.right)
                }
        
        return cell_format
    
    @staticmethod
    def _get_border_color(border_side) -> str:
        """Extract color from border side"""
        if border_side.color and border_side.color.rgb:
            rgb = border_side.color.rgb
            rgb_str = str(rgb) if not isinstance(rgb, str) else rgb
            if len(rgb_str) == 8:
                return rgb_str[2:]  # Remove alpha
            return rgb_str
        return '000000'  # Default black
