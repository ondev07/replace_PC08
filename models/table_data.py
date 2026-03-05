"""Model for table data with formatting"""
from typing import Optional


class CellFormat:
    """Represents formatting for a single cell"""
    
    def __init__(self):
        self.font_name: Optional[str] = None
        self.font_size: Optional[float] = None
        self.font_bold: bool = False
        self.font_italic: bool = False
        self.font_color: Optional[str] = None  # RGB hex string
        self.bg_color: Optional[str] = None    # RGB hex string
        self.alignment_horizontal: Optional[str] = None  # left, center, right
        self.alignment_vertical: Optional[str] = None    # top, center, bottom
        self.border_top: Optional[dict] = None
        self.border_bottom: Optional[dict] = None
        self.border_left: Optional[dict] = None
        self.border_right: Optional[dict] = None
    
    def __repr__(self):
        return f"CellFormat(font={self.font_name} {self.font_size}pt, bold={self.font_bold})"


class CellData:
    """Represents a single cell with value and formatting"""
    
    def __init__(self, value: str, cell_format: Optional[CellFormat] = None):
        self.value = value
        self.format = cell_format or CellFormat()
    
    def __repr__(self):
        return f"CellData(value='{self.value}')"


class TableData:
    """Represents a table with data and formatting"""
    
    def __init__(self):
        self.cells: list[list[CellData]] = []  # 2D array: rows x columns
        self.merge_ranges: list[dict] = []  # list of {start_row, start_col, end_row, end_col}
    
    def add_row(self, row_data: list[CellData]):
        """Add a row to the table"""
        self.cells.append(row_data)
    
    def add_merge_range(self, start_row: int, start_col: int, end_row: int, end_col: int):
        """Add a merge range"""
        self.merge_ranges.append({
            'start_row': start_row,
            'start_col': start_col,
            'end_row': end_row,
            'end_col': end_col
        })
    
    @property
    def rows(self) -> int:
        """Get number of rows"""
        return len(self.cells)
    
    @property
    def cols(self) -> int:
        """Get number of columns"""
        return len(self.cells[0]) if self.cells else 0
    
    def __repr__(self):
        return f"TableData(rows={self.rows}, cols={self.cols})"
