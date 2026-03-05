"""Service for handling text replacement"""
import os
from repositories import ExcelRepository, WordRepository


class ReplaceService:
    """Service for coordinating text replacement operations"""
    
    def __init__(self):
        self.excel_repo = ExcelRepository()
        self.word_repo = WordRepository()
    
    def process_replacement(
        self,
        excel_path: str,
        word_path: str,
        output_path: str,
        output_filename: str
    ) -> list:
        """
        Process text replacement from Excel data into Word document
        
        Args:
            excel_path: Path to Excel file with replacement data
            word_path: Path to Word template file
            output_path: Directory to save output file
            output_filename: Name of output file (without extension)
            
        Returns:
            List of ReplaceItem objects with replace_count filled
            
        Raises:
            Exception: If any operation fails
        """
        # Read replacement items from Excel
        replace_items = self.excel_repo.read_replace_items(excel_path)
        
        # Validate items
        is_valid, empty_keywords = self.excel_repo.validate_replace_items(replace_items)
        if not is_valid:
            raise Exception(f"Empty values found for keywords: {', '.join(empty_keywords)}")
        
        # Read Word document
        document = self.word_repo.read_document(word_path)
        
        # Perform replacements
        for item in replace_items:
            count = self.word_repo.replace_text_in_document(
                document,
                item.keyword,
                item.value
            )
            item.replace_count = count
        
        # Save document
        full_output_filename = output_filename if output_filename.endswith('.docx') else f"{output_filename}.docx"
        output_file = os.path.join(output_path, full_output_filename)
        self.word_repo.save_document(document, output_file)
        
        return replace_items
    
    def get_default_excel_path(self, base_path: str) -> str:
        """
        Get default Excel path
        
        Args:
            base_path: Base directory path
            
        Returns:
            Path to default Excel file if exists, else empty string
        """
        default_excel = os.path.join(base_path, "PC08_text_repalce.xlsx")
        if os.path.exists(default_excel):
            return default_excel
        return ""
    
    def get_default_word_path(self, base_path: str) -> str:
        """
        Get default Word path
        
        Args:
            base_path: Base directory path
            
        Returns:
            Path to default Word file if exists, else empty string
        """
        default_word = os.path.join(base_path, "PC08_template.docx")
        if os.path.exists(default_word):
            return default_word
        return ""
    
    def process_table_replacement(
        self,
        excel_path: str,
        sheet_name: str,
        word_path: str,
        table_index: int,
        output_path: str,
        output_filename: str
    ) -> str:
        """
        Replace table in Word document with data from Excel sheet
        
        Args:
            excel_path: Path to Excel file
            sheet_name: Name of sheet containing table data
            word_path: Path to Word template file
            table_index: Index of table to replace (0-based)
            output_path: Directory to save output file
            output_filename: Name of output file (without extension)
            
        Returns:
            Path to output file
            
        Raises:
            Exception: If any operation fails
        """
        # Read table data from Excel
        table_data = self.excel_repo.read_table_data(excel_path, sheet_name)
        
        # Read Word document
        document = self.word_repo.read_document(word_path)
        
        # Replace table with formatting
        self.word_repo.replace_table_with_formatting(document, table_index, table_data)
        
        # Save document
        full_output_filename = output_filename if output_filename.endswith('.docx') else f"{output_filename}.docx"
        output_file = os.path.join(output_path, full_output_filename)
        self.word_repo.save_document(document, output_file)
        
        return output_file
    
    def process_combined_replacement(
        self,
        excel_path: str,
        word_path: str,
        output_path: str,
        output_filename: str,
        table_replacements: list = None
    ) -> tuple:
        """
        Process both text and table replacements in one operation
        
        Args:
            excel_path: Path to Excel file
            word_path: Path to Word template file
            output_path: Directory to save output file
            output_filename: Name of output file
            table_replacements: List of dicts with 'sheet_name' and 'table_index'
                               e.g., [{'sheet_name': 'Nguồn nước', 'table_index': 0}]
            
        Returns:
            Tuple of (replace_items, output_file_path)
            
        Raises:
            Exception: If any operation fails
        """
        # Read replacement items from "Thông tin" sheet
        replace_items = self.excel_repo.read_replace_items(excel_path)
        
        # Validate items
        is_valid, empty_keywords = self.excel_repo.validate_replace_items(replace_items)
        if not is_valid:
            raise Exception(f"Empty values found for keywords: {', '.join(empty_keywords)}")
        
        # Read Word document
        document = self.word_repo.read_document(word_path)
        
        # Perform text replacements
        for item in replace_items:
            count = self.word_repo.replace_text_in_document(
                document,
                item.keyword,
                item.value
            )
            item.replace_count = count
        
        # Perform table replacements if specified
        if table_replacements:
            for table_replacement in table_replacements:
                sheet_name = table_replacement.get('sheet_name')
                placeholder_text = table_replacement.get('placeholder_text')
                
                if sheet_name and placeholder_text:
                    table_data = self.excel_repo.read_table_data(excel_path, sheet_name)
                    self.word_repo.replace_table_by_placeholder(document, placeholder_text, table_data)
        
        # Save document
        full_output_filename = output_filename if output_filename.endswith('.docx') else f"{output_filename}.docx"
        output_file = os.path.join(output_path, full_output_filename)
        self.word_repo.save_document(document, output_file)
        
        return replace_items, output_file
