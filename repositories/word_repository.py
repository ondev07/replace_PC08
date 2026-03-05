"""Repository for reading and writing Word documents"""
import os
from docx import Document
from docx.shared import RGBColor, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


class WordRepository:
    """Handles reading and writing Word documents"""
    
    @staticmethod
    def read_document(word_path: str) -> Document:
        """
        Read a Word document
        
        Args:
            word_path: Path to Word document
            
        Returns:
            Document object
            
        Raises:
            FileNotFoundError: If file doesn't exist
            Exception: If document is invalid
        """
        if not os.path.exists(word_path):
            raise FileNotFoundError(f"Word file not found: {word_path}")
        
        try:
            return Document(word_path)
        except Exception as e:
            raise Exception(f"Error reading Word document: {str(e)}")
    
    @staticmethod
    def save_document(document: Document, output_path: str) -> None:
        """
        Save a Word document
        
        Args:
            document: Document object to save
            output_path: Path to save the document
            
        Raises:
            Exception: If save operation fails
        """
        try:
            document.save(output_path)
        except Exception as e:
            raise Exception(f"Error saving Word document: {str(e)}")
    
    @staticmethod
    def replace_text_in_document(document: Document, keyword: str, replacement: str) -> int:
        """
        Replace all occurrences of keyword in document while preserving formatting
        
        Args:
            document: Document object
            keyword: Text to find
            replacement: Text to replace with (can contain \n for line breaks)
            
        Returns:
            Number of replacements made
        """
        replace_count = 0
        
        # Replace in paragraphs
        for paragraph in document.paragraphs:
            replace_count += WordRepository._replace_in_paragraph(paragraph, keyword, replacement)
        
        # Replace in tables
        for table in document.tables:
            for row in table.rows:
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        replace_count += WordRepository._replace_in_paragraph(paragraph, keyword, replacement)
        
        # Post-process: split paragraphs with newlines to preserve indentation/bullets
        WordRepository._split_paragraphs_with_newlines(document)
        
        return replace_count
    
    @staticmethod
    def _split_paragraphs_with_newlines(document: Document) -> None:
        """
        Split paragraphs containing newlines into multiple paragraphs.
        Each new paragraph copies the style of the original (preserves bullet points, indentation, etc.)
        
        Args:
            document: Document object
        """
        from copy import deepcopy
        
        # Process main document paragraphs
        paragraphs_to_split = []
        for para in document.paragraphs:
            if '\n' in para.text:
                paragraphs_to_split.append(para)
        
        # Split each paragraph
        for para in paragraphs_to_split:
            WordRepository._split_single_paragraph(para)
        
        # Process paragraphs in tables
        for table in document.tables:
            for row in table.rows:
                for cell in row.cells:
                    paragraphs_to_split = []
                    for para in cell.paragraphs:
                        if '\n' in para.text:
                            paragraphs_to_split.append(para)
                    
                    for para in paragraphs_to_split:
                        WordRepository._split_single_paragraph(para)
    
    @staticmethod
    def _split_single_paragraph(paragraph) -> None:
        """
        Split a single paragraph by newlines, creating new paragraphs with same style and formatting.
        
        Args:
            paragraph: Paragraph object to split
        """
        from copy import deepcopy
        if '\n' not in paragraph.text:
            return
        
        # Get the lines
        lines = paragraph.text.split('\n')
        
        # Get formatting from original paragraph (from first run)
        original_formatting = None
        if paragraph.runs:
            original_formatting = paragraph.runs[0].font
        
        # Get parent element and position
        para_element = paragraph._element
        parent = para_element.getparent()
        para_index = parent.index(para_element)
        
        # Keep only first line in original paragraph
        # Clear all runs and rebuild with first line only
        for run in paragraph.runs:
            r = run._element
            r.getparent().remove(r)
        
        if lines[0]:
            run = paragraph.add_run(lines[0])
            # Apply original formatting
            if original_formatting:
                WordRepository._apply_run_formatting(run, original_formatting)
        
        # Create new paragraphs for remaining lines
        for i, line in enumerate(lines[1:], 1):
            # Deep copy the original paragraph element to preserve all formatting
            new_para_elem = deepcopy(para_element)
            
            # Clear all run elements from new paragraph
            for run_elem in new_para_elem.findall('.//w:r', namespaces={'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}):
                run_elem.getparent().remove(run_elem)
            
            # Insert the new paragraph after current position
            parent.insert(para_index + i, new_para_elem)
            
            # Add text to new paragraph
            if line:
                # Create a new run element
                run_elem = OxmlElement('w:r')
                
                # Copy run properties from original if exists
                if paragraph.runs:
                    orig_run_pr = paragraph.runs[0]._element.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rPr')
                    if orig_run_pr is not None:
                        run_pr_copy = deepcopy(orig_run_pr)
                        run_elem.append(run_pr_copy)
                
                t_elem = OxmlElement('w:t')
                t_elem.text = line
                run_elem.append(t_elem)
                new_para_elem.append(run_elem)
    
    @staticmethod
    def _apply_run_formatting(run, source_font) -> None:
        """
        Apply formatting from source font to run
        
        Args:
            run: Target run
            source_font: Source font object
        """
        if source_font.bold is not None:
            run.font.bold = source_font.bold
        if source_font.italic is not None:
            run.font.italic = source_font.italic
        if source_font.underline is not None:
            run.font.underline = source_font.underline
        if source_font.size is not None:
            run.font.size = source_font.size
        if source_font.name is not None:
            run.font.name = source_font.name
        if source_font.color is not None:
            if source_font.color.rgb is not None:
                run.font.color.rgb = source_font.color.rgb
            elif source_font.color.theme_color is not None:
                run.font.color.theme_color = source_font.color.theme_color
    
    @staticmethod
    def _replace_in_paragraph(paragraph, keyword: str, replacement: str) -> int:
        """
        Replace text in a paragraph while preserving formatting and copying
        color of matched keyword (use majority color) to the replacement text.
        Handles line breaks (\n) in replacement text.
        
        Args:
            paragraph: Paragraph object
            keyword: Text to find
            replacement: Text to replace with
            
        Returns:
            Number of replacements made
        """
        if keyword not in paragraph.text:
            return 0
        
        # Build a list of char infos from runs
        chars = []  # each item: {'char': c, 'font': run.font, 'color': rgb or theme}
        for run in paragraph.runs:
            # determine run color
            color = None
            if run.font.color is not None:
                if run.font.color.rgb is not None:
                    color = run.font.color.rgb
                elif run.font.color.theme_color is not None:
                    color = run.font.color.theme_color
            for c in run.text:
                chars.append({'char': c, 'font': run.font, 'color': color})
        
        full_text = ''.join([c['char'] for c in chars])
        replace_count = 0
        new_chars = []
        i = 0
        while i < len(full_text):
            if full_text.startswith(keyword, i):
                # determine majority color of this occurrence
                segment_colors = [c['color'] for c in chars[i:i+len(keyword)] if c['color'] is not None]
                replacement_color = None
                replacement_highlight = None
                if segment_colors:
                    replacement_color = max(set(segment_colors), key=segment_colors.count)
                else:
                    # default text black
                    from docx.shared import RGBColor
                    replacement_color = RGBColor(0, 0, 0)
                
                # ALWAYS apply green highlight to all replacements
                from docx.enum.text import WD_COLOR_INDEX
                replacement_highlight = WD_COLOR_INDEX.BRIGHT_GREEN
                
                # add replacement characters (keep \n for post-processing)
                for ch in replacement:
                    # use font from first char of keyword segment
                    font = chars[i]['font']
                    new_chars.append({
                        'char': ch,
                        'font': font,
                        'color': replacement_color,
                        'highlight': replacement_highlight,
                        'is_replacement': True
                    })
                replace_count += 1
                i += len(keyword)
            else:
                # copy existing char
                existing = chars[i]
                new_chars.append({'char': existing['char'], 'font': existing['font'], 'color': existing['color'], 'is_replacement': False})
                i += 1
        
        if replace_count == 0:
            return 0
        
        # clear old runs
        for run in paragraph.runs:
            r = run._element
            r.getparent().remove(r)
        
        # rebuild paragraph, grouping contiguous chars with same formatting
        def same_format(a, b):
            return (
                a['font'].bold == b['font'].bold and
                a['font'].italic == b['font'].italic and
                a['font'].underline == b['font'].underline and
                a['font'].size == b['font'].size and
                a['font'].name == b['font'].name and
                a['color'] == b['color'] and
                a['font'].superscript == b['font'].superscript and
                a['font'].subscript == b['font'].subscript
            )
        
        buffer = None
        for char_info in new_chars:
            if buffer is None:
                buffer = char_info.copy()
                buffer['text'] = char_info['char']
            elif same_format(buffer, char_info):
                buffer['text'] += char_info['char']
            else:
                # flush buffer
                run = paragraph.add_run(buffer['text'])
                WordRepository._copy_run_formatting_from_info(buffer, run)
                buffer = char_info.copy()
                buffer['text'] = char_info['char']
        
        if buffer:
            run = paragraph.add_run(buffer['text'])
            WordRepository._copy_run_formatting_from_info(buffer, run)
        
        return replace_count
    
    @staticmethod
    def _copy_run_formatting_from_info(info, target_run) -> None:
        """
        Copy formatting based on the info dictionary to target run.
        """
        src_font = info['font']
        if src_font.bold is not None:
            target_run.font.bold = src_font.bold
        if src_font.italic is not None:
            target_run.font.italic = src_font.italic
        if src_font.underline is not None:
            target_run.font.underline = src_font.underline
        if src_font.size is not None:
            target_run.font.size = src_font.size
        if src_font.name is not None:
            target_run.font.name = src_font.name
        
        # CRITICAL: Copy superscript/subscript formatting
        if src_font.superscript is not None:
            target_run.font.superscript = src_font.superscript
        if src_font.subscript is not None:
            target_run.font.subscript = src_font.subscript
        
        # apply color override if provided
        if info.get('color') is not None:
            target_run.font.color.rgb = info['color']
        else:
            # copy original color if any
            if src_font.color is not None:
                if src_font.color.rgb is not None:
                    target_run.font.color.rgb = src_font.color.rgb
                elif src_font.color.theme_color is not None:
                    target_run.font.color.theme_color = src_font.color.theme_color
        # apply highlight if override provided
        if info.get('highlight') is not None:
            target_run.font.highlight_color = info['highlight']
        else:
            # copy highlight from source if exists
            if hasattr(src_font, 'highlight_color') and src_font.highlight_color is not None:
                target_run.font.highlight_color = src_font.highlight_color
    
    @staticmethod
    def _copy_run_formatting(source_run, target_run) -> None:
        """
        Copy all formatting from source run to target run
        
        Args:
            source_run: Source run with formatting
            target_run: Target run to apply formatting to
        """
        # Copy font properties
        if source_run.font.bold is not None:
            target_run.font.bold = source_run.font.bold
        
        if source_run.font.italic is not None:
            target_run.font.italic = source_run.font.italic
        
        if source_run.font.underline is not None:
            target_run.font.underline = source_run.font.underline
        
        if source_run.font.size is not None:
            target_run.font.size = source_run.font.size
        
        if source_run.font.name is not None:
            target_run.font.name = source_run.font.name
        
        # CRITICAL: Copy superscript/subscript formatting
        if source_run.font.superscript is not None:
            target_run.font.superscript = source_run.font.superscript
        
        if source_run.font.subscript is not None:
            target_run.font.subscript = source_run.font.subscript
        
        if source_run.font.color.rgb is not None:
            target_run.font.color.rgb = source_run.font.color.rgb
        
        if source_run.font.color.theme_color is not None:
            target_run.font.color.theme_color = source_run.font.color.theme_color
        
        # Copy background color
        if hasattr(source_run.font, 'highlight_color') and source_run.font.highlight_color is not None:
            target_run.font.highlight_color = source_run.font.highlight_color
    
    @staticmethod
    def replace_table_with_formatting(document: Document, table_index: int, table_data) -> None:
        """
        Replace entire table with new data and formatting from Excel
        
        Args:
            document: Document object
            table_index: Index of table to replace (0-based)
            table_data: TableData object with cells and formatting
            
        Raises:
            IndexError: If table_index is out of range
        """
        from models import TableData
        
        if table_index >= len(document.tables):
            raise IndexError(f"Table index {table_index} out of range. Document has {len(document.tables)} tables.")
        
        old_table = document.tables[table_index]
        
        # Get position of old table
        tbl_element = old_table._element
        parent = tbl_element.getparent()
        table_position = parent.index(tbl_element)
        
        # Remove old table
        parent.remove(tbl_element)
        
        # Create new table
        new_table = document.add_table(rows=table_data.rows, cols=table_data.cols)
        
        # Move new table to correct position
        new_tbl_element = new_table._element
        document._body._body.remove(new_tbl_element)
        parent.insert(table_position, new_tbl_element)
        
        # Populate data and formatting
        for row_idx, row_data in enumerate(table_data.cells):
            for col_idx, cell_data in enumerate(row_data):
                cell = new_table.rows[row_idx].cells[col_idx]
                
                # Set cell text
                cell.text = cell_data.value
                
                # Apply formatting
                WordRepository._apply_cell_formatting(cell, cell_data.format)
        
        # Apply merged cells
        for merge_range in table_data.merge_ranges:
            try:
                start_cell = new_table.rows[merge_range['start_row']].cells[merge_range['start_col']]
                end_cell = new_table.rows[merge_range['end_row']].cells[merge_range['end_col']]
                start_cell.merge(end_cell)
            except Exception:
                # Skip if merge fails
                pass
    
    @staticmethod
    def _apply_cell_formatting(cell, cell_format) -> None:
        """
        Apply formatting to a Word table cell
        
        Args:
            cell: Word table cell
            cell_format: CellFormat object
        """
        from docx.oxml.ns import qn
        
        # Apply formatting to all paragraphs in cell
        for paragraph in cell.paragraphs:
            # Alignment - horizontal
            if cell_format.alignment_horizontal:
                if cell_format.alignment_horizontal == 'center':
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                elif cell_format.alignment_horizontal == 'right':
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                elif cell_format.alignment_horizontal == 'left':
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
            
            # Alignment - vertical (applied to cell, not paragraph)
            if cell_format.alignment_vertical:
                tcPr = cell._element.get_or_add_tcPr()
                vAlign = qn('w:vAlign')
                # Find existing vAlign element
                existing_vAlign = tcPr.find(vAlign)
                if existing_vAlign is not None:
                    tcPr.remove(existing_vAlign)
                # Add new vAlign element
                new_vAlign = OxmlElement('w:vAlign')
                if cell_format.alignment_vertical == 'center':
                    new_vAlign.set(qn('w:val'), 'center')
                elif cell_format.alignment_vertical == 'bottom':
                    new_vAlign.set(qn('w:val'), 'bottom')
                elif cell_format.alignment_vertical == 'top':
                    new_vAlign.set(qn('w:val'), 'top')
                tcPr.append(new_vAlign)
            
            # Apply font formatting to all runs
            for run in paragraph.runs:
                if cell_format.font_name:
                    run.font.name = cell_format.font_name
                
                if cell_format.font_size:
                    run.font.size = Pt(cell_format.font_size)
                
                if cell_format.font_bold:
                    run.font.bold = True
                
                if cell_format.font_italic:
                    run.font.italic = True
                
                # Font color
                if cell_format.font_color:
                    try:
                        rgb_hex = cell_format.font_color
                        r = int(rgb_hex[0:2], 16)
                        g = int(rgb_hex[2:4], 16)
                        b = int(rgb_hex[4:6], 16)
                        run.font.color.rgb = RGBColor(r, g, b)
                    except Exception:
                        pass
        
        # Background color (shading)
        if cell_format.bg_color:
            try:
                WordRepository._set_cell_background(cell, cell_format.bg_color)
            except Exception:
                pass
        
        # Borders
        WordRepository._set_cell_borders(cell, cell_format)
    
    @staticmethod
    def _set_cell_background(cell, rgb_hex: str) -> None:
        """
        Set background color for a cell
        
        Args:
            cell: Word table cell
            rgb_hex: RGB color in hex format (RRGGBB)
        """
        shading_elm = OxmlElement('w:shd')
        shading_elm.set(qn('w:fill'), rgb_hex)
        cell._element.get_or_add_tcPr().append(shading_elm)
    
    @staticmethod
    def _set_cell_borders(cell, cell_format) -> None:
        """
        Set borders for a cell
        
        Args:
            cell: Word table cell
            cell_format: CellFormat object
        """
        tc = cell._element
        tcPr = tc.get_or_add_tcPr()
        
        # Create borders element
        tcBorders = OxmlElement('w:tcBorders')
        
        def add_border(border_name: str, border_info: dict):
            """Add a border to the cell"""
            if border_info:
                border = OxmlElement(f'w:{border_name}')
                # Map Excel border styles to Word
                style_map = {
                    'thin': 'single',
                    'medium': 'single',
                    'thick': 'thick',
                    'double': 'double',
                    'dotted': 'dotted',
                    'dashed': 'dashed'
                }
                excel_style = border_info.get('style', 'thin')
                word_style = style_map.get(excel_style, 'single')
                
                border.set(qn('w:val'), word_style)
                border.set(qn('w:sz'), '4')  # Border size
                border.set(qn('w:space'), '0')
                border.set(qn('w:color'), border_info.get('color', '000000'))
                tcBorders.append(border)
        
        # Add borders if they exist
        if cell_format.border_top:
            add_border('top', cell_format.border_top)
        if cell_format.border_bottom:
            add_border('bottom', cell_format.border_bottom)
        if cell_format.border_left:
            add_border('left', cell_format.border_left)
        if cell_format.border_right:
            add_border('right', cell_format.border_right)
        
        # Only add borders element if we have borders
        if len(tcBorders) > 0:
            tcPr.append(tcBorders)
    
    @staticmethod
    def find_table_by_bookmark(document: Document, bookmark_name: str) -> tuple:
        """
        Find a table in document by bookmark name
        
        Args:
            document: Document object
            bookmark_name: Name of the bookmark
            
        Returns:
            Tuple of (table_object, table_index) or (None, -1) if not found
        """
        from docx.oxml.ns import qn
        
        # Get the document XML element
        doc_element = document._element
        
        # Find bookmarkStart and bookmarkEnd with matching name
        bookmark_start = None
        bookmark_end = None
        
        for elem in doc_element.iter(qn('w:bookmarkStart')):
            if elem.get(qn('w:name')) == bookmark_name:
                bookmark_start = elem
                break
        
        if bookmark_start is None:
            return None, -1
        
        # Find corresponding bookmarkEnd
        bookmark_id = bookmark_start.get(qn('w:id'))
        for elem in doc_element.iter(qn('w:bookmarkEnd')):
            if elem.get(qn('w:id')) == bookmark_id:
                bookmark_end = elem
                break
        
        if bookmark_end is None:
            return None, -1
        
        # Find all elements between bookmarkStart and bookmarkEnd
        in_range = False
        for elem in doc_element.iter():
            if elem == bookmark_start:
                in_range = True
                continue
            
            if elem == bookmark_end:
                break
            
            if in_range and elem.tag == qn('w:tbl'):
                # Found table inside bookmark range
                for idx, table in enumerate(document.tables):
                    if table._element == elem:
                        return table, idx
        
        return None, -1
    
    @staticmethod
    def get_all_bookmarks(document: Document) -> list:
        """
        Get list of all bookmark names in document
        
        Args:
            document: Document object
            
        Returns:
            List of bookmark names
        """
        from docx.oxml.ns import qn
        
        bookmarks = []
        doc_element = document._element
        
        for elem in doc_element.iter(qn('w:bookmarkStart')):
            name = elem.get(qn('w:name'))
            if name:
                bookmarks.append(name)
        
        return bookmarks
    
    @staticmethod
    def find_table_by_placeholder(document: Document, placeholder_text: str) -> tuple:
        """
        Find a table in document by placeholder text inside it
        
        Args:
            document: Document object
            placeholder_text: Text to search for (e.g., '[TABLE_NGUON_NUOC]')
            
        Returns:
            Tuple of (table_object, table_index) or (None, -1) if not found
        """
        # Search through all tables
        for table_idx, table in enumerate(document.tables):
            # Search through all cells in table
            for row in table.rows:
                for cell in row.cells:
                    # Check all paragraphs in cell
                    for paragraph in cell.paragraphs:
                        if placeholder_text in paragraph.text:
                            return table, table_idx
        
        return None, -1
    
    @staticmethod
    def replace_table_by_placeholder(document: Document, placeholder_text: str, table_data) -> None:
        """
        Replace table by placeholder text with new data and formatting from Excel
        Removes old table and creates new one with exact Excel structure and formatting
        Preserves table width, margins, and style from original
        
        Args:
            document: Document object
            placeholder_text: Placeholder text marking the table (e.g., '[TABLE_NGUON_NUOC]')
            table_data: TableData object with cells and formatting
            
        Raises:
            ValueError: If placeholder not found or is not in a table
        """
        from docx.oxml.ns import qn
        
        table, table_index = WordRepository.find_table_by_placeholder(document, placeholder_text)
        
        if table is None:
            raise ValueError(f"Placeholder '{placeholder_text}' not found in any table in document")
        
        # Save original table XML properties (width, margins, borders, shading, style)
        orig_tbl_element = table._element
        orig_tbl_pr = orig_tbl_element.tblPr
        
        # Clone tblPr to preserve all properties
        from copy import deepcopy
        saved_tbl_pr = deepcopy(orig_tbl_pr)
        
        # Get table position
        parent = orig_tbl_element.getparent()
        table_position = parent.index(orig_tbl_element)
        
        # Remove old table
        parent.remove(orig_tbl_element)
        
        # Create new table with exact data dimensions
        new_table = document.add_table(rows=table_data.rows, cols=table_data.cols)
        new_tbl_element = new_table._element
        
        # Move new table to original position
        document._body._body.remove(new_tbl_element)
        parent.insert(table_position, new_tbl_element)
        
        # Restore original table properties (width, margins, style, borders, etc.)
        new_tbl_pr = new_tbl_element.tblPr
        # Clear new properties and use saved ones
        for child in list(new_tbl_pr):
            new_tbl_pr.remove(child)
        for child in list(saved_tbl_pr):
            new_tbl_pr.append(deepcopy(child))
        
        # Populate all cells with data and formatting
        for row_idx, row_data in enumerate(table_data.cells):
            for col_idx, cell_data in enumerate(row_data):
                cell = new_table.rows[row_idx].cells[col_idx]
                
                # Clear cell content completely
                for element in cell._element:
                    cell._element.remove(element)
                
                # Add paragraph and handle line breaks
                paragraph = cell.add_paragraph()
                
                if cell_data.value:
                    # Split by newlines and add runs with breaks
                    lines = cell_data.value.split('\n')
                    for i, line in enumerate(lines):
                        if i > 0:
                            # Add line break before subsequent lines
                            paragraph.add_run().add_break()
                        if line:
                            paragraph.add_run(line)
                
                # Apply formatting
                WordRepository._apply_cell_formatting(cell, cell_data.format)
        
        # Apply merged cells from Excel exactly as they are
        for merge_range in table_data.merge_ranges:
            try:
                start_row = merge_range['start_row']
                start_col = merge_range['start_col']
                end_row = merge_range['end_row']
                end_col = merge_range['end_col']
                
                # Only merge if cell exists and not already merged
                if (start_row < len(new_table.rows) and 
                    start_col < len(new_table.rows[start_row].cells) and
                    end_row < len(new_table.rows) and
                    end_col < len(new_table.rows[end_row].cells)):
                    
                    start_cell = new_table.rows[start_row].cells[start_col]
                    end_cell = new_table.rows[end_row].cells[end_col]
                    start_cell.merge(end_cell)
            except Exception:
                # Skip if merge fails
                pass
    
    @staticmethod
    def replace_table_by_bookmark(document: Document, bookmark_name: str, table_data) -> None:
        """
        Replace table by bookmark name with new data and formatting from Excel
        
        Args:
            document: Document object
            bookmark_name: Name of the bookmark marking the table
            table_data: TableData object with cells and formatting
            
        Raises:
            ValueError: If bookmark not found or is not a table
        """
        table, table_index = WordRepository.find_table_by_bookmark(document, bookmark_name)
        
        if table is None:
            raise ValueError(f"Bookmark '{bookmark_name}' not found in document")
        
        # Remove old table
        tbl_element = table._element
        parent = tbl_element.getparent()
        table_position = parent.index(tbl_element)
        parent.remove(tbl_element)
        
        # Create new table
        new_table = document.add_table(rows=table_data.rows, cols=table_data.cols)
        
        # Move new table to correct position
        new_tbl_element = new_table._element
        document._body._body.remove(new_tbl_element)
        parent.insert(table_position, new_tbl_element)
        
        # Populate data and formatting
        for row_idx, row_data in enumerate(table_data.cells):
            for col_idx, cell_data in enumerate(row_data):
                cell = new_table.rows[row_idx].cells[col_idx]
                
                # Set cell text
                cell.text = cell_data.value
                
                # Apply formatting
                WordRepository._apply_cell_formatting(cell, cell_data.format)
        
        # Apply merged cells
        for merge_range in table_data.merge_ranges:
            try:
                start_cell = new_table.rows[merge_range['start_row']].cells[merge_range['start_col']]
                end_cell = new_table.rows[merge_range['end_row']].cells[merge_range['end_col']]
                start_cell.merge(end_cell)
            except Exception:
                # Skip if merge fails
                pass

