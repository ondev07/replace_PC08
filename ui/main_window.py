"""Main UI window for the application"""
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import os
from services import ReplaceService
from repositories import ExcelRepository


class MainWindow:
    """Main application window"""
    
    def __init__(self, root: tk.Tk, base_path: str):
        self.root = root
        self.base_path = base_path
        self.service = ReplaceService()
        self.excel_repo = ExcelRepository()
        
        # Variables
        self.excel_path = tk.StringVar(value=self.service.get_default_excel_path(base_path))
        self.word_path = tk.StringVar(value=self.service.get_default_word_path(base_path))
        self.output_path = tk.StringVar(value=base_path)
        self.output_filename = tk.StringVar(value="PC08_output")
        
        # Table replacement variables
        self.enable_table_replacement = tk.BooleanVar(value=False)
        
        # Bảng 1: Nguồn nước
        self.table1_sheet_name = tk.StringVar(value="Nguồn nước")
        self.table1_placeholder_text = tk.StringVar(value="[TABLE_NGUON_NUOC]")
        
        # Bảng 2: Đặc điểm kiến trúc
        self.table2_sheet_name = tk.StringVar(value="Đặc điểm kiến trúc xây dựng")
        self.table2_placeholder_text = tk.StringVar(value="[TABLE_KIEN_TRUC]")
        
        # Bảng 3: Phương tiện
        self.table3_sheet_name = tk.StringVar(value="Phương tiện CC, CNCH")
        self.table3_placeholder_text = tk.StringVar(value="[TABLE_PHUONG_TIEN]")
        
        # Bảng 4: Thống kê
        self.table4_sheet_name = tk.StringVar(value="Thống kê hệ thống PCCC")
        self.table4_placeholder_text = tk.StringVar(value="[TABLE_THONG_KE]")
        
        self.last_results = None
        
        # Configure window
        self.root.title("PC08 Text Replacer")
        self.root.geometry("800x600")
        
        self.setup_ui()
    
    def setup_ui(self):
        """Setup the user interface with tabs"""
        # Create notebook (tabbed interface)
        notebook = ttk.Notebook(self.root)
        notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # Tab 1: Single File Processing
        single_frame = ttk.Frame(notebook, padding="10")
        notebook.add(single_frame, text="Single File Processing")
        self.setup_single_file_ui(single_frame)
        
        # Tab 2: Batch Processing
        batch_frame = ttk.Frame(notebook, padding="10")
        notebook.add(batch_frame, text="Batch Processing")
        self.setup_batch_processing_ui(batch_frame)
        
        # Configure grid
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
    
    def setup_single_file_ui(self, parent_frame):
        """Setup single file processing tab"""
        main_frame = ttk.Frame(parent_frame)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Excel selection
        ttk.Label(main_frame, text="Excel File (PC08_text_repalce.xlsx):").grid(
            row=0, column=0, sticky=tk.W, pady=5
        )
        excel_frame = ttk.Frame(main_frame)
        excel_frame.grid(row=0, column=1, sticky=(tk.W, tk.E), pady=5)
        excel_frame.columnconfigure(0, weight=1)
        
        ttk.Entry(excel_frame, textvariable=self.excel_path).grid(
            row=0, column=0, sticky=(tk.W, tk.E), padx=(0, 5)
        )
        ttk.Button(excel_frame, text="Browse", command=self.browse_excel).grid(
            row=0, column=1
        )
        
        # Word selection
        ttk.Label(main_frame, text="Word File (PC08_template.docx):").grid(
            row=1, column=0, sticky=tk.W, pady=5
        )
        word_frame = ttk.Frame(main_frame)
        word_frame.grid(row=1, column=1, sticky=(tk.W, tk.E), pady=5)
        word_frame.columnconfigure(0, weight=1)
        
        ttk.Entry(word_frame, textvariable=self.word_path).grid(
            row=0, column=0, sticky=(tk.W, tk.E), padx=(0, 5)
        )
        ttk.Button(word_frame, text="Browse", command=self.browse_word).grid(
            row=0, column=1
        )
        
        # Output path
        ttk.Label(main_frame, text="Save Location:").grid(
            row=2, column=0, sticky=tk.W, pady=5
        )
        output_path_frame = ttk.Frame(main_frame)
        output_path_frame.grid(row=2, column=1, sticky=(tk.W, tk.E), pady=5)
        output_path_frame.columnconfigure(0, weight=1)
        
        ttk.Entry(output_path_frame, textvariable=self.output_path).grid(
            row=0, column=0, sticky=(tk.W, tk.E), padx=(0, 5)
        )
        ttk.Button(output_path_frame, text="Browse", command=self.browse_output_path).grid(
            row=0, column=1
        )
        
        # Output filename
        ttk.Label(main_frame, text="Output Filename:").grid(
            row=3, column=0, sticky=tk.W, pady=5
        )
        ttk.Entry(main_frame, textvariable=self.output_filename).grid(
            row=3, column=1, sticky=(tk.W, tk.E), pady=5
        )
        
        # Separator
        ttk.Separator(main_frame, orient='horizontal').grid(
            row=4, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=15
        )
        
        # Table replacement section
        ttk.Label(main_frame, text="Table Replacement (Optional):", font=("Arial", 10, "bold")).grid(
            row=5, column=0, columnspan=2, sticky=tk.W, pady=(5, 10)
        )
        
        # Enable table replacement checkbox
        ttk.Checkbutton(
            main_frame,
            text="Replace tables from Excel sheets",
            variable=self.enable_table_replacement,
            command=self.toggle_table_options
        ).grid(row=6, column=0, columnspan=2, sticky=tk.W, pady=5)
        
        # Create table configuration entries
        self.table_entries = []
        tables_config = [
            (self.table1_sheet_name, self.table1_placeholder_text, "Bảng 1: Nguồn nước"),
            (self.table2_sheet_name, self.table2_placeholder_text, "Bảng 2: Đặc điểm kiến trúc"),
            (self.table3_sheet_name, self.table3_placeholder_text, "Bảng 3: Phương tiện CC, CNCH"),
            (self.table4_sheet_name, self.table4_placeholder_text, "Bảng 4: Thống kê PCCC"),
        ]
        
        current_row = 7
        for sheet_var, placeholder_var, label_text in tables_config:
            # Label
            ttk.Label(main_frame, text=label_text, font=("Arial", 9, "bold")).grid(
                row=current_row, column=0, columnspan=2, sticky=tk.W, pady=(8, 3)
            )
            current_row += 1
            
            # Sheet name
            ttk.Label(main_frame, text="  Sheet Name:").grid(
                row=current_row, column=0, sticky=tk.W, padx=(20, 5), pady=2
            )
            sheet_entry = ttk.Entry(main_frame, textvariable=sheet_var, state='disabled', width=50)
            sheet_entry.grid(row=current_row, column=1, sticky=(tk.W, tk.E), pady=2)
            current_row += 1
            
            # Placeholder text
            ttk.Label(main_frame, text="  Placeholder:").grid(
                row=current_row, column=0, sticky=tk.W, padx=(20, 5), pady=2
            )
            placeholder_entry = ttk.Entry(main_frame, textvariable=placeholder_var, state='disabled', width=50)
            placeholder_entry.grid(row=current_row, column=1, sticky=(tk.W, tk.E), pady=2)
            current_row += 1
            
            self.table_entries.append((sheet_entry, placeholder_entry))
        
        # Action buttons
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=current_row, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=20)
        button_frame.columnconfigure(0, weight=1)
        
        ttk.Button(button_frame, text="Start Replacement", command=self.perform_replacement).pack(
            side=tk.LEFT, padx=5
        )
        ttk.Button(button_frame, text="Clear", command=self.clear_form).pack(
            side=tk.LEFT, padx=5
        )
        
        # Results section
        ttk.Label(main_frame, text="Replacement Results:", font=("Arial", 10, "bold")).grid(
            row=current_row+1, column=0, columnspan=2, sticky=tk.W, pady=(20, 5)
        )
        
        # Results frame with scrollbar
        results_frame = ttk.Frame(main_frame)
        results_frame.grid(row=current_row+2, column=0, columnspan=2, sticky=(tk.W, tk.E, tk.N, tk.S), pady=5)
        results_frame.columnconfigure(0, weight=1)
        results_frame.rowconfigure(0, weight=1)
        
        main_frame.rowconfigure(current_row+2, weight=1)
        
        # Treeview for results
        scrollbar = ttk.Scrollbar(results_frame)
        scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))
        
        self.results_tree = ttk.Treeview(
            results_frame,
            columns=("Keyword", "Value", "Replacement Count"),
            height=15,
            yscrollcommand=scrollbar.set
        )
        scrollbar.config(command=self.results_tree.yview)
        
        self.results_tree.column("#0", width=0, stretch=tk.NO)
        self.results_tree.column("Keyword", anchor=tk.W, width=200)
        self.results_tree.column("Value", anchor=tk.W, width=300)
        self.results_tree.column("Replacement Count", anchor=tk.CENTER, width=150)
        
        self.results_tree.heading("#0", text="", anchor=tk.W)
        self.results_tree.heading("Keyword", text="Keyword", anchor=tk.W)
        self.results_tree.heading("Value", text="Value", anchor=tk.W)
        self.results_tree.heading("Replacement Count", text="Replacement Count", anchor=tk.CENTER)
        
        self.results_tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
    
    def setup_batch_processing_ui(self, parent_frame):
        """Setup batch processing tab"""
        main_frame = ttk.Frame(parent_frame)
        main_frame.pack(fill=tk.BOTH, expand=True)
        main_frame.columnconfigure(1, weight=1)
        
        # Template Word file selection
        ttk.Label(main_frame, text="Template Word File:").grid(
            row=0, column=0, sticky=tk.W, pady=5
        )
        batch_word_frame = ttk.Frame(main_frame)
        batch_word_frame.grid(row=0, column=1, sticky=(tk.W, tk.E), pady=5)
        batch_word_frame.columnconfigure(0, weight=1)
        
        self.batch_template_path = tk.StringVar(value=self.word_path.get())
        ttk.Entry(batch_word_frame, textvariable=self.batch_template_path).grid(
            row=0, column=0, sticky=(tk.W, tk.E), padx=(0, 5)
        )
        ttk.Button(batch_word_frame, text="Browse", command=self.browse_batch_template).grid(
            row=0, column=1
        )
        
        # Excel files selection
        ttk.Label(main_frame, text="Excel Files Directory:").grid(
            row=1, column=0, sticky=tk.W, pady=5
        )
        batch_excel_frame = ttk.Frame(main_frame)
        batch_excel_frame.grid(row=1, column=1, sticky=(tk.W, tk.E), pady=5)
        batch_excel_frame.columnconfigure(0, weight=1)
        
        self.batch_excel_dir = tk.StringVar(value=self.base_path)
        ttk.Entry(batch_excel_frame, textvariable=self.batch_excel_dir).grid(
            row=0, column=0, sticky=(tk.W, tk.E), padx=(0, 5)
        )
        ttk.Button(batch_excel_frame, text="Browse", command=self.browse_batch_excel_dir).grid(
            row=0, column=1
        )
        
        # Output directory selection
        ttk.Label(main_frame, text="Output Directory:").grid(
            row=2, column=0, sticky=tk.W, pady=5
        )
        batch_output_frame = ttk.Frame(main_frame)
        batch_output_frame.grid(row=2, column=1, sticky=(tk.W, tk.E), pady=5)
        batch_output_frame.columnconfigure(0, weight=1)
        
        self.batch_output_dir = tk.StringVar(value=self.base_path)
        ttk.Entry(batch_output_frame, textvariable=self.batch_output_dir).grid(
            row=0, column=0, sticky=(tk.W, tk.E), padx=(0, 5)
        )
        ttk.Button(batch_output_frame, text="Browse", command=self.browse_batch_output_dir).grid(
            row=0, column=1
        )
        
        # Enable table replacement checkbox
        ttk.Checkbutton(
            main_frame,
            text="Replace tables from Excel sheets",
            variable=self.enable_table_replacement,
            command=self.toggle_table_options_batch
        ).grid(row=3, column=0, columnspan=2, sticky=tk.W, pady=10)
        
        # Create table configuration entries (same as single file tab)
        self.batch_table_entries = []
        tables_config = [
            (self.table1_sheet_name, self.table1_placeholder_text, "Bảng 1: Nguồn nước"),
            (self.table2_sheet_name, self.table2_placeholder_text, "Bảng 2: Đặc điểm kiến trúc"),
            (self.table3_sheet_name, self.table3_placeholder_text, "Bảng 3: Phương tiện CC, CNCH"),
            (self.table4_sheet_name, self.table4_placeholder_text, "Bảng 4: Thống kê PCCC"),
        ]
        
        current_row = 4
        for sheet_var, placeholder_var, label_text in tables_config:
            # Label
            ttk.Label(main_frame, text=label_text, font=("Arial", 9, "bold")).grid(
                row=current_row, column=0, columnspan=2, sticky=tk.W, pady=(8, 3)
            )
            current_row += 1
            
            # Sheet name
            ttk.Label(main_frame, text="  Sheet Name:").grid(
                row=current_row, column=0, sticky=tk.W, padx=(20, 5), pady=2
            )
            sheet_entry = ttk.Entry(main_frame, textvariable=sheet_var, state='disabled', width=60)
            sheet_entry.grid(row=current_row, column=1, sticky=(tk.W, tk.E), pady=2)
            current_row += 1
            
            # Placeholder text
            ttk.Label(main_frame, text="  Placeholder:").grid(
                row=current_row, column=0, sticky=tk.W, padx=(20, 5), pady=2
            )
            placeholder_entry = ttk.Entry(main_frame, textvariable=placeholder_var, state='disabled', width=60)
            placeholder_entry.grid(row=current_row, column=1, sticky=(tk.W, tk.E), pady=2)
            current_row += 1
            
            self.batch_table_entries.append((sheet_entry, placeholder_entry))
        
        # Process button
        ttk.Button(main_frame, text="Process All Files", command=self.perform_batch_replacement).grid(
            row=current_row, column=0, columnspan=2, sticky=tk.W, padx=5, pady=10
        )
        
        # Progress section
        ttk.Label(main_frame, text="Processing Progress:", font=("Arial", 10, "bold")).grid(
            row=current_row+1, column=0, columnspan=2, sticky=tk.W, pady=(20, 5)
        )
        
        # Progress frame with scrollbar
        progress_frame = ttk.Frame(main_frame)
        progress_frame.grid(row=current_row+2, column=0, columnspan=2, sticky=(tk.W, tk.E, tk.N, tk.S), pady=5)
        progress_frame.columnconfigure(0, weight=1)
        progress_frame.rowconfigure(0, weight=1)
        
        main_frame.rowconfigure(current_row+2, weight=1)
        
        # Treeview for progress
        scrollbar = ttk.Scrollbar(progress_frame)
        scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))
        
        self.batch_progress_tree = ttk.Treeview(
            progress_frame,
            columns=("Status", "Details"),
            height=15,
            yscrollcommand=scrollbar.set
        )
        scrollbar.config(command=self.batch_progress_tree.yview)
        
        self.batch_progress_tree.column("#0", width=200, stretch=tk.NO)
        self.batch_progress_tree.column("Status", anchor=tk.CENTER, width=100)
        self.batch_progress_tree.column("Details", anchor=tk.W, width=400)
        
        self.batch_progress_tree.heading("#0", text="Excel File", anchor=tk.W)
        self.batch_progress_tree.heading("Status", text="Status", anchor=tk.CENTER)
        self.batch_progress_tree.heading("Details", text="Details", anchor=tk.W)
        
        self.batch_progress_tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
    
    def browse_excel(self):
        """Browse for Excel file"""
        file_path = filedialog.askopenfilename(
            initialdir=self.base_path,
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")],
            title="Select Excel file"
        )
        if file_path:
            self.excel_path.set(file_path)
    
    def browse_word(self):
        """Browse for Word file"""
        file_path = filedialog.askopenfilename(
            initialdir=self.base_path,
            filetypes=[("Word files", "*.docx"), ("All files", "*.*")],
            title="Select Word file"
        )
        if file_path:
            self.word_path.set(file_path)
    
    def browse_output_path(self):
        """Browse for output directory"""
        dir_path = filedialog.askdirectory(
            initialdir=self.output_path.get(),
            title="Select output directory"
        )
        if dir_path:
            self.output_path.set(dir_path)
    
    def toggle_table_options(self):
        """Enable/disable table replacement options"""
        state = 'normal' if self.enable_table_replacement.get() else 'disabled'
        for sheet_entry, placeholder_entry in self.table_entries:
            sheet_entry.config(state=state)
            placeholder_entry.config(state=state)
        # Also toggle batch table entries if they exist
        if hasattr(self, 'batch_table_entries'):
            for sheet_entry, placeholder_entry in self.batch_table_entries:
                sheet_entry.config(state=state)
                placeholder_entry.config(state=state)
    
    def toggle_table_options_batch(self):
        """Enable/disable table replacement options (called from batch tab)"""
        self.toggle_table_options()
    
    def clear_form(self):
        """Clear the form and results"""
        self.excel_path.set(self.service.get_default_excel_path(self.base_path))
        self.word_path.set(self.service.get_default_word_path(self.base_path))
        self.output_path.set(self.base_path)
        self.output_filename.set("PC08_output")
        
        # Clear table replacement options
        self.enable_table_replacement.set(False)
        self.table1_sheet_name.set("Nguồn nước")
        self.table1_placeholder_text.set("[TABLE_NGUON_NUOC]")
        self.table2_sheet_name.set("Đặc điểm kiến trúc xây dựng")
        self.table2_placeholder_text.set("[TABLE_KIEN_TRUC]")
        self.table3_sheet_name.set("Phương tiện CC, CNCH")
        self.table3_placeholder_text.set("[TABLE_PHUONG_TIEN]")
        self.table4_sheet_name.set("Thống kê hệ thống PCCC")
        self.table4_placeholder_text.set("[TABLE_THONG_KE]")
        self.toggle_table_options()
        
        # Clear results tree
        for item in self.results_tree.get_children():
            self.results_tree.delete(item)
    
    def perform_replacement(self):
        """Perform the text replacement"""
        # Validate inputs
        if not self.excel_path.get():
            messagebox.showerror("Error", "Please select an Excel file")
            return
        
        if not self.word_path.get():
            messagebox.showerror("Error", "Please select a Word file")
            return
        
        if not self.output_path.get():
            messagebox.showerror("Error", "Please select an output location")
            return
        
        if not self.output_filename.get():
            messagebox.showerror("Error", "Please enter an output filename")
            return
        
        # Validate table replacement inputs if enabled
        if self.enable_table_replacement.get():
            tables_vars = [
                (self.table1_sheet_name.get(), self.table1_placeholder_text.get()),
                (self.table2_sheet_name.get(), self.table2_placeholder_text.get()),
                (self.table3_sheet_name.get(), self.table3_placeholder_text.get()),
                (self.table4_sheet_name.get(), self.table4_placeholder_text.get()),
            ]
            for sheet_name, placeholder in tables_vars:
                if not sheet_name or not placeholder:
                    messagebox.showerror("Error", "Please fill in all sheet names and placeholders for table replacement")
                    return
        
        try:
            # Check for empty values in Excel
            replace_items = self.excel_repo.read_replace_items(self.excel_path.get())
            is_valid, empty_keywords = self.excel_repo.validate_replace_items(replace_items)
            
            if not is_valid:
                error_msg = f"The following keywords have empty values:\n\n{chr(10).join(empty_keywords)}"
                messagebox.showwarning("Warning", error_msg)
                return
            
            # Perform replacement
            if self.enable_table_replacement.get():
                # Combined replacement (text + tables)
                table_replacements = [
                    {
                        'sheet_name': self.table1_sheet_name.get(),
                        'placeholder_text': self.table1_placeholder_text.get()
                    },
                    {
                        'sheet_name': self.table2_sheet_name.get(),
                        'placeholder_text': self.table2_placeholder_text.get()
                    },
                    {
                        'sheet_name': self.table3_sheet_name.get(),
                        'placeholder_text': self.table3_placeholder_text.get()
                    },
                    {
                        'sheet_name': self.table4_sheet_name.get(),
                        'placeholder_text': self.table4_placeholder_text.get()
                    },
                ]
                
                results, output_file = self.service.process_combined_replacement(
                    self.excel_path.get(),
                    self.word_path.get(),
                    self.output_path.get(),
                    self.output_filename.get(),
                    table_replacements
                )
            else:
                # Text replacement only
                results = self.service.process_replacement(
                    self.excel_path.get(),
                    self.word_path.get(),
                    self.output_path.get(),
                    self.output_filename.get()
                )
            
            # Display results
            self.display_results(results)
            
            # Show success message
            output_filename = self.output_filename.get()
            if not output_filename.endswith('.docx'):
                output_filename = f"{output_filename}.docx"
            
            success_msg = f"Replacement completed successfully!\n\nOutput file: {output_filename}\nLocation: {self.output_path.get()}"
            
            if self.enable_table_replacement.get():
                tables_summary = "\nTables replaced:\n"
                for i, (sheet_var, placeholder_var) in enumerate([
                    (self.table1_sheet_name, self.table1_placeholder_text),
                    (self.table2_sheet_name, self.table2_placeholder_text),
                    (self.table3_sheet_name, self.table3_placeholder_text),
                    (self.table4_sheet_name, self.table4_placeholder_text),
                ], 1):
                    tables_summary += f"{i}. Sheet: {sheet_var.get()} → {placeholder_var.get()}\n"
                success_msg += tables_summary
            
            messagebox.showinfo("Success", success_msg)
            
        except Exception as e:
            messagebox.showerror("Error", f"An error occurred:\n\n{str(e)}")
    
    def browse_batch_template(self):
        """Browse for batch template Word file"""
        file_path = filedialog.askopenfilename(
            initialdir=self.base_path,
            filetypes=[("Word files", "*.docx"), ("All files", "*.*")],
            title="Select template Word file"
        )
        if file_path:
            self.batch_template_path.set(file_path)
    
    def browse_batch_excel_dir(self):
        """Browse for directory containing Excel files"""
        dir_path = filedialog.askdirectory(
            initialdir=self.batch_excel_dir.get(),
            title="Select directory containing Excel files"
        )
        if dir_path:
            self.batch_excel_dir.set(dir_path)
    
    def browse_batch_output_dir(self):
        """Browse for batch output directory"""
        dir_path = filedialog.askdirectory(
            initialdir=self.batch_output_dir.get(),
            title="Select output directory for batch processing"
        )
        if dir_path:
            self.batch_output_dir.set(dir_path)
    
    def perform_batch_replacement(self):
        """Perform batch replacement for multiple Excel files"""
        # Validate inputs
        if not self.batch_template_path.get():
            messagebox.showerror("Error", "Please select a template Word file")
            return
        
        if not self.batch_excel_dir.get():
            messagebox.showerror("Error", "Please select Excel files directory")
            return
        
        if not self.batch_output_dir.get():
            messagebox.showerror("Error", "Please select output directory")
            return
        
        import glob
        import os
        
        # Find all Excel files in directory
        excel_files = glob.glob(os.path.join(self.batch_excel_dir.get(), "*.xlsx")) + \
                      glob.glob(os.path.join(self.batch_excel_dir.get(), "*.xls"))
        
        if not excel_files:
            messagebox.showwarning("Warning", "No Excel files found in selected directory")
            return
        
        # Clear progress tree
        for item in self.batch_progress_tree.get_children():
            self.batch_progress_tree.delete(item)
        
        self.root.update()
        
        try:
            successful = 0
            failed = 0
            
            for excel_file in excel_files:
                filename = os.path.basename(excel_file)
                file_stem = os.path.splitext(filename)[0]  # Name without extension
                output_filename = file_stem + ".docx"
                
                # Add entry to progress tree
                item_id = self.batch_progress_tree.insert("", tk.END, text=filename)
                self.batch_progress_tree.item(item_id, values=("Processing", ""))
                self.root.update()
                
                try:
                    # Prepare table replacements if enabled
                    table_replacements = []
                    if self.enable_table_replacement.get():
                        table_replacements = [
                            {
                                'sheet_name': self.table1_sheet_name.get(),
                                'placeholder_text': self.table1_placeholder_text.get()
                            },
                            {
                                'sheet_name': self.table2_sheet_name.get(),
                                'placeholder_text': self.table2_placeholder_text.get()
                            },
                            {
                                'sheet_name': self.table3_sheet_name.get(),
                                'placeholder_text': self.table3_placeholder_text.get()
                            },
                            {
                                'sheet_name': self.table4_sheet_name.get(),
                                'placeholder_text': self.table4_placeholder_text.get()
                            },
                        ]
                    
                    # Perform replacement
                    if table_replacements:
                        self.service.process_combined_replacement(
                            excel_file,
                            self.batch_template_path.get(),
                            self.batch_output_dir.get(),
                            output_filename.rstrip('.docx'),
                            table_replacements
                        )
                    else:
                        self.service.process_replacement(
                            excel_file,
                            self.batch_template_path.get(),
                            self.batch_output_dir.get(),
                            output_filename.rstrip('.docx')
                        )
                    
                    # Update status
                    self.batch_progress_tree.item(item_id, values=("✓ Success", output_filename))
                    successful += 1
                    
                except Exception as e:
                    # Update status
                    self.batch_progress_tree.item(item_id, values=("✗ Failed", str(e)[:50]))
                    failed += 1
                
                self.root.update()
            
            # Show summary
            summary = f"Batch processing completed!\n\nSuccessful: {successful}\nFailed: {failed}"
            messagebox.showinfo("Batch Processing Complete", summary)
            
        except Exception as e:
            messagebox.showerror("Error", f"Batch processing error:\n\n{str(e)}")
    
    def display_results(self, results):
        """Display results in the treeview"""
        # Clear existing items
        for item in self.results_tree.get_children():
            self.results_tree.delete(item)
        
        # Add results
        for item in results:
            self.results_tree.insert(
                "",
                tk.END,
                values=(item.keyword, item.value, item.replace_count)
            )
