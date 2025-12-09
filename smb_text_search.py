import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import threading
import os
import pathlib
from pathlib import Path
import re
import chardet
import logging
from typing import List, Tuple

# Import required libraries for document processing
try:
    import docx
    from openpyxl import load_workbook
    from pptx import Presentation
    import pdfplumber
except ImportError as e:
    print(f"Missing required libraries. Install with: pip install python-docx openpyxl python-pptx pdfplumber")
    raise e

class SMBTextSearchApp:
    def __init__(self, root):
        self.root = root
        self.root.title("SMB Text Search")
        self.root.geometry("800x600")
        
        # Configure logging
        logging.basicConfig(level=logging.INFO)
        self.logger = logging.getLogger(__name__)
        
        # Create and setup GUI elements
        self.setup_gui()
        
        # Thread control
        self.search_thread = None
        self.stop_search = False
        
        # Results storage
        self.results = []
        self.all_files_searched = 0

    def setup_gui(self):
        # Main frame
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Configure grid weights for resizing
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        main_frame.rowconfigure(5, weight=1)
        
        # Path input
        ttk.Label(main_frame, text="Network Path (UNC):").grid(row=0, column=0, sticky=tk.W, pady=2)
        self.path_var = tk.StringVar()
        path_frame = ttk.Frame(main_frame)
        path_frame.grid(row=1, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=2)
        path_frame.columnconfigure(0, weight=1)
        self.path_entry = ttk.Entry(path_frame, textvariable=self.path_var)
        self.path_entry.grid(row=0, column=0, sticky=(tk.W, tk.E), padx=(0, 5))
        browse_btn = ttk.Button(path_frame, text="Browse", command=self.browse_path)
        browse_btn.grid(row=0, column=1)
        
        # Search text input
        ttk.Label(main_frame, text="Search Text:").grid(row=2, column=0, sticky=tk.W, pady=(10, 2))
        self.search_var = tk.StringVar()
        self.search_entry = ttk.Entry(main_frame, textvariable=self.search_var)
        self.search_entry.grid(row=3, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=2)
        
        # Case sensitive checkbox
        self.case_sensitive = tk.BooleanVar()
        case_check = ttk.Checkbutton(main_frame, text="Case Sensitive", variable=self.case_sensitive)
        case_check.grid(row=4, column=0, sticky=tk.W, pady=5)
        
        # Search button
        self.search_btn = ttk.Button(main_frame, text="Search", command=self.start_search)
        self.search_btn.grid(row=4, column=1, sticky=tk.E, pady=5)
        
        # Results list
        ttk.Label(main_frame, text="Results:").grid(row=5, column=0, sticky=tk.W, pady=(10, 2))
        result_frame = ttk.Frame(main_frame)
        result_frame.grid(row=6, column=0, columnspan=2, sticky=(tk.W, tk.E, tk.N, tk.S), pady=2)
        result_frame.columnconfigure(0, weight=1)
        result_frame.rowconfigure(0, weight=1)
        
        # Create treeview for results
        columns = ('File', 'Matches')
        self.result_tree = ttk.Treeview(result_frame, columns=columns, show='headings', height=15)
        self.result_tree.heading('File', text='File Path')
        self.result_tree.heading('Matches', text='Match Count')
        self.result_tree.column('File', width=500)
        self.result_tree.column('Matches', width=100)
        
        # Add scrollbar
        scrollbar = ttk.Scrollbar(result_frame, orient=tk.VERTICAL, command=self.result_tree.yview)
        self.result_tree.configure(yscrollcommand=scrollbar.set)
        
        self.result_tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))
        
        # Bind double-click to open file
        self.result_tree.bind("<Double-1>", self.open_selected_file)
        
        # Status bar
        self.status_var = tk.StringVar()
        self.status_var.set("Ready")
        status_bar = ttk.Label(main_frame, textvariable=self.status_var, relief=tk.SUNKEN, anchor=tk.W)
        status_bar.grid(row=7, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(10, 0))
        
        # Progress bar
        self.progress = ttk.Progressbar(main_frame, mode='determinate')
        self.progress.grid(row=8, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=5)
        
        # Stop button
        self.stop_btn = ttk.Button(main_frame, text="Stop", command=self.stop_searching, state=tk.DISABLED)
        self.stop_btn.grid(row=9, column=0, columnspan=2, pady=5)

    def browse_path(self):
        """Open dialog to select network path"""
        path = filedialog.askdirectory(title="Select Network Folder")
        if path:
            self.path_var.set(path)

    def normalize_path(self, path: str) -> str:
        """
        Normalize the path to ensure it's in the correct format for Windows.
        Convert forward slashes to backslashes and ensure proper UNC format.
        """
        # Replace forward slashes with backslashes
        path = path.replace('/', '\\')
        
        # Normalize the path
        normalized = os.path.normpath(path)
        
        # If it's a UNC path (starts with \\), ensure it has the correct format
        if normalized.startswith('\\\\'):
            # Already in correct format
            return normalized
        elif normalized.startswith('\\') and not normalized.startswith('\\\\'):
            # Single backslash at start, make it double
            return '\\' + normalized
        else:
            return normalized

    def start_search(self):
        """Start the search in a separate thread"""
        # Validate inputs
        path = self.path_var.get().strip()
        search_text = self.search_var.get().strip()
        
        if not path:
            messagebox.showerror("Error", "Please enter a network path")
            return
            
        if not search_text:
            messagebox.showerror("Error", "Please enter search text")
            return
        
        # Normalize the path
        normalized_path = self.normalize_path(path)
        
        # Check if the path exists
        if not os.path.isdir(normalized_path):
            messagebox.showerror("Error", f"Path does not exist or is not accessible: {normalized_path}\n\n"
                                        f"Make sure the network path is correct and you have access permissions.")
            return
        
        # Disable search button and enable stop button
        self.search_btn.config(state=tk.DISABLED)
        self.stop_btn.config(state=tk.NORMAL)
        
        # Reset results
        self.results = []
        self.all_files_searched = 0
        self.stop_search = False
        
        # Clear previous results
        for item in self.result_tree.get_children():
            self.result_tree.delete(item)
        
        # Start search in a new thread
        self.search_thread = threading.Thread(
            target=self.search_files,
            args=(normalized_path, search_text, self.case_sensitive.get())
        )
        self.search_thread.daemon = True
        self.search_thread.start()
        
        # Start checking if thread is complete
        self.check_thread()

    def check_thread(self):
        """Check if the search thread is still running"""
        if self.search_thread and self.search_thread.is_alive():
            self.root.after(100, self.check_thread)
        else:
            # Search completed
            self.search_btn.config(state=tk.NORMAL)
            self.stop_btn.config(state=tk.DISABLED)
            self.status_var.set(f"Search completed. Found {len(self.results)} files with matches.")

    def stop_searching(self):
        """Stop the current search"""
        self.stop_search = True
        self.status_var.set("Stopping search...")

    def search_files(self, path: str, search_text: str, case_sensitive: bool):
        """Search for text in files in the specified path"""
        try:
            # Prepare search pattern
            if case_sensitive:
                pattern = re.compile(re.escape(search_text))
            else:
                pattern = re.compile(re.escape(search_text), re.IGNORECASE)
            
            # Get all supported files
            supported_extensions = {'.txt', '.log', '.csv', '.pdf', '.docx', '.xlsx', '.pptx'}
            all_files = []
            
            # Walk through directory
            for root, dirs, files in os.walk(path):
                if self.stop_search:
                    break
                    
                for file in files:
                    if self.stop_search:
                        break
                        
                    file_path = os.path.join(root, file)
                    _, ext = os.path.splitext(file_path.lower())
                    
                    if ext in supported_extensions:
                        all_files.append(file_path)
            
            total_files = len(all_files)
            self.status_var.set(f"Searching through {total_files} files...")
            self.progress['maximum'] = total_files
            
            # Search each file
            for i, file_path in enumerate(all_files):
                if self.stop_search:
                    break
                    
                try:
                    matches = self.search_in_file(file_path, pattern, case_sensitive)
                    if matches > 0:
                        self.results.append((file_path, matches))
                        # Add to GUI in main thread
                        self.root.after(0, self.add_result_to_gui, file_path, matches)
                except Exception as e:
                    # Log error but continue searching
                    self.logger.warning(f"Error reading file {file_path}: {str(e)}")
                
                # Update progress
                self.all_files_searched += 1
                self.progress['value'] = i + 1
                self.status_var.set(f"Processed {i+1}/{total_files} files, found {len(self.results)} matches")
        
        except Exception as e:
            self.logger.error(f"Search error: {str(e)}")
            self.root.after(0, lambda: messagebox.showerror("Search Error", f"An error occurred during search: {str(e)}"))

    def search_in_file(self, file_path: str, pattern, case_sensitive: bool) -> int:
        """Search for pattern in a single file and return number of matches"""
        _, ext = os.path.splitext(file_path.lower())
        
        try:
            if ext == '.txt' or ext == '.log' or ext == '.csv':
                return self.search_in_text_file(file_path, pattern)
            elif ext == '.pdf':
                return self.search_in_pdf_file(file_path, pattern)
            elif ext == '.docx':
                return self.search_in_docx_file(file_path, pattern)
            elif ext == '.xlsx':
                return self.search_in_xlsx_file(file_path, pattern)
            elif ext == '.pptx':
                return self.search_in_pptx_file(file_path, pattern)
            else:
                return 0
        except PermissionError:
            self.logger.warning(f"Permission denied accessing file: {file_path}")
            return 0
        except Exception as e:
            self.logger.warning(f"Error processing file {file_path}: {str(e)}")
            return 0

    def search_in_text_file(self, file_path: str, pattern) -> int:
        """Search in text-based files (.txt, .log, .csv) with multiple encoding support"""
        encodings_to_try = ['utf-8', 'cp1251', 'latin1', 'utf-16']
        
        for encoding in encodings_to_try:
            try:
                with open(file_path, 'r', encoding=encoding) as f:
                    content = f.read()
                    matches = len(pattern.findall(content))
                    return matches
            except UnicodeDecodeError:
                continue
            except Exception:
                continue
        
        # If all encodings failed, try with chardet to detect encoding
        try:
            with open(file_path, 'rb') as f:
                raw_data = f.read()
                result = chardet.detect(raw_data)
                encoding = result['encoding']
                content = raw_data.decode(encoding)
                matches = len(pattern.findall(content))
                return matches
        except Exception:
            return 0

    def search_in_pdf_file(self, file_path: str, pattern) -> int:
        """Search in PDF file"""
        try:
            with pdfplumber.open(file_path) as pdf:
                text = ""
                for page in pdf.pages:
                    page_text = page.extract_text()
                    if page_text:
                        text += page_text
                matches = len(pattern.findall(text))
                return matches
        except Exception:
            return 0

    def search_in_docx_file(self, file_path: str, pattern) -> int:
        """Search in DOCX file"""
        try:
            doc = docx.Document(file_path)
            text = ""
            for paragraph in doc.paragraphs:
                text += paragraph.text + "\n"
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        text += cell.text + "\n"
            matches = len(pattern.findall(text))
            return matches
        except Exception:
            return 0

    def search_in_xlsx_file(self, file_path: str, pattern) -> int:
        """Search in XLSX file"""
        try:
            workbook = load_workbook(file_path, read_only=True)
            text = ""
            for sheet_name in workbook.sheetnames:
                sheet = workbook[sheet_name]
                for row in sheet.iter_rows(values_only=True):
                    for cell_value in row:
                        if cell_value is not None:
                            text += str(cell_value) + "\n"
            matches = len(pattern.findall(text))
            return matches
        except Exception:
            return 0

    def search_in_pptx_file(self, file_path: str, pattern) -> int:
        """Search in PPTX file"""
        try:
            presentation = Presentation(file_path)
            text = ""
            for slide in presentation.slides:
                for shape in slide.shapes:
                    if hasattr(shape, "text"):
                        text += shape.text + "\n"
            matches = len(pattern.findall(text))
            return matches
        except Exception:
            return 0

    def add_result_to_gui(self, file_path: str, matches: int):
        """Add a search result to the GUI treeview (called from main thread)"""
        self.result_tree.insert('', tk.END, values=(file_path, matches))

    def open_selected_file(self, event):
        """Open the selected file when double-clicked"""
        selection = self.result_tree.selection()
        if selection:
            item = self.result_tree.item(selection[0])
            file_path = item['values'][0]
            try:
                os.startfile(file_path)  # This works on Windows
            except Exception as e:
                messagebox.showerror("Error", f"Could not open file: {str(e)}")


def main():
    root = tk.Tk()
    app = SMBTextSearchApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()

# To build this application as a single .exe file using PyInstaller, run:
# pyinstaller --onefile --windowed --hidden-import=docx --hidden-import=openpyxl --hidden-import=pptx --hidden-import=pdfplumber smb_text_search.py