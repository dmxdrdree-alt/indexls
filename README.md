# SMB Text Search Application

A Python GUI application for searching text within files located on network shares using SMB/UNC paths.

## Features

- Search for text in various file formats: `.txt`, `.log`, `.csv`, `.pdf`, `.docx`, `.xlsx`, `.pptx`
- Support for UNC paths (e.g., `\\server\share`)
- Multi-threaded search to prevent GUI freezing
- Support for multiple text encodings (UTF-8, cp1251, etc.)
- Double-click to open found files
- Progress tracking and status updates
- Stop button to cancel ongoing searches

## Requirements

- Python 3.6+
- Windows OS (for UNC path support and file opening)

## Installation

1. Clone or download this repository
2. Install required packages:

```bash
pip install -r requirements.txt
```

## Usage

1. Run the application:

```bash
python smb_text_search.py
```

2. Enter the network path in UNC format (e.g., `\\server\share` or `//server/share` - it will be normalized automatically)
3. Enter the text to search for
4. Optionally check "Case Sensitive" for case-sensitive search
5. Click "Search" to start the search
6. Results will appear in the list below
7. Double-click on any result to open the file

## Building Executable

To create a standalone .exe file using PyInstaller:

```bash
pip install pyinstaller
pyinstaller --onefile --windowed --hidden-import=docx --hidden-import=openpyxl --hidden-import=pptx --hidden-import=pdfplumber smb_text_search.py
```

The executable will be created in the `dist` folder.

## Important Notes

- The application handles UNC paths correctly by normalizing them to Windows format
- Access denied errors are logged but don't stop the entire search
- The application uses multiple encoding detection for text files
- Only files with supported extensions are searched