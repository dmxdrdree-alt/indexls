# SMB Text Search Tool

This program recursively searches for text in network folders via SMB paths.
Supports various file formats including text files, Office documents, and PDFs.

## Features

- Recursive search through directory trees
- Supports SMB network paths (e.g., `\\server\docs`)
- Supports multiple file formats:
  - Text: `.txt`, `.log`, `.csv` (with UTF-8 and cp1251 encodings)
  - Office: `.docx`, `.xlsx`, `.pptx`
  - Documents: `.pdf`
- Command-line interface
- Error logging without interrupting execution
- Temporary file handling for network files

## Requirements

- Python 3.6+
- Required Python packages (install with `pip install -r requirements.txt`):
  - `python-docx` - for .docx files
  - `openpyxl` - for .xlsx files
  - `python-pptx` - for .pptx files
  - `pdfplumber` - for .pdf files
  - `pysmb` - for SMB connectivity
  - `chardet` - for encoding detection

## Installation

1. Install required packages:
   ```bash
   pip install -r requirements.txt
   ```

## Usage

```bash
python smb_text_search.py [search_text] [path] [options]
```

### Arguments

- `search_text`: Text to search for
- `path`: Path to search in (can be SMB path like `\\server\share`)

### Options

- `--smb-username`: SMB username (required for SMB paths)
- `--smb-password`: SMB password (required for SMB paths)
- `--smb-client-name`: SMB client machine name
- `--smb-port`: SMB port (default: 139)

### Examples

**Search on local path:**
```bash
python smb_text_search.py "important keyword" "/local/path/to/search"
```

**Search on SMB network path:**
```bash
python smb_text_search.py "important keyword" "\\server\share\docs" \
    --smb-username "myuser" \
    --smb-password "mypassword"
```

**Using environment variables for credentials:**
```bash
export SMB_USERNAME=myuser
export SMB_PASSWORD=mypassword
python smb_text_search.py "important keyword" "\\server\share\docs"
```

## Supported File Formats

- **Text files** (.txt, .log, .csv): Read with UTF-8, cp1251, and auto-detection
- **Word documents** (.docx): Text in paragraphs and tables
- **Excel spreadsheets** (.xlsx): Text in cells
- **PowerPoint presentations** (.pptx): Text in text frames
- **PDF documents** (.pdf): Extracted text content

## Error Handling

- Connection errors to SMB servers
- File access permission errors
- Corrupted file handling
- Encoding issues in text files
- All errors are logged but don't stop the search process

## Example Usage

```python
# Example of how to use the search functionality in code
from smb_text_search import search_recursive

# Search locally
results = search_recursive("/path/to/search", "search term")

# Search on SMB with credentials
results = search_recursive(
    "\\\\server\\share\\path",
    "search term",
    smb_username="username",
    smb_password="password",
    smb_client_name="client",
    smb_port=139
)
```

## Notes

- For SMB paths, credentials must be provided either as command-line arguments or environment variables
- Network files are temporarily downloaded for processing and cleaned up after use
- The tool logs all operations to both console and `smb_search.log` file