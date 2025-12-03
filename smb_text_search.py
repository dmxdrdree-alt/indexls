#!/usr/bin/env python3
"""
SMB Text Search Tool

This program recursively searches for text in network folders via SMB paths.
Supports various file formats including text files, Office documents, and PDFs.
"""

import argparse
import logging
import os
import sys
from pathlib import Path
import chardet
from smb.SMBConnection import SMBConnection
import tempfile
import io

# Import optional modules for different file formats
try:
    from docx import Document
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False
    print("Warning: python-docx not available. .docx files will be skipped.")

try:
    from openpyxl import load_workbook
    XLSX_AVAILABLE = True
except ImportError:
    XLSX_AVAILABLE = False
    print("Warning: openpyxl not available. .xlsx files will be skipped.")

try:
    from pptx import Presentation
    PPTX_AVAILABLE = True
except ImportError:
    PPTX_AVAILABLE = False
    print("Warning: python-pptx not available. .pptx files will be skipped.")

try:
    import pdfplumber
    PDF_AVAILABLE = True
except ImportError:
    PDF_AVAILABLE = False
    print("Warning: pdfplumber not available. .pdf files will be skipped.")


def setup_logging():
    """Setup logging configuration."""
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s - %(levelname)s - %(message)s',
        handlers=[
            logging.FileHandler('smb_search.log'),
            logging.StreamHandler()
        ]
    )
    return logging.getLogger(__name__)


def read_text_file(file_path, search_text):
    """
    Read and search text in .txt, .log, .csv files with different encodings.
    
    Args:
        file_path (str): Path to the file
        search_text (str): Text to search for
    
    Returns:
        bool: True if text is found, False otherwise
    """
    encodings = ['utf-8', 'cp1251', 'latin-1']
    
    for encoding in encodings:
        try:
            with open(file_path, 'r', encoding=encoding) as f:
                content = f.read().lower()
                if search_text.lower() in content:
                    return True
        except UnicodeDecodeError:
            continue
        except Exception as e:
            logging.error(f"Error reading {file_path} with {encoding}: {e}")
            continue
    
    # If all encodings fail, try detecting encoding
    try:
        with open(file_path, 'rb') as f:
            raw_data = f.read()
            detected = chardet.detect(raw_data)
            encoding = detected['encoding']
            content = raw_data.decode(encoding).lower()
            if search_text.lower() in content:
                return True
    except Exception as e:
        logging.error(f"Error reading {file_path} with detected encoding: {e}")
    
    return False


def read_docx_file(file_path, search_text):
    """
    Read and search text in .docx files.
    
    Args:
        file_path (str): Path to the file
        search_text (str): Text to search for
    
    Returns:
        bool: True if text is found, False otherwise
    """
    if not DOCX_AVAILABLE:
        return False
    
    try:
        doc = Document(file_path)
        for paragraph in doc.paragraphs:
            if search_text.lower() in paragraph.text.lower():
                return True
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    if search_text.lower() in cell.text.lower():
                        return True
    except Exception as e:
        logging.error(f"Error reading .docx file {file_path}: {e}")
    
    return False


def read_xlsx_file(file_path, search_text):
    """
    Read and search text in .xlsx files (in cells).
    
    Args:
        file_path (str): Path to the file
        search_text (str): Text to search for
    
    Returns:
        bool: True if text is found, False otherwise
    """
    if not XLSX_AVAILABLE:
        return False
    
    try:
        wb = load_workbook(file_path, read_only=True)
        for sheet in wb.worksheets:
            for row in sheet.iter_rows(values_only=True):
                for cell_value in row:
                    if cell_value is not None:
                        if search_text.lower() in str(cell_value).lower():
                            return True
    except Exception as e:
        logging.error(f"Error reading .xlsx file {file_path}: {e}")
    
    return False


def read_pptx_file(file_path, search_text):
    """
    Read and search text in .pptx files (in text frames).
    
    Args:
        file_path (str): Path to the file
        search_text (str): Text to search for
    
    Returns:
        bool: True if text is found, False otherwise
    """
    if not PPTX_AVAILABLE:
        return False
    
    try:
        prs = Presentation(file_path)
        for slide in prs.slides:
            for shape in slide.shapes:
                if hasattr(shape, "text"):
                    if search_text.lower() in shape.text.lower():
                        return True
                if shape.has_text_frame:
                    for paragraph in shape.text_frame.paragraphs:
                        for run in paragraph.runs:
                            if search_text.lower() in run.text.lower():
                                return True
    except Exception as e:
        logging.error(f"Error reading .pptx file {file_path}: {e}")
    
    return False


def read_pdf_file(file_path, search_text):
    """
    Read and search text in .pdf files.
    
    Args:
        file_path (str): Path to the file
        search_text (str): Text to search for
    
    Returns:
        bool: True if text is found, False otherwise
    """
    if not PDF_AVAILABLE:
        return False
    
    try:
        with pdfplumber.open(file_path) as pdf:
            for page in pdf.pages:
                text = page.extract_text()
                if text and search_text.lower() in text.lower():
                    return True
    except Exception as e:
        logging.error(f"Error reading .pdf file {file_path}: {e}")
    
    return False


def is_supported_file(file_path):
    """
    Check if the file extension is supported.
    
    Args:
        file_path (str): Path to the file
    
    Returns:
        bool: True if file is supported, False otherwise
    """
    supported_extensions = {'.txt', '.log', '.csv', '.docx', '.xlsx', '.pptx', '.pdf'}
    return Path(file_path).suffix.lower() in supported_extensions


def search_in_file(file_path, search_text):
    """
    Search for text in a specific file based on its extension.
    
    Args:
        file_path (str): Path to the file
        search_text (str): Text to search for
    
    Returns:
        bool: True if text is found, False otherwise
    """
    file_ext = Path(file_path).suffix.lower()
    
    try:
        if file_ext in ['.txt', '.log', '.csv']:
            return read_text_file(file_path, search_text)
        elif file_ext == '.docx':
            return read_docx_file(file_path, search_text)
        elif file_ext == '.xlsx':
            return read_xlsx_file(file_path, search_text)
        elif file_ext == '.pptx':
            return read_pptx_file(file_path, search_text)
        elif file_ext == '.pdf':
            return read_pdf_file(file_path, search_text)
        else:
            return False
    except Exception as e:
        logging.error(f"Error processing file {file_path}: {e}")
        return False


class SMBPathHandler:
    """
    A class to handle SMB path operations.
    """
    def __init__(self, username, password, client_machine_name, server_name, port=139):
        self.username = username
        self.password = password
        self.client_machine_name = client_machine_name
        self.server_name = server_name
        self.port = port
        self.conn = None
    
    def connect(self):
        """Establish connection to SMB server."""
        try:
            self.conn = SMBConnection(
                self.username,
                self.password,
                self.client_machine_name,
                self.server_name
            )
            connected = self.conn.connect(self.server_name, self.port)
            return connected
        except Exception as e:
            logging.error(f"Failed to connect to SMB server {self.server_name}: {e}")
            return False
    
    def list_path(self, service_name, path):
        """List files and directories in the given path."""
        try:
            return self.conn.listPath(service_name, path)
        except Exception as e:
            logging.error(f"Failed to list path {path}: {e}")
            return []
    
    def close(self):
        """Close the SMB connection."""
        if self.conn:
            self.conn.close()


def parse_smb_path(smb_path):
    """
    Parse SMB path to extract server, share, and directory path.
    
    Args:
        smb_path (str): SMB path in format \\server\share\directory
    
    Returns:
        tuple: (server_name, share_name, directory_path)
    """
    # Handle both formats: \\server\share and //server/share
    path_parts = Path(smb_path).parts
    
    if len(path_parts) < 3:
        raise ValueError(f"Invalid SMB path format: {smb_path}")
    
    server_name = path_parts[1]
    share_name = path_parts[2]
    directory_path = '/'.join(path_parts[3:]) if len(path_parts) > 3 else '/'
    
    return server_name, share_name, directory_path


def search_recursive(root_path, search_text, smb_handler=None, service_name=None, smb_username=None, smb_password=None, smb_client_name=None, smb_port=139):
    """
    Recursively search for text in all supported files in the directory tree.
    
    Args:
        root_path (str): Root directory path to search in
        search_text (str): Text to search for
        smb_handler (SMBPathHandler): SMB handler for network paths
        service_name (str): SMB service name (share name)
        smb_username (str): SMB username
        smb_password (str): SMB password
        smb_client_name (str): SMB client machine name
        smb_port (int): SMB port
    """
    logger = logging.getLogger(__name__)
    found_files = []
    
    # Check if it's an SMB path
    if root_path.startswith('\\\\') or root_path.startswith('//'):
        # This is an SMB path, parse and use SMB handler
        try:
            server_name, share_name, directory_path = parse_smb_path(root_path)
            
            # Initialize SMB handler if not provided
            if smb_handler is None:
                smb_handler = SMBPathHandler(
                    username=smb_username or os.getenv('SMB_USERNAME', ''),
                    password=smb_password or os.getenv('SMB_PASSWORD', ''),
                    client_machine_name=smb_client_name or os.getenv('SMB_CLIENT_NAME', 'client'),
                    server_name=server_name,
                    port=smb_port
                )
                
                if not smb_handler.connect():
                    logger.error(f"Could not connect to SMB server {server_name}")
                    return found_files
            
            # List items in the directory
            items = smb_handler.list_path(share_name, directory_path or '/')
            
            for item in items:
                if item.filename in ['.', '..']:
                    continue
                
                item_path = f"{root_path}/{item.filename}" if directory_path != '/' else f"{root_path}\\{item.filename}"
                full_smb_path = f"{directory_path}/{item.filename}" if directory_path != '/' else f"/{item.filename}"
                
                if item.isDirectory:
                    # Recursively search in subdirectory
                    found_in_subdir = search_recursive(
                        item_path, search_text, smb_handler, share_name,
                        smb_username, smb_password, smb_client_name, smb_port
                    )
                    found_files.extend(found_in_subdir)
                else:
                    # Process file if it's a supported type
                    if is_supported_file(item.filename):
                        logger.info(f"Searching in file: {item_path}")
                        # Download the file to temporary location to process
                        temp_file = download_smb_file(smb_handler, share_name, full_smb_path, item.filename)
                        if temp_file and search_in_file(temp_file, search_text):
                            found_files.append(item_path)
                            print(f"Found '{search_text}' in: {item_path}")
                        # Clean up temporary file
                        if temp_file:
                            try:
                                os.unlink(temp_file)
                            except:
                                pass  # Ignore errors when removing temp file
        except Exception as e:
            logger.error(f"Error accessing SMB path {root_path}: {e}")
            return found_files
    else:
        # Regular local path
        try:
            all_items = os.listdir(root_path)
        except Exception as e:
            logger.error(f"Error accessing path {root_path}: {e}")
            return found_files
        
        for item in all_items:
            item_path = os.path.join(root_path, item)
            
            try:
                is_dir = os.path.isdir(item_path)
                
                if is_dir:
                    # Recursively search in subdirectory
                    found_in_subdir = search_recursive(
                        item_path, search_text, smb_handler, service_name,
                        smb_username, smb_password, smb_client_name, smb_port
                    )
                    found_files.extend(found_in_subdir)
                else:
                    # Process file if it's a supported type
                    if is_supported_file(item_path):
                        logger.info(f"Searching in file: {item_path}")
                        if search_in_file(item_path, search_text):
                            found_files.append(item_path)
                            print(f"Found '{search_text}' in: {item_path}")
            except Exception as e:
                logger.error(f"Error processing {item_path}: {e}")
                continue
    
    return found_files


def download_smb_file(smb_handler, service_name, smb_path, filename):
    """
    Download an SMB file to a temporary location for processing.
    
    Args:
        smb_handler (SMBPathHandler): SMB handler
        service_name (str): SMB service name
        smb_path (str): Path to the file on SMB server
        filename (str): Name of the file
    
    Returns:
        str: Path to the temporary file, or None if failed
    """
    try:
        # Create a temporary file
        temp_file = tempfile.NamedTemporaryFile(delete=False, suffix=Path(filename).suffix)
        temp_path = temp_file.name
        temp_file.close()
        
        # Download the file content
        with open(temp_path, 'wb') as local_file:
            smb_handler.conn.retrieveFile(service_name, smb_path, local_file)
        
        return temp_path
    except Exception as e:
        logging.error(f"Failed to download SMB file {smb_path}: {e}")
        return None


def main():
    parser = argparse.ArgumentParser(
        description="Recursively search for text in network folder via SMB path"
    )
    parser.add_argument(
        "search_text",
        help="Text to search for"
    )
    parser.add_argument(
        "path",
        help="Path to search in (can be SMB path like \\\\server\\share)"
    )
    parser.add_argument(
        "--smb-username",
        help="SMB username (required for SMB paths)",
        default=os.getenv('SMB_USERNAME', '')
    )
    parser.add_argument(
        "--smb-password",
        help="SMB password (required for SMB paths)",
        default=os.getenv('SMB_PASSWORD', '')
    )
    parser.add_argument(
        "--smb-client-name",
        help="SMB client machine name",
        default=os.getenv('SMB_CLIENT_NAME', 'client')
    )
    parser.add_argument(
        "--smb-port",
        type=int,
        default=139,
        help="SMB port (default: 139)"
    )
    
    args = parser.parse_args()
    
    # Setup logging
    logger = setup_logging()
    
    # Validate inputs
    if not args.search_text:
        logger.error("Search text cannot be empty")
        sys.exit(1)
    
    if not args.path:
        logger.error("Path cannot be empty")
        sys.exit(1)
    
    logger.info(f"Starting search for '{args.search_text}' in '{args.path}'")
    
    # Check if it's an SMB path and ensure credentials are provided
    if args.path.startswith('\\\\') or args.path.startswith('//'):
        if not args.smb_username or not args.smb_password:
            logger.error("SMB username and password are required for SMB paths")
            print("Error: SMB username and password are required for SMB paths")
            print("Provide them using --smb-username and --smb-password or set SMB_USERNAME and SMB_PASSWORD environment variables")
            sys.exit(1)
    
    # Perform the search
    found_files = search_recursive(
        args.path, args.search_text,
        smb_username=args.smb_username,
        smb_password=args.smb_password,
        smb_client_name=args.smb_client_name,
        smb_port=args.smb_port
    )
    
    logger.info(f"Search completed. Found {len(found_files)} files containing '{args.search_text}'.")
    
    if not found_files:
        print(f"No files found containing '{args.search_text}'")
    else:
        print(f"\nSummary: Found {len(found_files)} files containing '{args.search_text}'")
    
    return found_files


if __name__ == "__main__":
    main()