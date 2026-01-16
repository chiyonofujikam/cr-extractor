import json
import logging
import sys
from pathlib import Path
from typing import Any, Dict, List, Tuple

from docx.table import Table

SUPPORTED_EXTENSIONS = ['.docx']
UNSUPPORTED_EXTENSIONS = ['.doc']

def get_function_name_and_version(doc_path: Path) -> Tuple[str, Tuple[str, ...]]:
    """
    Extract the function name and version from a document filename.

    Function name: last 3-letter alpha part of the stem, or stem if not found.
    Version: second part (index 1) after splitting by '_', or empty string.
    Returns the specified version plus the three alphabetically preceding versions.

    Args:
        doc_path: Path to the document file.

    Returns:
        Tuple[str, Tuple[str, ...]]: (function_name, (version, prev1, prev2, prev3))

    Example:
        >>> path = Path("HSD0000784046_M0_AVELIA_TCMS_SwDS_DRS_RC1.docx")
        >>> func, versions = get_function_name_and_version(path)
        >>> print(func, versions)
        ('DRS', ('M0', 'L0', 'K0', 'J0'))
    """
    doc_name_parts = doc_path.stem.split('_')
    version = doc_name_parts[1] if len(doc_name_parts) > 1 else ""
    func_name = next(
        (
            part
            for part in reversed(doc_name_parts)
            if len(part) == 3 and part.isalpha()
        ),
        doc_path.stem
    )

    versions = []
    if version:
        if len(version) >= 1 and version[0].isalpha():
            letter = version[0].upper()
            number = version[1:] if len(version) > 1 else ""

            for i in range(4):
                prev_letter_ord = ord(letter) - i
                if prev_letter_ord < ord('A'):
                    break
                prev_letter = chr(prev_letter_ord)
                versions.append(prev_letter + number)
        else:
            versions = [version]
    else:
        versions = [""]

    return func_name, tuple(versions)

def setup_logging(verbose: bool = False):
    """
    Configure logging for the application.

    Sets up both file and console handlers with appropriate log levels.
    Logs are written to .log/extractor.log file and printed to console.

    Args:
        verbose: If True, sets console log level to DEBUG, otherwise INFO.

    Example:
        >>> setup_logging(verbose=True)
        >>> logger = logging.getLogger(__name__)
        >>> logger.debug("This will appear in console and log file")
    """
    log_dir = Path(".log")
    log_dir.mkdir(exist_ok=True)
    log_file = log_dir / "extractor.log"

    log_format = '%(asctime)s - %(name)s - %(levelname)s - %(message)s'
    date_format = '%Y-%m-%d %H:%M:%S'

    file_handler = logging.FileHandler(log_file, encoding='utf-8')
    file_handler.setLevel(logging.DEBUG)
    file_handler.setFormatter(logging.Formatter(log_format, date_format))

    console_handler = logging.StreamHandler(sys.stdout)
    console_handler.setLevel(logging.DEBUG if verbose else logging.INFO)
    console_handler.setFormatter(logging.Formatter('%(asctime)s - %(levelname)s - %(message)s', date_format))

    root_logger = logging.getLogger()
    root_logger.setLevel(logging.DEBUG)
    root_logger.addHandler(file_handler)
    root_logger.addHandler(console_handler)

def save_json(data: Dict[str, Any], output_path: Path) -> None:
    """
    Save data to a JSON file.

    Creates the output directory if it doesn't exist and writes the data
    as formatted JSON with UTF-8 encoding.

    Args:
        data: Dictionary containing the data to save.
        output_path: Path to the output JSON file.

    Example:
        >>> data = {"headers": ["REVISIONS"], "rows": []}
        >>> save_json(data, Path("output/document.json"))
    """
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with open(output_path, 'w', encoding='utf-8') as f:
        json.dump(data, f, indent=2, ensure_ascii=False)

def find_word_documents(input_dir: Path) -> Tuple[List[Path], List[Path]]:
    """
    Find Word documents in the specified directory.

    Searches for both supported (.docx) and unsupported (.doc) Word document formats.

    Args:
        input_dir: Directory path to search for Word documents.

    Returns:
        Tuple containing:
            - List of paths to supported .docx files
            - List of paths to unsupported .doc files

    Example:
        >>> supported, unsupported = find_word_documents(Path("documents"))
        >>> print(f"Found {len(supported)} .docx files and {len(unsupported)} .doc files")
    """
    supported_files = []
    unsupported_files = []

    for ext in SUPPORTED_EXTENSIONS:
        supported_files.extend(input_dir.glob(f"*{ext}"))

    for ext in UNSUPPORTED_EXTENSIONS:
        unsupported_files.extend(input_dir.glob(f"*{ext}"))

    return supported_files, unsupported_files

def table_to_dataframe_format(table: Table) -> Dict[str, Any]:
    """
    Convert a Word document table to a dataframe-like dictionary format.

    Extracts table data, pads rows to equal length, uses first row as headers
    (with automatic naming for empty headers and duplicate handling), and converts
    remaining rows to dictionaries keyed by column headers.

    Args:
        table: The Word document table to convert.

    Returns:
        Dictionary containing:
            - "headers": List of column header names
            - "rows": List of dictionaries, each representing a row with column headers as keys

    Example:
        >>> table_data = table_to_dataframe_format(word_table)
        >>> print(table_data["headers"])
        ['REVISIONS', 'REVISIONS_2', 'REVISIONS_3']
        >>> print(table_data["rows"][0])
        {'REVISIONS': 'M0', 'REVISIONS_2': 'Author', 'REVISIONS_3': 'Date'}
    """
    data = []
    max_cols = 0

    for row in list(table.rows):
        row_data = [cell.text.strip() for cell in row.cells]
        data.append(row_data)
        if len(row_data) > max_cols:
            max_cols = len(row_data)

    padded_data = [row + [''] * (max_cols - len(row)) for row in data]

    if len(padded_data) > 1:
        columns = []
        for idx, h in enumerate(padded_data[0]):
            col_name = h if h else f"Column_{idx+1}"
            suffix = 2
            orig_col_name = col_name
            while col_name in columns:
                col_name = f"{orig_col_name}_{suffix}"
                suffix += 1
            columns.append(col_name)

        return {
            "headers": columns,
            "rows": list(
                {columns[i]: row_data[i] for i in range(len(columns))}
                for row_data in padded_data[1:]
            )
        }

    columns = [f"Column_{i+1}" for i in range(max_cols)]
    return {
        "headers": columns,
        "rows": [{columns[i]: padded_data[0][i] for i in range(len(columns))}] if padded_data else []
    }
