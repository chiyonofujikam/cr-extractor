# CR Extractor

A Python tool for extracting revision tables from Word documents and processing Change Requests (CR) data. Supports both command-line and graphical user interface (GUI) workflows.

## Features

- **Automatic Table Detection**: Identifies revision tables in Word documents by searching for "REVISIONS" in table headers
- **Version Filtering**: Automatically filters rows based on document version extracted from filename
- **Data Processing**: Converts table data to structured JSON format with proper column handling
- **CR Extraction**: Extracts Change Request information from revision tables
- **Multiple Interfaces**: Command-line interface (CLI) and graphical user interface (GUI)
- **Comprehensive Logging**: File and console logging with configurable verbosity

## Installation

### Prerequisites

- Python >= 3.11
- `uv` package manager

### Setup

1. Install `uv` if you haven't already:
```bash
pip install uv
```

2. Clone or navigate to the project directory:
```bash
cd cr_extractor
```

3. Install dependencies:
```bash
uv sync
```

Or install the package in editable mode:
```bash
uv pip install -e .
```

### Troubleshooting

#### Windows/OneDrive Hardlink Error

If you encounter an error like "Impossible d'exécuter l'opération de cloud sur un fichier comportant des liaisons permanentes" (os error 396) when running `uv sync`, this is due to OneDrive not supporting hardlinks. 

**Solution:** Set the `UV_CACHE_DIR` environment variable to a location outside OneDrive:

**PowerShell:**
```powershell
$env:UV_CACHE_DIR="C:\temp\uv-cache"
uv sync
```

**To make it permanent**, add this to your PowerShell profile:
```powershell
$env:UV_CACHE_DIR="C:\temp\uv-cache"
```

Or set it as a system environment variable through Windows Settings.

## Usage

### Graphical User Interface (GUI)

Launch the GUI application:

```bash
uv run extract-revisions-gui
```

**GUI Workflow:**
1. Click **Browse** next to "Document Directory" and select the folder containing your Word documents (.docx)
2. Click **Browse** next to "Query File" and select your Excel query file (.xlsx)
3. Optionally change the "Output Directory" (defaults to `output`)
4. Click **Start Processing** to begin extraction
5. Monitor progress in the logs panel
6. Use **Clear Logs** to clear the log display

The GUI provides real-time logging and error messages, making it easy to track processing status.

### Command Line Interface (CLI)

Basic usage:
```bash
uv run extract-revisions -i <input_directory> -q <query_file> [-o output_directory] [-v]
```

**Options:**
- `-i, --input-dir`: Directory containing Word documents (.docx) - **Required**
- `-q, --query-file`: Query file containing the revision keyword - **Required**
- `-o, --output`: Output directory for JSON files (default: `output`)
- `-v, --verbose`: Enable verbose logging (DEBUG level)

**Examples:**

```bash
# Basic usage
uv run extract-revisions -i utilfiles -q utilfiles/QueryResult.xlsx -o output

# With verbose logging
uv run extract-revisions -i utilfiles -q utilfiles/QueryResult.xlsx -o output -v

# Using the installed command (after uv pip install -e .)
extract-revisions -i utilfiles -q utilfiles/QueryResult.xlsx
```

### Python Module

You can also use the extractor as a Python module:

```python
from extractor.document_processor import RevisionTableExtractor
from extractor.cr_extractor import CRExtractorToExcel

# Process revision tables
extractor = RevisionTableExtractor(
    input_dir="utilfiles",
    output_dir="output"
)
dataset_list = extractor.process_all()

# Extract CR data
cr_extractor = CRExtractorToExcel(
    revision_table_datasets=dataset_list,
    query_file="utilfiles/QueryResult.xlsx",
    output_dir="output"
)
cr_extractor.extract_cr()
```

## How It Works

### Processing Pipeline

1. **Document Scanning**: Scans the input directory for Word documents (.docx format)
2. **Table Identification**: Identifies tables with "REVISIONS" in any header column (case-insensitive)
3. **Table Extraction**: Extracts the first matching table and converts it to a structured format
4. **Version Filtering**: Filters rows where the first column matches the version from the document filename:
   - Document name format: `DOCUMENTID_VERSION_...docx`
   - Extracts the second term (after splitting by `_`) as the version
   - Example: `HSD0000784046_M0_AVELIA_TCMS_SwDS_DRS_RC1.docx` → filters for rows with `M0` in the first column
5. **Data Processing**: Processes the last column by splitting text on newlines (`\n`) and converting to a list
6. **CR Extraction**: Extracts Change Request information based on the query file
7. **Output Generation**: Saves filtered data to JSON files and generates Excel output

### Search Parameters (Regex Patterns)

The extractor uses the following regular expressions for pattern matching:

#### CR ID Pattern
- **Pattern**: `r'\batvcm\d+'`
- **Description**: Matches Change Request IDs starting with "atvcm" followed by one or more digits
- **Example matches**: `atvcm01683256`, `atvcm01695810`, `atvcm01676759`
- **Usage**: Extracts CR IDs from revision table text

#### Requirement Impact Pattern
- **Pattern**: `rf'\bSDD_{re.escape(function_name)}_[A-Za-z0-9\-]+'`
- **Description**: Matches requirement impact identifiers in the format `SDD_<FUNCTION>_<ID>`
  - `SDD_` - Literal prefix
  - `<FUNCTION>` - Function name (dynamically escaped)
  - `_` - Separator
  - `<ID>` - Alphanumeric identifier with optional hyphens (e.g., `SIL0-0009`, `SIL0-0252`)
- **Example matches**: `SDD_CAT_SIL0-0009`, `SDD_DRS_SIL0-0252`, `SDD_FSD_SIL0-1234`
- **Usage**: Extracts requirement impact references associated with CRs

#### Table Header Pattern
- **Pattern**: Case-insensitive string matching for "revisions"
- **Description**: Searches for the keyword "revisions" (case-insensitive) in table header cells
- **Usage**: Identifies revision tables in Word documents

### Output Format

Each JSON file is named `{document_name}.json` and contains:

```json
{
  "table_index": 2,
  "headers": ["REVISIONS", "REVISIONS_2", "REVISIONS_3", "REVISIONS_4", "REVISIONS_5"],
  "rows": [
    {
      "REVISIONS": "M0",
      "REVISIONS_2": "Author Name",
      "REVISIONS_3": "22/04/2025",
      "REVISIONS_4": "All",
      "REVISIONS_5": [
        "CR atvcm01683256",
        "Description of change",
        "List of impact:",
        "SDD_DRS_SIL0-0252: Modification"
      ]
    }
  ],
  "function_name": "DRS",
  "version": "M0",
  "json_path": "HSD0000784046_M0_AVELIA_TCMS_SwDS_DRS_RC1.json"
}
```

**Key features:**
- Only rows matching the document version are included
- The last column (`REVISIONS_5`) is automatically split by newlines and saved as a list
- Headers are normalized (empty headers become `Column_N`, duplicate headers get suffixes)
- Function name and version are extracted from the filename

## Logging

The extractor uses Python's logging module with the following features:

- **Console output**: Shows INFO level messages with timestamps (DEBUG in verbose mode)
- **File logging**: All logs (including DEBUG) are saved to `.log/extractor.log`
- **GUI logging**: Real-time log display in the GUI application
- **Log format**: `YYYY-MM-DD HH:MM:SS - LEVEL - message`

**Example log output:**
```
2024-01-15 14:30:45 - INFO - Found 5 Word document(s)
2024-01-15 14:30:45 - INFO - Processing: document.docx
2024-01-15 14:30:46 - INFO - Filtered to 1 row(s) matching version 'M0'
2024-01-15 14:30:46 - INFO - Saved to: output/document.json
2024-01-15 14:30:46 - INFO - Processing complete. detected 5 revision table datasets.
```

## Project Structure

```
cr_extractor/
├── extractor/
│   ├── __init__.py              # Module exports
│   ├── cli.py                   # Command-line interface
│   ├── gui.py                   # Graphical user interface
│   ├── cr_extractor.py          # CR extraction logic
│   ├── document_processor.py    # Main extraction logic
│   └── utils.py                 # Utility functions
├── .log/
│   └── extractor.log            # Log file (auto-created)
├── output/                      # Output directory for JSON files
├── pyproject.toml               # Project configuration
├── uv.lock                      # Dependency lock file
└── README.md                    # This file
```

## Requirements

- Python >= 3.11
- python-docx >= 1.1.0
- pandas >= 2.3.3
- xlsxwriter >= 3.2.9
- ttkbootstrap >= 1.10.1

## Limitations & Notes

- Only `.docx` files are supported (`.doc` files are detected but skipped with a warning)
- The extractor looks for tables with "REVISIONS" in any header cell (case-insensitive)
- If multiple revision tables are found, only the first one is extracted
- If no matching version row is found, the output file will contain an empty `rows` array
- Document filenames should follow the format: `DOCUMENTID_VERSION_...docx` for proper version extraction

## Troubleshooting

### GUI Not Starting

If the GUI doesn't start, ensure you're using `uv`:
```bash
uv run extract-revisions-gui
```

### No Documents Found

- Verify the input directory path is correct
- Ensure documents have `.docx` extension (not `.doc`)
- Check file permissions

### No Revision Tables Found

- Verify your Word documents contain tables with "REVISIONS" in the header row
- Check that the table headers are in the first row
- Ensure the table is properly formatted

### Version Mismatch

- Verify document filenames follow the format: `DOCUMENTID_VERSION_...docx`
- Check that the version in the filename matches the version in the table's first column

## Building Standalone Executable

You can create a standalone executable that doesn't require Python to be installed.

### Prerequisites

- Python >= 3.11 installed
- All project dependencies installed (`uv sync`)

### Building the Executable

1. **Simple Build (GUI only)**:
   ```bash
   build_exe.bat
   ```

2. **Advanced Build (with options)**:
   ```bash
   # Build GUI executable
   build_exe_advanced.bat gui
   
   # Build CLI executable
   build_exe_advanced.bat cli
   
   # Build both GUI and CLI executables
   build_exe_advanced.bat both
   ```

### Output

The executable(s) will be created in the `dist` folder:
- `CR_Extractor.exe` or `CR_Extractor_GUI.exe` - GUI application
- `CR_Extractor_CLI.exe` - Command-line application

### Distribution

The executable is standalone and includes all dependencies. You can distribute it without requiring users to install Python or any dependencies.

**Note**: The first run of the executable may take a few seconds to extract temporary files. Subsequent runs will be faster.

## License

This project is provided as-is for internal use.
