import argparse

from extractor.document_processor import RevisionTableExtractor
from extractor.cr_extractor import CRExtractorToExcel
from extractor.utils import setup_logging


def main():
    """
    Main entry point for the command-line interface.

    Parses command-line arguments and processes Word documents to extract revision tables.

    Args:
        No direct arguments. Uses command-line arguments:
        -i, --input-dir: Directory containing Word documents
        -q, --query-file: Query file containing the revision keyword
        -o, --output: Output directory for JSON files (default: output)
        -v, --verbose: Enable verbose logging (DEBUG level)

    Returns:
        None

    Example:
        Run from command line:
        >>> python -m extractor.cli -i documents -q query.xlsx -o output -v
        Or:
        >>> extract-revisions -i documents -q query.xlsx -o output -v
    """
    parser = argparse.ArgumentParser(
        description="Extract revision tables from Word documents"
    )
    parser.add_argument(
        "-i", "--input-dir",
        type=str,
        help="Directory containing Word documents"
    )
    parser.add_argument(
        "-q", "--query-file",
        type=str,
        help="Query file containing the revision keyword"
    )
    parser.add_argument(
        "-o", "--output",
        type=str,
        default="output",
        help="Output directory for JSON files (default: output)"
    )
    parser.add_argument(
        "-v", "--verbose",
        action="store_true",
        help="Enable verbose logging (DEBUG level)"
    )

    args = parser.parse_args()

    setup_logging(verbose=args.verbose)

    rev_tabel_ext = RevisionTableExtractor(
        args.input_dir,
        args.output
    )
    dataset_list = rev_tabel_ext.process_all()

    cr_ext = CRExtractorToExcel(
        dataset_list,
        args.query_file,
        args.output
    )
    rows_data, excel_file_path = cr_ext.extract_cr()
    if excel_file_path:
        print(f"Excel file saved to: {excel_file_path}")

if __name__ == "__main__":
    main()
