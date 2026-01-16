import logging
from pathlib import Path
from typing import Any, Dict, List, Optional

from docx import Document
from docx.table import Table

from extractor.utils import (find_word_documents, get_function_name_and_version, save_json,
                             table_to_dataframe_format)

logger = logging.getLogger(__name__)


class RevisionTableExtractor:
    """
    Extracts revision tables from Word documents and processes them into structured JSON format.
    """
    def __init__(self, input_dir: str, output_dir: str = "output"):
        """
        Initialize the RevisionTableExtractor.

        Args:
            input_dir: Path to the directory containing Word documents to process.
            output_dir: Path to the output directory for JSON files. Defaults to "output".

        Example:
            >>> extractor = RevisionTableExtractor("documents", "output")
            >>> datasets = extractor.process_all()
        """
        self.input_dir = Path(input_dir)
        self.output_dir = Path(output_dir)
        self.output_dir.mkdir(parents=True, exist_ok=True)

        logger.info(f"Input directory: {self.input_dir}")
        logger.info(f"Output directory: {self.output_dir}")

    def has_revisions_in_any_header(self, table: Table, rev_keyword: str = "revisions") -> bool:
        """
        Check if any header cell in the table contains the specified keyword.

        Args:
            table: The Word document table to check.
            rev_keyword: Keyword to search for in header cells. Defaults to "revisions".

        Returns:
            True if any header contains the keyword (case-insensitive), False otherwise.

        Example:
            >>> if extractor.has_revisions_in_any_header(table):
            ...     print("Found revision table")
        """
        if not table.rows or len(table.rows[0].cells) == 0:
            return False

        return any(
            rev_keyword in cell.text.strip().lower()
            for cell in table.rows[0].cells
            if cell.text.strip()
        )

    def extract_revision_tables(self, doc_path: Path) -> Dict[str, Any]:
        """
        Extract the first revision table found in a Word document.

        Searches through all tables in the document and returns the first table
        that has 'revisions' in any of its header cells.

        Args:
            doc_path: Path to the Word document (.docx file).

        Returns:
            Dictionary containing:
                - "revision_table_dataframe": Dictionary with headers, rows, and table_index
                  if a revision table is found
                - "error": Error message string if an exception occurs

        Example:
            >>> result = extractor.extract_revision_tables(Path("document.docx"))
            >>> if "revision_table_dataframe" in result:
            ...     print(f"Found table at index {result['revision_table_dataframe']['table_index']}")
        """
        try:
            doc = Document(str(doc_path))
            revision_table_dataframe_format = None

            for table_idx, table in enumerate(doc.tables):
                if len(table.rows) == 0:
                    continue

                if self.has_revisions_in_any_header(table):
                    if revision_table_dataframe_format is None:
                        revision_table_dataframe_format = table_to_dataframe_format(table)
                        revision_table_dataframe_format["table_index"] = table_idx + 1
                    break

            result = {}
            if revision_table_dataframe_format is not None:
                result["revision_table_dataframe"] = revision_table_dataframe_format
            return result

        except Exception as e:
            return {"error": str(e)}

    def process_document(self, doc_path: Path) -> Optional[Path]:
        """
        Process a single document and save the revision table data to a JSON file.

        Extracts revision table data, filters rows by version (extracted from filename),
        processes the last column data by splitting on newlines, and saves the result as JSON.

        Args:
            doc_path: Path to the Word document to process.

        Returns:
            Dictionary containing the output data if successful, None if no revision table found.

        Example:
            >>> output_data = extractor.process_document(Path("HSD0000784046_M0_AVELIA.docx"))
            >>> if output_data:
            ...     print(f"Processed {output_data['function_name']} version {output_data['version']}")
        """
        logger.info(f"Processing: {doc_path.name}")
        extracted_data = self.extract_revision_tables(doc_path)
        json_path = self.output_dir / f"{doc_path.stem}.json"

        if "revision_table_dataframe" not in extracted_data:
            logger.warning(f"No revision table with REVISIONS header found in {doc_path.name}")
            return None

        output_data = extracted_data["revision_table_dataframe"]
        headers = output_data.get("headers")
        rows = output_data.get("rows")

        if not headers or not isinstance(headers, list) or len(headers) == 0:
            logger.warning(f"No headers found in {doc_path.name}")
            return None

        function_name, versions_to_match = get_function_name_and_version(doc_path)
        if not versions_to_match or not versions_to_match[0]:
            logger.warning(f"No version found in {doc_path.name}")
            return None

        versions_set = set(v for v in versions_to_match if v)
        filtered_rows = list(
            row for row in rows
            if row.get(headers[0], "").strip() in versions_set
        )

        if not filtered_rows:
            logger.warning(f"No rows found in {doc_path.name} matching versions {versions_to_match}")
            return None

        last_column_header = headers[-1]
        for row in filtered_rows:
            if last_column_header not in row:
                continue

            row[last_column_header] = list(
                line.strip().replace("\t", " ")
                for line in str(row[last_column_header]).split('\n')
                if line.strip()
            )
        logger.info(f"Filtered to {len(filtered_rows)} row(s) matching versions {versions_to_match}")
        output_data["json_path"] = json_path.name
        output_data["rows"] = filtered_rows
        output_data["function_name"] = function_name
        output_data["version"] = versions_to_match[0]
        output_data["versions"] = versions_to_match
        return output_data

    def process_all(self) -> List[Path]:
        """
        Process all Word documents in the input directory.

        Finds all .docx files in the input directory, processes each one,
        and saves the extracted revision table data to JSON files.

        Returns:
            List of dictionaries containing the output data for each document.

        Example:
            >>> extractor = RevisionTableExtractor("documents", "output")
            >>> datasets = extractor.process_all()
            >>> print(f"Processed {len(datasets)} documents")
        """
        supported_files, unsupported_files = find_word_documents(self.input_dir)

        if unsupported_files:
            logger.warning(f"Found {len(unsupported_files)} .doc file(s). python-docx only supports .docx format.")
            logger.warning(f"Files: {', '.join([f.name for f in unsupported_files])}")

        if not supported_files:
            logger.warning(f"No .docx documents found in {self.input_dir}")
            return []

        logger.info(f"Found {len(supported_files)} Word document(s)")

        output_data_list = []
        for doc_path in supported_files:
            try:
                output_data = self.process_document(doc_path)
                if output_data:
                    output_data_list.append(output_data)

            except Exception as e:
                logger.error(f"Error processing {doc_path.name}: {e}")

        logger.info(f"Processing complete. detected {len(output_data_list)} revision table datasets.")
        return output_data_list
