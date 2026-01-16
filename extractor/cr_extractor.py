import logging
import re
import warnings
from datetime import datetime
from typing import Any, Dict, List, Tuple, Optional
from pandas import DataFrame, read_excel, notna
from pathlib import Path

from extractor.validation_analyzer import ValidationAnalyzer
from extractor.excel_formatter import ExcelFormatter

logger = logging.getLogger(__name__)

COLUMN_NAMES = (
    "FONCTION", "VERSION", "CR",
    "SITE", "SCHEDULED VERSION", "PRODUCT VERSION",
    "REQUIREMENT IMPACT",
    "VALIDATION DESCRIPTION",
    "Crs 'atvcm'", "Crs 'ANOVTE'",
    "VALIDATION STATUS"
)

class CRExtractorToExcel:
    """
    Extracts CRs (IDs starting with 'atvcm') and requirement impacts (SDD_<function>_<id>) from revision tables.
    """
    def __init__(self, revision_table_datasets: List[Dict[str, Any]], query_file: str, output_dir: str):
        """
        Initialize extractor with revision table datasets.

        Args:
            revision_table_datasets: List of datasets with "function_name", "headers", "rows", and "versions" keys.
            query_file: Path to Excel query file containing CR ID and site information.
            output_dir: Output directory path for saving Excel files.

        Example:
            >>> datasets = [
                {
                    "function_name": "CAT",
                    "headers": [...],
                    "rows": [...],
                    "versions": ["M0", "L0", "K0", "J0"]
                }
            ]
            >>> extractor = CRExtractorToExcel(datasets, "query.xlsx", "output")
        """
        self.revision_table_datasets = revision_table_datasets
        self.query_file = read_excel(query_file)
        self.output_dir = Path(output_dir)
        self.validation_analyzer = ValidationAnalyzer(confidence_threshold=0.6)
        self.cr_extracted_df = DataFrame(columns=COLUMN_NAMES)

    def extract_cr(self) -> Tuple[List[Dict[str, Any]], Optional[Path]]:
        """
        Extract CRs and requirement impacts from all datasets.

        Returns:
            Tuple of (rows_data, excel_file_path) where:
            - rows_data: List of dictionaries with
              - FONCTION,
              - VERSION,
              - CR,
              - SITE,
              - SCHEDULED VERSION,
              - PRODUCT VERSION,
              - REQUIREMENT IMPACT,
              - VALIDATION DESCRIPTION,
              - VALIDATION STATUS,
              - Crs 'atvcm',
              - and Crs 'ANOVTE' keys.
            - excel_file_path: Path to the saved Excel file, or None if no data.

        Example:
            >>> results, file_path = extractor.extract_cr()
            >>> results[0]
            {
                'FONCTION': 'CAT',
                'VERSION': 'M0',
                'CR': 'atvcm01695810',
                'SITE': 'Site1', 'SCHEDULED VERSION': 'V1.0', 'PRODUCT VERSION': 'V2.0',
                'REQUIREMENT IMPACT': 'SDD_CAT_SIL0-0009',
                'VALIDATION DESCRIPTION': 'Description text',
                'VALIDATION STATUS': 'VALIDATED',
                "Crs 'atvcm'": 'atvcm01742328\natvcm01700957',
                "Crs 'ANOVTE'": 'ANOVTE-3738'
            }
        """
        rows_data = []

        for dataset in self.revision_table_datasets:
            function_name = dataset.get("function_name", "")
            headers = dataset.get("headers", [])
            dataset_rows = dataset.get("rows", [])
            if not headers or not dataset_rows:
                continue

            version_header = headers[0] if headers else ""
            last_column_header = headers[-1]
            for row in dataset_rows:
                version = row.get(version_header, "").strip() if version_header else ""
                revisions_list = row.get(last_column_header, [])
                if not isinstance(revisions_list, list):
                    continue

                cr_impacts = self.parse_cr_and_impacts(revisions_list, function_name)
                for cr_id, impacts in cr_impacts:
                    query_data = self.get_query_data(cr_id)
                    validation_status, _, crs_atvcm, crs_anovte = self.validation_analyzer.analyze(
                        query_data["validation_description"]
                    )
                    impacts_list = impacts if impacts else [""]
                    for impact in impacts_list:
                        rows_data.append(self._create_row_data(
                            function_name, version, cr_id, query_data,
                            validation_status, crs_atvcm, crs_anovte, impact
                        ))

        if rows_data:
            self.cr_extracted_df = DataFrame(rows_data)
            excel_file_path = self.save_excel()
        else:
            excel_file_path = None
        return rows_data, excel_file_path

    def _create_row_data(
        self, function_name: str, version: str, cr_id: str,
        query_data: Dict[str, str], validation_status: str,
        crs_atvcm: str, crs_anovte: str, impact: str
    ) -> Dict[str, Any]:
        """
        Create a row data dictionary for a CR entry.

        Args:
            function_name: Function name.
            version: Version string.
            cr_id: Change Request ID.
            query_data: Dictionary with site, scheduled_version, product_version, validation_description.
            validation_status: Validation status string.
            crs_atvcm: ATVCM CR identifiers.
            crs_anovte: ANOVTE CR identifiers.
            impact: Requirement impact string.

        Returns:
            Dictionary with row data.
        """
        return {
            "FONCTION": function_name,
            "VERSION": version,
            "CR": cr_id,
            "SITE": query_data["site"],
            "SCHEDULED VERSION": query_data["scheduled_version"],
            "PRODUCT VERSION": query_data["product_version"],
            "REQUIREMENT IMPACT": impact,
            "VALIDATION DESCRIPTION": query_data["validation_description"],
            "Crs 'atvcm'": crs_atvcm,
            "Crs 'ANOVTE'": crs_anovte,
            "VALIDATION STATUS": validation_status
        }

    def save_excel(self) -> Optional[Path]:
        """
        Save the extracted CR data to an Excel file with color coding for validation status.

        Saves the DataFrame to 'cr_extracted.xlsx' in the output directory.
        Applies color coding to the VALIDATION STATUS column:
        - VALIDATED: Light green (#C8E6C9)
        - UNKNOWN: Orange (#FFE0B2)
        - TO BE REVIEWED: Light red (#FFCDD2)
        - NOT VALIDATED: Light red (#FFCDD2)

        Returns:
            Path to the saved Excel file, or None if no data to save.

        Example:
            >>> file_path = extractor.save_excel()
        """
        if self.cr_extracted_df.empty:
            logger.warning("No CR data to save")
            return None

        file_path = self.output_dir / f'cr_extracted_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx'
        ExcelFormatter(
            self.cr_extracted_df,
            str(file_path)
        ).format()
        logger.info(f"Saved to {file_path}")
        return file_path

    def parse_cr_and_impacts(self, revisions_list: List[str], function_name: str) -> List[tuple]:
        """
        Parse CRs and impacts from revisions list. Impacts are associated with the preceding CR.

        Uses regex patterns to extract CR IDs (atvcm\d+) and requirement impacts (SDD_<function>_<id>).
        Impacts found after a CR ID are associated with that CR until the next CR ID is found.

        Args:
            revisions_list: List of strings containing CR IDs and requirement impacts.
            function_name: Function name used to match requirement impact patterns (e.g., "CAT", "DRS").

        Returns:
            List of tuples where each tuple contains (cr_id, list_of_impacts).

        Example:
            >>> revisions = ["CR atvcm01695810", "SDD_CAT_SIL0-0009: Modified", "CR atvcm01676759"]
            >>> parse_cr_and_impacts(revisions, "CAT")
            [('atvcm01695810', ['SDD_CAT_SIL0-0009']), ('atvcm01676759', [])]
        """
        cr_impacts = []
        current_cr = None
        current_impacts = []

        cr_pattern = re.compile(r'\batvcm\d+')
        impact_pattern = re.compile(rf'\bSDD_{re.escape(function_name)}_[A-Za-z0-9\-]+')

        for item in revisions_list:
            if not isinstance(item, str):
                continue

            item_stripped = item.strip()
            cr_match = cr_pattern.search(item_stripped)
            if cr_match:
                if current_cr:
                    cr_impacts.append((current_cr, current_impacts))

                current_cr = cr_match.group(0)
                current_impacts = list(
                    impact_match.group(0)
                    for impact_match in impact_pattern.finditer(item_stripped)
                )

            elif current_cr:
                for impact_match in impact_pattern.finditer(item_stripped):
                    current_impacts.append(impact_match.group(0))

        if current_cr:
            cr_impacts.append((current_cr, current_impacts))

        return cr_impacts

    def _find_column_by_name(self, column_name: str) -> Optional[str]:
        """
        Find a column in query file by case-insensitive name matching.

        Args:
            column_name: Column name to search for (case-insensitive).

        Returns:
            Actual column name if found, None otherwise.
        """
        if self.query_file is None:
            return None

        column_name_lower = column_name.lower()
        for col in self.query_file.columns:
            if col.lower() == column_name_lower:
                return col

        return None

    def get_query_data(self, cr_id: str) -> Dict[str, str]:
        """
        Get SITE, SCHEDULED VERSION, PRODUCT VERSION, and VALIDATION DESCRIPTION values from
        query dataframe by matching CR ID in the 'ID' column.

        Args:
            cr_id: Change Request ID to search for (e.g., "atvcm01683256").

        Returns:
            Dictionary with "site", "scheduled_version", "product_version", and "validation_description" keys.
            Values are strings if found, empty strings otherwise.

        Example:
            >>> data = extractor.get_query_data("atvcm01683256")
            >>> print(data)
            {
                'site': 'Site1',
                'scheduled_version': 'V1.0',
                'product_version': 'V2.0',
                'validation_description': 'Description text'
            }
        """
        result = {
            "site": "",
            "scheduled_version": "",
            "product_version": "",
            "validation_description": ""
        }

        if self.query_file is None or cr_id is None:
            return result

        if 'ID' not in self.query_file.columns:
            return result

        matches = self.query_file[self.query_file['ID'] == cr_id]
        if matches.empty:
            return result

        row = matches.iloc[0]
        
        if 'site' in self.query_file.columns:
            site_value = row['site']
            result["site"] = str(site_value) if notna(site_value) else ""

        scheduled_version_col = self._find_column_by_name('scheduled version')
        if scheduled_version_col:
            scheduled_version_value = row[scheduled_version_col]
            result["scheduled_version"] = str(scheduled_version_value) if notna(scheduled_version_value) else ""

        product_version_col = self._find_column_by_name('product version')
        if product_version_col:
            product_version_value = row[product_version_col]
            result["product_version"] = str(product_version_value) if notna(product_version_value) else ""

        validation_description_col = (
            self._find_column_by_name('validation_description') or
            self._find_column_by_name('validation description')
        )
        if validation_description_col:
            validation_description_value = row[validation_description_col]
            result["validation_description"] = str(validation_description_value) if notna(validation_description_value) else ""

        return result
