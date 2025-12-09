import logging
import re
from typing import Any, Dict, List
from pandas import DataFrame, read_excel, notna
from pathlib import Path

logger = logging.getLogger(__name__)

class CRExtractorToExcel:
    """
    Extracts CRs (IDs starting with 'atvcm') and requirement impacts (SDD_<function>_<id>) from revision tables.
    """
    def __init__(self, revision_table_datasets: List[Dict[str, Any]], query_file: str, output_dir: str):
        """
        Initialize extractor with revision table datasets.

        Args:
            revision_table_datasets: List of datasets with "function_name", "headers", and "rows" keys.
            query_file: Path to Excel query file containing CR ID and site information.
            output_dir: Output directory path for saving Excel files.

        Example:
            >>> datasets = [{"function_name": "CAT", "headers": [...], "rows": [...]}]
            >>> extractor = CRExtractorToExcel(datasets, "query.xlsx", "output")
        """
        self.revision_table_datasets = revision_table_datasets
        self.query_file = read_excel(query_file)
        self.output_dir = Path(output_dir)
        self.cr_extracted_df = DataFrame(columns=("FONCTION", "CR", "SITE", "REQUIREMENT IMPACT"))

    def extract_cr(self) -> List[Dict[str, Any]]:
        """
        Extract CRs and requirement impacts from all datasets.

        Returns:
            List of dictionaries with FONCTION, CR, SITE, and REQUIREMENT IMPACT keys.

        Example:
            >>> results = extractor.extract_cr()
            >>> results[0]
            {'FONCTION': 'CAT', 'CR': 'atvcm01695810', 'SITE': 'Site1', 'REQUIREMENT IMPACT': 'SDD_CAT_SIL0-0009'}
        """
        rows_data = []

        for dataset in self.revision_table_datasets:
            function_name = dataset.get("function_name", "")
            headers = dataset.get("headers", [])
            dataset_rows = dataset.get("rows", [])

            if not headers or not dataset_rows:
                continue

            last_column_header = headers[-1]

            for row in dataset_rows:
                revisions_list = row.get(last_column_header, [])

                if not isinstance(revisions_list, list):
                    continue

                cr_impacts = self.parse_cr_and_impacts(revisions_list, function_name)

                for cr_id, impacts in cr_impacts:
                    site = self.get_site_from_query(cr_id)
                    rows_data.append({
                        "FONCTION": function_name,
                        "CR": cr_id,
                        "SITE": site,
                        "REQUIREMENT IMPACT": "\n".join(impacts) if impacts else ""
                    })

        if rows_data:
            self.cr_extracted_df = DataFrame(rows_data)
        self.save_excel()
        return rows_data

    def save_excel(self):
        """
        Save the extracted CR data to an Excel file.

        Saves the DataFrame to 'cr_extracted.xlsx' in the output directory.
        Logs a warning if no data is available to save.

        Example:
            >>> extractor.save_excel()
            # Saves to output/cr_extracted.xlsx
        """
        if self.cr_extracted_df.empty:
            logger.warning("No CR data to save")
            return
        self.cr_extracted_df.to_excel(self.output_dir / "cr_extracted.xlsx", index=False)
        logger.info(f"Saved to {self.output_dir / 'cr_extracted.xlsx'}")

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
                current_impacts = []

                for impact_match in impact_pattern.finditer(item_stripped):
                    current_impacts.append(impact_match.group(0))
            elif current_cr:
                for impact_match in impact_pattern.finditer(item_stripped):
                    current_impacts.append(impact_match.group(0))

        if current_cr:
            cr_impacts.append((current_cr, current_impacts))

        return cr_impacts

    def get_site_from_query(self, cr_id: str) -> str:
        """
        Get SITE value from query dataframe by matching CR ID in the 'ID' column.

        Args:
            cr_id: Change Request ID to search for (e.g., "atvcm01683256").

        Returns:
            SITE value as string if found, empty string otherwise.

        Example:
            >>> site = extractor.get_site_from_query("atvcm01683256")
            >>> print(site)
            "Site1"
        """
        if self.query_file is None or cr_id is None:
            return ""

        if 'ID' not in self.query_file.columns or 'site' not in self.query_file.columns:
            return ""

        matches = self.query_file[self.query_file['ID'] == cr_id]
        if not matches.empty:
            site_value = matches.iloc[0]['site']
            return str(site_value) if notna(site_value) else ""

        return ""
