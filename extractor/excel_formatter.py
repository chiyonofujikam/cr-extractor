"""
Excel Formatting Module

Handles all Excel file styling and formatting operations.
"""

import warnings
from typing import Optional
from pandas import DataFrame
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

warnings.filterwarnings("ignore", message=".*Workbook contains no default style.*", category=UserWarning)
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

EXCEL_CONFIG = {
    "header_fill_color": "ADD8E6",
    "header_font_size": 12,
    "data_font_size": 11,
    "row_height": 80,
    "column_width": 150,
    "sheet_name": "CRs",
    "font_name": "Raleway"
}

VALIDATION_STATUS_COLORS = {
    "VALIDATED": "C8E6C9",
    "UNKNOWN": "FFE0B2",
    "TO BE REVIEWED": "FFCDD2",
    "NOT VALIDATED": "FFCDD2"
}


class ExcelFormatter:
    """
    Handles Excel file formatting and styling operations.
    """

    def __init__(self, df: DataFrame, file_path: str):
        """
        Initialize Excel formatter with DataFrame and file path.

        Args:
            df: DataFrame containing the data to format.
            file_path: Path to the Excel file to format.
        """
        self.df = df
        self.file_path = file_path

    def format(self) -> None:
        """
        Apply all formatting to the Excel file.

        Formats headers, data rows, dimensions, alignment, and borders.
        """
        try:
            with warnings.catch_warnings():
                warnings.filterwarnings("ignore", message=".*Workbook contains no default style.*", category=UserWarning)
                warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")
                self.df.to_excel(
                    self.file_path,
                    index=False,
                    sheet_name=EXCEL_CONFIG["sheet_name"]
                )
                wb = load_workbook(self.file_path)
                ws = wb[EXCEL_CONFIG["sheet_name"]]

                validation_status_col = self._format_headers(ws)
                self._format_data_rows(ws, validation_status_col)
                self._apply_alignment(ws)
                self._apply_borders(ws)

                wb.save(self.file_path)
                wb.close()

        except Exception as e:
            import logging
            logger = logging.getLogger(__name__)
            logger.warning(f"Could not apply formatting to Excel file: {e}")

    def _format_headers(self, ws) -> Optional[int]:
        """
        Format Excel worksheet headers.

        Args:
            ws: OpenPyXL worksheet object.

        Returns:
            Column index of VALIDATION STATUS column, or None if not found.
        """
        header_row = 1
        header_fill = PatternFill(
            start_color=EXCEL_CONFIG["header_fill_color"],
            end_color=EXCEL_CONFIG["header_fill_color"],
            fill_type="solid"
        )
        header_font = Font(name=EXCEL_CONFIG["font_name"], bold=True, size=EXCEL_CONFIG["header_font_size"])
        validation_status_col = None

        for col_idx, cell in enumerate(ws[header_row], start=1):
            cell.fill = header_fill
            cell.font = header_font
            if cell.value == "VALIDATION STATUS":
                validation_status_col = col_idx

        return validation_status_col

    def _format_data_rows(self, ws, validation_status_col: Optional[int]) -> None:
        """
        Format Excel worksheet data rows with fonts and validation status colors.

        Args:
            ws: OpenPyXL worksheet object.
            validation_status_col: Column index of VALIDATION STATUS column.
        """
        data_font = Font(name=EXCEL_CONFIG["font_name"], size=EXCEL_CONFIG["data_font_size"])
        status_fills = {
            status: PatternFill(start_color=color, end_color=color, fill_type="solid")
            for status, color in VALIDATION_STATUS_COLORS.items()
        }

        for row_idx, (idx, row) in enumerate(self.df.iterrows(), start=2):
            for col_idx in range(1, len(self.df.columns) + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                cell.font = data_font

            if validation_status_col:
                validation_status = str(row.get("VALIDATION STATUS", "")).strip().upper()
                cell = ws.cell(row=row_idx, column=validation_status_col)
                fill = status_fills.get(validation_status)
                if fill:
                    cell.fill = fill

    def _apply_alignment(self, ws) -> None:
        """
        Apply text alignment and wrapping to all cells in Excel worksheet.

        Args:
            ws: OpenPyXL worksheet object.
        """
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for cell in row:
                if cell.alignment is None:
                    cell.alignment = Alignment(wrap_text=True, vertical='top')
                else:
                    cell.alignment = Alignment(
                        wrap_text=True,
                        vertical=cell.alignment.vertical if cell.alignment.vertical else 'top',
                        horizontal=cell.alignment.horizontal if cell.alignment.horizontal else 'general'
                    )

    def _apply_borders(self, ws) -> None:
        """
        Apply borders to all cells in Excel worksheet.

        Args:
            ws: OpenPyXL worksheet object.
        """
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for cell in row:
                cell.border = thin_border
