import logging
import os
import subprocess
import sys
import threading
import textwrap
from pathlib import Path
from tkinter import (BOTH, DISABLED, END, LEFT, NORMAL, RIGHT, WORD, StringVar, X, Y,
                     filedialog, messagebox)

from ttkbootstrap import Button, Entry, Frame, Label, Labelframe, Scrollbar, Treeview, Window

from extractor.cr_extractor import CRExtractorToExcel
from extractor.document_processor import RevisionTableExtractor
from extractor.utils import setup_logging

COLUMN_WIDTHS = {
    "REQUIREMENT IMPACT": 400,
    "SCHEDULED VERSION": 180,
    "PRODUCT VERSION": 180,
    "VALIDATION DESCRIPTION": 300,
    "VALIDATION STATUS": 180,
    "Crs 'atvcm'": 200,
    "Crs 'ANOVTE'": 200,
    "default": 150
}

COLUMN_ANCHORS = {
    "VALIDATION STATUS": "center",
    "default": "w"
}

WRAP_WIDTHS = {
    "REQUIREMENT IMPACT": 60,
    "VALIDATION DESCRIPTION": 50,
    "default": 30
}

STATUS_TAGS = {
    "VALIDATED": "status_validated",
    "UNKNOWN": "status_unknown",
    "TO BE REVIEWED": "status_to_be_reviewed",
    "NOT VALIDATED": "status_not_validated"
}

STATUS_COLORS = {
    "status_validated": "#C8E6C9",
    "status_unknown": "#FFE0B2",
    "status_to_be_reviewed": "#FFCDD2",
    "status_not_validated": "#FFCDD2",
    "status_default": ""
}


class ExtractorGUI:
    """
    GUI application for the CR Extractor tool.

    Provides a graphical interface for selecting input directories, query files,
    and output directories, and processing Word documents to extract revision tables.
    """
    def __init__(self, root):
        """
        Initialize the GUI application.

        Args:
            root: Tkinter root window instance.

        Example:
            >>> root = Window(themename="cosmo")
            >>> app = ExtractorGUI(root)
            >>> root.mainloop()
        """
        self.root = root
        self.root.title("CR Extractor")
        self.root.geometry("1100x800")

        self.doc_dir_var = StringVar()
        self.query_file_var = StringVar()
        self.output_dir_var = StringVar(value="output")
        self.is_processing = False
        self.cr_extractor = None
        self.treeview = None
        self.treeview_scrollbar_y = None
        self.treeview_scrollbar_x = None

        self.setup_ui()
        self.setup_logging()

    def setup_ui(self):
        """
        Set up the user interface components.

        Creates the main window layout with file selection fields, buttons,
        and log display area.

        Example:
            Called automatically during initialization.
        """
        main_frame = Frame(self.root, padding="10")
        main_frame.pack(fill=BOTH, expand=True)

        file_frame = Labelframe(main_frame, text="File Selection", padding="10")
        file_frame.pack(fill=X, pady=(0, 10))

        doc_dir_frame = Frame(file_frame)
        doc_dir_frame.pack(fill=X, pady=5)
        Label(doc_dir_frame, text="Document Directory:", width=20).pack(side=LEFT, padx=(0, 5))
        Entry(doc_dir_frame, textvariable=self.doc_dir_var, width=50).pack(side=LEFT, fill=X, expand=True, padx=(0, 5))
        Button(
            doc_dir_frame, text="Browse",
            command=self.browse_doc_dir, width=12
        ).pack(side=LEFT)

        query_file_frame = Frame(file_frame)
        query_file_frame.pack(fill=X, pady=5)
        Label(query_file_frame, text="Query File:", width=20).pack(side=LEFT, padx=(0, 5))
        Entry(query_file_frame, textvariable=self.query_file_var, width=50).pack(side=LEFT, fill=X, expand=True, padx=(0, 5))
        Button(
            query_file_frame, text="Browse",
            command=self.browse_query_file, width=12
        ).pack(side=LEFT)

        output_dir_frame = Frame(file_frame)
        output_dir_frame.pack(fill=X, pady=5)
        Label(output_dir_frame, text="Output Directory:", width=20).pack(side=LEFT, padx=(0, 5))
        Entry(output_dir_frame, textvariable=self.output_dir_var, width=50).pack(side=LEFT, fill=X, expand=True, padx=(0, 5))
        Button(
            output_dir_frame, text="Browse",
            command=self.browse_output_dir, width=12
        ).pack(side=LEFT)

        treeview_frame = Frame(main_frame)
        treeview_frame.pack(fill=BOTH, expand=True, padx=5, pady=(10, 5))

        columns = (
            "FONCTION", "VERSION", "CR",
            "SITE", "SCHEDULED VERSION",
            "PRODUCT VERSION",
            "REQUIREMENT IMPACT",
            "VALIDATION DESCRIPTION",
            "Crs 'atvcm'",
            "Crs 'ANOVTE'",
            "VALIDATION STATUS"
        )
        self.treeview = Treeview(treeview_frame, columns=columns, show="headings", height=20)

        column_colors = {
            "FONCTION": "#E3F2FD",
            "VERSION": "#E1F5FE",
            "CR": "#F3E5F5",
            "SITE": "#E8F5E9",
            "SCHEDULED VERSION": "#FFF9C4",
            "PRODUCT VERSION": "#FCE4EC",
            "REQUIREMENT IMPACT": "#FFF3E0",
            "VALIDATION DESCRIPTION": "#E0F2F1",
            "VALIDATION STATUS": "#F1F8E9",
            "Crs 'atvcm'": "#FFF9C4",
            "Crs 'ANOVTE'": "#FFF9C4"
        }

        for col in columns:
            self.treeview.heading(col, text=col)
            width = COLUMN_WIDTHS.get(col, COLUMN_WIDTHS["default"])
            anchor = COLUMN_ANCHORS.get(col, COLUMN_ANCHORS["default"])
            self.treeview.column(col, width=width, anchor=anchor)

        self.column_colors = column_colors
        self.setup_treeview_tags()
        self.treeview_scrollbar_y = Scrollbar(treeview_frame, orient="vertical", command=self.treeview.yview)
        self.treeview_scrollbar_x = Scrollbar(treeview_frame, orient="horizontal", command=self.treeview.xview)
        self.treeview.configure(yscrollcommand=self.treeview_scrollbar_y.set, xscrollcommand=self.treeview_scrollbar_x.set)
        self.treeview.grid(row=0, column=0, sticky="nsew")
        self.treeview_scrollbar_y.grid(row=0, column=1, sticky="ns")
        self.treeview_scrollbar_x.grid(row=1, column=0, sticky="ew")
        treeview_frame.grid_rowconfigure(0, weight=1)
        treeview_frame.grid_columnconfigure(0, weight=1)

        button_frame = Frame(main_frame)
        button_frame.pack(fill=X, pady=(10, 0))

        self.exit_button = Button(
            button_frame,
            text="Exit",
            command=self.shutdown,
            bootstyle="danger",
            width=20
        )
        self.exit_button.pack(side=RIGHT, padx=5)

        self.start_button = Button(
            button_frame,
            text="Start Processing",
            command=self.start_processing,
            bootstyle="success",
            width=20
        )
        self.start_button.pack(side=RIGHT, padx=5)

    def setup_logging(self):
        """
        Set up logging.

        Configures logging handlers.

        Example:
            Called automatically during initialization.
        """
        setup_logging(verbose=False)

        logger = logging.getLogger(__name__)
        logger.info("GUI initialized")

    def browse_doc_dir(self):
        """
        Browse for document directory.

        Opens a directory selection dialog and updates the document directory variable.

        Example:
            Called when user clicks the "Browse" button next to Document Directory field.
        """
        directory = filedialog.askdirectory(title="Select Document Directory")
        if directory:
            self.doc_dir_var.set(directory)

    def browse_query_file(self):
        """
        Browse for query file.

        Opens a file selection dialog for Excel files and updates the query file variable.

        Example:
            Called when user clicks the "Browse" button next to Query File field.
        """
        file_path = filedialog.askopenfilename(
            title="Select Query File",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        if file_path:
            self.query_file_var.set(file_path)

    def browse_output_dir(self):
        """
        Browse for output directory.

        Opens a directory selection dialog and updates the output directory variable.

        Example:
            Called when user clicks the "Browse" button next to Output Directory field.
        """
        directory = filedialog.askdirectory(title="Select Output Directory")
        if directory:
            self.output_dir_var.set(directory)

    def validate_inputs(self):
        """
        Validate that all required inputs are provided.

        Checks that document directory, query file, and output directory are specified
        and that the paths exist.

        Returns:
            True if all inputs are valid, False otherwise.

        Example:
            >>> if gui.validate_inputs():
            ...     gui.start_processing()
        """
        if not self.doc_dir_var.get():
            messagebox.showerror("Error", "Please select a document directory.")
            return False
        if not self.query_file_var.get():
            messagebox.showerror("Error", "Please select a query file.")
            return False
        if not self.output_dir_var.get():
            messagebox.showerror("Error", "Please specify an output directory.")
            return False

        doc_dir = Path(self.doc_dir_var.get())
        if not doc_dir.exists() or not doc_dir.is_dir():
            messagebox.showerror("Error", f"Document directory does not exist: {doc_dir}")
            return False

        query_file = Path(self.query_file_var.get())
        if not query_file.exists() or not query_file.is_file():
            messagebox.showerror("Error", f"Query file does not exist: {query_file}")
            return False

        return True

    def process_documents(self):
        """
        Process documents in a separate thread.

        Extracts revision tables from Word documents and processes CR data.
        Updates UI state during processing and displays success/error messages.

        Example:
            Called automatically in a separate thread when processing starts.
        """
        logger = logging.getLogger(__name__)

        try:
            self.is_processing = True
            self.start_button.config(state=DISABLED, text="Processing...")

            doc_dir = self.doc_dir_var.get()
            query_file = self.query_file_var.get()
            output_dir = self.output_dir_var.get()

            logger.info(f"Starting processing...")
            logger.info(f"Document directory: {doc_dir}")
            logger.info(f"Query file: {query_file}")
            logger.info(f"Output directory: {output_dir}")

            rev_table_ext = RevisionTableExtractor(doc_dir, output_dir)
            dataset_list = rev_table_ext.process_all()

            self.cr_extractor = CRExtractorToExcel(dataset_list, query_file, output_dir)
            rows_data, excel_file_path = self.cr_extractor.extract_cr()

            self.root.after(0, self.update_dataframe_display)

            logger.info("Processing completed successfully!")
            if excel_file_path and excel_file_path.exists():
                self.root.after(0, lambda: self.ask_open_file(excel_file_path))
            else:
                messagebox.showinfo("Success", "Processing completed successfully!")

        except Exception as e:
            logger.error(f"Error during processing: {e}", exc_info=True)
            messagebox.showerror("Error", f"An error occurred during processing:\n{str(e)}")
        finally:
            self.is_processing = False
            self.start_button.config(state=NORMAL, text="Start Processing")

    def start_processing(self):
        """
        Start the document processing in a separate thread.

        Validates inputs and launches processing in a background thread to keep
        the GUI responsive.

        Example:
            Called when user clicks the "Start Processing" button.
        """
        if self.is_processing:
            return

        if not self.validate_inputs():
            return

        thread = threading.Thread(target=self.process_documents, daemon=True)
        thread.start()

    def setup_treeview_tags(self):
        """
        Set up tags for Treeview columns with different background colors.

        Creates tags for each column to apply different background colors.
        Since Treeview doesn't support per-cell backgrounds, rows cycle through
        column colors creating visual distinction.
        Also sets up validation status tags for row-level coloring.

        Example:
            Called automatically during UI setup.
        """
        for col_name, color in self.column_colors.items():
            tag_name = f"col_{col_name.replace(' ', '_')}"
            self.treeview.tag_configure(tag_name, background=color)

        for tag_name, color in STATUS_COLORS.items():
            self.treeview.tag_configure(tag_name, background=color)

    def wrap_text(self, text, width=50):
        """
        Wrap text to specified width for better display in Treeview.

        Args:
            text: Text string to wrap.
            width: Maximum width in characters. Defaults to 50.

        Returns:
            Wrapped text string with newlines.

        Example:
            >>> wrapped = self.wrap_text("Very long text that needs wrapping", width=20)
        """
        if not isinstance(text, str):
            text = str(text)
        if not text:
            return ""
        return "\n".join(textwrap.wrap(text, width=width, break_long_words=True, break_on_hyphens=True))

    def update_dataframe_display(self):
        """
        Update the dataframe display in the Data tab.

        Displays the extracted CR data in a Treeview widget with text wrapping.

        Example:
            Called automatically after processing completes.
        """
        if self.cr_extractor is None or self.cr_extractor.cr_extracted_df.empty:
            return

        for item in self.treeview.get_children():
            self.treeview.delete(item)

        df = self.cr_extractor.cr_extracted_df
        
        for row_idx, (idx, row) in enumerate(df.iterrows()):
            values = []
            for col in df.columns:
                cell_value = row[col]
                if col == "VALIDATION STATUS":
                    values.append(str(cell_value) if cell_value else "")
                else:
                    wrap_width = WRAP_WIDTHS.get(col, WRAP_WIDTHS["default"])
                    wrapped_text = self.wrap_text(cell_value, width=wrap_width)
                    values.append(wrapped_text)

            validation_status = str(row.get("VALIDATION STATUS", "")).strip().upper()
            status_tag = STATUS_TAGS.get(validation_status, "status_default")

            col_idx = row_idx % len(df.columns)
            col_tag = f"col_{df.columns[col_idx].replace(' ', '_')}"
            item = self.treeview.insert("", END, values=values, tags=(col_tag, status_tag))

        for col in df.columns:
            width = COLUMN_WIDTHS.get(col, COLUMN_WIDTHS["default"])
            anchor = COLUMN_ANCHORS.get(col, COLUMN_ANCHORS["default"])
            self.treeview.column(col, width=width, anchor=anchor)

    def ask_open_file(self, file_path: Path):
        """
        Ask the user if they want to open the Excel file.

        Args:
            file_path: Path to the Excel file to potentially open.

        Example:
            Called after processing completes successfully.
        """
        response = messagebox.askyesno(
            "File Saved",
            f"Processing completed successfully!\n\n"
            f"File saved to:\n{file_path}\n\n"
            f"Would you like to open the file now?",
            icon="question"
        )

        if not response:
            return

        try:
            if os.name == 'nt':
                os.startfile(file_path)
            elif os.name == 'posix':
                if sys.platform == 'darwin':
                    subprocess.run(['open', str(file_path)])
                else:
                    subprocess.run(['xdg-open', str(file_path)])
            else:
                subprocess.run(['open', str(file_path)], check=False)

            logger = logging.getLogger(__name__)
            logger.info(f"Opened file: {file_path}")
        except Exception as e:
            logger = logging.getLogger(__name__)
            logger.error(f"Could not open file: {e}")
            messagebox.showerror(
                "Error",
                f"Could not open the file:\n{str(e)}\n\n"
                f"File location: {file_path}"
            )

    def shutdown(self):
        """
        Shutdown the application.

        Prompts for confirmation if processing is in progress, then closes the application.

        Example:
            Called when user clicks the "Exit" button.
        """
        if self.is_processing:
            if not messagebox.askyesno(
                "Confirm Exit",
                "Processing is in progress. Are you sure you want to exit?"
            ):
                return

        logger = logging.getLogger(__name__)
        logger.info("Application shutting down")
        self.root.quit()
        self.root.destroy()

def main():
    """
    Main entry point for the GUI application.

    Creates the main window and starts the GUI event loop.

    Example:
        >>> if __name__ == "__main__":
        ...     main()
    """
    root = Window(themename="cosmo")
    ExtractorGUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()

