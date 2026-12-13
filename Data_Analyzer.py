import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import pandas as pd
import numpy as np

import matplotlib
matplotlib.use("TkAgg")

import matplotlib.pyplot as plt

from matplotlib.backends.backend_tkagg import (
    FigureCanvasTkAgg,
    NavigationToolbar2Tk
)


class DataAnalyzerApp:

    def __init__(self, root):

        self.root = root
        self.root.title("Professional Data Analyzer")
        self.root.geometry("1250x800")
        self.root.minsize(1050, 700)

        # Application variables
        self.file_path = None
        self.df = None
        self.report_df = None
        self.chart_figure = None
        self.chart_canvas = None
        self.toolbar = None

        self.text_columns = []
        self.numeric_columns = []

        self.setup_style()
        self.create_interface()

    # ==========================================
    # STYLING
    # ==========================================

    def setup_style(self):

        style = ttk.Style()

        style.theme_use("clam")

        style.configure(
            "Title.TLabel",
            font=("Segoe UI", 20, "bold"),
            foreground="#1E293B"
        )

        style.configure(
            "Heading.TLabel",
            font=("Segoe UI", 11, "bold"),
            foreground="#334155"
        )

        style.configure(
            "TButton",
            font=("Segoe UI", 10),
            padding=7
        )

        style.configure(
            "Treeview",
            font=("Segoe UI", 10),
            rowheight=28
        )

        style.configure(
            "Treeview.Heading",
            font=("Segoe UI", 10, "bold")
        )

    # ==========================================
    # MAIN INTERFACE
    # ==========================================

    def create_interface(self):

        # Header
        header = ttk.Frame(self.root, padding=15)
        header.pack(fill="x")

        ttk.Label(
            header,
            text="DATA ANALYZER",
            style="Title.TLabel"
        ).pack(anchor="w")

        ttk.Label(
            header,
            text="Analyze Excel and CSV files without writing code",
            font=("Segoe UI", 10)
        ).pack(anchor="w", pady=3)

        # File Selection
        file_frame = ttk.LabelFrame(
            self.root,
            text="File Selection",
            padding=12
        )

        file_frame.pack(fill="x", padx=15, pady=5)

        self.file_entry = ttk.Entry(
            file_frame,
            font=("Segoe UI", 10)
        )

        self.file_entry.pack(
            side="left",
            fill="x",
            expand=True,
            padx=5
        )

        ttk.Button(
            file_frame,
            text="Browse File",
            command=self.browse_file
        ).pack(side="left", padx=5)

        ttk.Button(
            file_frame,
            text="Read File",
            command=self.read_file
        ).pack(side="left", padx=5)

        # Dataset Information
        info_frame = ttk.LabelFrame(
            self.root,
            text="Dataset Information",
            padding=12
        )

        info_frame.pack(fill="x", padx=15, pady=5)

        self.rows_label = ttk.Label(
            info_frame,
            text="Total Rows: -"
        )

        self.rows_label.pack(side="left", padx=20)

        self.columns_label = ttk.Label(
            info_frame,
            text="Total Columns: -"
        )

        self.columns_label.pack(side="left", padx=20)

        self.text_label = ttk.Label(
            info_frame,
            text="Text Columns: -"
        )

        self.text_label.pack(side="left", padx=20)

        self.numeric_label = ttk.Label(
            info_frame,
            text="Numeric Columns: -"
        )

        self.numeric_label.pack(side="left", padx=20)

        # Report Builder
        report_frame = ttk.LabelFrame(
            self.root,
            text="Report Builder",
            padding=12
        )

        report_frame.pack(fill="x", padx=15, pady=5)

        # Group By
        ttk.Label(
            report_frame,
            text="Group By Column:"
        ).grid(row=0, column=0, padx=8, pady=8)

        self.group_var = tk.StringVar()

        self.group_combo = ttk.Combobox(
            report_frame,
            textvariable=self.group_var,
            state="readonly",
            width=20
        )

        self.group_combo.grid(
            row=0,
            column=1,
            padx=8
        )

        # Aggregation
        ttk.Label(
            report_frame,
            text="Aggregation:"
        ).grid(row=0, column=2, padx=8)

        self.aggregation_var = tk.StringVar()

        self.aggregation_combo = ttk.Combobox(
            report_frame,
            textvariable=self.aggregation_var,
            state="readonly",
            width=15,
            values=[
                "sum",
                "mean",
                "average",
                "max",
                "min",
                "count",
                "median"
            ]
        )

        self.aggregation_combo.grid(
            row=0,
            column=3,
            padx=8
        )

        # Value Column
        ttk.Label(
            report_frame,
            text="Value Column:"
        ).grid(row=0, column=4, padx=8)

        self.value_var = tk.StringVar()

        self.value_combo = ttk.Combobox(
            report_frame,
            textvariable=self.value_var,
            state="readonly",
            width=20
        )

        self.value_combo.grid(
            row=0,
            column=5,
            padx=8
        )

        ttk.Button(
            report_frame,
            text="Preview Report",
            command=self.preview_report
        ).grid(
            row=0,
            column=6,
            padx=15
        )

        # Export Controls
        export_frame = ttk.Frame(report_frame)

        export_frame.grid(
            row=1,
            column=0,
            columnspan=7,
            pady=12
        )

        ttk.Label(
            export_frame,
            text="Export Format:"
        ).pack(side="left", padx=5)

        self.export_format_var = tk.StringVar(
            value="Excel (.xlsx)"
        )

        self.export_combo = ttk.Combobox(
            export_frame,
            textvariable=self.export_format_var,
            state="readonly",
            values=[
                "Excel (.xlsx)",
                "CSV (.csv)"
            ],
            width=15
        )

        self.export_combo.pack(
            side="left",
            padx=5
        )

        ttk.Button(
            export_frame,
            text="Export Report",
            command=self.export_report
        ).pack(side="left", padx=10)

        # Main Content Notebook
        self.notebook = ttk.Notebook(self.root)

        self.notebook.pack(
            fill="both",
            expand=True,
            padx=15,
            pady=10
        )

        # Report Tab
        self.report_tab = ttk.Frame(self.notebook)

        self.notebook.add(
            self.report_tab,
            text="Report Preview"
        )

        self.create_report_table()

        # Chart Tab
        self.chart_tab = ttk.Frame(self.notebook)

        self.notebook.add(
            self.chart_tab,
            text="Chart Visualization"
        )

        self.create_chart_interface()

        # Status Bar
        self.status_var = tk.StringVar(
            value="Ready | Please select a CSV or Excel file"
        )

        status_bar = ttk.Label(
            self.root,
            textvariable=self.status_var,
            relief="sunken",
            padding=7
        )

        status_bar.pack(
            fill="x",
            side="bottom"
        )

    # ==========================================
    # REPORT TABLE
    # ==========================================

    def create_report_table(self):

        self.tree = ttk.Treeview(
            self.report_tab,
            show="headings"
        )

        vertical_scroll = ttk.Scrollbar(
            self.report_tab,
            orient="vertical",
            command=self.tree.yview
        )

        horizontal_scroll = ttk.Scrollbar(
            self.report_tab,
            orient="horizontal",
            command=self.tree.xview
        )

        self.tree.configure(
            yscrollcommand=vertical_scroll.set,
            xscrollcommand=horizontal_scroll.set
        )

        self.tree.pack(
            side="top",
            fill="both",
            expand=True
        )

        vertical_scroll.pack(
            side="right",
            fill="y"
        )

        horizontal_scroll.pack(
            side="bottom",
            fill="x"
        )

    # ==========================================
    # CHART INTERFACE
    # ==========================================

    def create_chart_interface(self):

        controls = ttk.Frame(
            self.chart_tab,
            padding=10
        )

        controls.pack(fill="x")

        ttk.Label(
            controls,
            text="Chart Type:"
        ).pack(side="left", padx=5)

        self.chart_type_var = tk.StringVar()

        self.chart_combo = ttk.Combobox(
            controls,
            textvariable=self.chart_type_var,
            state="readonly",
            values=[
                "Bar Chart",
                "Column Chart",
                "Line Chart",
                "Pie Chart"
            ],
            width=18
        )

        self.chart_combo.pack(
            side="left",
            padx=5
        )

        self.chart_combo.set("Column Chart")

        ttk.Button(
            controls,
            text="Preview Chart",
            command=self.preview_chart
        ).pack(side="left", padx=10)

        ttk.Button(
            controls,
            text="Export Chart",
            command=self.export_chart
        ).pack(side="left", padx=5)

        self.chart_area = ttk.Frame(
            self.chart_tab
        )

        self.chart_area.pack(
            fill="both",
            expand=True
        )

    # ==========================================
    # BROWSE FILE
    # ==========================================

    def browse_file(self):

        path = filedialog.askopenfilename(

            title="Select Dataset",

            filetypes=[
                ("Data Files", "*.csv *.xlsx *.xls"),
                ("CSV Files", "*.csv"),
                ("Excel Files", "*.xlsx *.xls"),
                ("All Files", "*.*")
            ]

        )

        if path:

            self.file_path = path

            self.file_entry.delete(0, tk.END)

            self.file_entry.insert(0, path)

            self.df = None
            self.report_df = None

            self.clear_report()
            self.clear_chart()

            self.reset_dataset_info()

            self.group_combo["values"] = []
            self.value_combo["values"] = []

            self.status_var.set(
                "File selected | Click Read File"
            )

    # ==========================================
    # RESET DATASET INFORMATION
    # ==========================================

    def reset_dataset_info(self):

        self.rows_label.config(text="Total Rows: -")
        self.columns_label.config(text="Total Columns: -")
        self.text_label.config(text="Text Columns: -")
        self.numeric_label.config(text="Numeric Columns: -")

    # ==========================================
    # READ FILE
    # ==========================================

    def read_file(self):

        if not self.file_path:

            messagebox.showerror(
                "File Error",
                "Please select a file first."
            )

            return

        try:

            extension = os.path.splitext(
                self.file_path
            )[1].lower()

            if extension == ".csv":

                self.df = pd.read_csv(
                    self.file_path,
                    encoding="utf-8-sig"
                )

            elif extension in [".xlsx", ".xls"]:

                self.df = pd.read_excel(
                    self.file_path
                )

            else:

                messagebox.showerror(
                    "Invalid File",
                    "Please select a CSV or Excel file."
                )

                return

            if self.df.empty:

                messagebox.showwarning(
                    "Empty Dataset",
                    "The selected file contains no data."
                )

                self.df = None
                return

            # Remove extra spaces from headings
            self.df.columns = [
                str(column).strip()
                for column in self.df.columns
            ]

            # Detect columns
            self.detect_columns()

            # Dataset Information
            self.rows_label.config(
                text=f"Total Rows: {len(self.df):,}"
            )

            self.columns_label.config(
                text=f"Total Columns: {len(self.df.columns)}"
            )

            self.text_label.config(
                text=f"Text Columns: {len(self.text_columns)}"
            )

            self.numeric_label.config(
                text=f"Numeric Columns: {len(self.numeric_columns)}"
            )

            # Update Dropdowns
            self.group_combo["values"] = self.text_columns

            self.value_combo["values"] = self.numeric_columns

            self.group_var.set("")
            self.value_var.set("")
            self.aggregation_var.set("")

            self.report_df = None

            self.clear_report()
            self.clear_chart()

            # Display all column headings
            headings = "\n".join(
                [f"• {col}" for col in self.df.columns]
            )

            messagebox.showinfo(
                "File Successfully Read",
                f"Dataset Loaded Successfully!\n\n"
                f"Rows: {len(self.df):,}\n"
                f"Columns: {len(self.df.columns)}\n\n"
                f"Column Headings:\n{headings}"
            )

            self.status_var.set(
                "Dataset loaded successfully | Ready for analysis"
            )

        except Exception as e:

            self.df = None

            messagebox.showerror(
                "Reading Error",
                f"Unable to read file.\n\n{str(e)}"
            )

    # ==========================================
    # DYNAMIC COLUMN DETECTION
    # ==========================================

    def detect_columns(self):

        self.text_columns = []
        self.numeric_columns = []

        for column in self.df.columns:

            series = self.df[column]

            # Already numeric
            if pd.api.types.is_numeric_dtype(series):

                self.numeric_columns.append(column)

            else:

                # Try converting text into numbers
                converted = pd.to_numeric(
                    series,
                    errors="coerce"
                )

                non_empty = series.notna()

                valid_count = converted[non_empty].notna().sum()

                total_count = non_empty.sum()

                if total_count > 0 and (
                    valid_count / total_count >= 0.80
                ):

                    self.numeric_columns.append(column)

                    # Convert numeric-looking text
                    self.df[column] = converted

                else:

                    self.text_columns.append(column)

    # ==========================================
    # CLEAR REPORT
    # ==========================================

    def clear_report(self):

        for item in self.tree.get_children():

            self.tree.delete(item)

        self.tree["columns"] = ()

    # ==========================================
    # CLEAR CHART
    # ==========================================

    def clear_chart(self):

        if self.chart_canvas:

            self.chart_canvas.get_tk_widget().destroy()

            self.chart_canvas = None

        if self.toolbar:

            self.toolbar.destroy()

            self.toolbar = None

        self.chart_figure = None

    # ==========================================
    # PREVIEW REPORT
    # ==========================================

    def preview_report(self):

        if self.df is None:

            messagebox.showerror(
                "Read Error",
                "Please select and read a file first."
            )

            return

        group_column = self.group_var.get()

        aggregation = self.aggregation_var.get()

        value_column = self.value_var.get()

        if not group_column:

            messagebox.showerror(
                "Selection Error",
                "Please select Group By Column."
            )

            return

        if not aggregation:

            messagebox.showerror(
                "Selection Error",
                "Please select Aggregation Method."
            )

            return

        if not value_column:

            messagebox.showerror(
                "Selection Error",
                "Please select Value Column."
            )

            return

        try:

            # Average is equivalent to mean
            if aggregation == "average":

                aggregation = "mean"

            # Prepare GroupBy
            result = self.df.groupby(
                group_column,
                dropna=False
            )[value_column].agg(aggregation)

            # Convert Series into DataFrame
            self.report_df = result.reset_index()

            # Rename aggregation column
            result_column = f"{aggregation}_{value_column}"

            self.report_df.columns = [
                group_column,
                result_column
            ]

            # Sort descending
            self.report_df = self.report_df.sort_values(
                by=result_column,
                ascending=False,
                na_position="last"
            ).reset_index(drop=True)

            # Reset previous outputs
            self.clear_report()
            self.clear_chart()

            # Display report
            self.display_report()

            self.notebook.select(
                self.report_tab
            )

            self.status_var.set(
                f"Report generated successfully | "
                f"{len(self.report_df)} groups"
            )

        except Exception as e:

            messagebox.showerror(
                "Report Error",
                str(e)
            )

    # ==========================================
    # DISPLAY REPORT
    # ==========================================

    def display_report(self):

        if self.report_df is None:

            return

        columns = list(self.report_df.columns)

        self.tree["columns"] = columns

        for column in columns:

            self.tree.heading(
                column,
                text=column
            )

            self.tree.column(
                column,
                width=180,
                anchor="center"
            )

        # Display first 1000 rows for GUI responsiveness.
        # Full report remains available for export.

        display_data = self.report_df.head(1000)

        for _, row in display_data.iterrows():

            values = []

            for value in row:

                if pd.isna(value):

                    values.append("")

                else:

                    values.append(str(value))

            self.tree.insert(
                "",
                tk.END,
                values=values
            )

        if len(self.report_df) > 1000:

            self.status_var.set(
                "Showing first 1000 rows | "
                "Export includes the complete report"
            )

    # ==========================================
    # EXPORT REPORT
    # ==========================================

    def export_report(self):

        if self.df is None:

            messagebox.showerror(
                "Error",
                "Please read the input file first."
            )

            return

        if self.report_df is None:

            messagebox.showerror(
                "Error",
                "Please generate a report first."
            )

            return

        try:

            folder = os.path.dirname(
                self.file_path
            )

            original_name = os.path.splitext(
                os.path.basename(self.file_path)
            )[0]

            if self.export_format_var.get() == "Excel (.xlsx)":

                output_path = os.path.join(
                    folder,
                    f"{original_name}_report.xlsx"
                )

                self.report_df.to_excel(
                    output_path,
                    index=False
                )

            else:

                output_path = os.path.join(
                    folder,
                    f"{original_name}_report.csv"
                )

                self.report_df.to_csv(
                    output_path,
                    index=False,
                    encoding="utf-8-sig"
                )

            messagebox.showinfo(
                "Export Successful",
                f"Report exported successfully!\n\n"
                f"Location:\n{output_path}"
            )

            self.status_var.set(
                "Report exported successfully"
            )

        except Exception as e:

            messagebox.showerror(
                "Export Error",
                str(e)
            )

    # ==========================================
    # PREVIEW CHART
    # ==========================================

    def preview_chart(self):

        if self.df is None:

            messagebox.showerror(
                "Error",
                "Please read a file first."
            )

            return

        if self.report_df is None:

            messagebox.showerror(
                "Error",
                "Please generate a report first."
            )

            return

        chart_type = self.chart_type_var.get()

        if not chart_type:

            messagebox.showerror(
                "Error",
                "Please select a chart type."
            )

            return

        try:

            self.clear_chart()

            group_column = self.report_df.columns[0]

            value_column = self.report_df.columns[1]

            # Avoid overcrowded charts
            chart_data = self.report_df.head(30).copy()

            labels = chart_data[group_column].astype(str)

            values = chart_data[value_column]

            fig, ax = plt.subplots(
                figsize=(9, 5),
                dpi=100
            )

            fig.subplots_adjust(
                bottom=0.25,
                left=0.12,
                right=0.95,
                top=0.88
            )

            # Bar Chart
            if chart_type == "Bar Chart":

                ax.barh(
                    labels[::-1],
                    values[::-1]
                )

                ax.set_xlabel(value_column)

                ax.set_ylabel(group_column)

                ax.set_title(
                    f"{value_column} by {group_column}"
                )

            # Column Chart
            elif chart_type == "Column Chart":

                ax.bar(
                    labels,
                    values
                )

                ax.set_xlabel(group_column)

                ax.set_ylabel(value_column)

                ax.set_title(
                    f"{value_column} by {group_column}"
                )

                plt.setp(
                    ax.get_xticklabels(),
                    rotation=45,
                    ha="right"
                )

            # Line Chart
            elif chart_type == "Line Chart":

                ax.plot(
                    labels,
                    values,
                    marker="o",
                    linewidth=2
                )

                ax.set_xlabel(group_column)

                ax.set_ylabel(value_column)

                ax.set_title(
                    f"{value_column} Trend by {group_column}"
                )

                plt.setp(
                    ax.get_xticklabels(),
                    rotation=45,
                    ha="right"
                )

            # Pie Chart
            elif chart_type == "Pie Chart":

                if (values < 0).any():

                    raise ValueError(
                        "Pie charts cannot display negative values."
                    )

                if values.sum() <= 0:

                    raise ValueError(
                        "Pie chart requires a positive total."
                    )

                ax.pie(
                    values,
                    labels=labels,
                    autopct="%1.1f%%",
                    startangle=90
                )

                ax.set_title(
                    f"{value_column} Distribution"
                )

            fig.tight_layout()

            self.chart_figure = fig

            # Embed chart inside Tkinter
            self.chart_canvas = FigureCanvasTkAgg(
                fig,
                master=self.chart_area
            )

            self.chart_canvas.draw()

            self.chart_canvas.get_tk_widget().pack(
                fill="both",
                expand=True
            )

            # Navigation toolbar
            self.toolbar = NavigationToolbar2Tk(
                self.chart_canvas,
                self.chart_area
            )

            self.toolbar.update()

            self.notebook.select(
                self.chart_tab
            )

            self.status_var.set(
                f"{chart_type} generated successfully"
            )

        except Exception as e:

            self.clear_chart()

            messagebox.showerror(
                "Chart Error",
                str(e)
            )

    # ==========================================
    # EXPORT CHART
    # ==========================================

    def export_chart(self):

        if self.chart_figure is None:

            messagebox.showerror(
                "Error",
                "Please generate a chart first."
            )

            return

        try:

            folder = os.path.dirname(
                self.file_path
            )

            original_name = os.path.splitext(
                os.path.basename(self.file_path)
            )[0]

            chart_type = self.chart_type_var.get().replace(
                " ",
                "_"
            ).lower()

            output_path = os.path.join(
                folder,
                f"{original_name}_{chart_type}.png"
            )

            self.chart_figure.savefig(
                output_path,
                dpi=300,
                bbox_inches="tight"
            )

            messagebox.showinfo(
                "Chart Exported",
                f"Chart saved successfully!\n\n"
                f"Location:\n{output_path}"
            )

            self.status_var.set(
                "Chart exported successfully"
            )

        except Exception as e:

            messagebox.showerror(
                "Export Error",
                str(e)
            )


# ==========================================
# APPLICATION ENTRY POINT
# ==========================================

def main():

    root = tk.Tk()

    app = DataAnalyzerApp(root)

    root.mainloop()


if __name__ == "__main__":

    main()