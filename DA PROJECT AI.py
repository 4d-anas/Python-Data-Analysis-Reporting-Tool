
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import os
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg


class DataAnalysisApp:

    def __init__(self, root):
        self.root = root
        self.root.title("Dynamic Data Analysis & Report Builder")
        self.root.geometry("1150x800")

        self.df = None
        self.report = None
        self.file_path = ""
        self.canvas = None
        self.figure = None

        self.create_gui()

    # ---------------- GUI ----------------

    def create_gui(self):

        file_frame = ttk.LabelFrame(self.root, text="File Selection")
        file_frame.pack(fill="x", padx=10, pady=5)

        ttk.Label(file_frame, text="Select CSV / Excel File:").pack(anchor="w")

        self.path_entry = ttk.Entry(file_frame)
        self.path_entry.pack(side="left", fill="x", expand=True, padx=5)

        ttk.Button(file_frame, text="Browse",
                   command=self.browse_file).pack(side="left", padx=5)

        ttk.Button(file_frame, text="Read",
                   command=self.read_file).pack(side="left", padx=5)

        self.info = tk.Text(self.root, height=4)
        self.info.pack(fill="x", padx=10, pady=5)

        # Report Builder

        report_frame = ttk.LabelFrame(self.root, text="Report Builder")
        report_frame.pack(fill="x", padx=10, pady=5)

        ttk.Label(report_frame, text="Group By Column").grid(
            row=0, column=0, padx=5, pady=10)

        self.group_var = tk.StringVar()
        self.group_combo = ttk.Combobox(
            report_frame, textvariable=self.group_var,
            state="readonly", width=18)
        self.group_combo.grid(row=0, column=1, padx=5)

        ttk.Label(report_frame, text="Aggregation").grid(
            row=0, column=2, padx=5)

        self.agg_var = tk.StringVar(value="sum")
        self.agg_combo = ttk.Combobox(
            report_frame, textvariable=self.agg_var,
            values=["sum", "mean", "average", "max",
                    "min", "count", "median"],
            state="readonly", width=12)
        self.agg_combo.grid(row=0, column=3, padx=5)

        ttk.Label(report_frame, text="Value Column").grid(
            row=0, column=4, padx=5)

        self.value_var = tk.StringVar()
        self.value_combo = ttk.Combobox(
            report_frame, textvariable=self.value_var,
            state="readonly", width=18)
        self.value_combo.grid(row=0, column=5, padx=5)

        ttk.Button(report_frame, text="Preview Report",
                   command=self.preview_report).grid(
            row=1, column=0, padx=5, pady=10)

        ttk.Label(report_frame, text="Export Format").grid(
            row=1, column=2, padx=5)

        self.format_var = tk.StringVar(value="Excel (.xlsx)")
        ttk.Combobox(
            report_frame, textvariable=self.format_var,
            values=["Excel (.xlsx)", "CSV (.csv)"],
            state="readonly", width=15
        ).grid(row=1, column=3, padx=5)

        ttk.Button(report_frame, text="Export Report",
                   command=self.export_report).grid(
            row=1, column=4, padx=5)

        # Chart Builder

        chart_frame = ttk.LabelFrame(self.root, text="Chart Builder")
        chart_frame.pack(fill="x", padx=10, pady=5)

        ttk.Label(chart_frame, text="Chart Type").pack(
            side="left", padx=10)

        self.chart_var = tk.StringVar()

        ttk.Combobox(
            chart_frame, textvariable=self.chart_var,
            values=["Bar", "Column", "Line", "Pie"],
            state="readonly", width=15
        ).pack(side="left", padx=5)

        ttk.Button(chart_frame, text="Preview Chart",
                   command=self.preview_chart).pack(
            side="left", padx=5)

        ttk.Button(chart_frame, text="Export Chart",
                   command=self.export_chart).pack(
            side="left", padx=5)

        # Preview Area

        preview_frame = ttk.LabelFrame(
            self.root, text="Report Preview")
        preview_frame.pack(fill="both", expand=True,
                           padx=10, pady=5)

        self.tree = ttk.Treeview(
            preview_frame, show="headings")

        self.tree.pack(side="left", fill="both", expand=True)

        scroll_y = ttk.Scrollbar(
            preview_frame, orient="vertical",
            command=self.tree.yview)

        scroll_y.pack(side="right", fill="y")

        self.tree.configure(yscrollcommand=scroll_y.set)

        self.chart_area = ttk.Frame(self.root)
        self.chart_area.pack(fill="both", expand=True,
                             padx=10, pady=5)

    # ---------------- Browse File ----------------

    def browse_file(self):

        path = filedialog.askopenfilename(
            filetypes=[
                ("Data Files", "*.csv *.xlsx *.xls"),
                ("CSV Files", "*.csv"),
                ("Excel Files", "*.xlsx *.xls")
            ])

        if path:
            self.path_entry.delete(0, tk.END)
            self.path_entry.insert(0, path)

    # ---------------- Clean Data ----------------

    def clean_text_data(self):

        for col in self.df.select_dtypes(
                include=["object", "string"]).columns:

            # Preserve ID columns
            if col.lower().endswith("_id") or col.lower() == "id":
                self.df[col] = self.df[col].astype("string").str.strip()
                continue

            self.df[col] = (
                self.df[col]
                .astype("string")
                .str.strip()
                .str.replace(r"\s+", " ", regex=True)
                .str.title()
            )

    # ---------------- Read File ----------------

    def read_file(self):

        path = self.path_entry.get().strip()

        if not path:
            messagebox.showerror("Error", "Please select a file.")
            return

        try:
            if path.lower().endswith(".csv"):
                self.df = pd.read_csv(path)

            elif path.lower().endswith((".xlsx", ".xls")):
                self.df = pd.read_excel(path)

            else:
                messagebox.showerror(
                    "Error", "Unsupported file format.")
                return

            self.file_path = path

            # Clean text before generating reports
            self.clean_text_data()

            # Remove duplicate rows
            self.df.drop_duplicates(inplace=True)

            # Detect numeric columns, including numeric-looking text
            self.numeric_columns = []

            for col in self.df.columns:
                converted = pd.to_numeric(
                    self.df[col], errors="coerce")

                if converted.notna().any():
                    self.numeric_columns.append(col)

            self.text_columns = [
                col for col in self.df.columns
                if col not in self.numeric_columns
            ]

            self.group_combo["values"] = self.text_columns
            self.value_combo["values"] = self.numeric_columns

            if self.text_columns:
                self.group_combo.current(0)

            if self.numeric_columns:
                self.value_combo.current(0)

            self.info.delete("1.0", tk.END)

            self.info.insert(
                tk.END,
                f"Total Rows: {len(self.df)}\n"
                f"Total Columns: {len(self.df.columns)}\n"
                f"Column Headings: {', '.join(self.df.columns)}\n"
                "Text cleaning completed successfully."
            )

            self.report = None
            self.clear_preview()

            messagebox.showinfo(
                "Success", "File read and cleaned successfully!")

        except Exception as e:
            messagebox.showerror("Error", str(e))

    # ---------------- Clear Preview ----------------

    def clear_preview(self):

        self.tree.delete(*self.tree.get_children())
        self.tree["columns"] = ()

        if self.canvas:
            self.canvas.get_tk_widget().destroy()
            self.canvas = None

        if self.figure:
            plt.close(self.figure)
            self.figure = None

    # ---------------- Preview Report ----------------

    def preview_report(self):

        if self.df is None:
            messagebox.showerror("Error", "Please read a file first.")
            return

        group = self.group_var.get()
        value = self.value_var.get()
        agg = self.agg_var.get()

        if not group or not value:
            messagebox.showerror(
                "Error", "Please select both columns.")
            return

        try:
            data = self.df.copy()

            # Convert selected value column into numeric format
            data[value] = pd.to_numeric(
                data[value], errors="coerce")

            if agg == "average":
                agg = "mean"

            if agg == "count":
                result = data.groupby(group)[value].count().reset_index()
            else:
                result = (
                    data.groupby(group)[value]
                    .agg(agg)
                    .reset_index()
                )

            result = result.sort_values(
                by=value, ascending=False)

            self.report = result

            self.tree.delete(*self.tree.get_children())
            self.tree["columns"] = list(result.columns)

            for col in result.columns:
                self.tree.heading(col, text=col)
                self.tree.column(
                    col, width=150, anchor="center")

            for _, row in result.iterrows():
                self.tree.insert(
                    "", "end",
                    values=list(row))

            if self.canvas:
                self.canvas.get_tk_widget().destroy()
                self.canvas = None

            messagebox.showinfo(
                "Success", "Report generated successfully!")

        except Exception as e:
            messagebox.showerror("Error", str(e))

    # ---------------- Export Report ----------------

    def export_report(self):

        if self.report is None:
            messagebox.showerror(
                "Error", "Please preview the report first.")
            return

        try:
            folder = os.path.dirname(self.file_path)

            if self.format_var.get() == "Excel (.xlsx)":
                output = os.path.join(
                    folder, "Analysis_Report.xlsx")

                self.report.to_excel(
                    output, index=False)

            else:
                output = os.path.join(
                    folder, "Analysis_Report.csv")

                self.report.to_csv(
                    output, index=False)

            messagebox.showinfo(
                "Success", f"Report saved at:\n{output}")

        except Exception as e:
            messagebox.showerror("Error", str(e))

    # ---------------- Preview Chart ----------------

    def preview_chart(self):

        if self.report is None:
            messagebox.showerror(
                "Error", "Please preview the report first.")
            return

        chart_type = self.chart_var.get()

        if not chart_type:
            messagebox.showerror(
                "Error", "Please select a chart type.")
            return

        try:
            if self.canvas:
                self.canvas.get_tk_widget().destroy()
                self.canvas = None

            if self.figure:
                plt.close(self.figure)

            group = self.report.columns[0]
            value = self.report.columns[1]

            self.figure, ax = plt.subplots(
                figsize=(8, 3.5))

            x = self.report[group].astype(str)
            y = self.report[value]

            if chart_type == "Bar":
                ax.barh(x, y)
                ax.invert_yaxis()

            elif chart_type == "Column":
                ax.bar(x, y)

            elif chart_type == "Line":
                ax.plot(x, y, marker="o")

            elif chart_type == "Pie":

                if (y < 0).any() or y.sum() <= 0:
                    raise ValueError(
                        "Pie charts require non-negative values "
                        "with a positive total.")

                ax.pie(
                    y, labels=x,
                    autopct="%1.1f%%")

            ax.set_title(f"{chart_type} Chart")
            ax.set_xlabel(group)
            ax.set_ylabel(value)

            self.figure.tight_layout()

            self.canvas = FigureCanvasTkAgg(
                self.figure, master=self.chart_area)

            self.canvas.draw()

            self.canvas.get_tk_widget().pack(
                fill="both", expand=True)

        except Exception as e:
            messagebox.showerror("Error", str(e))

    # ---------------- Export Chart ----------------

    def export_chart(self):

        if self.figure is None:
            messagebox.showerror(
                "Error", "Please preview the chart first.")
            return

        try:
            folder = os.path.dirname(self.file_path)

            output = os.path.join(
                folder, "Analysis_Chart.png")

            self.figure.savefig(
                output, dpi=300, bbox_inches="tight")

            messagebox.showinfo(
                "Success", f"Chart saved at:\n{output}")

        except Exception as e:
            messagebox.showerror("Error", str(e))


# ---------------- Main Program ----------------

if __name__ == "__main__":

    root = tk.Tk()
    app = DataAnalysisApp(root)
    root.mainloop()
