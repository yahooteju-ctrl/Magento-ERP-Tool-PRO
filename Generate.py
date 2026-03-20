import pandas as pd
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinterdnd2 import DND_FILES, TkinterDnD
from pandastable import Table
import os
import re

# ---------------- CONFIG ---------------- #

magento_columns = [
    "sku", "name", "item_number", "price", "qty",
    "vendor_code", "vendor_name", "uom_erp",
    "ram", "storage_capacity",
    "size", "carpet_size", "color",
    "barcodes",
    "configurable_variations",
    "configurable_variation_labels",
    "url_key",
    "status"
]

# ---------------- UTIL ---------------- #

def generate_url_key(name, sku, country):
    if not name or not sku:
        return ""

    url = f"{name}-{country}-{sku}".lower()

    url = re.sub(r'[^\w]+', '-', url)
    url = re.sub(r'-+', '-', url)
    return url.strip('-')

# ---------------- APP ---------------- #

class MagentoApp:

    def __init__(self, root):
        self.root = root
        self.root.title("Magento ERP Tool PRO")
        self.root.geometry("1100x700")

        self.files = []
        self.df_preview = None

        self.create_ui()

    # ---------------- UI ---------------- #

    def create_ui(self):

        title = ttk.Label(self.root, text="Magento ERP Tool PRO", font=("Arial", 18, "bold"))
        title.pack(pady=5)

        # Country dropdown
        frame = ttk.Frame(self.root)
        frame.pack()

        ttk.Label(frame, text="Country:").pack(side="left")

        self.country_var = tk.StringVar()
        self.country_box = ttk.Combobox(
            frame,
            textvariable=self.country_var,
            values=["qatar", "uae", "oman"],
            state="readonly",
            width=10
        )
        self.country_box.pack(side="left", padx=5)
        self.country_box.set("qatar")

        self.country_box.bind("<<ComboboxSelected>>", self.update_slug_preview)

        # Slug preview
        self.slug_var = tk.StringVar()
        ttk.Label(self.root, textvariable=self.slug_var, foreground="blue").pack()

        # Drag drop
        self.drop_label = tk.Label(
            self.root,
            text="Drag & Drop Excel Files Here",
            height=4,
            relief="ridge"
        )
        self.drop_label.pack(fill="x", padx=10, pady=5)

        self.drop_label.drop_target_register(DND_FILES)
        self.drop_label.dnd_bind("<<Drop>>", self.drop_files)

        # Buttons
        btn = ttk.Frame(self.root)
        btn.pack(pady=5)

        ttk.Button(btn, text="Select Files", command=self.select_files).pack(side="left", padx=5)
        ttk.Button(btn, text="Process", command=self.process_files).pack(side="left", padx=5)

        # Toolbar (ERP)
        toolbar = ttk.Frame(self.root)
        toolbar.pack(fill="x", pady=5)

        ttk.Button(toolbar, text="➕ Add Row", command=self.add_row).pack(side="left", padx=5)
        ttk.Button(toolbar, text="🗑 Delete Row", command=self.delete_row).pack(side="left", padx=5)
        ttk.Button(toolbar, text="📋 Duplicate Row", command=self.duplicate_row).pack(side="left", padx=5)
        ttk.Button(toolbar, text="✔ Validate", command=self.validate_data).pack(side="left", padx=5)

        # Table frame
        self.table_frame = tk.Frame(self.root)
        self.table_frame.pack(fill="both", expand=True)

    # ---------------- FILE HANDLING ---------------- #

    def drop_files(self, event):
        self.files = self.root.tk.splitlist(event.data)
        messagebox.showinfo("Loaded", f"{len(self.files)} file(s) added")

    def select_files(self):
        self.files = filedialog.askopenfilenames(filetypes=[("Excel Files", "*.xlsx")])

    # ---------------- PROCESS ---------------- #

    def process_files(self):

        if not self.files:
            messagebox.showwarning("Warning", "No files selected")
            return

        all_output = []
        country = self.country_var.get()

        for file in self.files:

            df = pd.read_excel(file)
            df.columns = df.columns.str.strip()

            if "Parent Name" not in df.columns or "Barcode No." not in df.columns:
                continue

            attribute_cols = [
                c for c in df.columns
                if c.lower() in ["ram", "storage capacity", "size", "color", "carpet size"]
            ]

            output_rows = []

            grouped = df.groupby("Parent Name", dropna=False)

            for parent, group in grouped:

                group = group.reset_index(drop=True)

                # CHILD ROWS
                for _, row in group.iterrows():

                    out = {col: "" for col in magento_columns}

                    out["sku"] = str(row.get("Barcode No.", "")).strip()
                    out["name"] = row.get("Product Name", "")
                    out["item_number"] = row.get("Item No.", "")
                    out["price"] = row.get("Standard Price With VAT", "")
                    out["qty"] = row.get("Location Stock", "")
                    out["vendor_code"] = str(row.get("Vendor No.", "")).strip()
                    out["vendor_name"] = row.get("Vendor Name", "")
                    out["uom_erp"] = row.get("UOM Code", "")

                    out["ram"] = row.get("Ram", "")
                    out["storage_capacity"] = row.get("Storage Capacity", "")
                    out["size"] = row.get("Size", "")
                    out["carpet_size"] = row.get("Carpet Size", "")
                    out["color"] = row.get("Color", "")

                    out["url_key"] = generate_url_key(out["name"], out["sku"], country)

                    if not out["sku"] or not out["name"]:
                        out["status"] = "MISSING"

                    output_rows.append(out)

                # PARENT ROW
                first = group.iloc[0]
                last = group.iloc[-1]

                parent_row = {col: "" for col in magento_columns}

                parent_row["sku"] = f"{first['Barcode No.']}-{last['Barcode No.']}"
                parent_row["name"] = parent

                parent_row["vendor_code"] = str(first.get("Vendor No.", "")).strip()

                parent_row["barcodes"] = ",".join(group["Barcode No."].astype(str))

                parent_row["url_key"] = generate_url_key(parent, parent_row["sku"], country)

                # variations
                config_list = []
                for _, row in group.iterrows():
                    temp = f"sku={row['Barcode No.']}"
                    for col in attribute_cols:
                        if pd.notna(row[col]):
                            key = col.lower().replace(" ", "_")
                            temp += f",{key}={row[col]}"
                    config_list.append(temp)

                parent_row["configurable_variations"] = "|".join(config_list)

                output_rows.append(parent_row)

            all_output.append(pd.DataFrame(output_rows)[magento_columns])

        self.df_preview = pd.concat(all_output, ignore_index=True)

        self.show_table(self.df_preview)
        self.update_slug_preview()

    # ---------------- TABLE (ERP GRID) ---------------- #

    def show_table(self, df):

        for w in self.table_frame.winfo_children():
            w.destroy()

        self.pt = Table(self.table_frame, dataframe=df, showtoolbar=True, showstatusbar=True)
        self.pt.show()

    # ---------------- SLUG PREVIEW ---------------- #

    def update_slug_preview(self, event=None):

        try:
            if self.df_preview is not None and len(self.df_preview) > 0:
                row = self.df_preview.iloc[0]
                slug = row.get("url_key", "")
                self.slug_var.set(f"Slug Preview: {slug}")
        except:
            pass

    # ---------------- ERP ACTIONS ---------------- #

    def add_row(self):
        df = self.pt.model.df
        df = pd.concat([df, pd.DataFrame([{c: "" for c in df.columns}])], ignore_index=True)
        self.pt.model.df = df
        self.pt.redraw()

    def delete_row(self):
        try:
            r = self.pt.getSelectedRow()
            df = self.pt.model.df.drop(df.index[r]).reset_index(drop=True)
            self.pt.model.df = df
            self.pt.redraw()
        except:
            messagebox.showwarning("Select row", "Please select a row")

    def duplicate_row(self):
        try:
            r = self.pt.getSelectedRow()
            df = self.pt.model.df
            df = pd.concat([df, pd.DataFrame([df.iloc[r]])], ignore_index=True)
            self.pt.model.df = df
            self.pt.redraw()
        except:
            messagebox.showwarning("Select row", "Select a row")

    # ---------------- VALIDATION ---------------- #

    def validate_data(self):

        df = self.pt.model.df

        errors = 0

        for _, row in df.iterrows():
            if not str(row.get("sku", "")).strip():
                errors += 1
            if not str(row.get("name", "")).strip():
                errors += 1

            try:
                float(row.get("price", 0))
            except:
                errors += 1

        messagebox.showinfo("Validation", f"Errors found: {errors}")

    # ---------------- EXPORT ---------------- #

    def export_file(self):

        path = filedialog.asksaveasfilename(defaultextension=".xlsx")

        if path:
            self.pt.model.df.to_excel(path, index=False)
            messagebox.showinfo("Saved", "File exported successfully")

# ---------------- RUN ---------------- #

root = TkinterDnD.Tk()
app = MagentoApp(root)
root.mainloop()