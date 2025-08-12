import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import random
import os
import sys
import subprocess

# ---------------------------
# SAMPLE DATA CREATION
# ---------------------------
def create_excel():
    """Create sample Excel with duplicates, s.no blank."""
    names = ["Taufeeq", "Fayaz", "Ashik", "Abid", "Shakthi", "Nikilesh"]
    places = ["Chennai", "Bangalore", "Hyderabad", "Mumbai", "Delhi", "Pune", "Kolkata"]

    data = {
        "name": [random.choice(names) for _ in range(200)],
        "s.no": ["" for _ in range(200)],
        "salary": [random.randint(20000, 80000) for _ in range(200)],
        "places": [random.choice(places) for _ in range(200)]
    }

    df = pd.DataFrame(data)
    file_name = "sample_duplicates.xlsx"
    df.to_excel(file_name, index=False)
    print(f"Excel file '{file_name}' created successfully.")


# ---------------------------
# MAIN APPLICATION CLASS
# ---------------------------
class DuplicateAnalyzerApp:
    def __init__(self, root):
        self.root = root
        self.file_path = None
        self.df = None

        APP_TITLE = "Duplicates Finder"
        FONT_BOLD_10 = ("Segoe UI", 10, "bold")
        FONT_NORMAL_10 = ("Segoe UI", 10)
        FONT_BTN = ("Segoe UI", 11, "bold")

        root.title(APP_TITLE)
        root.geometry("980x640")
        root.resizable(False, False)

        # Labels
        tk.Label(root, text="File:", font=FONT_BOLD_10).place(x=10, y=10)
        self.file_label = tk.Label(root, text="No file selected", font=FONT_NORMAL_10)
        self.file_label.place(x=10, y=35)

        # Buttons
        self.upload_btn = tk.Button(root, text="📂 Upload Excel", bg="#1f6f8b", fg="white", font=FONT_BTN,
                                    activebackground="#185f6f", relief="flat", padx=10, pady=6,
                                    command=self.upload_file)
        self.upload_btn.place(x=10, y=65, width=960, height=45)

        self.reload_btn = tk.Button(root, text="🔄 Reload File", bg="#246fbf", fg="white", font=FONT_BTN,
                                    activebackground="#1f5fa0", relief="flat", padx=10, pady=6,
                                    command=self.reload_file)
        self.reload_btn.place(x=10, y=115, width=960, height=45)

        # Dropdowns
        tk.Label(root, text="Select Column 1:", font=FONT_BOLD_10).place(x=10, y=170)
        self.col1_cb = ttk.Combobox(root, state="readonly")
        self.col1_cb.place(x=10, y=195, width=960, height=30)

        tk.Label(root, text="Select Column 2:", font=FONT_BOLD_10).place(x=10, y=240)
        self.col2_cb = ttk.Combobox(root, state="readonly")
        self.col2_cb.place(x=10, y=265, width=960, height=30)

        # Analyze Button
        self.analyze_btn = tk.Button(root, text="Analyze", bg="#246fbf", fg="white", font=FONT_BTN,
                                     activebackground="#1f5fa0", relief="flat", padx=10, pady=8,
                                     command=self.analyze_data)
        self.analyze_btn.place(x=10, y=310, width=960, height=50)

        # Status Label
        self.status_label = tk.Label(root, text="Ready — upload an Excel file to begin.", font=("Segoe UI", 9))
        self.status_label.place(x=10, y=370)

    # ---------------------------
    # FILE HANDLING
    # ---------------------------
    def upload_file(self):
        self.file_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
        if self.file_path:
            try:
                self.df = pd.read_excel(self.file_path)
                columns = self.df.columns.tolist()
                self.col1_cb["values"] = columns
                self.col2_cb["values"] = columns
                self.file_label.config(text=os.path.basename(self.file_path))
                self.status_label.config(text="File uploaded. Select columns to analyze.")
            except Exception as e:
                messagebox.showerror("Error", f"Could not read file: {e}")

    def reload_file(self):
        if not self.file_path:
            messagebox.showwarning("Warning", "No file selected to reload.")
            return
        try:
            self.df = pd.read_excel(self.file_path)
            self.status_label.config(text="File reloaded successfully.")
        except Exception as e:
            messagebox.showerror("Error", f"Could not reload file: {e}")

    # ---------------------------
    # ANALYSIS
    # ---------------------------
    def analyze_data(self):
        col1 = self.col1_cb.get()
        col2 = self.col2_cb.get()

        if not col1 or not col2:
            messagebox.showerror("Error", "Please select both columns.")
            return

        if self.df is None:
            messagebox.showerror("Error", "Please upload a file first.")
            return

        try:
            self.df[col2] = self.df.groupby(col1).cumcount() + 1
            self.df.to_excel(self.file_path, index=False)

            # Auto open file
            try:
                if sys.platform.startswith("win"):
                    os.startfile(self.file_path)
                elif sys.platform.startswith("darwin"):
                    subprocess.run(["open", self.file_path])
                else:
                    subprocess.run(["xdg-open", self.file_path])
            except Exception as e:
                messagebox.showwarning("Warning", f"File saved but could not open automatically: {e}")

            messagebox.showinfo("Success", f"Analysis complete.\nResults saved in:\n{os.path.basename(self.file_path)}")
            self.status_label.config(text="Analysis completed successfully.")
        except Exception as e:
            messagebox.showerror("Error", f"Analysis failed: {e}")


# ---------------------------
# RUN APP
# ---------------------------
if __name__ == "__main__":
    create_excel()  # Create sample Excel for testing
    root = tk.Tk()
    app = DuplicateAnalyzerApp(root)
    root.mainloop()
