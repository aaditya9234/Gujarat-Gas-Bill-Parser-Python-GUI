import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import os
import pandas as pd
import PyPDF2
import re
from datetime import datetime
import threading

class GasBillParserApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Gas Bill Parser")
        self.root.geometry("1200x700")
        
        # Initialize variables
        self.data = []
        self.selected_files = []
        self.date_format = "DD/MM/YYYY"
        self.filter_options = []
        
        # Column definitions
        self.columns = [
            "File Name", "Consumer ID", "Name", "Billing_Month", "Billed_Units", 
            "Reading_Date", "Month_Start", "Month_End", "Consumed Units (SCM)", 
            "MMBTU", "Amount (₹)"
        ]
        
        # Default export columns (all selected)
        self.export_columns = {col: tk.BooleanVar(value=True) for col in self.columns}
        
        # Create GUI components
        self.create_widgets()
        
    def create_widgets(self):
        # Main frame
        main_frame = tk.Frame(self.root)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # Header
        header_frame = tk.Frame(main_frame)
        header_frame.pack(fill=tk.X, pady=(0, 10))
        
        tk.Label(header_frame, text="Gas Bill Parser", font=("Arial", 16, "bold")).pack()
        
        # Controls frame
        controls_frame = tk.Frame(main_frame)
        controls_frame.pack(fill=tk.X, pady=(0, 10))
        
        # File selection buttons
        self.file_button = tk.Button(controls_frame, text="Select File(s)", command=self.select_files)
        self.file_button.pack(side=tk.LEFT, padx=5)
        
        self.folder_button = tk.Button(controls_frame, text="Select Folder", command=self.select_folder)
        self.folder_button.pack(side=tk.LEFT, padx=5)
        
        self.add_button = tk.Button(controls_frame, text="Add More Files", command=self.add_files, state=tk.DISABLED)
        self.add_button.pack(side=tk.LEFT, padx=5)
        
        # Process button
        self.process_button = tk.Button(controls_frame, text="Process Files", command=self.process_files, state=tk.DISABLED)
        self.process_button.pack(side=tk.LEFT, padx=5)
        
        # Clear button
        self.clear_button = tk.Button(controls_frame, text="Clear Session", command=self.clear_session, state=tk.DISABLED)
        self.clear_button.pack(side=tk.LEFT, padx=5)
        
        # Date format selection
        date_format_frame = tk.Frame(controls_frame)
        date_format_frame.pack(side=tk.RIGHT, padx=5)
        
        tk.Label(date_format_frame, text="Date Format:").pack(side=tk.LEFT)
        self.date_format_var = tk.StringVar(value=self.date_format)
        date_format_combo = ttk.Combobox(date_format_frame, textvariable=self.date_format_var, 
                                        values=["DD/MM/YYYY", "MM/DD/YYYY"], width=12, state="readonly")
        date_format_combo.pack(side=tk.LEFT, padx=5)
        date_format_combo.bind("<<ComboboxSelected>>", self.on_date_format_change)
        
        # Progress bar and status
        progress_frame = tk.Frame(main_frame)
        progress_frame.pack(fill=tk.X, pady=(0, 10))
        
        self.progress_bar = ttk.Progressbar(progress_frame, orient="horizontal", length=300, mode="determinate")
        self.progress_bar.pack(fill=tk.X, pady=(0, 5))
        
        self.progress_label = tk.Label(progress_frame, text="No files selected")
        self.progress_label.pack()
        
        # Filter section
        filter_frame = tk.Frame(main_frame)
        filter_frame.pack(fill=tk.X, pady=(0, 10))
        
        tk.Label(filter_frame, text="Filter by Consumer ID:").pack(side=tk.LEFT)
        
        # Filter dropdown
        self.filter_var = tk.StringVar()
        self.filter_combo = ttk.Combobox(filter_frame, textvariable=self.filter_var, width=20, state="readonly")
        self.filter_combo.pack(side=tk.LEFT, padx=5)
        self.filter_combo.bind("<<ComboboxSelected>>", self.apply_filter)
        
        self.filter_button = tk.Button(filter_frame, text="Apply Filter", command=self.apply_filter)
        self.filter_button.pack(side=tk.LEFT, padx=5)
        
        # Export buttons
        export_frame = tk.Frame(main_frame)
        export_frame.pack(fill=tk.X, pady=(0, 10))
        
        self.export_excel_btn = tk.Button(export_frame, text="Export to Excel", command=self.export_to_excel, state=tk.DISABLED)
        self.export_excel_btn.pack(side=tk.LEFT, padx=5)
        
        self.export_csv_btn = tk.Button(export_frame, text="Export to CSV", command=self.export_to_csv, state=tk.DISABLED)
        self.export_csv_btn.pack(side=tk.LEFT, padx=5)
        
        # Column selection frame
        column_frame = tk.Frame(main_frame)
        column_frame.pack(fill=tk.X, pady=(0, 10))
        
        tk.Label(column_frame, text="Select columns to export:").pack(side=tk.LEFT)
        
        # Create checkboxes for each column
        self.column_checkboxes = {}
        for i, col in enumerate(self.columns):
            cb = tk.Checkbutton(column_frame, text=col, variable=self.export_columns[col])
            cb.pack(side=tk.LEFT, padx=5)
            self.column_checkboxes[col] = cb
        
        # Select/Deselect all buttons
        select_all_btn = tk.Button(column_frame, text="Select All", command=self.select_all_columns)
        select_all_btn.pack(side=tk.RIGHT, padx=5)
        
        deselect_all_btn = tk.Button(column_frame, text="Deselect All", command=self.deselect_all_columns)
        deselect_all_btn.pack(side=tk.RIGHT, padx=5)
        
        # Treeview for displaying data
        self.tree = ttk.Treeview(main_frame, columns=self.columns, show="headings")
        
        # Define column headings
        for col in self.columns:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=100)
        
        # Add scrollbar
        scrollbar = ttk.Scrollbar(main_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.tree.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        # Status label
        self.status_label = tk.Label(main_frame, text="Ready", bd=1, relief="sunken", anchor=tk.W)
        self.status_label.pack(fill=tk.X, pady=(0, 5))
        
        # Start with empty data
        self.update_treeview()
    
    def select_all_columns(self):
        for var in self.export_columns.values():
            var.set(True)
    
    def deselect_all_columns(self):
        for var in self.export_columns.values():
            var.set(False)
    
    def on_date_format_change(self, event=None):
        self.date_format = self.date_format_var.get()
        self.update_treeview()
    
    def select_files(self):
        file_paths = filedialog.askopenfilenames(
            title="Select Files",
            filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")]
        )
        if file_paths:
            self.selected_files = list(file_paths)
            self.update_process_button()
            self.progress_label.config(text=f"{len(self.selected_files)} files selected. Click 'Process Files' to start.")
            self.add_button.config(state=tk.NORMAL)
            self.clear_button.config(state=tk.NORMAL)
    
    def select_folder(self):
        folder_path = filedialog.askdirectory(title="Select Folder")
        if folder_path:
            pdf_files = [os.path.join(folder_path, f) for f in os.listdir(folder_path) if f.lower().endswith('.pdf')]
            if pdf_files:
                self.selected_files = pdf_files
                self.update_process_button()
                self.progress_label.config(text=f"{len(self.selected_files)} files selected. Click 'Process Files' to start.")
                self.add_button.config(state=tk.NORMAL)
                self.clear_button.config(state=tk.NORMAL)
            else:
                messagebox.showwarning("No PDF files", "No PDF files found in the selected folder.")
    
    def add_files(self):
        file_paths = filedialog.askopenfilenames(
            title="Add More Files",
            filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")]
        )
        if file_paths:
            # Add new files to existing selection
            self.selected_files.extend(file_paths)
            self.update_process_button()
            self.progress_label.config(text=f"{len(self.selected_files)} files selected. Click 'Process Files' to start.")
    
    def update_process_button(self):
        if self.selected_files:
            self.process_button.config(state=tk.NORMAL)
        else:
            self.process_button.config(state=tk.DISABLED)
    
    def process_files(self):
        if not self.selected_files:
            messagebox.showwarning("No Files", "Please select files to process.")
            return
            
        # Show progress bar
        self.progress_bar["maximum"] = len(self.selected_files)
        self.progress_bar["value"] = 0
        self.status_label.config(text="Processing files...")
        self.process_button.config(state=tk.DISABLED)
        self.file_button.config(state=tk.DISABLED)
        self.folder_button.config(state=tk.DISABLED)
        self.add_button.config(state=tk.DISABLED)
        
        # Process files in background thread
        thread = threading.Thread(target=self._process_files_thread)
        thread.start()
    
    def _process_files_thread(self):
        try:
            total_files = len(self.selected_files)
            processed_count = 0
            
            for i, file_path in enumerate(self.selected_files):
                if not os.path.exists(file_path):
                    continue
                    
                # Update progress
                self.root.after(0, self.progress_label.config, {"text": f"Processing {os.path.basename(file_path)} ({i+1}/{total_files})"})
                self.root.after(0, self.progress_bar.config, {"value": i+1})
                
                # Extract data from PDF
                parsed_data = self.parse_pdf(file_path)
                if parsed_data:
                    self.data.extend(parsed_data)
                    processed_count += 1
                    
                # Update status
                self.root.after(0, self.status_label.config, {"text": f"Processed {i+1}/{total_files} files"})
                
            # Update filter options
            consumer_ids = list(set([row["Consumer ID"] for row in self.data]))
            self.filter_options = consumer_ids
            self.root.after(0, self.update_filter_combo)
            
            # Update treeview after all processing is done
            self.root.after(0, self.update_treeview)
            
        except Exception as e:
            self.root.after(0, messagebox.showerror, "Error", f"An error occurred: {str(e)}")
        
        finally:
            # Enable buttons
            self.root.after(0, self.process_button.config, {"state": tk.NORMAL})
            self.root.after(0, self.file_button.config, {"state": tk.NORMAL})
            self.root.after(0, self.folder_button.config, {"state": tk.NORMAL})
            self.root.after(0, self.add_button.config, {"state": tk.NORMAL})
            self.root.after(0, self.export_excel_btn.config, {"state": tk.NORMAL if self.data else tk.DISABLED})
            self.root.after(0, self.export_csv_btn.config, {"state": tk.NORMAL if self.data else tk.DISABLED})
            self.root.after(0, self.status_label.config, {"text": f"Processing completed. {len(self.data)} records found."})
    
    def update_filter_combo(self):
        self.filter_combo["values"] = ["All"] + self.filter_options
        self.filter_var.set("All")
    
    def convert_date_format(self, date_str):
        """Convert date string to selected format"""
        if not date_str:
            return ""
        
        try:
            # Parse the date (assuming it's in DD.MM.YYYY format from PDF)
            dt = datetime.strptime(date_str, "%d.%m.%Y")
            
            # Convert to selected format
            if self.date_format == "MM/DD/YYYY":
                return dt.strftime("%m/%d/%Y")
            else:  # DD/MM/YYYY
                return dt.strftime("%d/%m/%Y")
        except ValueError:
            # If parsing fails, return original string
            return date_str
    
    def parse_pdf(self, file_path):
        """Extract data from a PDF file"""
        data = []
        try:
            with open(file_path, 'rb') as file:
                pdf_reader = PyPDF2.PdfReader(file)
                
                # Extract text from first page
                page = pdf_reader.pages[0]
                text = page.extract_text()
                
                # Extract relevant information using regex patterns
                consumer_id_match = re.search(r'Customer ID:\s*(\d+)', text)
                name_match = re.search(r'COMMERCIAL\n([^\n]+)', text)
                billing_period_match = re.search(r'Billing Period\s*([\d\.]+)\s*to\s*([\d\.]+)', text)
                reading_date_match = re.search(r'Reading Date\s*([\d\.]+)', text)
                consumed_units_match = re.search(r'Total Consumed Unit with C/F:\s*([\d\.]+)', text)
                mmbtu_match = re.search(r'Total Gas Consumption in MMBTU\*\s*([\d\.]+)', text)
                amount_match = re.search(r'Current Charges\s*([\d,]+\.?\d*)', text)
                
                # Parse values
                consumer_id = consumer_id_match.group(1) if consumer_id_match else ""
                name = name_match.group(1).strip() if name_match else ""
                
                # Extract dates
                reading_date_raw = reading_date_match.group(1) if reading_date_match else ""
                month_start_raw = ""
                month_end_raw = ""
                billing_month = ""
                
                if billing_period_match:
                    month_start_raw = billing_period_match.group(1)
                    month_end_raw = billing_period_match.group(2)
                    
                    # Determine billing month (using end date)
                    try:
                        month_end_dt = datetime.strptime(month_end_raw, "%d.%m.%Y")
                        billing_month = month_end_dt.strftime("%b-%y")
                    except ValueError:
                        pass
                
                consumed_units = float(consumed_units_match.group(1)) if consumed_units_match else 0
                mmbtu = float(mmbtu_match.group(1)) if mmbtu_match else 0
                amount = float(amount_match.group(1).replace(',', '')) if amount_match else 0
                
                # Convert dates to selected format
                reading_date = self.convert_date_format(reading_date_raw)
                month_start = self.convert_date_format(month_start_raw)
                month_end = self.convert_date_format(month_end_raw)
                
                # Create row data
                row = {
                    "File Name": os.path.basename(file_path),
                    "Consumer ID": consumer_id,
                    "Name": name,
                    "Billing_Month": billing_month,
                    "Billed_Units": "",  # Not directly available in the PDF
                    "Reading_Date": reading_date,
                    "Month_Start": month_start,
                    "Month_End": month_end,
                    "Consumed Units (SCM)": consumed_units,
                    "MMBTU": mmbtu,
                    "Amount (₹)": amount
                }
                
                data.append(row)
                
        except Exception as e:
            print(f"Error processing {file_path}: {e}")
            return []
        
        return data
    
    def update_treeview(self):
        # Clear existing items
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        # Filter data if needed
        filtered_data = self.data
        if self.filter_var.get() and self.filter_var.get() != "All":
            filter_value = self.filter_var.get().strip()
            filtered_data = [row for row in self.data if filter_value.lower() in str(row["Consumer ID"]).lower()]
        
        # Insert filtered data into treeview
        for row in filtered_data:
            values = []
            for col in self.columns:
                if col == "Amount (₹)":
                    values.append(f"{row[col]:,.2f}")
                else:
                    values.append(row[col])
            self.tree.insert("", tk.END, values=values)
    
    def apply_filter(self, event=None):
        self.update_treeview()
    
    def clear_session(self):
        # Clear all data and reset UI
        self.data = []
        self.selected_files = []
        self.filter_options = []
        
        # Reset UI elements
        self.update_treeview()
        self.progress_label.config(text="No files selected")
        self.progress_bar["value"] = 0
        self.status_label.config(text="Ready")
        self.filter_combo["values"] = []
        self.filter_var.set("")
        
        # Disable buttons
        self.process_button.config(state=tk.DISABLED)
        self.add_button.config(state=tk.DISABLED)
        self.clear_button.config(state=tk.DISABLED)
        self.export_excel_btn.config(state=tk.DISABLED)
        self.export_csv_btn.config(state=tk.DISABLED)
    
    def export_to_excel(self):
        if not self.data:
            messagebox.showwarning("No Data", "No data to export.")
            return
        
        # Get selected columns
        selected_cols = [col for col, var in self.export_columns.items() if var.get()]
        if not selected_cols:
            messagebox.showwarning("No Columns", "Please select at least one column to export.")
            return
        
        # Get file path
        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        
        if not file_path:
            return
        
        # Create DataFrame with selected columns
        df = pd.DataFrame(self.data)
        df_selected = df[selected_cols]
        
        # Export to Excel
        try:
            df_selected.to_excel(file_path, index=False)
            messagebox.showinfo("Success", f"Data exported to {file_path}")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to export data: {str(e)}")
    
    def export_to_csv(self):
        if not self.data:
            messagebox.showwarning("No Data", "No data to export.")
            return
        
        # Get selected columns
        selected_cols = [col for col, var in self.export_columns.items() if var.get()]
        if not selected_cols:
            messagebox.showwarning("No Columns", "Please select at least one column to export.")
            return
        
        # Get file path
        file_path = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")]
        )
        
        if not file_path:
            return
        
        # Create DataFrame with selected columns
        df = pd.DataFrame(self.data)
        df_selected = df[selected_cols]
        
        # Export to CSV
        try:
            df_selected.to_csv(file_path, index=False)
            messagebox.showinfo("Success", f"Data exported to {file_path}")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to export data: {str(e)}")

def main():
    root = tk.Tk()
    app = GasBillParserApp(root)
    root.mainloop()

if __name__ == "__main__":
    main()