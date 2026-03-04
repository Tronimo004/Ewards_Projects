import pandas as pd
from datetime import datetime
import os
import tkinter as tk
from tkinter import ttk, messagebox, filedialog  # Added filedialog
from tkcalendar import DateEntry

class MRRAllocationApp:
    def __init__(self, root):
        self.root = root
        self.root.title("MRR Allocation Tool")
        self.root.geometry("650x750")
        
        self.client_data = self.load_client_data()
        self.create_widgets()
    
    def load_client_data(self):
        """Load client names from Excel file"""
        client_path = r"C:\Users\Divya Jain\OneDrive\Desktop\Ewards client.xlsx"
        try:
            if os.path.exists(client_path):
                df = pd.read_excel(client_path)
                if 'Client Name' in df.columns:
                    return sorted(df['Client Name'].dropna().unique().tolist())
            return []
        except Exception as e:
            messagebox.showwarning(
                "Client Data",
                f"Could not load client list:\n{str(e)}\n\nYou can manually enter client names."
            )
            return []
    
    def create_widgets(self):
        # Main container
        main_frame = ttk.Frame(self.root, padding=20)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Bulk Upload Section - Row 0
        bulk_frame = ttk.LabelFrame(main_frame, text="Bulk Upload", padding=10)
        bulk_frame.grid(row=0, column=0, columnspan=2, sticky="ew", pady=5)
        
        ttk.Button(
            bulk_frame, 
            text="Upload Excel File for Bulk Processing", 
            command=self.bulk_upload
        ).pack(pady=5)
        
        self.bulk_status = ttk.Label(bulk_frame, text="No file selected")
        self.bulk_status.pack(pady=5)
        
        # Separator - Row 1
        ttk.Separator(main_frame, orient='horizontal').grid(row=1, column=0, columnspan=2, sticky="ew", pady=10)
        
        # Individual Entry Section - Row 2
        individual_frame = ttk.LabelFrame(main_frame, text="Individual Entry", padding=10)
        individual_frame.grid(row=2, column=0, columnspan=2, sticky="ew", pady=5)
        
        # Client Name Frame
        client_frame = ttk.LabelFrame(individual_frame, text="Client Name", padding=10)
        client_frame.grid(row=0, column=0, columnspan=2, sticky="ew", pady=5)
        
        # Client type selection
        self.client_type = tk.StringVar(value="existing")
        ttk.Radiobutton(
            client_frame, text="Existing Client", 
            variable=self.client_type, value="existing",
            command=self.toggle_client_input
        ).grid(row=0, column=0, padx=5, sticky="w")
        
        ttk.Radiobutton(
            client_frame, text="New Client", 
            variable=self.client_type, value="new",
            command=self.toggle_client_input
        ).grid(row=0, column=1, padx=5, sticky="w")
        
        # Client dropdown and entry
        self.client_dropdown = ttk.Combobox(client_frame, values=self.client_data, state="normal")
        self.client_dropdown.grid(row=1, column=0, columnspan=2, sticky="ew", pady=5)
        self.client_dropdown.bind('<KeyRelease>', self.filter_clients)
        
        self.client_entry = ttk.Entry(client_frame)
        
        # Form fields - starting from row 1 in individual_frame
        fields = [
            ("Outlet Names (comma-separated)", "outlet_names", "entry"),
            ("Product Name", "product", "entry"),
            ("Subscription Type", "sub_renewal", "dropdown"),
            ("BD Activation Date", "bd_date", "calendar"),
            ("Number of Months", "num_months", "entry"),
            ("Total Amount (for all outlets)", "total_amount", "entry"),
            ("Number of Outlets", "num_outlets", "entry")
        ]
        
        self.entries = {}
        for i, (label_text, field_name, field_type) in enumerate(fields):
            ttk.Label(individual_frame, text=label_text).grid(
                row=i+1, column=0, padx=5, pady=5, sticky="w"
            )
            
            if field_type == "entry":
                entry = ttk.Entry(individual_frame)
                entry.grid(row=i+1, column=1, padx=5, pady=5, sticky="ew")
                self.entries[field_name] = entry
            
            elif field_type == "dropdown":
                combo = ttk.Combobox(individual_frame, values=["Subscription", "Renewal"], state="readonly")
                combo.current(0)
                combo.grid(row=i+1, column=1, padx=5, pady=5, sticky="ew")
                self.entries[field_name] = combo
            
            elif field_type == "calendar":
                cal = DateEntry(individual_frame, date_pattern='yyyy-mm-dd')
                cal.grid(row=i+1, column=1, padx=5, pady=5, sticky="ew")
                self.entries[field_name] = cal
        
        # Button frame
        btn_frame = ttk.Frame(individual_frame)
        btn_frame.grid(row=len(fields)+2, column=0, columnspan=2, pady=20)
        
        ttk.Button(btn_frame, text="Allocate MRR", command=self.submit_form).pack(side=tk.LEFT, padx=10)
        ttk.Button(btn_frame, text="Clear Form", command=self.clear_form).pack(side=tk.LEFT, padx=10)
        
        # Configure grid weights
        main_frame.columnconfigure(1, weight=1)
        individual_frame.columnconfigure(1, weight=1)
        client_frame.columnconfigure(1, weight=1)
        
        self.toggle_client_input()
    
    def bulk_upload(self):
        """Handle bulk Excel file upload"""
        file_path = filedialog.askopenfilename(
            title="Select Excel File for Bulk Upload",
            filetypes=[("Excel files", "*.xlsx *.xls")]
        )
        
        if not file_path:
            return
        
        self.bulk_status.config(text=f"Processing: {os.path.basename(file_path)}")
        self.root.update()  # Update UI to show status change
        
        try:
            bulk_df = pd.read_excel(file_path)
            
            expected_columns = [
                'brand_name', 'outlet_names', 'product', 'sub_renewal',
                'bd_date', 'num_months', 'total_amount', 'num_outlets'
            ]
            
            missing_columns = [col for col in expected_columns if col not in bulk_df.columns]
            if missing_columns:
                raise ValueError(f"Missing columns in upload file: {', '.join(missing_columns)}")
            
            success_count = 0
            error_rows = []
            
            for index, row in bulk_df.iterrows():
                try:
                    # Convert date to proper format if it's a datetime object
                    bd_date = row['bd_date']
                    if hasattr(bd_date, 'strftime'):
                        bd_date = bd_date.strftime('%Y-%m-%d')
                    else:
                        bd_date = str(bd_date)
                    
                    data = {
                        "brand_name": str(row['brand_name']).strip(),
                        "outlet_names": [x.strip() for x in str(row['outlet_names']).split(",")],
                        "product": str(row['product']).strip(),
                        "sub_renewal": str(row['sub_renewal']).strip(),
                        "bd_date": bd_date,
                        "num_months": int(row['num_months']),
                        "total_amount": float(row['total_amount']),
                        "num_outlets": int(row['num_outlets'])
                    }
                    
                    self.validate_form_data(data)
                    self.update_excel(data)
                    success_count += 1
                    
                except Exception as e:
                    error_rows.append((index + 1, str(e)))  # +1 for 0-indexing to row number
            
            # Show results
            if error_rows:
                error_msg = f"Successfully processed: {success_count} records\n\nErrors occurred in {len(error_rows)} rows:\n"
                for row_num, error in error_rows[:10]:
                    error_msg += f"Row {row_num}: {error}\n"
                
                if len(error_rows) > 10:
                    error_msg += f"\n... and {len(error_rows) - 10} more errors"
                
                messagebox.showwarning("Bulk Processing Results", error_msg)
            else:
                messagebox.showinfo("Bulk Processing Complete", f"Successfully processed all {success_count} records!")
            
            self.bulk_status.config(text="Bulk processing completed")
            
        except Exception as e:
            messagebox.showerror("Bulk Upload Error", f"Could not process bulk upload:\n\n{str(e)}")
            self.bulk_status.config(text="Upload failed")
    
    def toggle_client_input(self):
        if self.client_type.get() == "existing":
            self.client_entry.grid_forget()
            self.client_dropdown.grid(row=1, column=0, columnspan=2, sticky="ew", pady=5)
        else:
            self.client_dropdown.grid_forget()
            self.client_entry.grid(row=1, column=0, columnspan=2, sticky="ew", pady=5)
    
    def filter_clients(self, event=None):
        typed = self.client_dropdown.get()
        if typed == '':
            self.client_dropdown['values'] = self.client_data
        else:
            self.client_dropdown['values'] = [
                client for client in self.client_data 
                if typed.lower() in client.lower()
            ]
    
    def clear_form(self):
        if self.client_type.get() == "existing":
            self.client_dropdown.set('')
        else:
            self.client_entry.delete(0, tk.END)
        
        for field_name, widget in self.entries.items():
            if isinstance(widget, ttk.Entry):
                widget.delete(0, tk.END)
            elif isinstance(widget, ttk.Combobox):
                widget.set("Subscription") if field_name == "sub_renewal" else widget.set('')
            elif hasattr(widget, 'set_date'):
                widget.set_date(datetime.now().strftime('%Y-%m-%d'))
    
    def submit_form(self):
        try:
            if self.client_type.get() == "existing":
                brand_name = self.client_dropdown.get().strip()
                if not brand_name:
                    raise ValueError("Please select a client from the dropdown")
            else:
                brand_name = self.client_entry.get().strip()
                if not brand_name:
                    raise ValueError("Please enter a client name")
            
            data = {
                "brand_name": brand_name,
                "outlet_names": [x.strip() for x in self.entries["outlet_names"].get().split(",")],
                "product": self.entries["product"].get().strip(),
                "sub_renewal": self.entries["sub_renewal"].get(),
                "bd_date": self.entries["bd_date"].get_date().strftime('%Y-%m-%d'),
                "num_months": self.entries["num_months"].get(),
                "total_amount": self.entries["total_amount"].get(),
                "num_outlets": self.entries["num_outlets"].get()
            }
            
            self.validate_form_data(data)
            self.update_excel(data)
            
            messagebox.showinfo("Success", f"MRR allocated successfully for {data['brand_name']}!")
            self.clear_form()
            
        except Exception as e:
            messagebox.showerror("Error", f"Could not process your request:\n\n{str(e)}")
    
    def validate_form_data(self, data):
        for field, value in data.items():
            if not value:
                raise ValueError(f"Please enter a value for: {field.replace('_', ' ').title()}")
        
        try:
            data["num_months"] = int(data["num_months"])
            data["total_amount"] = float(data["total_amount"])
            data["num_outlets"] = int(data["num_outlets"])
        except ValueError:
            raise ValueError("Please enter valid numbers for months/amount/outlets")
        
        if data["num_outlets"] != len(data["outlet_names"]):
            raise ValueError(
                f"Number of outlets ({data['num_outlets']}) doesn't match "
                f"the number of outlet names provided ({len(data['outlet_names'])})"
            )
    
    def update_excel(self, data):
        filepath = r"C:\Users\user\Desktop\Ewards office\MRR Sample.xlsx"
        
        if not os.path.exists(filepath):
            raise FileNotFoundError(f"Could not find Excel file at: {filepath}")
        
        df = pd.read_excel(filepath)
        month_columns = df.columns[23:]
        
        per_outlet_amount = round(data["total_amount"] / data["num_outlets"], 2)
        
        for outlet in data["outlet_names"]:
            allocations = self.calculate_monthly_allocations(
                per_outlet_amount, 
                data["num_months"], 
                data["bd_date"], 
                month_columns
            )
            
            new_row = {
                "created_at": datetime.now(),
                "segment": "eWards",
                "brand_name": data["brand_name"],
                "outlet_name": outlet,
                "accounting_name": data["brand_name"],
                "product": data["product"],
                "product renewal/subscription": data["sub_renewal"],
                "bd_activation_date": datetime.strptime(data["bd_date"], "%Y-%m-%d"),
                "no._of_months": data["num_months"],
                "amount": per_outlet_amount,
                **allocations
            }
            
            df = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)
        
        df.to_excel(filepath, index=False)
    
    def calculate_monthly_allocations(self, per_outlet_amount, num_months, bd_date, month_columns):
        monthly_mrr = round(per_outlet_amount / num_months, 2)
        start_date = datetime.strptime(bd_date, "%Y-%m-%d").replace(day=1)
        allocations = {}
        
        for month_col in month_columns:
            month_str = month_col.split("_")[0]
            year_str = month_col.split("_")[1]
            month_date = datetime.strptime(f"{month_str} {year_str}", "%b %Y")
            
            if (month_date >= start_date) and (month_date < pd.DateOffset(months=num_months) + start_date):
                allocations[month_col] = monthly_mrr
            else:
                allocations[month_col] = ""
        
        return allocations

if __name__ == "__main__":
    root = tk.Tk()
    try:
        import pandas
        from tkcalendar import DateEntry
        app = MRRAllocationApp(root)
        root.mainloop()
    except ImportError as e:
        response = messagebox.askyesno(
            "Dependencies Missing",
            f"Required package missing: {str(e)}\n\nInstall now?",
            icon='warning'
        )
        if response:
            import subprocess
            try:
                subprocess.check_call(["pip", "install", "pandas", "tkcalendar", "openpyxl"])
                messagebox.showinfo("Success", "Packages installed successfully!\nPlease restart the application.")
            except Exception as install_error:
                messagebox.showerror("Install Failed", f"Could not install packages:\n{str(install_error)}")
        root.destroy()