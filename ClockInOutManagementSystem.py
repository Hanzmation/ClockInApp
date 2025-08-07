import tkinter as tk
from tkinter import ttk, messagebox, simpledialog
from datetime import datetime
import os
import json
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, PatternFill

class ClockInOutApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Employee Time Clock System")
        self.root.geometry("500x600")
        self.root.configure(bg='#f0f0f0')
        
        # Configuration file paths
        self.config_file = "config.json"
        self.excel_file = "attendance_records.xlsx"
        
        # Default settings
        self.admin_password = "admin123"
        self.employee_list = ["Min"]
        self.load_config()
        
        # Current employee information variable
        self.current_employee = None
        self.is_admin_mode = False
        
        # Initialize Excel file
        self.init_excel_file()
        
        self.create_widgets()
        self.update_display()
    
    def load_config(self):
        """Load admin password and employee list from config file"""
        if os.path.exists(self.config_file):
            try:
                with open(self.config_file, 'r', encoding='utf-8') as f:
                    config = json.load(f)
                    self.admin_password = config.get('admin_password', 'admin123')
                    self.employee_list = config.get('employee_list', self.employee_list)
            except:
                pass
    
    def save_config(self):
        """Save settings to file"""
        config = {
            'admin_password': self.admin_password,
            'employee_list': self.employee_list
        }
        with open(self.config_file, 'w', encoding='utf-8') as f:
            json.dump(config, f, ensure_ascii=False, indent=2)
    
    def init_excel_file(self):
        """Initialize Excel file"""
        if not os.path.exists(self.excel_file):
            wb = Workbook()
            ws = wb.active
            ws.title = "AttendanceRecords"
            
            # Set headers
            headers = ["Employee Name", "Date", "Clock In", "Clock Out", "Total Hours", "Notes"]
            for col, header in enumerate(headers, 1):
                cell = ws.cell(row=1, column=col, value=header)
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal='center')
                cell.fill = PatternFill(start_color="CCCCCC", end_color="CCCCCC", fill_type="solid")
            
            # Adjust column widths
            column_widths = [15, 12, 15, 15, 15, 20]
            for col, width in enumerate(column_widths, 1):
                ws.column_dimensions[chr(64 + col)].width = width
            
            wb.save(self.excel_file)
    
    def create_widgets(self):
        """Create GUI widgets"""
        # Title
        title_frame = tk.Frame(self.root, bg='#f0f0f0')
        title_frame.pack(pady=20)
        
        title_label = tk.Label(title_frame, text="Employee Time Clock System", 
                              font=("Arial", 20, "bold"), bg='#f0f0f0', fg='#333')
        title_label.pack()
        
        # Current time display
        self.time_frame = tk.Frame(self.root, bg='#f0f0f0')
        self.time_frame.pack(pady=10)
        
        self.current_time_label = tk.Label(self.time_frame, text="", 
                                          font=("Arial", 14), bg='#f0f0f0', fg='#666')
        self.current_time_label.pack()
        
        # Employee selection dropdown
        employee_frame = tk.Frame(self.root, bg='#f0f0f0')
        employee_frame.pack(pady=20)
        
        tk.Label(employee_frame, text="Employee:", font=("Arial", 12), bg='#f0f0f0').pack(side=tk.LEFT)
        self.employee_var = tk.StringVar()
        self.employee_dropdown = ttk.Combobox(employee_frame, textvariable=self.employee_var, 
                                            values=self.employee_list, font=("Arial", 12), 
                                            width=18, state="readonly")
        self.employee_dropdown.pack(side=tk.LEFT, padx=10)
        self.employee_dropdown.bind('<<ComboboxSelected>>', self.on_employee_selected)
        
        # Clock in/out buttons
        button_frame = tk.Frame(self.root, bg='#f0f0f0')
        button_frame.pack(pady=30)
        
        self.clock_in_btn = tk.Button(button_frame, text="Clock In", 
                                     font=("Arial", 16, "bold"), 
                                     bg='#4CAF50', fg='white', 
                                     width=10, height=2,
                                     command=self.clock_in)
        self.clock_in_btn.pack(side=tk.LEFT, padx=20)
        
        self.clock_out_btn = tk.Button(button_frame, text="Clock Out", 
                                      font=("Arial", 16, "bold"), 
                                      bg='#f44336', fg='white', 
                                      width=10, height=2,
                                      command=self.clock_out)
        self.clock_out_btn.pack(side=tk.LEFT, padx=20)
        
        # Today's attendance records display
        self.records_frame = tk.Frame(self.root, bg='#f0f0f0')
        self.records_frame.pack(pady=20, fill=tk.BOTH, expand=True)
        
        tk.Label(self.records_frame, text="Today's Attendance Records", 
                font=("Arial", 14, "bold"), bg='#f0f0f0').pack(pady=10)
        
        # Text widget for displaying records
        self.records_text = tk.Text(self.records_frame, height=10, width=60, 
                                   font=("Arial", 10), state=tk.DISABLED)
        scrollbar = tk.Scrollbar(self.records_frame, orient=tk.VERTICAL, command=self.records_text.yview)
        self.records_text.configure(yscrollcommand=scrollbar.set)
        
        self.records_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=10)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Admin menu button
        admin_frame = tk.Frame(self.root, bg='#f0f0f0')
        admin_frame.pack(side=tk.BOTTOM, pady=10)
        
        self.admin_btn = tk.Button(admin_frame, text="Admin Mode", 
                                  font=("Arial", 10), 
                                  command=self.toggle_admin_mode)
        self.admin_btn.pack()
        
        # Admin menu (initially hidden)
        self.admin_menu_frame = tk.Frame(self.root, bg='#e0e0e0')
        
        tk.Button(self.admin_menu_frame, text="View All Records", 
                 command=self.view_all_records).pack(side=tk.LEFT, padx=5)
        tk.Button(self.admin_menu_frame, text="Manage Employees", 
                 command=self.manage_employees).pack(side=tk.LEFT, padx=5)
        tk.Button(self.admin_menu_frame, text="Change Password", 
                 command=self.change_password).pack(side=tk.LEFT, padx=5)
        tk.Button(self.admin_menu_frame, text="Delete Records", 
                 command=self.delete_records).pack(side=tk.LEFT, padx=5)
        
        # Start time update
        self.update_time()
    
    def on_employee_selected(self, event=None):
        """Handle employee selection"""
        self.update_display()
    
    def update_time(self):
        """Update current time"""
        current_time = datetime.now().strftime("%B %d, %Y %H:%M:%S")
        self.current_time_label.config(text=current_time)
        self.root.after(1000, self.update_time)
    
    def update_display(self):
        """Update today's records display"""
        employee_name = self.employee_var.get().strip()
        if not employee_name:
            return
            
        today = datetime.now().strftime("%Y-%m-%d")
        records = self.get_today_records(employee_name, today)
        
        self.records_text.config(state=tk.NORMAL)
        self.records_text.delete(1.0, tk.END)
        
        if records:
            for i, record in enumerate(records, 1):
                clock_in = record.get('clock_in', 'Not recorded')
                clock_out = record.get('clock_out', 'Not recorded')
                duration = record.get('duration', 'Calculating...')
                
                text = f"[Session {i}]\n"
                text += f"Clock In: {clock_in}\n"
                text += f"Clock Out: {clock_out}\n"
                text += f"Duration: {duration}\n"
                text += "-" * 30 + "\n\n"
                
                self.records_text.insert(tk.END, text)
        else:
            self.records_text.insert(tk.END, "No attendance records for today.")
        
        self.records_text.config(state=tk.DISABLED)
    
    def get_today_records(self, employee_name, date):
        """Get today's attendance records"""
        try:
            wb = load_workbook(self.excel_file)
            ws = wb.active
            records = []
            
            for row in ws.iter_rows(min_row=2, values_only=True):
                if row[0] == employee_name and row[1] == date:
                    record = {
                        'clock_in': row[2] if row[2] else 'Not recorded',
                        'clock_out': row[3] if row[3] else 'Not recorded',
                        'duration': row[4] if row[4] else 'Calculating...'
                    }
                    records.append(record)
            
            return records
        except Exception as e:
            print(f"Record query error: {e}")
            return []
    
    def clock_in(self):
        """Handle clock in"""
        employee_name = self.employee_var.get().strip()
        if not employee_name:
            messagebox.showerror("Error", "Please select an employee.")
            return
        
        now = datetime.now()
        date = now.strftime("%Y-%m-%d")
        time = now.strftime("%H:%M:%S")
        
        try:
            wb = load_workbook(self.excel_file)
            ws = wb.active
            
            # Add clock in record to new row
            new_row = ws.max_row + 1
            ws.cell(row=new_row, column=1, value=employee_name)
            ws.cell(row=new_row, column=2, value=date)
            ws.cell(row=new_row, column=3, value=time)
            
            wb.save(self.excel_file)
            messagebox.showinfo("Clock In Complete", f"{employee_name}'s clock in has been recorded.\nTime: {time}")
            
            self.update_display()
            
        except Exception as e:
            messagebox.showerror("Error", f"An error occurred while recording clock in: {e}")
    
    def clock_out(self):
        """Handle clock out"""
        employee_name = self.employee_var.get().strip()
        if not employee_name:
            messagebox.showerror("Error", "Please select an employee.")
            return
        
        now = datetime.now()
        date = now.strftime("%Y-%m-%d")
        time = now.strftime("%H:%M:%S")
        
        try:
            wb = load_workbook(self.excel_file)
            ws = wb.active
            
            # Find the last record for today without clock out time
            last_row = None
            for row in range(ws.max_row, 1, -1):
                if (ws.cell(row=row, column=1).value == employee_name and 
                    ws.cell(row=row, column=2).value == date and
                    not ws.cell(row=row, column=4).value):  # No clock out time
                    last_row = row
                    break
            
            if last_row:
                # Record clock out time
                ws.cell(row=last_row, column=4, value=time)
                
                # Calculate work duration
                clock_in_time = ws.cell(row=last_row, column=3).value
                if clock_in_time:
                    clock_in_dt = datetime.strptime(f"{date} {clock_in_time}", "%Y-%m-%d %H:%M:%S")
                    clock_out_dt = datetime.strptime(f"{date} {time}", "%Y-%m-%d %H:%M:%S")
                    duration = clock_out_dt - clock_in_dt
                    
                    # Convert time to hours:minutes format
                    total_seconds = int(duration.total_seconds())
                    hours = total_seconds // 3600
                    minutes = (total_seconds % 3600) // 60
                    duration_str = f"{hours}h {minutes}m"
                    
                    ws.cell(row=last_row, column=5, value=duration_str)
                
                wb.save(self.excel_file)
                messagebox.showinfo("Clock Out Complete", f"{employee_name}'s clock out has been recorded.\nTime: {time}")
                
                self.update_display()
            else:
                messagebox.showwarning("Warning", "No clock in record found for today or already clocked out.")
                
        except Exception as e:
            messagebox.showerror("Error", f"An error occurred while recording clock out: {e}")
    
    def toggle_admin_mode(self):
        """Toggle admin mode"""
        if not self.is_admin_mode:
            password = simpledialog.askstring("Admin Authentication", "Enter admin password:", show='*')
            if password == self.admin_password:
                self.is_admin_mode = True
                self.admin_btn.config(text="Switch to User Mode")
                self.admin_menu_frame.pack(side=tk.BOTTOM, before=self.admin_btn.master, pady=5)
            else:
                messagebox.showerror("Authentication Failed", "Incorrect password.")
        else:
            self.is_admin_mode = False
            self.admin_btn.config(text="Admin Mode")
            self.admin_menu_frame.pack_forget()
    
    def view_all_records(self):
        """View all records"""
        if not self.is_admin_mode:
            return
        
        # Display all records in new window
        records_window = tk.Toplevel(self.root)
        records_window.title("All Attendance Records")
        records_window.geometry("800x600")
        
        # Create treeview
        tree = ttk.Treeview(records_window, columns=("name", "date", "in", "out", "duration", "note"), show="headings")
        tree.heading("#1", text="Employee Name")
        tree.heading("#2", text="Date")
        tree.heading("#3", text="Clock In")
        tree.heading("#4", text="Clock Out")
        tree.heading("#5", text="Duration")
        tree.heading("#6", text="Notes")
        
        # Set column widths
        tree.column("#1", width=120)
        tree.column("#2", width=100)
        tree.column("#3", width=100)
        tree.column("#4", width=100)
        tree.column("#5", width=100)
        tree.column("#6", width=150)
        
        # Load data
        try:
            wb = load_workbook(self.excel_file)
            ws = wb.active
            
            for row in ws.iter_rows(min_row=2, values_only=True):
                tree.insert("", "end", values=row)
        except Exception as e:
            messagebox.showerror("Error", f"An error occurred while loading records: {e}")
        
        # Add scrollbar
        scrollbar_y = ttk.Scrollbar(records_window, orient=tk.VERTICAL, command=tree.yview)
        tree.configure(yscrollcommand=scrollbar_y.set)
        
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar_y.pack(side=tk.RIGHT, fill=tk.Y)
    
    def manage_employees(self):
        """Manage employee list"""
        if not self.is_admin_mode:
            return
        
        # Employee management window
        emp_window = tk.Toplevel(self.root)
        emp_window.title("Manage Employees")
        emp_window.geometry("400x500")
        
        # Current employees list
        tk.Label(emp_window, text="Current Employees:", font=("Arial", 12, "bold")).pack(pady=10)
        
        emp_listbox = tk.Listbox(emp_window, height=15)
        emp_listbox.pack(pady=10, padx=20, fill=tk.BOTH, expand=True)
        
        # Populate listbox
        for emp in self.employee_list:
            emp_listbox.insert(tk.END, emp)
        
        # Buttons frame
        btn_frame = tk.Frame(emp_window)
        btn_frame.pack(pady=10)
        
        def add_employee():
            name = simpledialog.askstring("Add Employee", "Enter employee name:")
            if name and name.strip() and name not in self.employee_list:
                self.employee_list.append(name.strip())
                emp_listbox.insert(tk.END, name.strip())
                self.employee_dropdown['values'] = self.employee_list
                self.save_config()
            elif name in self.employee_list:
                messagebox.showwarning("Warning", "Employee already exists.")
        
        def remove_employee():
            selection = emp_listbox.curselection()
            if selection:
                emp_name = emp_listbox.get(selection[0])
                if messagebox.askyesno("Confirm", f"Remove {emp_name} from employee list?"):
                    self.employee_list.remove(emp_name)
                    emp_listbox.delete(selection[0])
                    self.employee_dropdown['values'] = self.employee_list
                    self.save_config()
        
        tk.Button(btn_frame, text="Add Employee", command=add_employee).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="Remove Employee", command=remove_employee).pack(side=tk.LEFT, padx=5)
    
    def change_password(self):
        """Change admin password"""
        if not self.is_admin_mode:
            return
        
        new_password = simpledialog.askstring("Change Password", "Enter new admin password:", show='*')
        if new_password:
            confirm_password = simpledialog.askstring("Confirm Password", "Re-enter password:", show='*')
            if new_password == confirm_password:
                self.admin_password = new_password
                self.save_config()
                messagebox.showinfo("Success", "Password has been changed.")
            else:
                messagebox.showerror("Error", "Passwords do not match.")
    
    def delete_records(self):
        """Delete records"""
        if not self.is_admin_mode:
            return
        
        response = messagebox.askyesno("Confirm", "Are you sure you want to delete all attendance records?\nThis action cannot be undone.")
        if response:
            try:
                # Create new workbook
                wb = Workbook()
                ws = wb.active
                ws.title = "AttendanceRecords"
                
                # Recreate headers only
                headers = ["Employee Name", "Date", "Clock In", "Clock Out", "Total Hours", "Notes"]
                for col, header in enumerate(headers, 1):
                    cell = ws.cell(row=1, column=col, value=header)
                    cell.font = Font(bold=True)
                    cell.alignment = Alignment(horizontal='center')
                    cell.fill = PatternFill(start_color="CCCCCC", end_color="CCCCCC", fill_type="solid")
                
                wb.save(self.excel_file)
                messagebox.showinfo("Complete", "All records have been deleted.")
                self.update_display()
                
            except Exception as e:
                messagebox.showerror("Error", f"An error occurred while deleting records: {e}")

def main():
    root = tk.Tk()
    app = ClockInOutApp(root)
    root.mainloop()

if __name__ == "__main__":
    main()
