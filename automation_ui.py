import tkinter as tk
from tkinter import filedialog
from threading import Thread
from service_automation import run_service
from resource_automation import run_resource
from time_entry import run_time_entry
from service_project_automation import run_service_project

class AutomationUI:
    def __init__(self, root, name):
        # GUI setup
        self.root = root
        self.name = name
        self.root.title(f"{name} Automation GUI")
        
        # File Path
        lbl = tk.Label(root, text="Excel File Path:")
        lbl.grid(row=0, column=0, padx=10, pady=10)
        self.path_entry = tk.Entry(root, width=50)
        self.path_entry.grid(row=0, column=1, padx=10, pady=10)
        tk.Button(root, text="Browse", command=self.browse_file_path).grid(row=0, column=2, padx=10, pady=10)
        
        # Output Label
        self.output_label = tk.Label(root, text="")
        self.output_label.grid(row=1, column=0, columnspan=3, pady=10)
        
        # Status Label
        self.status_label = tk.Label(root, text="Idle")
        self.status_label.grid(row=2, column=0, columnspan=3, pady=10)
        
        # Run Button
        self.run_button = tk.Button(self.root, text="Run Automation", command=self.run_script)
        self.run_button.grid(row=3, column=0, columnspan=3, pady=10)
    
    def browse_file_path(self):
        file_path = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx")])
        if file_path:
            self.path_entry.delete(0, tk.END)
            self.path_entry.insert(0, file_path)

    def run_script(self):
        file_path = self.path_entry.get()
        if not file_path:
            return

        self.status_label.config(text="Running...")
        self.run_button.config(state=tk.DISABLED, disabledforeground="black")
        
        def worker():
            success = None
            error_message = None
            try:
                automation_map = {
                    "Service": run_service,
                    "Resource": run_resource,
                    "Time Entry": run_time_entry,
                    "Service Project": run_service_project
                }
                if self.name in automation_map:
                    success = automation_map[self.name](file_path)
                else:
                    raise ValueError(f"Unknown automation type: {self.name}")
            except Exception as e:
                error_message = f"Error: {e}"
            finally:
                self.root.after(0, lambda: self.update_ui(success, error_message))
        
        Thread(target=worker, daemon=True).start()
    
    def update_ui(self, success, error_message=None):
        if error_message:
            self.output_label.config(text=error_message)
        else:
            self.output_label.config(text=f"All {self.name.lower()}s have been processed." if success else "An error has occurred.")
        
        self.status_label.config(text="Idle")
        self.run_button.config(state=tk.NORMAL)


def launch_ui(name):
    root = tk.Tk()
    app = AutomationUI(root, name)
    root.mainloop()
