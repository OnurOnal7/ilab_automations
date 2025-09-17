import tkinter as tk
from tkinter import filedialog
from threading import Thread
from functools import partial
from main import run_charge_entry

def browse_file_path(entry_widget):
    file_path = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx")])
    entry_widget.delete(0, tk.END)
    entry_widget.insert(0, file_path)

def run_script(read_path_entry, write_path_entry, output_label, status_label):
    read_path = read_path_entry.get()
    write_path = write_path_entry.get()
    status_label.config(text="Running...")

    def worker():
        try:
            run_charge_entry(read_path, write_path)
            output_label.config(text="All charges have been entered.")
        except Exception as e:
            output_label.config(text=f"Error: {e}")
        finally:
            status_label.config(text="Idle")

    script_thread = Thread(target=worker)
    script_thread.start()

# GUI setup
root = tk.Tk()
root.title("Charge Entry Automation GUI")

# Read File Path
read_path_label = tk.Label(root, text="Read Workbook Path:")
read_path_label.grid(row=0, column=0, padx=10, pady=10)
read_path_entry = tk.Entry(root, width=50)
read_path_entry.grid(row=0, column=1, padx=10, pady=10)
browse_read_button = tk.Button(root, text="Browse", command=partial(browse_file_path, read_path_entry))
browse_read_button.grid(row=0, column=2, padx=10, pady=10)

# Write File Path
write_path_label = tk.Label(root, text="Write Workbook Path:")
write_path_label.grid(row=1, column=0, padx=10, pady=10)
write_path_entry = tk.Entry(root, width=50)
write_path_entry.grid(row=1, column=1, padx=10, pady=10)
browse_write_button = tk.Button(root, text="Browse", command=partial(browse_file_path, write_path_entry))
browse_write_button.grid(row=1, column=2, padx=10, pady=10)

# Output Label
output = tk.Label(root, text="")
output.grid(row=2, column=0, columnspan=3, pady=10)

# Status Label
status = tk.Label(root, text="Idle")
status.grid(row=3, column=0, columnspan=3, pady=10)

# Run Button
run_button = tk.Button(root, text="Run Automation", command=partial(run_script, read_path_entry, write_path_entry, output, status))
run_button.grid(row=4, column=0, columnspan=3, pady=10)

# Start the GUI event loop
root.mainloop()
