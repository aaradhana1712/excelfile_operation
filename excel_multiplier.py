import openpyxl
import tkinter as tk
from tkinter import filedialog, messagebox
import os
import sys

def process_excel(file_path, show_ui_message=False):
    try:
        # Load the workbook and select the active worksheet
        wb = openpyxl.load_workbook(file_path)
        sheet = wb.active

        # Iterate through the rows
        for row in range(1, sheet.max_row + 1):
            val_a = sheet.cell(row=row, column=1).value
            val_b = sheet.cell(row=row, column=2).value
            
            # Check if both values are numbers (int or float)
            if isinstance(val_a, (int, float)) and isinstance(val_b, (int, float)):
                # Multiply and store in column C (column=3)
                sheet.cell(row=row, column=3).value = val_a * val_b

        # Save the changes to the same file
        wb.save(file_path)
        
        print(f"Success: File '{os.path.basename(file_path)}' processed successfully! Multiplication saved in Column C.")
        if show_ui_message:
            messagebox.showinfo("Success", f"File '{os.path.basename(file_path)}' processed successfully!\nMultiplication saved in Column C.")
            
    except PermissionError:
        print("Error: Permission Denied! Please close the Excel file if it is open and try again.")
        if show_ui_message:
            messagebox.showerror("Error", "Permission Denied! Please close the Excel file if it is open and try again.")
    except Exception as e:
        print(f"Error: An error occurred:\n{str(e)}")
        if show_ui_message:
            messagebox.showerror("Error", f"An error occurred:\n{str(e)}")

def main():
    # Agar command line (CMD) me file ka naam diya gaya hai
    if len(sys.argv) > 1:
        file_path = sys.argv[1]
        if os.path.exists(file_path):
            process_excel(file_path, show_ui_message=False)
        else:
            print(f"Error: File '{file_path}' nahi mili. Kripya sahi path check karein.")
    else:
        # Agar normal double-click se open kiya gaya hai, to popup window khulegi
        root = tk.Tk()
        root.withdraw()

        # Ask user to select an Excel file
        file_path = filedialog.askopenfilename(
            title="Select Excel File",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )

        if file_path:
            process_excel(file_path, show_ui_message=True)
        else:
            print("Koi file select nahi ki gayi.")

if __name__ == "__main__":
    main()
