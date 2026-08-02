import os
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pdfplumber
import pandas as pd
import re

# --- Windows Strict DPI Awareness ---
try:
    from ctypes import windll
    windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    pass

def resource_path(relative_path):
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

def process_files(file_list, output_base_dir, status_label, progress_bar, root, buttons):
    if not file_list:
        root.after(0, lambda: messagebox.showwarning("Warning", "No PDF files found to process."))
        root.after(0, lambda: status_label.config(text="Status: Waiting for input..."))
        for btn in buttons:
            root.after(0, lambda b=btn: b.config(state=tk.NORMAL))
        return

    output_folder = os.path.join(output_base_dir, "Excel_Outputs")
    if not os.path.exists(output_folder):
        os.makedirs(output_folder)

    total_files = len(file_list)
    root.after(0, lambda: progress_bar.config(maximum=total_files, value=0))
    success_count, error_count = 0, 0

    date_pattern = re.compile(r"^(\d{2}[ \-][a-zA-Z]{3}[ \-]\d{4})")
    money_pattern = re.compile(r'(?:INR\s*)?([\d,]+\.\d{2}|-)')

    def clean_amount(val):
        if val == '-':
            return ''
        return val.replace(',', '')

    for index, pdf_path in enumerate(file_list):
        filename = os.path.basename(pdf_path)
        excel_path = os.path.join(output_folder, filename.replace('.pdf', '.xlsx'))
        
        root.after(0, lambda f=filename: status_label.config(text=f"Processing: {f}"))
        
        try:
            transactions = []
            current_transaction = None
            
            with pdfplumber.open(pdf_path) as pdf:
                for page in pdf.pages:
                    text = page.extract_text()
                    if not text:
                        continue
                        
                    lines = text.split('\n')
                    
                    for line in lines:
                        match = date_pattern.match(line.strip())
                        
                        if match:
                            if current_transaction:
                                transactions.append(current_transaction)
                                
                            date_str = match.group(1)
                            rest_of_line = line.strip()[len(date_str):].strip()
                            amounts = money_pattern.findall(rest_of_line)
                            
                            if len(amounts) >= 3:
                                balance, credit, debit = amounts[-1], amounts[-2], amounts[-3]
                                
                                desc = re.sub(r'(?:INR\s*)?([\d,]+\.\d{2}|-)\s*$', '', rest_of_line)
                                desc = re.sub(r'(?:INR\s*)?([\d,]+\.\d{2}|-)\s*$', '', desc)
                                desc = re.sub(r'(?:INR\s*)?([\d,]+\.\d{2}|-)\s*$', '', desc)
                                
                                current_transaction = {
                                    "Date": date_str,
                                    "Transaction Details": desc.strip(),
                                    "Debits": clean_amount(debit),
                                    "Credits": clean_amount(credit),
                                    "Balance": clean_amount(balance)
                                }
                            else:
                                current_transaction = {
                                    "Date": date_str, "Transaction Details": rest_of_line, 
                                    "Debits": "", "Credits": "", "Balance": ""
                                }
                        else:
                            if current_transaction and line.strip():
                                if "Page" not in line and "ACCOUNT" not in line and "Balance" not in line and "Total" not in line:
                                    current_transaction["Transaction Details"] += " " + line.strip()

            if current_transaction:
                transactions.append(current_transaction)

            if transactions:
                df = pd.DataFrame(transactions)
                df['Debits'] = pd.to_numeric(df['Debits'], errors='coerce')
                df['Credits'] = pd.to_numeric(df['Credits'], errors='coerce')
                df['Balance'] = pd.to_numeric(df['Balance'], errors='coerce')
                
                df.to_excel(excel_path, index=False)
                success_count += 1
            else:
                error_count += 1
                print(f"Skipped {filename}: No transactions matched.")

        except Exception as e:
            error_count += 1
            print(f"Failed {filename}: {e}")
            
        root.after(0, lambda v=index+1: progress_bar.config(value=v))

    final_msg = f"Completed!\nSuccess: {success_count}\nFailed: {error_count}\nSaved in: {output_folder}"
    root.after(0, lambda: messagebox.showinfo("Process Complete", final_msg))
    root.after(0, lambda: status_label.config(text="Status: Ready"))
    for btn in buttons:
        root.after(0, lambda b=btn: b.config(state=tk.NORMAL))

def start_single():
    filepath = filedialog.askopenfilename(title="Select Bank Statement PDF", filetypes=[("PDF files", "*.pdf")])
    if filepath:
        btn_single.config(state=tk.DISABLED)
        btn_bulk.config(state=tk.DISABLED)
        status_label.config(text="Status: Initializing...")
        base_dir = os.path.dirname(filepath)
        threading.Thread(target=process_files, args=([filepath], base_dir, status_label, progress_bar, root, [btn_single, btn_bulk]), daemon=True).start()

def start_bulk():
    folder = filedialog.askdirectory(title="Select Folder Containing PDFs")
    if folder:
        btn_single.config(state=tk.DISABLED)
        btn_bulk.config(state=tk.DISABLED)
        status_label.config(text="Status: Initializing...")
        pdf_files = [os.path.join(folder, f) for f in os.listdir(folder) if f.lower().endswith('.pdf')]
        threading.Thread(target=process_files, args=(pdf_files, folder, status_label, progress_bar, root, [btn_single, btn_bulk]), daemon=True).start()

# --- UI Setup ---
root = tk.Tk()
root.title("Bank Statement Extractor Pro")
root.geometry("650x500")
root.minsize(650, 500)
root.eval('tk::PlaceWindow . center')
root.configure(bg="#f4f4f4")

# Main App Icon
icon_path = resource_path("app_icon.ico")
if os.path.exists(icon_path):
    root.iconbitmap(icon_path)

style = ttk.Style()
style.theme_use('clam')
style.configure('TProgressbar', thickness=20, background='green')

tk.Label(root, text="PDF to Excel Converter", font=("Segoe UI", 22, "bold"), bg="#f4f4f4").pack(pady=25)
tk.Label(root, text="Select an option to begin processing:", font=("Segoe UI", 14), bg="#f4f4f4").pack(pady=10)

frame_buttons = tk.Frame(root, bg="#f4f4f4")
frame_buttons.pack(pady=20)

# --- Load Custom Images ---
try:
    # Subsample increased to 6 to make the PNGs smaller and fit better
    root.img_single = tk.PhotoImage(file=resource_path("single.png")).subsample(6, 6)
    root.img_bulk = tk.PhotoImage(file=resource_path("bulk.png")).subsample(6, 6)
except Exception as e:
    print(f"Warning: Icons missing or not PNG format. Fallback to text only. Error: {e}")
    root.img_single = None
    root.img_bulk = None

# Create large clickable buttons instead of radio buttons
btn_single = tk.Button(frame_buttons, text="Process Single File", image=root.img_single, compound=tk.TOP, command=start_single, bg="white", font=("Segoe UI", 12, "bold"), padx=20, pady=10, cursor="hand2", relief=tk.RAISED, bd=3)
btn_single.pack(side=tk.LEFT, padx=30)

btn_bulk = tk.Button(frame_buttons, text="Process Bulk Folder", image=root.img_bulk, compound=tk.TOP, command=start_bulk, bg="white", font=("Segoe UI", 12, "bold"), padx=20, pady=10, cursor="hand2", relief=tk.RAISED, bd=3)
btn_bulk.pack(side=tk.LEFT, padx=30)

progress_bar = ttk.Progressbar(root, orient="horizontal", length=500, mode="determinate", style='TProgressbar')
progress_bar.pack(pady=20)

status_label = tk.Label(root, text="Status: Waiting for input...", fg="blue", font=("Segoe UI", 12, "bold"), bg="#f4f4f4")
status_label.pack(pady=5)

root.mainloop()