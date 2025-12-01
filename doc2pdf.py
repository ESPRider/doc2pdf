# convert_docx_to_pdf_with_dialog.py
# Windows only (uses Word COM + tkinter folder picker)
# V2.0 - 12/1/2025 - Elliot Porter

import os
from pathlib import Path
import win32com.client
import tkinter as tk
from tkinter import filedialog

def select_folder():
    root = tk.Tk()
    root.withdraw()  # Hide the main window
    root.update()    # Make sure it's ready

    folder = filedialog.askdirectory(
        title="Select the folder containing .docx files to convert to PDF"
    )
    
    root.destroy()
    return Path(folder) if folder else None

def convert_folder_to_pdf(folder_path, recursive=True):
    folder_path = Path(folder_path).resolve()
    
    if not folder_path.exists():
        print(f"Folder not found: {folder_path}")
        return
    
    print(f"Selected folder: {folder_path}\n")
    
    # Connect to Word
    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    word.DisplayAlerts = False

    try:
        pattern = "**/*.docx" if recursive else "*.docx"
        docx_files = [p for p in folder_path.glob(pattern) if not p.name.startswith("~$")]
        
        if not docx_files:
            print("No .docx files found in the selected folder.")
            input("\nPress Enter to exit...")
            return
        
        print(f"Found {len(docx_files)} .docx file(s). Starting conversion...\n")
        
        for i, docx_path in enumerate(docx_files, 1):
            pdf_path = docx_path.with_suffix(".pdf")
            
            # Skip if PDF exists and is newer
            if pdf_path.exists() and pdf_path.stat().st_mtime >= docx_path.stat().st_mtime:
                print(f"[{i}/{len(docx_files)}] Skipping (up-to-date): {docx_path.name}")
                continue
            
            print(f"[{i}/{len(docx_files)}] Converting: {docx_path.name} → {pdf_path.name}")
            
            try:
                doc = word.Documents.Open(str(docx_path))
                doc.SaveAs(str(pdf_path), FileFormat=17)  # 17 = wdFormatPDF
                doc.Close()
                print(f"   Success: {pdf_path.name}\n")
            except Exception as e:
                print(f"   Failed: {docx_path.name} | Error: {e}\n")
        
        print("All done! PDFs saved in the same folders as the original files.")
    
    finally:
        word.Quit()

# ————————————————————
# Main
# ————————————————————
if __name__ == "__main__":
    print("DOCX → PDF Converter (using Microsoft Word)\n")
    
    folder = select_folder()
    
    if not folder:
        print("No folder selected. Exiting.")
    else:
        convert_folder_to_pdf(folder, recursive=True)
    
    print("\nPress Enter to close...")
    input()