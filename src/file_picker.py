import os
import sys
import tkinter as tk
from tkinter import filedialog

def main():
    root = tk.Tk()
    root.withdraw()
    # Force window to top
    root.call('wm', 'attributes', '.', '-topmost', True)
    
    doc_path = filedialog.askopenfilename(
        title="Select Word Document to Update",
        filetypes=[("Word Documents", "*.docx")]
    )
    root.destroy()
    if doc_path:
        print(doc_path)
        sys.exit(0)
    else:
        sys.exit(1)

if __name__ == "__main__":
    main()
