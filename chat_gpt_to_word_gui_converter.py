import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import threading
import json
import os
import sys
import subprocess
from pathlib import Path
from chatgpt_converter import ChatGPTConverter  # Import the new class

REQUIRED_PACKAGES = ["requests", "beautifulsoup4", "python-docx", "latex2mathml", "lxml"]
CONFIG_FILE = "chatgpt_converter_config.json"

def check_and_install_packages():
    """Checks for missing packages and installs them."""
    import importlib.util
    missing = []
    # Map import names to pip package names
    pkg_map = {"bs4": "beautifulsoup4", "docx": "python-docx"}
    
    for pkg in REQUIRED_PACKAGES:
        # Normalize name for check
        check_name = "bs4" if pkg == "beautifulsoup4" else ("docx" if pkg == "python-docx" else pkg)
        if importlib.util.find_spec(check_name) is None:
            missing.append(pkg)
            
    if missing:
        print(f"Installing missing packages: {', '.join(missing)}")
        try:
            subprocess.check_call([sys.executable, "-m", "pip", "install"] + missing)
            print("Successfully installed missing packages.")
        except Exception as e:
            print(f"Failed to install packages: {e}")

# Run check before anything else
check_and_install_packages()

# Official Microsoft XSLT for MathML to OMML
XSLT_PATH = r"C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL"

def load_config():
    """Load config from file"""
    default_config = {
        "last_url": "https://chatgpt.com/share/",
        "default_output_dir": "",
        "compact_mode": True
    }
    try:
        if os.path.exists(CONFIG_FILE):
            with open(CONFIG_FILE, 'r') as f:
                config = json.load(f)
                # Ensure all default keys exist
                for k, v in default_config.items():
                    if k not in config:
                        config[k] = v
                return config
    except:
        pass
    return default_config

def save_config(url=None, output_dir=None, compact_mode=None):
    """Save config to file"""
    config = load_config()
    if url is not None:
        config["last_url"] = url
    if output_dir is not None:
        config["default_output_dir"] = output_dir
    if compact_mode is not None:
        config["compact_mode"] = bool(compact_mode)
    try:
        with open(CONFIG_FILE, 'w') as f:
            json.dump(config, f, indent=4)
    except:
        pass

class ChatGPTConverterGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("ChatGPT to Word Converter")
        self.root.geometry("600x600")
        self.root.configure(bg="#f0f0f0")
        
        # Load config
        self.config = load_config()

        # Styles
        style = ttk.Style()
        style.configure("TButton", padding=6, relief="flat", background="#007bff")
        style.configure("TLabel", background="#f0f0f0", font=("Segoe UI", 10))
        style.configure("Header.TLabel", font=("Segoe UI", 14, "bold"))

        # Main Frame
        main_frame = ttk.Frame(root, padding="20")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # Header
        ttk.Label(main_frame, text="ChatGPT Shared Link Converter", style="Header.TLabel").pack(pady=(0, 20))

        # URL Input
        ttk.Label(main_frame, text="ChatGPT Shared Link:").pack(anchor=tk.W)
        self.url_var = tk.StringVar(value=self.config.get("last_url", "https://chatgpt.com/share/"))
        self.url_entry = ttk.Entry(main_frame, textvariable=self.url_var, width=70)
        self.url_entry.pack(fill=tk.X, pady=(5, 15))

        # Default Output Directory
        ttk.Label(main_frame, text="Default Output Directory:").pack(anchor=tk.W)
        dir_frame = ttk.Frame(main_frame)
        dir_frame.pack(fill=tk.X, pady=(5, 15))
        
        self.dir_var = tk.StringVar(value=self.config.get("default_output_dir", ""))
        self.dir_entry = ttk.Entry(dir_frame, textvariable=self.dir_var)
        self.dir_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        
        ttk.Button(dir_frame, text="Browse...", command=self.browse_directory).pack(side=tk.RIGHT, padx=(10, 0))

        # Output File
        ttk.Label(main_frame, text="Output FileName (or full path):").pack(anchor=tk.W)
        file_frame = ttk.Frame(main_frame)
        file_frame.pack(fill=tk.X, pady=(5, 15))
        
        self.file_var = tk.StringVar(value="chatgpt_export.docx")
        self.file_entry = ttk.Entry(file_frame, textvariable=self.file_var)
        self.file_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        
        ttk.Button(file_frame, text="Browse...", command=self.browse_file).pack(side=tk.RIGHT, padx=(10, 0))

        # Compact Mode (default ON)
        self.compact_mode_var = tk.BooleanVar(value=self.config.get("compact_mode", True))
        ttk.Checkbutton(
            main_frame,
            text="Compact mode (reduced line spacing)",
            variable=self.compact_mode_var,
            command=self.on_compact_mode_change
        ).pack(anchor=tk.W, pady=(0, 10))

        # Convert Button
        self.convert_btn = ttk.Button(main_frame, text="Convert to Word", command=self.start_conversion)
        self.convert_btn.pack(pady=10)

        # Log Window
        ttk.Label(main_frame, text="Status Log:").pack(anchor=tk.W)
        
        # Create frame with scrollbar for log
        log_frame = ttk.Frame(main_frame)
        log_frame.pack(fill=tk.BOTH, expand=True, pady=10)
        
        # Add scrollbar
        scrollbar = ttk.Scrollbar(log_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.log_text = tk.Text(log_frame, height=20, state=tk.DISABLED, font=("Consolas", 9), 
                                yscrollcommand=scrollbar.set, wrap=tk.WORD)
        self.log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.log_text.yview)

        # XSLT Status
        xslt_status = "System XSLT Found" if os.path.exists(XSLT_PATH) else "System XSLT NOT FOUND (Math will be plain text)"
        self.status_bar = ttk.Label(main_frame, text=xslt_status, font=("Segoe UI", 9, "italic"))
        self.status_bar.pack(anchor=tk.S, pady=5)

        # Initialize Converter
        self.converter = ChatGPTConverter()
        self.converter.set_logger(self.log)

    def log(self, message):
        self.log_text.config(state=tk.NORMAL)
        self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)
        self.log_text.config(state=tk.DISABLED)
        self.root.update_idletasks()

    def browse_directory(self):
        directory = filedialog.askdirectory()
        if directory:
            self.dir_var.set(directory)
            save_config(output_dir=directory)

    def on_compact_mode_change(self):
        save_config(compact_mode=self.compact_mode_var.get())

    def browse_file(self):
        # If default dir is set, start there
        initial_dir = self.dir_var.get()
        filename = filedialog.asksaveasfilename(
            initialdir=initial_dir if initial_dir and os.path.exists(initial_dir) else None,
            defaultextension=".docx", 
            filetypes=[("Word Documents", "*.docx")]
        )
        if filename:
            self.file_var.set(filename)

    def start_conversion(self):
        url = self.url_var.get().strip()
        out = self.file_var.get().strip()
        default_dir = self.dir_var.get().strip()
        compact_mode = self.compact_mode_var.get()

        if not url:
            messagebox.showerror("Error", "Please enter a valid ChatGPT link.")
            return
        
        # Save config
        save_config(url=url, output_dir=default_dir, compact_mode=compact_mode)
        
        # Determine final output path
        # If 'out' is just a filename (no directory) and 'default_dir' exists
        if not os.path.isabs(out) and default_dir:
            # Check if 'out' contains any path separators
            if os.path.dirname(out) == "":
                out = os.path.join(default_dir, out)
        
        # Get unique filename if file already exists
        out = self.converter.get_unique_filename(out)
        self.file_var.set(out)
        self.log(f"Output will be saved to: {out}")
        self.log(f"Compact mode: {'ON' if compact_mode else 'OFF'}")
        
        self.convert_btn.config(state=tk.DISABLED)
        threading.Thread(target=self.run_conversion_thread, args=(url, out, compact_mode), daemon=True).start()

    def run_conversion_thread(self, url, out_file, compact_mode):
        try:
            success, message = self.converter.convert(url, out_file, compact_mode=compact_mode)
            if success:
                messagebox.showinfo("Success", message)
            else:
                messagebox.showerror("Error", message)

        except Exception as e:
            self.log(f"CRITICAL ERROR: {e}")
            messagebox.showerror("Error", f"An error occurred: {e}")
        finally:
            self.convert_btn.config(state=tk.NORMAL)

if __name__ == "__main__":
    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except:
        pass
        
    root = tk.Tk()
    app = ChatGPTConverterGUI(root)
    root.mainloop()
