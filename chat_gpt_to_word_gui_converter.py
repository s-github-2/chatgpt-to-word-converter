import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import threading
import requests, json, re, os, sys, subprocess
from bs4 import BeautifulSoup
from docx import Document
from lxml import etree
import latex2mathml.converter
from docx.oxml import parse_xml

REQUIRED_PACKAGES = ["requests", "beautifulsoup4", "python-docx", "latex2mathml", "lxml"]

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

def add_math_to_paragraph(paragraph, omml_element):
    """Add OMML math element to paragraph properly"""
    # Create a new run to hold the math
    run = paragraph.add_run()
    
    # The OMML element needs to be added to the run's element
    # Math should be at paragraph level, not run level
    # So we add it directly to the paragraph
    p_elem = paragraph._p
    
    # Insert the OMML element
    p_elem.append(omml_element)

class ChatGPTConverterGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("ChatGPT to Word Converter")
        self.root.geometry("600x600")
        self.root.configure(bg="#f0f0f0")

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
        self.url_var = tk.StringVar(value="https://chatgpt.com/share/698baa03-20fc-800f-aef9-59b75f91a652")
        self.url_entry = ttk.Entry(main_frame, textvariable=self.url_var, width=70)
        self.url_entry.pack(fill=tk.X, pady=(5, 15))

        # Output File
        ttk.Label(main_frame, text="Output FileName:").pack(anchor=tk.W)
        file_frame = ttk.Frame(main_frame)
        file_frame.pack(fill=tk.X, pady=(5, 15))
        
        self.file_var = tk.StringVar(value="chatgpt_export.docx")
        self.file_entry = ttk.Entry(file_frame, textvariable=self.file_var)
        self.file_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        
        ttk.Button(file_frame, text="Browse...", command=self.browse_file).pack(side=tk.RIGHT, padx=(10, 0))

        # Convert Button
        self.convert_btn = ttk.Button(main_frame, text="Convert to Word", command=self.start_conversion)
        self.convert_btn.pack(pady=10)

        # Log Window
        ttk.Label(main_frame, text="Status Log:").pack(anchor=tk.W)
        self.log_text = tk.Text(main_frame, height=15, state=tk.DISABLED, font=("Consolas", 9))
        self.log_text.pack(fill=tk.BOTH, expand=True, pady=10)

        # XSLT Status
        xslt_status = "System XSLT Found" if os.path.exists(XSLT_PATH) else "System XSLT NOT FOUND (Math will be plain text)"
        self.status_bar = ttk.Label(main_frame, text=xslt_status, font=("Segoe UI", 9, "italic"))
        self.status_bar.pack(anchor=tk.S, pady=5)

    def log(self, message):
        self.log_text.config(state=tk.NORMAL)
        self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)
        self.log_text.config(state=tk.DISABLED)
        self.root.update_idletasks()

    def browse_file(self):
        filename = filedialog.asksaveasfilename(defaultextension=".docx", filetypes=[("Word Documents", "*.docx")])
        if filename:
            self.file_var.set(filename)

    def start_conversion(self):
        url = self.url_var.get().strip()
        out = self.file_var.get().strip()
        if not url:
            messagebox.showerror("Error", "Please enter a valid ChatGPT link.")
            return
        
        self.convert_btn.config(state=tk.DISABLED)
        threading.Thread(target=self.run_conversion_thread, args=(url, out), daemon=True).start()

    def rebuild(self, obj, data, memo=None):
        if memo is None: memo = {}
        obj_id = id(obj)
        if obj_id in memo: return memo[obj_id]
        if isinstance(obj, dict):
            res = {}; memo[obj_id] = res
            for k, v in obj.items():
                if isinstance(k, str) and k.startswith('_'):
                    try:
                        k_idx = int(k[1:])
                        k_name = data[k_idx]
                        val = data[v] if isinstance(v, int) and 0 <= v < len(data) else v
                        res[k_name] = self.rebuild(val, data, memo)
                    except: res[k] = v
                else:
                    val = data[v] if isinstance(v, int) and 0 <= v < len(data) else v
                    res[k] = self.rebuild(val, data, memo)
            return res
        if isinstance(obj, list):
            res = []; memo[obj_id] = res
            for i in obj:
                val = data[i] if isinstance(i, int) and 0 <= i < len(data) else i
                res.append(self.rebuild(val, data, memo))
            return res
        return obj

    def run_conversion_thread(self, url, out_file):
        try:
            self.log(f"Fetching: {url}")
            headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'}
            try:
                html = requests.get(url, headers=headers).text
            except Exception as e:
                self.log(f"Fetch Error: {e}")
                return

            soup = BeautifulSoup(html, 'html.parser')
            conv = None
            for s in soup.find_all('script'):
                content = s.string or s.text
                if not content or 'sharedConversation' not in content: continue
                # Robust regex for JS-escaped strings
                matches = re.findall(r'enqueue\("((?:[^"\\]|\\.)*)"\)', content)
                for m in matches:
                    try:
                        raw_data = json.loads(f'"{m}"')
                        data = json.loads(raw_data)
                        if not isinstance(data, list): continue
                        for item in data:
                            if isinstance(item, dict):
                                r = self.rebuild(item, data)
                                if isinstance(r, dict) and ('sharedConversation' in r or 'mapping' in r):
                                    conv = r.get('sharedConversation') or r
                                    break
                        if conv: break
                    except Exception as e:
                        continue
                if conv: break
            
            if not conv:
                self.log("Error: Could not find conversation data.")
                return

            mapping = conv.get('mapping', {})
            msgs = []
            curr = conv.get('current_node') or (list(mapping.keys())[-1] if mapping else None)
            while curr:
                node = mapping.get(curr)
                if not node: break
                m = node.get('message')
                if m and m.get('author', {}).get('role') in ['user', 'assistant']:
                    content = ''.join([str(p) for p in m.get('content', {}).get('parts', [])])
                    msgs.insert(0, {'role': m['author']['role'], 'content': content})
                curr = node.get('parent')

            self.log(f"Found {len(msgs)} messages. Generating Word doc...")
            doc = Document()
            doc.add_heading('ChatGPT Extract', 0)
            
            # Load transformation
            if not os.path.exists(XSLT_PATH):
                self.log(f"WARNING: XSLT not found at {XSLT_PATH}. Math will be plain text.")
                transform = None
            else:
                try:
                    xslt_tree = etree.parse(XSLT_PATH)
                    transform = etree.XSLT(xslt_tree)
                except Exception as e:
                    self.log(f"XSLT Load Error: {e}")
                    transform = None

            for m in msgs:
                doc.add_paragraph(f"{m['role'].capitalize()}:").runs[0].bold = True
                
                content = m['content']
                
                # Split by headers and non-headers
                # Process line by line, but keep track of whether we're in a math block
                lines = content.split('\n')
                i = 0
                
                # Define the add_namespace function once at the top level
                def add_namespace(element, namespace):
                    new_elem = etree.Element(
                        f'{{{namespace}}}{etree.QName(element).localname}',
                        nsmap={'m': namespace}
                    )
                    new_elem.text = element.text
                    new_elem.tail = element.tail
                    for key, value in element.attrib.items():
                        new_elem.set(key, value)
                    for child in element:
                        new_child = add_namespace(child, namespace)
                        new_elem.append(new_child)
                    return new_elem
                
                while i < len(lines):
                    line = lines[i]
                    
                    if not line.strip():
                        i += 1
                        continue
                    
                    # Check if line is a header
                    header_match = re.match(r'^(#{1,6})\s+(.+)$', line)
                    if header_match:
                        level = len(header_match.group(1))
                        header_text = header_match.group(2)
                        
                        # Convert common LaTeX to Unicode for headers
                        def latex_to_unicode(text):
                            # First, handle \left and \right commands (remove them but keep the delimiter)
                            text = re.sub(r'\\left\\?\{', '{', text)
                            text = re.sub(r'\\right\\?\}', '}', text)
                            text = re.sub(r'\\left\[', '[', text)
                            text = re.sub(r'\\right\]', ']', text)
                            text = re.sub(r'\\left\\?\(', '(', text)
                            text = re.sub(r'\\right\\?\)', ')', text)
                            text = re.sub(r'\\left\\b', '', text)  # \left without delimiter
                            text = re.sub(r'\\right\\b', '', text)  # \right without delimiter
                            
                            # Common LaTeX commands to Unicode
                            replacements = {
                                r'\\mathbb\{R\}': 'ℝ',
                                r'\\mathbb\{C\}': 'ℂ',
                                r'\\mathbb\{Z\}': 'ℤ',
                                r'\\mathbb\{Q\}': 'ℚ',
                                r'\\mathbb\{N\}': 'ℕ',
                                r'\\mathbb\{P\}': 'ℙ',
                                r'\\times': '×',
                                r'\\cdot': '·',
                                r'\\alpha': 'α',
                                r'\\beta': 'β',
                                r'\\gamma': 'γ',
                                r'\\delta': 'δ',
                                r'\\epsilon': 'ε',
                                r'\\varepsilon': 'ε',
                                r'\\theta': 'θ',
                                r'\\lambda': 'λ',
                                r'\\mu': 'μ',
                                r'\\pi': 'π',
                                r'\\sigma': 'σ',
                                r'\\tau': 'τ',
                                r'\\phi': 'φ',
                                r'\\varphi': 'φ',
                                r'\\infty': '∞',
                                r'\\leq': '≤',
                                r'\\geq': '≥',
                                r'\\neq': '≠',
                                r'\\approx': '≈',
                                r'\\subset': '⊂',
                                r'\\supset': '⊃',
                                r'\\in': '∈',
                                r'\\forall': '∀',
                                r'\\exists': '∃',
                                r'\\wedge': '∧',
                                r'\\vee': '∨',
                                r'\\neg': '¬',
                                r'\\emptyset': '∅',
                                r'\\rightarrow': '→',
                                r'\\leftarrow': '←',
                                r'\\Rightarrow': '⇒',
                                r'\\Leftarrow': '⇐',
                            }
                            
                            # Apply replacements
                            for latex, unicode_char in replacements.items():
                                text = re.sub(latex, unicode_char, text)
                            
                            # Handle superscripts (simple cases)
                            superscript_map = {
                                '0': '⁰', '1': '¹', '2': '²', '3': '³', '4': '⁴',
                                '5': '⁵', '6': '⁶', '7': '⁷', '8': '⁸', '9': '⁹',
                                'n': 'ⁿ', '+': '⁺', '-': '⁻', '=': '⁼'
                            }
                            
                            def replace_superscript(match):
                                sup_text = match.group(1)
                                return ''.join(superscript_map.get(c, c) for c in sup_text)
                            
                            text = re.sub(r'\^(\d+|[n+\-=])', replace_superscript, text)
                            text = re.sub(r'\^\{(\d+)\}', replace_superscript, text)
                            
                            # Handle subscripts (simple cases)
                            subscript_map = {
                                '0': '₀', '1': '₁', '2': '₂', '3': '₃', '4': '₄',
                                '5': '₅', '6': '₆', '7': '₇', '8': '₈', '9': '₉',
                                'n': 'ₙ', 'i': 'ᵢ', 'j': 'ⱼ', 'k': 'ₖ'
                            }
                            
                            def replace_subscript(match):
                                sub_text = match.group(1)
                                return ''.join(subscript_map.get(c, c) for c in sub_text)
                            
                            text = re.sub(r'_(\d+|[nijk])', replace_subscript, text)
                            text = re.sub(r'_\{(\d+|[nijk])\}', replace_subscript, text)
                            
                            # Remove remaining backslashes but preserve braces that are actual braces
                            text = text.replace('\\', '')
                            
                            return text
                        
                        # Process math in header text
                        # Extract and convert inline math
                        def convert_inline_math(match):
                            math_content = match.group(1)
                            return latex_to_unicode(math_content)
                        
                        header_text = re.sub(r'\\\((.*?)\\\)', convert_inline_math, header_text)
                        header_text = re.sub(r'\$(.*?)\$', convert_inline_math, header_text)
                        
                        # Remove markdown bold from header text
                        header_text = re.sub(r'\*\*(.+?)\*\*', r'\1', header_text)
                        
                        doc.add_heading(header_text, level=min(level, 3))
                        i += 1
                        continue
                    
                    # Check if this line starts a display math block
                    if line.strip() == '\\[':
                        # Collect all lines until \]
                        math_lines = []
                        i += 1
                        while i < len(lines) and lines[i].strip() != '\\]':
                            math_lines.append(lines[i])
                            i += 1
                        
                        # Process the display math
                        if math_lines and transform:
                            math_content = '\n'.join(math_lines)
                            p = doc.add_paragraph()
                            try:
                                # Preprocess LaTeX
                                clean = math_content.strip()
                                
                                # Handle aligned environments
                                if '\\begin{aligned}' in clean or '\\begin{align}' in clean:
                                    clean = re.sub(r'\\begin\{aligned?\}', '', clean)
                                    clean = re.sub(r'\\end\{aligned?\}', '', clean)
                                    clean = clean.replace('&=', '=')
                                    clean = clean.replace('&', '')
                                    clean = clean.replace('\\\\', '  ')
                                
                                # LaTeX -> MathML
                                mathml_str = latex2mathml.converter.convert(clean)
                                
                                # Parse MathML
                                mml_tree = etree.fromstring(mathml_str.encode('utf-8'))
                                
                                # MathML -> OMML transformation
                                omml_result = transform(mml_tree)
                                omml_root = omml_result.getroot()
                                
                                # Add namespace
                                math_ns = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
                                namespaced_omml = add_namespace(omml_root, math_ns)
                                omml_str = etree.tostring(namespaced_omml, encoding='unicode')
                                
                                omml_element = parse_xml(omml_str)
                                
                                # Create a proper run for the math element
                                run = p.add_run()
                                run._r.append(omml_element)
                                
                            except Exception as e:
                                self.log(f"Display math error: {e}")
                                import traceback
                                traceback.print_exc()
                                p.add_run(math_content)
                        
                        i += 1
                        continue
                    
                    # Process regular paragraph with inline math and markdown
                    p = doc.add_paragraph()
                    parts = re.split(r'(\$\$.*?\$\$|\$.*?\$|\\\(.*?\\\))', line, flags=re.DOTALL)
                    
                    for part in parts:
                        if not part: continue
                        # Check if this is inline math
                        is_math = False
                        clean = part
                        
                        if part.startswith('$$') and part.endswith('$$'):
                            clean = part[2:-2]
                            is_math = True
                        elif part.startswith('$') and part.endswith('$') and len(part) > 1:
                            clean = part[1:-1]
                            is_math = True
                        elif part.startswith('\\(') and part.endswith('\\)'):
                            clean = part[2:-2]
                            is_math = True
                        
                        if is_math and transform:
                            try:
                                clean = clean.strip()
                                
                                # LaTeX -> MathML
                                mathml_str = latex2mathml.converter.convert(clean)
                                
                                # Parse MathML
                                mml_tree = etree.fromstring(mathml_str.encode('utf-8'))
                                
                                # MathML -> OMML transformation
                                omml_result = transform(mml_tree)
                                omml_root = omml_result.getroot()
                                
                                # Add namespace
                                math_ns = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
                                namespaced_omml = add_namespace(omml_root, math_ns)
                                omml_str = etree.tostring(namespaced_omml, encoding='unicode')
                                
                                omml_element = parse_xml(omml_str)
                                
                                # Create a proper run for the math element
                                run = p.add_run()
                                run._r.append(omml_element)
                                
                            except Exception as e:
                                self.log(f"Inline math error: {e}")
                                import traceback
                                traceback.print_exc()
                                p.add_run(clean)
                        else:
                            # Regular text - process markdown formatting
                            bold_parts = re.split(r'(\*\*.*?\*\*)', part)
                            for bp in bold_parts:
                                if bp.startswith('**') and bp.endswith('**'):
                                    p.add_run(bp[2:-2]).bold = True
                                elif bp:
                                    p.add_run(bp)
                    
                    i += 1
            
            doc.save(out_file)
            self.log(f"SUCCESS: {out_file} created.")
            messagebox.showinfo("Success", f"Document saved to:\n{out_file}")

        except Exception as e:
            self.log(f"CRITICAL ERROR: {e}")
            messagebox.showerror("Error", f"An error occurred: {e}")
        finally:
            self.convert_btn.config(state=tk.NORMAL)

if __name__ == "__main__":
    root = tk.Tk()
    app = ChatGPTConverterGUI(root)
    root.mainloop()