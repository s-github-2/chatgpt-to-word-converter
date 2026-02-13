import requests
import json
import re
import os
import sys
from bs4 import BeautifulSoup
from docx import Document
from lxml import etree
import latex2mathml.converter
from docx.oxml import parse_xml
from pathlib import Path

# Official Microsoft XSLT for MathML to OMML
XSLT_PATH = r"C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL"

class ChatGPTConverter:
    def __init__(self):
        self.log_callback = print  # Default logger

    def set_logger(self, callback):
        """Set a callback function for logging."""
        self.log_callback = callback

    def log(self, message):
        """Log message using the callback."""
        if self.log_callback:
            self.log_callback(message)

    def get_unique_filename(self, filepath):
        """Generate unique filename by appending _1, _2, etc if file exists"""
        if not os.path.exists(filepath):
            return filepath
        
        path = Path(filepath)
        base = path.stem
        ext = path.suffix
        directory = path.parent
        
        counter = 1
        while True:
            new_name = f"{base}_{counter}{ext}"
            new_path = directory / new_name
            if not os.path.exists(new_path):
                return str(new_path)
            counter += 1

    def fetch_chatgpt_data(self, url):
        self.log(f"Fetching: {url}")
        headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'}
        try:
            html = requests.get(url, headers=headers).text
        except Exception as e:
            self.log(f"Fetch Error: {e}")
            return None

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
            return None
        return conv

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

    def extract_messages(self, conv):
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
        return msgs

    def preprocess_latex_math(self, latex_str):
        """Preprocess LaTeX to fix common issues before conversion to MathML"""
        
        # Fix matrix formatting - matrices need proper structure
        if 'bmatrix' in latex_str or 'pmatrix' in latex_str or 'vmatrix' in latex_str:
            # Ensure spaces around \\ for proper row separation
            latex_str = re.sub(r'\\\\\s*', r' \\\\ ', latex_str)
            
            # For very compact matrices like [2\\3], add explicit spacing
            latex_str = re.sub(r'(\d+)\s*\\\\\s*(\d+)', r'\1 \\\\ \2', latex_str)
            
            # Try to detect and fix single-column vectors that might be formatted oddly
            # Pattern: \begin{bmatrix}2\\3\end{bmatrix} or similar
            def fix_compact_matrix(match):
                content = match.group(1)
                # Add space after numbers before \\
                content = re.sub(r'(\d+|\w+)\s*\\\\\s*', r'\1 \\\\ ', content)
                return f'\\begin{{bmatrix}}{content}\\end{{bmatrix}}'
            
            latex_str = re.sub(r'\\begin\{bmatrix\}(.*?)\\end\{bmatrix\}', fix_compact_matrix, latex_str, flags=re.DOTALL)
        
        # Handle aligned environments
        if '\\begin{aligned}' in latex_str or '\\begin{align}' in latex_str:
            latex_str = re.sub(r'\\begin\{aligned?\}', '', latex_str)
            latex_str = re.sub(r'\\end\{aligned?\}', '', latex_str)
            latex_str = latex_str.replace('&=', '=')
            latex_str = latex_str.replace('&', '')
            latex_str = latex_str.replace('\\\\', '  ')
        
        return latex_str

    def latex_to_unicode(self, text):
        """Converts common LaTeX commands to Unicode characters"""
        # First, handle \\left and \\right commands (remove them but keep the delimiter)
        text = re.sub(r'\\left\\?\{', '{', text)
        text = re.sub(r'\\right\\?\}', '}', text)
        text = re.sub(r'\\left\[', '[', text)
        text = re.sub(r'\\right\]', ']', text)
        text = re.sub(r'\\left\\?\(', '(', text)
        text = re.sub(r'\\right\\?\)', ')', text)
        text = re.sub(r'\\left\\b', '', text)  # \\left without delimiter
        text = re.sub(r'\\right\\b', '', text)  # \\right without delimiter
        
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
        for latex_cmd, unicode_char in replacements.items():
            text = re.sub(latex_cmd, unicode_char, text)
        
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

    def fix_mathml_for_office(self, mathml_str):
        """
        Transforms MathML using lxml to wrap matrices/tables in mfenced.
        """
        try:
            # Parse the MathML
            root = etree.fromstring(mathml_str.encode('utf-8'))
            
            # Delimiter mapping
            open_delims = {'[', '(', '{', '|', '&#x0005B;', '&#x00028;', '&#x0007B;', '&#x0007C;'}
            close_delims = {']', ')', '}', '|', '&#x0005D;', '&#x00029;', '&#x0007D;', '&#x0007C;'}
            
            delim_map = {
                '[': '[', '(': '(', '{': '{', '|': '|',
                '&#x0005B;': '[', '&#x00028;': '(', '&#x0007B;': '{', '&#x0007C;': '|'
            }
            delim_map_rev = {
                ']': ']', ')': ')', '}': '}', '|': '|',
                '&#x0005D;': ']', '&#x00029;': ')', '&#x0007D;': '}', '&#x0007C;': '|'
            }

            # Find all mtable elements regardless of namespace
            mtables = root.xpath('.//*[local-name()="mtable"]')
            
            for mtable in mtables:
                parent = mtable.getparent()
                if parent is None: continue
                
                children = list(parent)
                try:
                    idx = children.index(mtable)
                except ValueError: continue
                
                # Check immediate siblings for delimiters
                prev_mo = children[idx-1] if idx > 0 else None
                next_mo = children[idx+1] if idx < len(children)-1 else None
                
                is_matrix = False
                o_char = '['
                c_char = ']'
                
                if prev_mo is not None and next_mo is not None:
                    if prev_mo.tag.endswith('mo') and next_mo.tag.endswith('mo'):
                        p_text = (prev_mo.text or "").strip()
                        n_text = (next_mo.text or "").strip()
                        
                        if p_text in open_delims and n_text in close_delims:
                            is_matrix = True
                            o_char = delim_map.get(p_text, '[')
                            c_char = delim_map_rev.get(n_text, ']')
                
                if is_matrix:
                    # Create mfenced with the same namespace
                    ns = mtable.nsmap.get(None, "http://www.w3.org/1998/Math/MathML")
                    mfenced = etree.Element(f"{{{ns}}}mfenced", nsmap={None: ns})
                    mfenced.set("open", o_char)
                    mfenced.set("close", c_char)
                    
                    # Replace mo markers and table with mfenced
                    parent.insert(idx, mfenced)
                    mfenced.append(mtable)
                    parent.remove(prev_mo)
                    parent.remove(next_mo)
            
            return etree.tostring(root, encoding='unicode')
            
        except Exception as e:
            return mathml_str

    def add_namespace(self, element, namespace):
        """Adds the namespace to the element and its children"""
        new_elem = etree.Element(
            f'{{{namespace}}}{etree.QName(element).localname}',
            nsmap={'m': namespace}
        )
        new_elem.text = element.text
        new_elem.tail = element.tail
        for key, value in element.attrib.items():
            new_elem.set(key, value)
        for child in element:
            new_child = self.add_namespace(child, namespace)
            new_elem.append(new_child)
        return new_elem

    def process_message(self, doc, message, transform):
        doc.add_paragraph(f"{message['role'].capitalize()}:").runs[0].bold = True
        
        content = message['content']
        lines = content.split('\n')
        i = 0
        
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
                
                def convert_inline_math_header(match):
                    math_content = match.group(1)
                    return self.latex_to_unicode(math_content)
                
                header_text = re.sub(r'\\\((.*?)\\\)', convert_inline_math_header, header_text)
                header_text = re.sub(r'\$(.*?)\$', convert_inline_math_header, header_text)
                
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
                        clean = self.preprocess_latex_math(math_content.strip())
                        
                        # LaTeX -> MathML
                        try:
                            mathml_str = latex2mathml.converter.convert(clean)
                            # Fix for Office
                            mathml_str = self.fix_mathml_for_office(mathml_str)
                        except Exception as e:
                            self.log(f"Display math - LaTeX->MathML failed: {e}")
                            raise
                        
                        # Parse MathML
                        mml_tree = etree.fromstring(mathml_str.encode('utf-8'))
                        
                        # MathML -> OMML transformation
                        omml_result = transform(mml_tree)
                        omml_root = omml_result.getroot()
                        
                        # Add namespace
                        math_ns = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
                        namespaced_omml = self.add_namespace(omml_root, math_ns)
                        omml_str = etree.tostring(namespaced_omml, encoding='unicode')
                        
                        omml_element = parse_xml(omml_str)
                        
                        # Create a proper run for the math element
                        run = p.add_run()
                        run._r.append(omml_element)
                        self.log(f"Display math - Successfully added to document")
                        
                    except Exception as e:
                        self.log(f"Display math error: {type(e).__name__}: {str(e)}")
                        p.add_run(math_content)
                
                i += 1
                continue
            
            # Check if this line contains the start of a multi-line math block
            multiline_math_start = re.search(r'\\begin\{(bmatrix|pmatrix|vmatrix|matrix|array|cases|aligned)\}', line)
            if multiline_math_start:
                # Find the matching \end{...}
                env_name = multiline_math_start.group(1)
                math_lines = [line]
                i += 1
                
                # Keep collecting lines until we find the closing tag
                while i < len(lines):
                    math_lines.append(lines[i])
                    if f'\\end{{{env_name}}}' in lines[i]:
                        break
                    i += 1
                
                complete_latex = '\n'.join(math_lines)
                
                # Check if there's text before the math
                prefix = line[:multiline_math_start.start()]
                
                p = doc.add_paragraph()
                
                # Add prefix text if exists
                if prefix.strip():
                    bold_parts = re.split(r'(\*\*.*?\*\*)', prefix)
                    for bp in bold_parts:
                        if bp.startswith('**') and bp.endswith('**'):
                            p.add_run(bp[2:-2]).bold = True
                        elif bp:
                            p.add_run(bp)
                
                # Process the math block
                if transform:
                    try:
                        # Extract just the LaTeX math (including delimiters)
                        latex_match = re.search(r'(\\begin\{' + env_name + r'\}.*?\\end\{' + env_name + r'\})', complete_latex, flags=re.DOTALL)
                        if latex_match:
                            latex_code = latex_match.group(1)
                            
                            # Check if it's wrapped in $ or \( \)
                            full_match = re.search(r'(\$+|\\\()(.*?\\begin\{' + env_name + r'\}.*?\\end\{' + env_name + r'\}.*?)(\$+|\\\))', complete_latex, flags=re.DOTALL)
                            if full_match:
                                latex_code = full_match.group(2)
                            
                            clean = self.preprocess_latex_math(latex_code.strip())
                            
                            # LaTeX -> MathML
                            try:
                                mathml_str = latex2mathml.converter.convert(clean)
                                mathml_str = self.fix_mathml_for_office(mathml_str)
                            except Exception as e:
                                raise
                            
                            # Parse MathML
                            mml_tree = etree.fromstring(mathml_str.encode('utf-8'))
                            
                            # Transform to OMML
                            omml_result = transform(mml_tree)
                            omml_root = omml_result.getroot()
                            
                            # Add namespace
                            math_ns = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
                            namespaced_omml = self.add_namespace(omml_root, math_ns)
                            omml_str = etree.tostring(namespaced_omml, encoding='unicode')
                            
                            omml_element = parse_xml(omml_str)
                            
                            # Create a proper run for the math element
                            run = p.add_run()
                            run._r.append(omml_element)
                            
                            self.log(f"Multi-line math successfully rendered")
                            
                    except Exception as e:
                        self.log(f"Multi-line math error: {type(e).__name__}: {str(e)}")
                        p.add_run(complete_latex)
                else:
                    p.add_run(complete_latex)
                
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
                
                # Heuristic: Check if text contains strong LaTeX indicators even without delimiters
                if not is_math and transform:
                    # List of LaTeX commands that strongly suggest math context
                    latex_indicators = [
                        '\\text{', '\\times', '\\frac', '\\sum', '\\int', '\\sqrt', 
                        '\\begin{', '\\left', '\\right', '\\mathbb', '\\mathcal',
                        '\\alpha', '\\beta', '\\gamma', '\\sigma', '\\theta', '\\lambda',
                        '\\cdot', '\\geq', '\\leq', '\\neq', '\\approx'
                    ]
                    
                    # Check if any indicator is present
                    if any(indicator in part for indicator in latex_indicators):
                        # Attempt to interpret as math
                        # We use a try-except block specifically for this heuristic
                        # If it fails, we fall back to treating it as text
                        try:
                            test_clean = self.preprocess_latex_math(part.strip())
                            # Try a dry run conversion to see if it's valid LaTeX/MathML
                            latex2mathml.converter.convert(test_clean)
                            
                            # If we get here, it's likely valid math
                            clean = test_clean
                            is_math = True
                            self.log(f"Heuristic math detection found: {part[:50]}...")
                        except:
                            # Not valid math, treat as text
                            is_math = False

                if is_math and transform:
                    try:
                        # Preprocess LaTeX
                        clean = self.preprocess_latex_math(clean.strip())
                        
                        # LaTeX -> MathML
                        try:
                            mathml_str = latex2mathml.converter.convert(clean)
                            # Fix for Office
                            mathml_str = self.fix_mathml_for_office(mathml_str)
                        except Exception as e:
                            # If it was a heuristic match, maybe it wasn't math after all?
                            # But we already did a dry run.
                            raise
                        
                        # Parse MathML
                        try:
                            mml_tree = etree.fromstring(mathml_str.encode('utf-8'))
                        except Exception as e:
                            # self.log(f"Inline math - MathML parsing failed: {e}")
                            raise
                        
                        # MathML -> OMML transformation
                        try:
                            omml_result = transform(mml_tree)
                            omml_root = omml_result.getroot()
                        except Exception as e:
                            # self.log(f"Inline math - MathML->OMML transformation failed: {e}")
                            raise
                        
                        # Add namespace
                        math_ns = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
                        namespaced_omml = self.add_namespace(omml_root, math_ns)
                        omml_str = etree.tostring(namespaced_omml, encoding='unicode')
                        
                        omml_element = parse_xml(omml_str)
                        
                        # Create a proper run for the math element
                        run = p.add_run()
                        run._r.append(omml_element)
                        
                    except Exception as e:
                        # Quietly fall back to text for heuristic matches to avoid log spam
                        # self.log(f"Inline math error: {type(e).__name__}: {str(e)}")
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

    def convert(self, url, out_file):
        try:
            self.log("Starting conversion...")
            # 1. Fetch Data
            conv = self.fetch_chatgpt_data(url)
            if not conv:
                return False, "Could not fetch conversation data"

            # 2. Extract Messages
            msgs = self.extract_messages(conv)
            self.log(f"Found {len(msgs)} messages. Generating Word doc...")
            
            # 3. Initialize Document
            doc = Document()
            doc.add_heading('ChatGPT Extract', 0)
            
            # 4. Load Transformation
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

            # 5. Process Messages
            for m in msgs:
                try:
                    self.process_message(doc, m, transform)
                except Exception as e:
                    self.log(f"Error processing message: {e}")
                    # Continue to next message instead of crashing entirely

            # 6. Save Document
            # Ensure output directory exists
            out_path = Path(out_file)
            out_path.parent.mkdir(parents=True, exist_ok=True)
            
            doc.save(out_file)
            self.log(f"SUCCESS: {out_file} created.")
            return True, f"Document saved to {out_file}"

        except Exception as e:
            self.log(f"CRITICAL ERROR: {e}")
            import traceback
            traceback.print_exc()
            return False, str(e)
