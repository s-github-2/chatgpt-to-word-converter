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
from docx.enum.text import WD_LINE_SPACING, WD_ALIGN_PARAGRAPH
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

    def append_math_run(self, paragraph, latex_source, transform, context="Math"):
        """Append a LaTeX expression as OMML into an existing paragraph."""
        if not transform:
            return False

        try:
            clean = self.preprocess_latex_math(latex_source.strip())

            mathml_str = latex2mathml.converter.convert(clean)
            mathml_str = self.fix_mathml_for_office(mathml_str)

            mml_tree = etree.fromstring(mathml_str.encode('utf-8'))
            omml_result = transform(mml_tree)
            omml_root = omml_result.getroot()

            math_ns = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
            namespaced_omml = self.add_namespace(omml_root, math_ns)
            omml_str = etree.tostring(namespaced_omml, encoding='unicode')

            omml_element = parse_xml(omml_str)
            run = paragraph.add_run()
            run._r.append(omml_element)
            return True
        except Exception as e:
            self.log(f"{context} error: {type(e).__name__}: {str(e)}")
            return False

    def normalize_message_math_delimiters(self, content):
        """Normalize malformed/mismatched math delimiters produced in model output."""
        normalized = content.replace('\r\n', '\n')

        # Common malformed block: starts with \( and ends with \]
        normalized = re.sub(r'\\\(([\s\S]*?)\\\]', r'\\[\1\\]', normalized)

        # Less common inverse mismatch: starts with \[ and ends with \)
        normalized = re.sub(r'\\\[([\s\S]*?)\\\)', r'\\[\1\\]', normalized)

        # If \( ... \) spans multiple lines, treat it as display math for line-wise parsing
        def multiline_inline_to_display(match):
            inner = match.group(1)
            if '\n' in inner:
                return f"\\[{inner}\\]"
            return match.group(0)

        normalized = re.sub(r'\\\(([\s\S]*?)\\\)', multiline_inline_to_display, normalized)
        return normalized

    def process_text_runs(self, paragraph, text, transform):
        """
        Processes text, handling inline math (delimiters an heuristics) and markdown bold.
        Appends runs to the provided paragraph.
        """
        parts = re.split(r'(\$\$.*?\$\$|\$.*?\$|\\\[.*?\\\]|\\\(.*?\\\))', text, flags=re.DOTALL)
        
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
            elif part.startswith('\\[') and part.endswith('\\]'):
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
                    self.log(f"Inline math - Processing: {clean[:80]}")
                    if not self.append_math_run(paragraph, clean, transform, context="Inline math"):
                        paragraph.add_run(clean)
                except Exception as e:
                    # Quietly fall back to text for heuristic matches to avoid log spam
                    # self.log(f"Inline math error: {type(e).__name__}: {str(e)}")
                    paragraph.add_run(clean)
            else:
                # Regular text - process markdown formatting
                bold_parts = re.split(r'(\*\*.*?\*\*)', part)
                for bp in bold_parts:
                    if bp.startswith('**') and bp.endswith('**'):
                        paragraph.add_run(bp[2:-2]).bold = True
                    elif bp:
                        paragraph.add_run(bp)

    def is_markdown_table_separator(self, line):
        """Return True if line is a markdown table separator like |---|:---:|---:|."""
        if '|' not in line:
            return False
        parts = self.split_markdown_table_row(line)
        if len(parts) < 2:
            return False
        for part in parts:
            token = part.strip()
            if not re.match(r'^:?-{3,}:?$', token):
                return False
        return True

    def split_markdown_table_row(self, line):
        """Split a markdown table row into stripped cells, respecting escaped pipes and inline code."""
        row = line.rstrip('\n').strip()
        if row.startswith('|'):
            row = row[1:]
        if row.endswith('|'):
            row = row[:-1]

        cells = []
        current = []
        in_code = False
        i = 0
        while i < len(row):
            ch = row[i]

            if ch == '`':
                in_code = not in_code
                current.append(ch)
                i += 1
                continue

            if ch == '\\' and i + 1 < len(row):
                nxt = row[i + 1]
                if nxt == '|':
                    current.append('|')
                    i += 2
                    continue
                current.append(ch)
                current.append(nxt)
                i += 2
                continue

            if ch == '|' and not in_code:
                cells.append(''.join(current).strip())
                current = []
                i += 1
                continue

            current.append(ch)
            i += 1

        cells.append(''.join(current).strip())
        return cells

    def parse_markdown_table_alignments(self, separator_line, col_count):
        """Parse markdown alignment row and return per-column paragraph alignments."""
        tokens = self.split_markdown_table_row(separator_line)
        alignments = []
        for idx in range(col_count):
            token = tokens[idx].strip() if idx < len(tokens) else '---'
            if re.match(r'^:-{3,}:$', token):
                alignments.append(WD_ALIGN_PARAGRAPH.CENTER)
            elif re.match(r'^:-{3,}$', token):
                alignments.append(WD_ALIGN_PARAGRAPH.LEFT)
            elif re.match(r'^-{3,}:$', token):
                alignments.append(WD_ALIGN_PARAGRAPH.RIGHT)
            else:
                alignments.append(None)
        return alignments

    def render_markdown_table(self, doc, rows, transform, alignments=None):
        """Render markdown table rows into a real Word table."""
        if not rows:
            return

        col_count = max(len(r) for r in rows)
        table = doc.add_table(rows=len(rows), cols=col_count)
        table.style = 'Table Grid'

        for r_idx, row in enumerate(rows):
            for c_idx in range(col_count):
                value = row[c_idx] if c_idx < len(row) else ''
                paragraph = table.cell(r_idx, c_idx).paragraphs[0]
                paragraph.text = ''
                self.process_text_runs(paragraph, value, transform)
                if alignments and c_idx < len(alignments) and alignments[c_idx] is not None:
                    paragraph.alignment = alignments[c_idx]
                if r_idx == 0:
                    for run in paragraph.runs:
                        run.bold = True

    def process_message(self, doc, message, transform):
        doc.add_paragraph(f"{message['role'].capitalize()}:").runs[0].bold = True
        
        content = self.normalize_message_math_delimiters(message['content'])
        lines = content.split('\n')
        i = 0
        
        while i < len(lines):
            line = lines[i]
            
            if not line.strip():
                i += 1
                continue

            # Check if this is a markdown table block
            if i + 1 < len(lines) and '|' in line and self.is_markdown_table_separator(lines[i + 1]):
                table_rows = [self.split_markdown_table_row(line)]
                alignments = self.parse_markdown_table_alignments(lines[i + 1], len(table_rows[0]))
                i += 2  # skip header and separator

                while i < len(lines):
                    row_line = lines[i]
                    if not row_line.strip() or '|' not in row_line:
                        break
                    if self.is_markdown_table_separator(row_line):
                        i += 1
                        continue

                    parsed = self.split_markdown_table_row(row_line)
                    if len(parsed) < 2:
                        break
                    table_rows.append(parsed)
                    i += 1

                if len(table_rows) >= 2:
                    col_count = max(len(r) for r in table_rows)
                    for r in table_rows:
                        if len(r) < col_count:
                            r.extend([''] * (col_count - len(r)))
                    if len(alignments) < col_count:
                        alignments.extend([None] * (col_count - len(alignments)))
                    self.render_markdown_table(doc, table_rows, transform, alignments=alignments)
                    continue
            
            # Check if line is a header
            # Check if line is a header
            header_match = re.match(r'^(#{1,6})\s+(.+)$', line)
            if header_match:
                level = len(header_match.group(1))
                header_text = header_match.group(2)
                
                # Create empty heading and process content specifically
                h = doc.add_heading('', level=min(level, 3))
                self.process_text_runs(h, header_text, transform)
                
                i += 1
                continue
            
            # Check if this line starts or contains a display math block \[ ... \]
            display_start = line.find('\\[')
            if display_start != -1:
                prefix = line[:display_start]
                remainder = line[display_start + 2:]

                math_lines = []
                suffix = ''
                end_index = i
                found_end = False

                if '\\]' in remainder:
                    before_end, suffix = remainder.split('\\]', 1)
                    math_lines.append(before_end)
                    found_end = True
                else:
                    math_lines.append(remainder)
                    j = i + 1
                    while j < len(lines):
                        cur = lines[j]
                        if '\\]' in cur:
                            before_end, suffix = cur.split('\\]', 1)
                            math_lines.append(before_end)
                            found_end = True
                            end_index = j
                            break
                        math_lines.append(cur)
                        j += 1

                if found_end:
                    p = doc.add_paragraph()

                    if prefix:
                        self.process_text_runs(p, prefix, transform)

                    math_content = '\n'.join(math_lines).strip()
                    if math_content:
                        if self.append_math_run(p, math_content, transform, context="Display math"):
                            self.log("Display math - Successfully added to document")
                        else:
                            p.add_run(math_content)

                    if suffix:
                        self.process_text_runs(p, suffix, transform)

                    i = end_index + 1
                    continue
            
            # Check if this line contains the start of a multi-line math block
            multiline_math_start = re.search(r'\\begin\{(bmatrix|pmatrix|vmatrix|matrix|array|cases|aligned)\}', line)
            if multiline_math_start:
                # Find the matching \end{...}
                env_name = multiline_math_start.group(1)
                math_lines = [line]

                # If closing tag is not on the same line, collect following lines
                if f'\\end{{{env_name}}}' not in line:
                    i += 1
                    while i < len(lines):
                        math_lines.append(lines[i])
                        if f'\\end{{{env_name}}}' in lines[i]:
                            break
                        i += 1
                
                complete_latex = '\n'.join(math_lines)
                
                # Check if there's text before the math
                prefix = line[:multiline_math_start.start()]
                prefix = re.sub(r'\\\(\s*\\displaystyle\s*', '', prefix)
                prefix = prefix.replace('\\(', '').replace('\\)', '').replace('\\[', '').replace('\\]', '')
                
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
            self.process_text_runs(p, line, transform)
            
            i += 1

    def apply_compact_spacing(self, doc):
        """Apply compact paragraph spacing across common styles."""
        style_names = ['Normal', 'List Paragraph']
        for style_name in style_names:
            try:
                pf = doc.styles[style_name].paragraph_format
                pf.space_before = 0
                pf.space_after = 0
                pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
            except Exception:
                continue

    def convert(self, url, out_file, compact_mode=True):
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
            if compact_mode:
                self.apply_compact_spacing(doc)
            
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
