"""
Matrix Rendering Test Program
Tests different approaches to render column vectors in Word
"""

import os
from docx import Document
from lxml import etree
import latex2mathml.converter
from docx.oxml import parse_xml

# Path to Microsoft's XSLT
XSLT_PATH = r"C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL"

def add_namespace(element, namespace):
    """Add namespace to XML elements recursively"""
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

def preprocess_latex_math(latex_str):
    """Preprocess LaTeX to fix common issues before conversion to MathML"""
    import re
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

def fix_mathml_for_office(mathml_str):
    """
    Transforms MathML using lxml to wrap matrices/tables in mfenced.
    This is much more robust than regex for complex expressions.
    """
    from lxml import etree
    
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
        # Fallback to original string if XML parsing fails
        import traceback
        print(f"  Warning: MathML XML fix failed: {e}")
        return mathml_str

def test_matrix_approach(doc, approach_name, latex_code, description):
    """Test a specific matrix rendering approach"""
    print(f"\nTesting: {approach_name}")
    print(f"LaTeX: {latex_code}")
    print(f"Description: {description}")
    
    # Add section header
    doc.add_heading(f"Approach {approach_name}", level=2)
    doc.add_paragraph(f"Description: {description}")
    doc.add_paragraph(f"LaTeX code: {latex_code}")
    doc.add_paragraph("Result:")
    
    p = doc.add_paragraph()
    
    try:
        # Check if XSLT exists
        if not os.path.exists(XSLT_PATH):
            p.add_run(f"XSLT not found. Plain text: {latex_code}")
            print("  Result: XSLT not found - added as plain text")
            return False
        
        # Preprocess LaTeX
        clean = preprocess_latex_math(latex_code.strip())
        print(f"  Preprocessed: {clean}")
        
        # Load XSLT
        xslt_doc = etree.parse(XSLT_PATH)
        transform = etree.XSLT(xslt_doc)
        
        # Convert LaTeX to MathML
        print(f"  Converting LaTeX to MathML...")
        try:
            mathml_str = latex2mathml.converter.convert(clean)
            # Fix for Office
            mathml_str = fix_mathml_for_office(mathml_str)
        except Exception as math_e:
            print(f"  FAILED MathML conversion: {math_e}")
            raise
            
        print(f"  MathML (first 100 chars): {mathml_str[:100]}...")
        
        # Parse MathML
        try:
            mml_tree = etree.fromstring(mathml_str.encode('utf-8'))
        except Exception as xml_e:
            print(f"  FAILED XML parsing: {xml_e}")
            raise
        
        # Transform to OMML
        print(f"  Transforming MathML to OMML...")
        try:
            omml_result = transform(mml_tree)
            omml_root = omml_result.getroot()
        except Exception as trans_e:
            print(f"  FAILED Transformation: {trans_e}")
            raise
        
        # Add namespace
        math_ns = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
        namespaced_omml = add_namespace(omml_root, math_ns)
        omml_str = etree.tostring(namespaced_omml, encoding='unicode')
        
        # Parse and add to document
        omml_element = parse_xml(omml_str)
        run = p.add_run()
        run._r.append(omml_element)
        
        print("  Result: SUCCESS")
        return True
        
    except Exception as e:
        import traceback
        error_msg = f"Error: {type(e).__name__}: {str(e)}"
        print(f"  Result: FAILED - {error_msg}")
        print(f"  Traceback: {traceback.format_exc()}")
        p.add_run(f"FAIL: {error_msg}")
        return False

def main():
    print("="*70)
    print("Matrix Rendering Test Program")
    print("="*70)
    
    doc = Document()
    doc.add_heading('Matrix Rendering Test Results', level=1)
    doc.add_paragraph("Testing different approaches to render column vectors in Word")
    
    # Test cases - different matrix LaTeX formats
    test_cases = [
        ("1", r"v = \begin{bmatrix}2\\3\end{bmatrix}", 
         "Standard bmatrix with double backslash"),
        
        ("2", r"v = \begin{bmatrix}2 \\ 3\end{bmatrix}", 
         "Bmatrix with spaces around double backslash"),
        
        ("3", r"v = \begin{bmatrix} 2 \\ 3 \end{bmatrix}", 
         "Bmatrix with extra spaces everywhere"),
        
        ("4", r"v = \left[\begin{matrix}2\\3\end{matrix}\right]", 
         "Matrix environment with brackets"),
        
        ("5", r"v = \left[\begin{array}{c}2\\3\end{array}\right]", 
         "Array environment (centered column)"),
        
        ("6", r"v = \begin{pmatrix}2\\3\end{pmatrix}", 
         "Pmatrix (parentheses matrix)"),
        
        ("7", r"\begin{bmatrix}2\\3\end{bmatrix}", 
         "Just the matrix without equation"),
        
        ("8", r"\left[\begin{array}{c} 2 \\ 3 \end{array}\right]", 
         "Array with explicit brackets and spaces"),
        
        ("9", r"\begin{bmatrix}1\\0\end{bmatrix}", 
         "Different numbers (1,0)"),
        
        ("10", r"e_1 = \begin{bmatrix}1\\0\end{bmatrix}", 
         "With subscript label"),
        
        ("11", r"\begin{bmatrix}2\cr3\end{bmatrix}", 
         "Using \\cr instead of \\\\"),
        
        ("12", r"\left[\begin{smallmatrix}2\\3\end{smallmatrix}\right]", 
         "Smallmatrix environment"),
        
        ("13", "v = \\begin{bmatrix}\n2 \\\\\n3\n\\end{bmatrix}", 
         "Multi-line bmatrix (with actual newlines)"),
        
        ("14", "A = \\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}", 
         "2x2 Matrix with pmatrix"),
        
        ("15", "x = \\begin{cases} a & x > 0 \\\\ b & x \\leq 0 \\end{cases}", 
         "Cases environment"),
    ]
    
    successful = []
    failed = []
    
    for approach_name, latex_code, description in test_cases:
        success = test_matrix_approach(doc, approach_name, latex_code, description)
        if success:
            successful.append(approach_name)
        else:
            failed.append(approach_name)
        
        # Add spacing between tests
        doc.add_paragraph()
    
    # Summary
    doc.add_page_break()
    doc.add_heading('Summary', level=1)
    doc.add_paragraph(f"Total tests: {len(test_cases)}")
    doc.add_paragraph(f"Successful: {len(successful)} - Approaches: {', '.join(successful)}")
    doc.add_paragraph(f"Failed: {len(failed)} - Approaches: {', '.join(failed)}")
    
    # Save document
    output_file = "matrix_test_results_v3.docx"
    doc.save(output_file)
    
    print("\n" + "="*70)
    print("SUMMARY")
    print("="*70)
    print(f"Total tests: {len(test_cases)}")
    print(f"Successful: {len(successful)} - Approaches: {', '.join(successful)}")
    print(f"Failed: {len(failed)} - Approaches: {', '.join(failed)}")
    print(f"\nDocument saved to: {output_file}")
    print("="*70)

if __name__ == "__main__":
    main()