
from lxml import etree
import re
import latex2mathml.converter

def fix_mathml_for_office_xml(mathml_str):
    # Ensure namespaces are handled
    # latex2mathml might or might not include the namespace in the string
    # We'll just parse it as is, but we might need to handle the default namespace
    
    try:
        # Strip outer <math> if needed for parsing, but etree likes the root
        root = etree.fromstring(mathml_str.encode('utf-8'))
    except Exception as e:
        print(f"Parsing error: {e}")
        return mathml_str

    # Delimiter map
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

    # Find all mtable elements
    # Using xpath with wildcard for namespace if present
    namespaces = {'m': 'http://www.w3.org/1998/Math/MathML'}
    mtables = root.xpath('.//*[local-name()="mtable"]')
    
    for mtable in mtables:
        parent = mtable.getparent()
        if parent is None: continue
        
        # Get children list to find indices
        children = list(parent)
        idx = children.index(mtable)
        
        # Check siblings
        prev_mo = children[idx-1] if idx > 0 else None
        next_mo = children[idx+1] if idx < len(children)-1 else None
        
        # Check if they are <mo> and contain delimiters
        is_matrix = False
        o_delim = '['
        c_delim = ']'
        
        if prev_mo is not None and next_mo is not None:
            if prev_mo.tag.endswith('mo') and next_mo.tag.endswith('mo'):
                p_text = prev_mo.text.strip() if prev_mo.text else ""
                n_text = next_mo.text.strip() if next_mo.text else ""
                
                # Check for entities or literal
                if p_text in open_delims and n_text in close_delims:
                    is_matrix = True
                    o_delim = delim_map.get(p_text, '[')
                    c_delim = delim_map_rev.get(n_text, ']')
        
        if is_matrix:
            # Create mfenced
            # We need to preserve the namespace if it exists
            ns = mtable.nsmap.get(None, "http://www.w3.org/1998/Math/MathML")
            mfenced = etree.Element(f"{{{ns}}}mfenced", nsmap={None: ns})
            mfenced.set("open", o_delim)
            mfenced.set("close", c_delim)
            
            # Move mtable into mfenced
            parent.insert(idx, mfenced)
            mfenced.append(mtable)
            
            # Remove the old mo elements
            parent.remove(prev_mo)
            parent.remove(next_mo)
            
    return etree.tostring(root, encoding='unicode')

# Test cases
test_cases = [
    r"v = \begin{bmatrix} 2 \\ 3 \end{bmatrix}",
    r"e_1 = \begin{bmatrix} 1 \\ 0 \end{bmatrix}, e_2 = \begin{bmatrix} 0 \\ 1 \end{bmatrix}",
    r"\begin{pmatrix} a & b \\ c & d \end{pmatrix}"
]

for latex in test_cases:
    print(f"\n--- Testing LaTeX: {latex} ---")
    mathml = latex2mathml.converter.convert(latex)
    fixed = fix_mathml_for_office_xml(mathml)
    if 'mfenced' in fixed:
        print("SUCCESS Fixed MathML snippet:")
        # Print a snippet around mfenced
        match = re.search(r'<[^>]*mfenced.*?>.*?</[^>]*mfenced>', fixed, re.DOTALL)
        if match:
            print(match.group(0))
    else:
        print("FAILED to fix.")
        print(fixed)
