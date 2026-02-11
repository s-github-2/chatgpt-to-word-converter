
import re
import latex2mathml.converter

def fix_mathml_for_office(mathml_str):
    """Current implementation for reference"""
    delims = {
        '&#x0005B;': '[', '&#x0005D;': ']', 
        '&#x00028;': '(', '&#x00029;': ')',
        '&#x0007B;': '{', '&#x0007D;': '}',
        '&#x0007C;': '|',
        '[': '[', ']': ']',
        '(': '(', ')': ')',
        '{': '{', '}': '}',
        '|': '|'
    }
    def replace_with_mfenced(match):
        open_raw = match.group(1).strip()
        table = match.group(2)
        close_raw = match.group(3).strip()
        def get_delim(raw, default):
            for e, c in delims.items():
                if e in raw: return c
            clean = re.sub(r'<[^>]+>', '', raw).strip()
            return clean[0] if clean else default
        return f'<mfenced open="{get_delim(open_raw, "[")}" close="{get_delim(close_raw, "]")}"><mtable>{table}</mtable></mfenced>'
    
    # Current regex
    pattern = r'<mrow>(?:\s*<mrow>)?\s*<mo[^>]*>(.*?)</mo>\s*<mtable>(.*?)</mtable>\s*<mo[^>]*>(.*?)</mo>\s*(?:</mrow>)?\s*</mrow>'
    return re.sub(pattern, replace_with_mfenced, mathml_str, flags=re.DOTALL)

# Test with prefix
latex_code = r"v = \begin{bmatrix} 2 \\ 3 \end{bmatrix}"
mathml = latex2mathml.converter.convert(latex_code)
print("--- Original MathML ---")
print(mathml)

result = fix_mathml_for_office(mathml)
print("\n--- After Fix ---")
print(result)

if '<mfenced' in result:
    print("\nSUCCESS: Matrix detected and fixed.")
else:
    print("\nFAILED: Matrix NOT detected (likely due to 'v=' prefix).")
