
import re

def fix_mathml_for_office(mathml_str):
    # Map of hex entities or literal characters for replacement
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
        open_delim_raw = match.group(1).strip()
        table_content = match.group(2)
        close_delim_raw = match.group(3).strip()
        
        # Extract delimiter character from entity or literal
        def get_delim(raw, default):
            if not raw: return default
            # Check if it's a hex entity in the match itself
            for entity, char in delims.items():
                if entity in raw: return char
            # Otherwise return the first non-space character
            clean = re.sub(r'<[^>]+>', '', raw).strip()
            return clean[0] if clean else default

        open_delim = get_delim(open_delim_raw, '[')
        close_delim = get_delim(close_delim_raw, ']')
        
        return f'<mfenced open="{open_delim}" close="{close_delim}"><mtable>{table_content}</mtable></mfenced>'

    pattern = r'<mrow>(?:\s*<mrow>)?\s*<mo[^>]*>(.*?)</mo>\s*<mtable>(.*?)</mtable>\s*<mo[^>]*>(.*?)</mo>\s*(?:</mrow>)?\s*</mrow>'
    
    new_mathml = re.sub(pattern, replace_with_mfenced, mathml_str, flags=re.DOTALL)
    return new_mathml

# Approach 8 MathML (truncated for test)
target_mml = '<math xmlns="http://www.w3.org/1998/Math/MathML" display="inline"><mrow><mrow><mo stretchy="true" fence="true" form="prefix">[</mo><mtable><mtr>CONTENT</mtr></mtable><mo stretchy="true" fence="true" form="postfix">]</mo></mrow></mrow></math>'

result = fix_mathml_for_office(target_mml)
print("--- Result of Refined Fix ---")
print(result)
if '<mfenced open="[" close="]">' in result:
    print("\nSUCCESS: mfenced created correctly for nested mrow and mo attributes!")
else:
    print("\nFAILED: mfenced not found.")
