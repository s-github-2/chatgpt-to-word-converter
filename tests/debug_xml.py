
import os, re
from lxml import etree
import latex2mathml.converter

XSLT_PATH = r"C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL"

def debug_matrix():
    latex_code = r"\begin{bmatrix}1&2\\3&4\end{bmatrix}"
    print(f"Base LaTeX: {latex_code}")
    
    # Base MathML
    base_mathml = latex2mathml.converter.convert(latex_code)
    
    # Variations to test
    variations = [
        ("Clean mfenced + mtable", '<math xmlns="http://www.w3.org/1998/Math/MathML"><mfenced open="[" close="]"><mtable><mtr><mtd><mn>2</mn></mtd></mtr><mtr><mtd><mn>3</mn></mtd></mtr></mtable></mfenced></math>'),
        ("Original 1x2", base_mathml)
    ]
    
    if os.path.exists(XSLT_PATH):
        xslt_doc = etree.parse(XSLT_PATH)
        transform = etree.XSLT(xslt_doc)
        
        for name, mml in variations:
            print(f"\n--- Testing Variation: {name} ---")
            try:
                # Ensure it has exactly one <math> tag
                if mml.count("<math") > 1:
                    # Strip outer if nested
                    mml = re.sub(r'^.*?<math', '<math', mml)
                    mml = re.sub(r'</math>.*$', '</math>', mml)
                
                mml_tree = etree.fromstring(mml.encode('utf-8'))
                omml_result = transform(mml_tree)
                omml_str = etree.tostring(omml_result, encoding='unicode', pretty_print=True)
                
                # Also check for brackets
                if '<m:d>' in omml_str:
                    print("SUCCESS: Detected m:d (Brackets found)!")
                else:
                    print("FAILED: No m:d (Brackets are plain text or missing)")
                
                # Check for matrix inside
                if '<m:m ' in omml_str or '<m:m>' in omml_str:
                    print("SUCCESS: Detected m:m inside!")
                
                # Print the OMML for inspection
                print("\n--- OMML Fragment ---")
                print(omml_str)
            except Exception as e:
                print(f"Error: {e}")
    else:
        print("\nXSLT not found!")

if __name__ == "__main__":
    debug_matrix()
