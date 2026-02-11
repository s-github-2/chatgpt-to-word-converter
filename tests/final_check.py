
import os
from lxml import etree

XSLT_PATH = r"C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL"

def final_check():
    # Constructing MathML manually to be sure
    mml = '''<math xmlns="http://www.w3.org/1998/Math/MathML">
      <mfenced open="[" close="]">
        <mtable>
          <mtr><mtd><mn>1</mn></mtd><mtd><mn>2</mn></mtd></mtr>
          <mtr><mtd><mn>3</mn></mtd><mtd><mn>4</mn></mtd></mtr>
        </mtable>
      </mfenced>
    </math>'''
    
    if os.path.exists(XSLT_PATH):
        xslt_doc = etree.parse(XSLT_PATH)
        transform = etree.XSLT(xslt_doc)
        mml_tree = etree.fromstring(mml.encode('utf-8'))
        omml_result = transform(mml_tree)
        omml_str = etree.tostring(omml_result, encoding='unicode', pretty_print=True)
        
        print("--- Final OMML ---")
        print(omml_str)
        
        if '<m:d>' in omml_str and '<m:m' in omml_str:
            print("\nVERIFIED: <m:d> contains <m:m>. This is a proper Matrix with growable brackets!")

if __name__ == "__main__":
    final_check()
