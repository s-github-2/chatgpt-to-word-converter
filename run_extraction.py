import requests, json, re, os, sys, subprocess
from bs4 import BeautifulSoup
from docx import Document
from docx.oxml import parse_xml
from lxml import etree
import latex2mathml.converter

REQUIRED_PACKAGES = ["requests", "beautifulsoup4", "python-docx", "latex2mathml", "lxml"]

def check_and_install_packages():
    import importlib.util
    missing = []
    for pkg in REQUIRED_PACKAGES:
        check_name = "bs4" if pkg == "beautifulsoup4" else ("docx" if pkg == "python-docx" else pkg)
        if importlib.util.find_spec(check_name) is None:
            missing.append(pkg)
    if missing:
        print(f"Installing missing packages: {', '.join(missing)}")
        try:
            subprocess.check_call([sys.executable, "-m", "pip", "install"] + missing)
        except Exception as e:
            print(f"Failed to install packages: {e}")

check_and_install_packages()

# Official Microsoft XSLT for MathML to OMML
XSLT_PATH = r"C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL"

def rebuild(obj, data, memo=None):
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
                    res[k_name] = rebuild(val, data, memo)
                except: res[k] = v
            else:
                val = data[v] if isinstance(v, int) and 0 <= v < len(data) else v
                res[k] = rebuild(val, data, memo)
        return res
    if isinstance(obj, list):
        res = []; memo[obj_id] = res
        for i in obj:
            val = data[i] if isinstance(i, int) and 0 <= i < len(data) else i
            res.append(rebuild(val, data, memo))
        return res
    return obj

def run_conversion(url, out_file):
    print(f"Fetching: {url}")
    headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'}
    try:
        html = requests.get(url, headers=headers).text
    except Exception as e:
        print(f"Fetch Error: {e}")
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
                        r = rebuild(item, data)
                        if isinstance(r, dict) and ('sharedConversation' in r or 'mapping' in r):
                            conv = r.get('sharedConversation') or r
                            break
                if conv: break
            except Exception as e:
                continue
        if conv: break
    
    if not conv:
        print("Error: Could not find conversation data.")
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

    print(f"Found {len(msgs)} messages. Generating Word doc...")
    doc = Document()
    doc.add_heading('ChatGPT Extract', 0)
    
    # Load transformation
    if not os.path.exists(XSLT_PATH):
        print(f"WARNING: XSLT not found at {XSLT_PATH}. Math will be plain text.")
        transform = None
    else:
        try:
            xslt_tree = etree.parse(XSLT_PATH)
            transform = etree.XSLT(xslt_tree)
        except Exception as e:
            print(f"XSLT Load Error: {e}")
            transform = None

    for m in msgs:
        doc.add_paragraph(f"{m['role'].capitalize()}:").runs[0].bold = True
        p = doc.add_paragraph()
        parts = re.split(r'(\$\$.*?\$\$|\$.*?\$|\\\[.*?\\\]|\\\(.*?\\\))', m['content'], flags=re.DOTALL)
        
        for part in parts:
            if not part: continue
            if part.startswith(('$', '\\')) and transform:
                clean = part
                for d in ['$$', '$', '\\\\[', '\\\\]', '\\(', '\\)']:
                    clean = clean.replace(d, '')
                try:
                    # LaTeX -> MathML
                    mathml_str = latex2mathml.converter.convert(clean.strip())
                    # Use HTML parser for MathML to handle entities correctly
                    parser = etree.HTMLParser()
                    mml_tree = etree.fromstring(mathml_str, parser)
                    # The transform expects the math element
                    math_node = mml_tree.xpath('//math')[0]
                    # MathML -> OMML
                    omml_tree = transform(math_node)
                    # Convert to string and wrap in oMathPara if needed
                    # Actually MML2OMML outputs oMath directly or wrapped.
                    omml_str = etree.tostring(omml_tree, encoding='unicode')
                    p._p.append(parse_xml(omml_str))
                except Exception as e:
                    print(f"Math Error: {e}")
                    p.add_run(part)
            else:
                p.add_run(part)
    
    doc.save(out_file)
    print(f"SUCCESS: {out_file} created.")

if __name__ == "__main__":
    LINK = "https://chatgpt.com/share/698baa03-20fc-800f-aef9-59b75f91a652"
    run_conversion(LINK, "chatgpt_export.docx")
