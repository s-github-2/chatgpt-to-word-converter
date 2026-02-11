import json

nb = {
 "cells": [
  {
   "cell_type": "markdown",
   "metadata": {},
   "source": [
    "# ChatGPT to Word Document Converter\n",
    "\n",
    "Preserves math equations as native Word objects using system XSLT.\n",
    "\n",
    "## 1. Install Dependencies"
   ]
  },
  {
   "cell_type": "code",
   "execution_count": None,
   "metadata": {},
   "outputs": [],
   "source": [
    "import sys, subprocess, importlib.util\n",
    "packages = ['requests', 'beautifulsoup4', 'python-docx', 'latex2mathml', 'lxml']\n",
    "missing = [p for p in packages if importlib.util.find_spec('bs4' if p == 'beautifulsoup4' else ('docx' if p == 'python-docx' else p)) is None]\n",
    "if missing:\n",
    "    print(f'Installing missing: {missing}')\n",
    "    subprocess.check_call([sys.executable, '-m', 'pip', 'install', *missing])\n",
    "else: print('All packages present.')"
   ]
  },
  {
   "cell_type": "markdown",
   "metadata": {},
   "source": [
    "## 2. Implementation Core"
   ]
  },
  {
   "cell_type": "code",
   "execution_count": None,
   "metadata": {},
   "outputs": [],
   "source": [
    "import requests, json, re, os\n",
    "from bs4 import BeautifulSoup\n",
    "from docx import Document\n",
    "from docx.oxml import parse_xml\n",
    "from lxml import etree\n",
    "import latex2mathml.converter\n",
    "\n",
    "XSLT_PATH = r\"C:\\Program Files\\Microsoft Office\\root\\Office16\\MML2OMML.XSL\"\n",
    "print(f\"System: Robust Parser Loaded (XSLT: {'Found' if os.path.exists(XSLT_PATH) else 'NOT FOUND'}) \")\n",
    "\n",
    "def rebuild(obj, data, memo=None):\n",
    "    if memo is None: memo = {}\n",
    "    obj_id = id(obj)\n",
    "    if obj_id in memo: return memo[obj_id]\n",
    "    if isinstance(obj, dict):\n",
    "        res = {}; memo[obj_id] = res\n",
    "        for k, v in obj.items():\n",
    "            if isinstance(k, str) and k.startswith('_'):\n",
    "                try:\n",
    "                    k_idx = int(k[1:]); k_name = data[k_idx]\n",
    "                    val = data[v] if isinstance(v, int) and 0 <= v < len(data) else v\n",
    "                    res[k_name] = rebuild(val, data, memo)\n",
    "                except: res[k] = v\n",
    "            else:\n",
    "                val = data[v] if isinstance(v, int) and 0 <= v < len(data) else v\n",
    "                res[k] = rebuild(val, data, memo)\n",
    "        return res\n",
    "    if isinstance(obj, list):\n",
    "        res = []; memo[obj_id] = res\n",
    "        for i in obj:\n",
    "            val = data[i] if isinstance(i, int) and 0 <= i < len(data) else i\n",
    "            res.append(rebuild(val, data, memo))\n",
    "        return res\n",
    "    return obj\n",
    "\n",
    "def get_chat_data(url):\n",
    "    headers = {'User-Agent': 'Mozilla/5.0'}\n",
    "    html = requests.get(url, headers=headers).text\n",
    "    soup = BeautifulSoup(html, 'html.parser')\n",
    "    conv = None\n",
    "    for s in soup.find_all('script'):\n",
    "        content = s.string or s.text\n",
    "        if not content or 'sharedConversation' not in content: continue\n",
    "        matches = re.findall(r'enqueue\\(\"((?:[^\"\\\\\\\\\\\\\\\\]|\\\\\\\\\\\\\\\\.)*)\"\\)', content)\n",
    "        for m in matches:\n",
    "            try:\n",
    "                data = json.loads(json.loads(f'\"{m}\"'))\n",
    "                for item in data:\n",
    "                    if isinstance(item, dict):\n",
    "                        r = rebuild(item, data)\n",
    "                        if isinstance(r, dict) and ('sharedConversation' in r or 'mapping' in r):\n",
    "                            conv = r.get('sharedConversation') or r; break\n",
    "                if conv: break\n",
    "            except: continue\n",
    "        if conv: break\n",
    "    if not conv: raise ValueError(\"Could not find conversation data.\")\n",
    "    mapping = conv.get('mapping', {})\n",
    "    msgs, curr = [], conv.get('current_node') or list(mapping.keys())[-1]\n",
    "    while curr:\n",
    "        node = mapping.get(curr); m = node.get('message')\n",
    "        if m and m.get('author', {}).get('role') in ['user', 'assistant']:\n",
    "            msgs.insert(0, {'role': m['author']['role'], 'content': ''.join([str(p) for p in m.get('content', {}).get('parts', [])])})\n",
    "        curr = node.get('parent')\n",
    "    return msgs\n",
    "\n",
    "def create_docx(msgs, out):\n",
    "    doc = Document(); doc.add_heading('ChatGPT Extract', 0)\n",
    "    transform = etree.XSLT(etree.parse(XSLT_PATH)) if os.path.exists(XSLT_PATH) else None\n",
    "    for m in msgs:\n",
    "        doc.add_paragraph(f\"{m['role'].capitalize()}:\").runs[0].bold = True\n",
    "        p = doc.add_paragraph()\n",
    "        parts = re.split(r'(\\\\$\\\\$.*?\\\\$\\\\$|\\\\$.*?\\\\$|\\\\\\\\\\\\[.*?\\\\\\\\\\\\]|\\\\\\\\\\\\(.*?\\\\\\\\\\\\))', m['content'], flags=re.DOTALL)\n",
    "        for part in parts:\n",
    "            if not part: continue\n",
    "            if part.startswith(('$', '\\\\')) and transform:\n",
    "                clean = part\n",
    "                for d in ['$$', '$', r'\\\\\\\\[', r'\\\\\\\\\\\\\\\\', r'\\\\\\\\\\\\(', r'\\\\\\\\\\\\)']:\n",
    "                    clean = clean.replace(d, '')\n",
    "                try:\n",
    "                    mathml = latex2mathml.converter.convert(clean.strip())\n",
    "                    math_node = etree.fromstring(mathml, etree.HTMLParser()).xpath('//math')[0]\n",
    "                    omml_str = etree.tostring(transform(math_node), encoding='unicode')\n",
    "                    p._p.append(parse_xml(omml_str))\n",
    "                except: p.add_run(part)\n",
    "            else: p.add_run(part)\n",
    "    doc.save(out)"
   ]
  },
  {
   "cell_type": "markdown",
   "metadata": {},
   "source": [
    "## 3. Run Conversion"
   ]
  },
  {
   "cell_type": "code",
   "execution_count": None,
   "metadata": {},
   "outputs": [],
   "source": [
    "LINK = \"https://chatgpt.com/share/698baa03-20fc-800f-aef9-59b75f91a652\"\n",
    "try:\n",
    "    msgs = get_chat_data(LINK)\n",
    "    create_docx(msgs, \"chatgpt_export.docx\")\n",
    "    print(f\"SUCCESS! Saved to chatgpt_export.docx\")\n",
    "except Exception as e:\n",
    "    print(f\"ERROR: {e}\")"
   ]
  }
 ],
 "metadata": {
  "kernelspec": { "display_name": "Python 3", "name": "python3" },
  "language_info": { "name": "python", "version": "3.12.0" }
 },
 "nbformat": 4, "nbformat_minor": 5
}

with open('chatgpt_to_word.ipynb', 'w', encoding='utf-8') as f:
    json.dump(nb, f, indent=1)
