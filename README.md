# ChatGPT to Word Converter (GUI)

Utility that converts a shared ChatGPT conversation link into a Microsoft Word document (.docx).

Included files
- `chat_gpt_to_word_gui_converter.py` — Tkinter GUI wrapper that provides a simple interface to paste a shared ChatGPT link and export a .docx file.
- `chatgpt_converter.py` — Core converter class `ChatGPTConverter` which fetches, parses and renders the conversation into a Word document.

Installation

1. Create and activate a virtual environment (recommended):

Windows (PowerShell):

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
```

2. Install dependencies:

```powershell
pip install -r requirements.txt
```

Usage

- Run the GUI:

```powershell
python chat_gpt_to_word_gui_converter.py
```

- The GUI will prompt for a ChatGPT shared link and an output filename. It will try to install missing packages automatically if needed.

Preparing a GitHub repository

To publish this as a repo on GitHub from this folder:

```powershell
git init
git add .
git commit -m "Initial commit: ChatGPT to Word Converter"
# If you have GitHub CLI installed you can create & push in one step:
gh repo create <repo-name> --public --source=. --remote=origin --push
# Or create a repo on github.com, then:
git remote add origin https://github.com/<username>/<repo-name>.git
git branch -M main
git push -u origin main
```

Notes
- The converter attempts to transform LaTeX/Math fragments into Office math using a system XSLT at `C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL`. If that is not present, math will be inserted as plaintext or using a fallback rendering.
- `tkinter` is used for the GUI and is part of Python on Windows by default.

Files you may edit
- `chatgpt_converter.py` — primary logic for fetching/parsing and document generation.
- `chat_gpt_to_word_gui_converter.py` — GUI and small helper functions (configuration file: `chatgpt_converter_config.json`).

License

Add a license file if you plan to distribute this project publicly.

Enjoy!
