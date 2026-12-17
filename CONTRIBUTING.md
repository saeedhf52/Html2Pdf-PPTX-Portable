# Contributing

Contributions, bug reports, and feature ideas are welcome!

## Local Development Setup

```powershell
git clone https://github.com/saeedhf52/Html2Pdf-PPTX-Portable.git
cd Html2Pdf-PPTX-Portable
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python src\html2pdf_pptx\app.py
```

## Running Tests

```powershell
python -m unittest discover -s tests -v
```

## Building the Standalone `.exe`

```powershell
pip install pyinstaller
.\build.ps1
```

## Pull Request Guidelines
- Keep external runtime dependencies minimal (`pypdf` and `websockets` only for runtime; zero Pillow/Playwright/lxml bloat).
- Test both **RTL (Persian/Arabic)** and **LTR** HTML decks when touching `cdp_engine.py` or `pptx_builder.py`.
- Run `python -m unittest discover -s tests -v` before opening a PR.
