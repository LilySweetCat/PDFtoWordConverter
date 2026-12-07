# Local PDF-to-Word Converter

An application for Windows. Documents are processed directly on your computer; the program does not upload any PDF or Word files to the internet. No internet connection, Microsoft Word installation, or user account is required for conversion.

## Running from Source

Requires Python.
An internet connection is needed only once to install dependencies; all subsequent operations are performed locally.

```powershell
python -m venv .venv
.venv\Scripts\python -m pip install -r requirements.txt
.venv\Scripts\python converter.py
```

## Testing and Building an Executable (EXE)

```powershell
.venv\Scripts\python test_conversion.py
.venv\Scripts\python -m pip install pyinstaller
.venv\Scripts\python -m PyInstaller --noconfirm --clean --onefile --windowed --name PDFtoWord --collect-all pdf2docx converter.py
```

Result: `dist\PDFtoWord.exe`.
The build includes third-party libraries; their respective licenses are bundled within the packages (for instance, PyMuPDF is licensed under the AGPL or a commercial license).
