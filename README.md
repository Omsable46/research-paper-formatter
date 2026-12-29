# Research Paper Formatter

A local-first application for formatting research manuscripts according to journal templates.

## Windows setup

### Requirements
- Windows 10 or Windows 11 (64-bit)
- Python 3.12 installed with the Python Launcher (`py`)
- Internet access for the first-time Python dependency installation

Optional:
- Ollama with qwen2.5:3b for local AI analysis
- LibreOffice for PDF previews and page-layout analysis

### Start the application

1. Extract the ZIP file.
2. Open the extracted folder.
3. Double-click `Start_Research_Formatter.bat`.
4. Wait for the backend to start.
5. Open http://127.0.0.1:8000/ if the browser does not open automatically.

The first launch installs the Python dependencies. Later launches reuse the environment.

Keep the backend terminal open while using the application.

## Notes

- Documents are processed locally by the application.
- AI features require Ollama and the configured model.
- PDF features require LibreOffice.
- Internet is not required after dependencies and optional components have been installed.
