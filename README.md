# SummaFolder

A desktop app that reads a folder of research papers and writes one PDF report about them.

## What it does

- Opens every PDF and DOCX in the folder you choose.
- Picks out each paper's title, authors and keywords.
- Writes a short summary by choosing key sentences from the text. It doesn't use AI, and the papers stay on your computer.
- Checks how similar the papers are to each other.
- Saves everything in a PDF report.

Titles and authors are guessed from the first lines of each paper, so check them.

## Run it

You need Python 3 with Tkinter.

```bash
pip install pdfplumber python-docx reportlab rapidfuzz
python research_summary_app.py
```

`dist/research_summary_app.exe` is a built copy for Windows. `research_summary_app.spec` is the PyInstaller file used to build it.
