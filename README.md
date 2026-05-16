# Word Index Generator

A Flask web app that reads a `.docx` Word document, extracts all headings (H1–H6) with estimated page numbers, and generates a beautifully formatted **Table of Contents / Index page** as either a `.docx` or `.pdf` file.

---

## Features

- Upload any `.docx` document
- Auto-detects headings using Word heading styles (Heading 1 – Heading 6)
- Estimates page numbers based on document structure
- Preview headings in the browser — edit page numbers if needed
- Export as `.docx` (Word) or `.pdf`
- Leader dot alignment (dots between heading and page number)
- Proper indentation per heading level

---

## Project Structure

```
word_index_app/
├── app.py                  # Flask application (routes)
├── requirements.txt        # Python dependencies
├── utils/
│   ├── __init__.py
│   ├── docx_parser.py      # Extracts headings from .docx
│   └── index_generator.py  # Generates .docx and .pdf index files
├── templates/
│   └── index.html          # Frontend UI
├── static/
│   ├── css/style.css
│   └── js/app.js
├── uploads/                # Temp uploaded files (auto-created)
└── outputs/                # Generated index files (auto-created)
```

---

## Setup & Run

### 1. Install dependencies

```bash
pip install -r requirements.txt
```

### 2. Run the app

```bash
python app.py
```

### 3. Open in browser

```
http://localhost:5000
```

---

## How It Works

1. User uploads a `.docx` file
2. `docx_parser.py` reads all paragraphs and detects those with **Heading 1–6** styles
3. Page numbers are **estimated** based on paragraph position (Word's python-docx API doesn't expose real page numbers)
4. User can **manually correct** page numbers in the preview before generating
5. `index_generator.py` creates a formatted index file with leader dots

> **Tip:** For more accurate page numbers, check your document's actual page numbers and adjust in the preview panel before generating.

---

## Example Output

```
Table of Contents

1  INTRODUCTION ................................ 3
  1.1  Background of the Project ............... 3
  1.2  Problem Statement ....................... 4
  1.3  Objectives of the Project ............... 5
  1.4  Scope of the Project .................... 5
  1.5  Significance of the Project ............. 6
  1.6  Limitations of the Project .............. 7
  1.7  Organization of the Report .............. 7
  1.8  Technology Overview ..................... 8
```
