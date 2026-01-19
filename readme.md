# Docx Hyperlink Expander

A python utility that scans `.docx` files and **expands embedded hyperlinks**, appending the full URL and its display name directly into the document content.

This is especially useful for:
- Auditing documents with hidden hyperlinks
- Exporting Word files to platforms that do not preserve clickable links
- Improving transparency and traceability of references

----

## 🚀 Features

- Detects embedded hyperlinks inside:
    - Paragraphs
    - Tables
    - Nested tables
- Appends links in the format:
    <https://example.com|Example name>

## 📁 Project Structure

    project-root/
    │
    ├── files/
    │ ├── Import/ # Place input .docx files here
    │ └── Export/ # Processed files will be saved here
    │
    ├── main.py # Main processing script
    └── README.md

----

## 🧰 Requirements

- Python **3.9+**
- Dependencies:
    - `python-docx`
- Install dependencies with:
    ```bash
    pip install python-docx

## ▶️ How to use

1. Clone or download this repository
2. Place one or more `.docx` files inside:
    files/Import/
3. Run the script:
    python main.py
4. Processed files will be saved to:
    files/Export/

## ⏱ Processing Logs

During execution, the script prints:
- Start and end timestamps
- Processing time per file
- Number of hyperlinks expanded
- Total execution time

## 🌐 Language
⚠️ The system is currently available in Portuguese only.

