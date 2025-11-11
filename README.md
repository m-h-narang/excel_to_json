# Excel → JSON Converter

A lightweight and reusable Python utility for converting Excel spreadsheets into structured JSON files.

---

## ✨ Features

- Converts `.xlsx` and `.xls` files into `.json`
- Automatically detects and cleans headers
- Replaces missing values with empty strings
- Supports **two output modes**:
  - List of row dictionaries
  - Key–value mapping (if you specify a column to act as key)
- UTF-8 encoded, pretty-printed JSON output
- Command-line friendly and easy to integrate into pipelines

---

## 🧰 Requirements

```bash
pip install pandas openpyxl

