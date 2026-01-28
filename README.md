# 📄 PPT to PDF Converter (Python)

A simple Python script to convert **PowerPoint (.ppt / .pptx)** files into **PDF** format using **Microsoft PowerPoint via COM automation** on Windows.

---

## 🚀 Features

* Converts PowerPoint presentations to PDF
* Uses native Microsoft PowerPoint (high-quality output)
* Minimal and easy-to-use Python script
* Ideal for automation and batch processing

---

## 🛠️ Requirements

* **Windows OS** (Required)
* **Microsoft PowerPoint** (Installed)
* **Python 3.x**
* **pywin32** library

Install the required Python package:

```bash
pip install pywin32
```

---

## 📂 Project Structure

```text
PPT_TO_PDF.py
README.md
```

---

## 📜 How It Works

The script:

1. Launches Microsoft PowerPoint in the background
2. Opens the specified PowerPoint file
3. Saves it as a PDF
4. Closes PowerPoint safely

This process is handled using Windows COM (`win32com.client`).
Source file used in this repository: 

---

## ▶️ Usage

### 1️⃣ Update file paths in the script

```python
ppt_file = r"D:\Download\CSPS\name.docx"
pdf_file = r"D:\Download\CSPS\name.pdf"
```

⚠️ **Note:**

* Input file should be `.ppt` or `.pptx` (not `.docx`)
* Ensure the output directory exists

### 2️⃣ Run the script

```bash
python PPT_TO_PDF.py
```

### 3️⃣ Output

```text
Conversion completed successfully!
```

---

## ⚠️ Important Notes

* Works **only on Windows**
* Microsoft PowerPoint **must be installed**
* Script uses PowerPoint SaveAs format code `32` (PDF)
* Not suitable for Linux/macOS without PowerPoint alternatives

---

## 🔧 Common Issues & Fixes

**Issue:** `pywintypes.com_error`
**Fix:**

* Ensure PowerPoint is installed
* Run Python as Administrator
* Verify input file path and extension

---

## 📌 Use Cases

* Internship / college automation projects
* Bulk PPT to PDF conversion
* Office workflow automation
* Academic submissions

---

## 📜 License

This project is open-source and free to use for educational and personal purposes.
