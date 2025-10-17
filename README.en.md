# XLS String to PDF

[Русский](README.md) | **English** | [简体中文](README.zh-CN.md)

---

## Description

**XLS String to PDF** is a powerful tool for converting data from Excel files (XLS/XLSX) into formatted DOCX or PDF documents. The script automatically splits data into separate files with a specified number of records, creating structured tasks with full Cyrillic and Unicode support.

### Key Features

- 📊 **Read Excel Files** — support for XLS and XLSX formats
- 📝 **Multiple Output Formats** — create DOCX or PDF documents
- 🔤 **Full Cyrillic Support** — correct display of Russian text
- ✂️ **Split into Parts** — automatic division of data into multiple files
- 🧹 **Text Cleanup** — remove HTML and Markdown markup while preserving links
- 📄 **Formatting** — each task on a separate page with clear structure
- 🏷️ **Smart Headers** — automatic task title generation from the first column
- 🚫 **Exclude Duplication** — first column used only for headers

---

## System Requirements

### Required Components

- **Python** version 3.6 or higher
- **pip** — Python package manager

### Check Python Version

```powershell
python --version
```

Should display Python version 3.6+

---

## Installation

### 1. Install Required Dependencies

For working with DOCX format:

```powershell
pip install pandas openpyxl python-docx xlrd
```

### 2. Install Additional Dependencies for PDF

If PDF export is required:

```powershell
pip install reportlab
```

### 3. Full Installation (all formats)

To install all dependencies at once:

```powershell
pip install pandas openpyxl python-docx xlrd reportlab
```

### Dependency List

| Library | Version | Purpose |
|---------|---------|---------|
| `pandas` | >= 1.0.0 | Working with Excel files |
| `openpyxl` | >= 3.0.0 | Reading XLSX files |
| `python-docx` | >= 0.8.0 | Creating DOCX documents |
| `xlrd` | >= 1.0.0 | Reading old XLS files |
| `reportlab` | >= 3.5.0 | Creating PDF documents (optional) |

---

## Usage

### Interactive Mode

The easiest way to use — run the script without parameters:

```powershell
python xls_string_to_pdf.py
```

The script will ask you questions:
1. **Path to XLS file** — full or relative path
2. **Number of rows per file** — how many tasks in one document (default: 10)
3. **File format** — `docx` or `pdf` (default: docx)
4. **Clean description** — whether to remove HTML/Markdown tags (y/N)

#### Interactive Session Example

```
=== XLS to DOCX/PDF Converter with Cyrillic Support and Cleanup ===

📋 Headers will be automatically taken from the first row of the file
🏷️ Task titles will be generated from the first column
🚫 First column is NOT duplicated in the task body
🔤 Full Cyrillic and Unicode support
🧹 Optional cleanup of the 'Description' column

Enter path to XLS file: tasks.xlsx
Number of rows per file (default 10): 5
File format (docx/pdf, default docx): docx
Enable cleanup of 'Description' column from HTML/Markdown? (y/N): y
```

### Command Line Mode

For automation and use in scripts:

```powershell
python xls_string_to_pdf.py <file_path> [options]
```

#### Positional Arguments

- `input_file` — **required** — path to input Excel file

#### Optional Parameters

| Parameter | Short Form | Default Value | Description |
|-----------|------------|---------------|-------------|
| `--chunk-size` | - | 10 | Number of tasks in one file |
| `--format` | - | docx | Output file format (`docx` or `pdf`) |
| `--clean-description` | - | disabled | Enable cleanup of "Description" column |

### Usage Examples

#### Example 1: Basic Usage (DOCX, 10 tasks per file)

```powershell
python xls_string_to_pdf.py tasks.xlsx
```

#### Example 2: Create PDF with 20 tasks per file

```powershell
python xls_string_to_pdf.py tasks.xlsx --format pdf --chunk-size 20
```

#### Example 3: With HTML/Markdown cleanup in description

```powershell
python xls_string_to_pdf.py tasks.xlsx --clean-description
```

#### Example 4: Full Configuration

```powershell
python xls_string_to_pdf.py "C:\Data\tasks.xlsx" --chunk-size 15 --format pdf --clean-description
```

#### Example 5: Using paths with spaces

```powershell
python xls_string_to_pdf.py "G:\Projects\My Tasks\tasks.xlsx" --chunk-size 5
```

---

## Excel File Structure

### Input File Requirements

1. **First row** — column headers
2. **First column** — used to create task headers
3. **Other columns** — task fields (included in document body)

### Excel File Structure Example

| Task Number | Title | Description | Status | Priority | Assignee |
|-------------|-------|-------------|--------|----------|----------|
| 1 | Develop form | Create login form with validation | In Progress | High | John D. |
| 2 | Configure DB | Set up PostgreSQL connection | Done | Medium | Jane S. |
| 3 | Write tests | Unit tests for auth module | New | Low | Mike R. |

### Processing Result

For each row, a task is created:

```
Task 1

Title: Develop form
Description: Create login form with validation
Status: In Progress
Priority: High
Assignee: John D.

════════════════════════════════════════
[Next page]

Task 2

Title: Configure DB
Description: Set up PostgreSQL connection
Status: Done
Priority: Medium
Assignee: Jane S.
```

---

## Text Cleanup Function

### Purpose

The `--clean-description` flag activates cleanup of the **"Description"** column from HTML and Markdown markup while preserving useful information.

### What Gets Removed

- ✅ HTML tags: `<div>`, `<span>`, `<p>`, `<br>` and others
- ✅ Markdown formatting: `**bold**`, `*italic*`, `# headings`
- ✅ Code blocks: `` `code` ``, ` ```block``` `
- ✅ Markdown lists: `- item`, `* item`
- ✅ Quotes: `> quote`
- ✅ Multiple spaces and line breaks

### What Gets Preserved

- ✅ **Regular links**: `http://example.com`
- ✅ **Markdown links**: `[text](url)` → converted to `text (url)`
- ✅ **HTML links**: `<a href="url">text</a>` → converted to `text (url)`
- ✅ **Bracketed links**: `<http://example.com>` → preserved as is
- ✅ **Tags with Cyrillic**: `<Note>` — not considered an HTML tag
- ✅ **Line breaks**: paragraph structure is preserved
- ✅ **Task text**: main content remains untouched

### Cleanup Example

#### Before cleanup:

```html
<div>
  <p>Need to **implement** login functionality.</p>
  <p>Link: [documentation](http://docs.example.com)</p>
  <p>API: <a href="http://api.example.com">API link</a></p>
  <p><Important note> don't delete!</p>
</div>
```

#### After cleanup:

```
Need to implement login functionality.
Link: documentation (http://docs.example.com)
API: API link (http://api.example.com)
<Important note> don't delete!
```

---

## Font Configuration

### For DOCX

The script automatically uses **Times New Roman** font with Cyrillic support:

- **Regular text**: Times New Roman, 11pt
- **Task header**: Times New Roman, 16pt, bold
- **Field names**: Times New Roman, 11pt, bold

### For PDF

The script automatically tries to find and use system fonts with Cyrillic support:

#### Windows:
- `Times New Roman` (times.ttf, timesbd.ttf)
- `Arial` (arial.ttf, arialbd.ttf)

#### macOS:
- `Times New Roman`
- `Times` (system)

#### Linux:
- `Liberation Serif`
- `DejaVu Serif`

If no system font is found, standard `Times-Roman` is used.

---

## Output Files

### Output Folder Structure

After script execution, a results folder is created:

```
output_docx_files/        # for DOCX
  ├── tasks_part_0001.docx
  ├── tasks_part_0002.docx
  └── tasks_part_0003.docx

output_pdf_files/         # for PDF
  ├── tasks_part_0001.pdf
  ├── tasks_part_0002.pdf
  └── tasks_part_0003.pdf
```

### File Naming

Name format: `tasks_part_XXXX.{docx|pdf}`

- `XXXX` — four-digit part number (0001, 0002, 0003, ...)
- Files are numbered sequentially starting from 0001

### Document Formatting

#### Structure of each document:

1. **Task N** — first level header
2. **Field 1**: Value 1
3. **Field 2**: Value 2
4. ...
5. **Page separator**
6. **Task N+1** — next task

#### Features:

- Each task starts on a new page
- Field names are **bold**
- Empty values are replaced with "**—**"
- Multi-line values preserve structure with line breaks
- First column used only for header and not duplicated in body

---

## Error Handling

### Common Problems and Solutions

#### 1. File not found

**Error:**
```
❌ File tasks.xlsx not found!
```

**Solution:**
- Check the file path correctness
- Use absolute path: `C:\Users\...\tasks.xlsx`
- Make sure the file exists

#### 2. Missing dependencies

**Error:**
```
ModuleNotFoundError: No module named 'pandas'
```

**Solution:**
```powershell
pip install pandas openpyxl python-docx xlrd
```

#### 3. PDF unavailable

**Message:**
```
❌ To create PDF files, install: pip install reportlab
✓ Switched to DOCX format
```

**Solution:**
```powershell
pip install reportlab
```

#### 4. Encoding issues

**Error:** Gibberish instead of Russian text

**Solution:**
- Make sure Excel file is saved in Unicode (UTF-8)
- For PDF check Cyrillic font availability

#### 5. Excel reading error

**Error:**
```
❌ Error: Excel file format cannot be determined
```

**Solution:**
- Check that the file is actually an Excel document
- Try resaving the file in XLSX format
- Install additional engines: `pip install openpyxl xlrd`

---

## Advanced Usage

### Batch Processing

#### Process multiple files (PowerShell):

```powershell
Get-ChildItem *.xlsx | ForEach-Object {
    python xls_string_to_pdf.py $_.FullName --chunk-size 10
}
```

#### Process with different settings:

```powershell
# Small files (5 tasks)
python xls_string_to_pdf.py small_tasks.xlsx --chunk-size 5

# Large files (50 tasks)
python xls_string_to_pdf.py large_tasks.xlsx --chunk-size 50 --format pdf

# With description cleanup
python xls_string_to_pdf.py messy_tasks.xlsx --clean-description
```

### Script Integration

#### Python script for automation:

```python
import subprocess
import os

files = ['tasks1.xlsx', 'tasks2.xlsx', 'tasks3.xlsx']

for file in files:
    if os.path.exists(file):
        subprocess.run([
            'python', 
            'xls_string_to_pdf.py',
            file,
            '--chunk-size', '15',
            '--format', 'docx',
            '--clean-description'
        ])
```

### Task Scheduling (Task Scheduler)

Create a bat file `convert_tasks.bat`:

```batch
@echo off
cd /d "G:\path\to\script"
python xls_string_to_pdf.py "G:\path\to\tasks.xlsx" --chunk-size 10 --format docx
pause
```

Add a task to Windows Task Scheduler for automatic execution.

---

## Logging and Debugging

### Output Levels

The script outputs detailed information about the process:

- 📖 **Reading file** — information about the engine used
- 📋 **Data structure** — found columns and headers
- 📝 **Task example** — first task to verify structure
- 📊 **Statistics** — number of rows and files
- ⚙️ **Progress** — processing each chunk
- ✓ **Results** — list of created files
- 🎉 **Completion** — summary information

### Output Example

```
📖 Reading file: tasks.xlsx
✓ File read with engine: openpyxl
📋 Found columns: 6
📋 Headers: ['Number', 'Title', 'Description', 'Status', 'Priority', 'Assignee']
📋 First column 'Number' will be used for task headers
🧹 Cleanup enabled for column: Description
✓ Data rows: 47

📝 Task structure example:

🏷️ Header: 'Task 1'
📋 Task fields (excluding first column):
  Title: Develop login form
  Description: Create form with validation...
    🧹 [HTML/Markdown cleanup applied]
  Status: In Progress
  Priority: High
  ... and 1 more fields

📊 Will create 5 DOCX format files
📊 10 records per file
🔤 With Cyrillic support
🚫 Without first column duplication in task body
🧹 With 'Description' column cleanup from HTML/Markdown

⚙️ Processing chunk 1/5 (rows 1-10)
✓ Created: tasks_part_0001.docx
⚙️ Processing chunk 2/5 (rows 11-20)
✓ Created: tasks_part_0002.docx
...

🎉 Processing completed!
📁 Files created: 5
📂 Files saved in folder: output_docx_files
```

---

## FAQ (Frequently Asked Questions)

### Q: Are old XLS formats supported?

**A:** Yes, the script automatically detects the format and uses the appropriate engine (xlrd for XLS, openpyxl for XLSX).

### Q: Can I change the number of tasks per file?

**A:** Yes, use the `--chunk-size N` parameter, where N is the desired number of tasks.

### Q: How to process a file with more than 1000 rows?

**A:** The script will automatically split the data into parts. For example, for 1000 rows with `--chunk-size 50`, 20 files will be created.

### Q: What if I don't want to clean the description?

**A:** Simply don't use the `--clean-description` flag. Cleanup is disabled by default.

### Q: Can I change the file numbering format?

**A:** Numbering is hardcoded in the `tasks_part_XXXX` format. Changing it requires source code modification.

### Q: Are images in description supported?

**A:** No, the script works only with text data. Images and attachments are not processed.

### Q: Can I export only specific columns?

**A:** The current version exports all columns. For selective export, you need to prepare the Excel file in advance.

### Q: How to change the font in documents?

**A:** To change fonts, you need to modify the `setup_docx_fonts()` and `setup_pdf_fonts()` methods in the source code.

### Q: Does the script work on Linux/macOS?

**A:** Yes, the script is cross-platform and works on Windows, Linux, and macOS with Python 3.6+.

---

## Technical Details

### Architecture

The script is built on object-oriented architecture using the `TaskProcessor` class:

```
TaskProcessor
├── __init__()              # Initialize parameters
├── read_excel_file()       # Read Excel with auto format detection
├── get_task_title()        # Generate task title
├── process_field_value()   # Process field values
├── clean_description_text()# Clean HTML/Markdown
├── create_docx_file()      # Create DOCX document
├── create_pdf_file()       # Create PDF document
├── setup_docx_fonts()      # Configure fonts for DOCX
├── setup_pdf_fonts()       # Configure fonts for PDF
├── add_multiline_paragraph() # Add multi-line text
└── process()               # Main processing method
```

### Supported Formats

| Format | Extension | Library | Status |
|--------|-----------|---------|--------|
| Excel 97-2003 | .xls | xlrd | ✅ Supported |
| Excel 2007+ | .xlsx | openpyxl | ✅ Supported |
| Word 2007+ | .docx | python-docx | ✅ Supported |
| PDF | .pdf | reportlab | ✅ Optional |

### Special Character Handling

- **Unicode** — full support (Cyrillic, Latin, special characters)
- **Emoji** — automatic replacement `✅` to `:done:`
- **Line breaks** — preserved in output documents
- **HTML entities** — escaped for correct display

---

## License and Authorship

The script is provided "as is" without any warranties. Free for use in commercial and non-commercial projects.

---

## Support

If you have problems using the script:

1. Check the **"Error Handling"** section
2. Make sure dependencies are correctly installed
3. Check the input Excel file format
4. Run the script with a small sample file for testing

---

## Version

**Current version**: 1.0  
**Updated**: October 2024  
**Compatibility**: Python 3.6+

---

## Real-World Scenario Examples

### Scenario 1: Export tasks from tracker

```powershell
# Export tasks from Jira/Trello to Excel
# Run converter with description cleanup
python xls_string_to_pdf.py jira_export.xlsx --clean-description --chunk-size 20
```

### Scenario 2: Prepare documents for printing

```powershell
# Create PDF with 5 tasks per sheet for printing
python xls_string_to_pdf.py tasks.xlsx --format pdf --chunk-size 5
```

### Scenario 3: Distribute tasks among employees

```powershell
# Create separate files with 10 tasks for each employee
python xls_string_to_pdf.py employee_tasks.xlsx --chunk-size 10
```

---

## Acknowledgments

The script uses the following open-source libraries:
- **pandas** — data analysis and processing
- **openpyxl** — working with Excel
- **python-docx** — creating Word documents
- **reportlab** — generating PDFs

Thanks to the developer community for creating these wonderful tools! 🙏

---

**Happy working! 🚀**
