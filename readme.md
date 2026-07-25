# 📊 Excel Filtering & Classification Tool

A lightweight, user-friendly desktop application built with **PyQt5**, **Pandas**, and **OpenPyXL**. This tool allows you to easily process, group, and distribute Excel dataset rows into dedicated worksheets based on selected column values—either using a custom template or generating new sheets on the fly.

---

## ✨ Features

* **Drag-and-Drop Interface:** Easily drag and drop your source data Excel file and optional template file.
* **Dynamic Column Detection:** Automatically extracts and lists columns from your dataset for one-click selection.
* **Multi-Column Grouping:** Group and filter data using one or multiple criteria columns simultaneously.
* **Flexible Sheet Management:**
  * **Template Mode:** Match grouped data with existing sheet names in a pre-formatted template.
  * **Auto-Creation Mode:** Dynamically create new worksheets named after unique group values.
* **Sheet Orientation Toggle:** Choose between **Left-to-Right (LTR)** and **Right-to-Left (RTL)** view layouts.
* **Custom Output Settings:** Set custom header rows, data start rows, and output file names.
* **Detailed Execution Report:** Instant summary report displaying processed row counts and saved directory path.

---

## 🛠️ Prerequisites & Installation

Make sure you have **Python 3.8+** installed on your system.

### Install Dependencies
Install all required libraries at once using the `requirements.txt` file:

```bash
pip install -r requirements.txt
🚀 How to Run
Run the main Python script directly from your terminal:

Bash
python main_en.py
📖 How to Use
Select Source File: Drag and drop your main Excel dataset (.xlsx or .xls) into the Required box.

(Optional) Select Template File: Drag and drop an existing Excel template into the Optional box if you want to populate pre-styled sheets.

Configure Rows:

Set the Column Headers Row Number (default is 1).

Set the Data Starting Row Number (default is 2).

Select Filter Columns: Check the box next to the column(s) you wish to classify your data by.

Choose Sheet Mode & Layout:

Select whether to use existing template sheets or generate brand new ones.

Choose display orientation (LTR or RTL).

Set File Name & Run: Enter your preferred output file name and click 🚀 Start Processing.

📦 Building a Standalone Executable (.exe)
To bundle the application into a single executable file with a custom icon for Windows:

PowerShell
python -m PyInstaller --noconfirm --onefile --windowed --icon="app_icon.ico" --add-data "app_icon.ico;." main_en.py
Find your compiled application inside the newly created dist/ folder!

👤 Author
Developed with ❤️ by AYOUB_LAG