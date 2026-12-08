# User Manual: TSV/CSV to Excel Converter

**TSV/CSV Converter** is a powerful GUI application designed to convert plain text tabular data (TSV, CSV, TXT) into Excel format (XLSX) or back into CSV. The software is highly optimized for processing large datasets and supports advanced features such as data splitting, Excel-based multi-layout templates, filtering, and pivot table generation.

## Key Features

* **Smart Detection:** Automatically detects file encoding (UTF-8, Windows-1251, etc.) and delimiters (comma, semicolon, tab).
* **Data Splitting:** Split your source file into separate files and into Excel sheets independently, based on the values in the selected columns. Both dimensions can be combined ("files × sheets").
* **Excel-Based Multi-Layout:** Load a list of "column = value" pairs from a ready-made Excel file (the "..." buttons) for filtering and for splitting into files/sheets (see `DOC/excel_template_ru.md`).
* **Output Columns:** Choose exactly which columns appear in the result and in which order.
* **Filtering:** Exclude unnecessary rows before conversion to save time and space.
* **Pivot Tables:** Automatically generate pivot tables with custom data aggregation (Sum, Average, Count, Max, Min) and a preview dialog.
* **Memory Optimization:** Features a dual-mode engine to prevent out-of-memory errors when processing massive files.
* **Excel Limit Control:** Sheets with more than 1,000,000 rows are automatically split into parts (sheet, sheet_2, sheet_3, ...).

## Step-by-Step Guide

**1. Adding Files**

* Drag and drop `.tsv`, `.csv`, or `.txt` files directly into the file list area, or use the add file button. You can load multiple files for batch processing.
* The "Rows: N" counter is recalculated automatically, taking all configured filters into account.
* Splitting, filtering, Excel templates, and column selection work only when **exactly one** file is in the list; with multiple files these controls are disabled (files are converted as-is, without splitting).

**2. Output Configuration**

* **Output Format:** Choose between `xlsx` (Excel) or `csv`.
* **Save to:** Specify the destination folder for the converted files ("Browse..." button). Starting a conversion is blocked until a folder is set.

**3. Advanced Tools (Optional)**

* **Split into files by column:** Select a column from the dropdown and check the desired values in the dialog. Rows with these values are written to **separate files**; unselected values go to an "Others" file.
* **Split into sheets by column:** The same, but the result is **sheets** inside a single Excel workbook.
* **Combination:** If both splits are active, the result is "files × sheets" (the program warns about this in the log).
* **"..." Buttons (Excel multi-templates):** Next to each of the three dropdowns (files, sheets, filter) there is a "..." button that loads "column = value" pairs from an Excel file. For the filter it acts as a compound condition (conditions on different columns are combined with AND); for splits it defines a layout: each pair → its own file/sheet, everything else → "All the rest". An active template is marked as `...•`. The file format is described in `DOC/excel_template_ru.md`.
* **Filter by column:** Select a column and check only the values you want to keep. Rows not matching these values will be completely ignored, speeding up conversion and reducing file size.
* **Output columns → "Configure...":** Choose which columns appear in the output file and reorder them by dragging. If not all columns are selected, automatic deduplication of identical rows is enabled.
* **Pivot Table:** Click the pivot table button to group your data by rows and columns and add calculated fields (e.g., Sum of sales, Count of records). A preview with Excel export is available.

**4. Program Settings (⚙ Settings)**

* Change the **Theme** (Light / Dark).
* Enable **Auto-open** to launch the file automatically once conversion is finished.
* Enable **Auto-delete** to remove the original source file after a successful conversion (use with caution!).
* Adjust the **RAM Threshold**: if the total number of rows exceeds this limit, the program switches to a strict memory-saving mode (`constant_memory`). This slows down the conversion slightly but ensures the program doesn't crash on huge files.

**5. Starting the Conversion**

* Click the **▶ Start** button.
* Before processing, a **split forecast** is printed to the log: which files, sheets and parts will be created and how many rows each will contain.
* During the process you can monitor the progress bar and a details panel: current file and operation, rows processed, elapsed time, Estimated Time of Arrival (ETA) and speed (rows/sec). You can abort the process at any time with the **⏹ Stop** button.

**6. Post-Conversion Actions**

* The **📂 Open File** button opens the result (with multiple outputs — the last generated file).
* The **🗑 Delete File** button removes all generated files if you realize you made a mistake in the settings.
* The **📄 Export Report** button saves a detailed log of the conversion process as an HTML file.

## CSV Format Notes

* CSV does not support sheets: if "split into sheets" is active, each "sheet group" is saved as a **separate CSV file**.
* CSV files are written in UTF-8 with BOM, using a semicolon delimiter.
* For CSV output, the pivot table is saved as a separate file next to the result.