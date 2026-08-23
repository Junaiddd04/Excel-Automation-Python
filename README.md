# Excel Data Automation & Reporting System

A Python-based **Excel data automation project** that automatically collects multiple Excel files, combines and cleans the data, calculates key business KPIs, generates a formatted final report, creates a backup, and records the complete process in a log file.

The automation is designed to run automatically using **Windows Task Scheduler**, eliminating repetitive manual Excel reporting tasks.

---

## 📌 Project Overview

In many organizations, Excel reports are received or generated regularly and require repetitive manual tasks such as:

* Combining multiple Excel files
* Removing duplicate records
* Handling missing values
* Calculating business KPIs
* Creating a final consolidated report
* Formatting Excel files
* Creating backups
* Tracking whether the process completed successfully

This project automates the complete workflow using **Python**.

Once the input Excel files are placed inside the `input` folder, the automation can be executed manually or scheduled through **Windows Task Scheduler**.

---

## 🚀 Key Features

* 📂 Automatically reads multiple `.xlsx` files
* 🔗 Combines all Excel files into a single dataset
* 🧹 Removes duplicate records
* 🔧 Handles missing values automatically
* 📊 Calculates important business KPIs
* 📄 Generates a consolidated Excel report
* 🎨 Automatically formats the Excel report
* 💾 Creates a backup of the final report
* 📝 Maintains detailed execution logs
* ⚙️ Can be scheduled using Windows Task Scheduler
* 🛡️ Includes exception handling to prevent silent failures

---

## 🔄 Automation Workflow

```text
Excel Files
    ↓
Input Folder
    ↓
Read All Excel Files
    ↓
Combine Data
    ↓
Remove Duplicates
    ↓
Handle Missing Values
    ↓
Calculate KPIs
    ↓
Generate Final Excel Report
    ↓
Format Excel Report
    ↓
Create Backup
    ↓
Write Execution Logs
```

---

## 📊 KPIs Calculated

The automation calculates the following KPIs:

### 1. Total Sales

Calculates the total value of the `price` column.

```python
total_sales = df["price"].sum()
```

### 2. Total Orders

Counts the number of unique orders.

```python
total_orders = df["orderid"].nunique()
```

### 3. Average Order Value

Calculates the average value of the `price` column.

```python
average_order_value = df["price"].mean()
```

### 4. Most Sold Product

Identifies the product associated with the highest number of orders.

```python
most_sold_product = df.groupby("product")["orderid"].count().idxmax()
```

The KPI results are currently recorded in the automation log file.

---

## 🧹 Data Cleaning

The `clean_data()` function performs basic data cleaning.

### Duplicate Removal

Duplicate rows are removed using:

```python
df.drop_duplicates(inplace=True)
```

### Missing Value Handling

For numeric columns, missing values are replaced with `0`.

For non-numeric columns, missing values are replaced with `"NA"`.

```python
if pd.api.types.is_numeric_dtype(df[column]):
    df[column].fillna(0, inplace=True)
else:
    df[column].fillna("NA", inplace=True)
```

This ensures the final dataset does not contain unexpected missing values.

---

## 📁 Project Structure

```text
Excel-Automation/
│
├── Python_Script.py
│
├── input/
│   ├── sales_january.xlsx
│   ├── sales_february.xlsx
│   └── sales_march.xlsx
│
├── output/
│   └── final_clean_report.xlsx
│
├── backup/
│   └── final_clean_report.xlsx
│
├── Automation Logging.log
│
└── README.md
```

### Folder Description

| File / Folder            | Purpose                                  |
| ------------------------ | ---------------------------------------- |
| `Python_Script.py`          | Main Python automation script            |
| `input/`                 | Contains source Excel files              |
| `output/`                | Stores the generated final report        |
| `backup/`                | Stores a backup copy of the final report |
| `Automation Logging.log` | Stores automation execution logs         |
| `README.md`              | Project documentation                    |

---

## 🛠️ Technologies Used

* **Python**
* **Pandas** – Data processing and cleaning
* **OpenPyXL** – Excel formatting and workbook manipulation
* **Pathlib** – File and directory management
* **Logging** – Automation monitoring and error tracking
* **Shutil** – Backup file management
* **Windows Task Scheduler** – Automated execution

---

## 📦 Python Libraries

Install the required libraries using:

```bash
pip install pandas openpyxl
```

The following modules are also used from Python's standard library:

```text
os
pathlib
logging
shutil
```

No separate installation is required for these modules.

---

## ⚙️ How the Automation Works

### Step 1 — Locate Project Directories

The script dynamically identifies its own directory:

```python
base_dir = Path(__file__).resolve().parent
```

This allows the project to use relative folders instead of hard-coded file paths.

---

### Step 2 — Read Excel Files

The script searches the `input` folder for Excel files:

```python
for file in input_folder.glob("*.xlsx"):
    df = pd.read_excel(file)
```

Every Excel file is loaded into a Pandas DataFrame.

---

### Step 3 — Combine Files

All DataFrames are combined into one:

```python
final_df = pd.concat(all_files, ignore_index=True)
```

This creates one consolidated dataset from multiple source files.

---

### Step 4 — Clean Data

The automation:

1. Removes duplicate rows.
2. Identifies numeric and non-numeric columns.
3. Replaces missing numeric values with `0`.
4. Replaces missing text values with `"NA"`.

---

### Step 5 — Calculate KPIs

The automation calculates:

* Total Sales
* Total Orders
* Average Order Value
* Most Sold Product

These values are written into the log file.

---

### Step 6 — Generate Excel Report

The cleaned dataset is exported to:

```text
output/final_clean_report.xlsx
```

---

### Step 7 — Format Excel Report

OpenPyXL is used to improve report readability.

The automation:

* Makes the first-row headers bold
* Automatically adjusts column widths
* Saves the formatted workbook

Example:

```python
for cell in ws[1]:
    cell.font = Font(bold=True)
```

---

### Step 8 — Create Backup

The final report is copied to the `backup` folder:

```python
shutil.copy(output_file, backup_folder)
```

This provides a backup of the generated report.

---

### Step 9 — Logging

The project maintains a detailed log file:

```text
Automation Logging.log
```

Example log events include:

```text
Automation started
All files appended in the list
Final combined file created
Duplicates removed
Missing values filled
KPIs Calculated
final Excel file saved
Headers converted to bold
Column width adjusted
Final report backed up successfully
Automation Completed successfully
Automation process ended
```

If an error occurs, it is recorded in the log:

```text
Automation Failed: <error message>
```

---

# ⏰ Windows Task Scheduler Setup

The automation can be scheduled to run automatically using **Windows Task Scheduler**.

This allows the Python script to run at a predefined time without manually executing it.

## Step 1 — Find Python Path

Open Command Prompt and run:

```bash
where python
```

Example:

```text
C:\Users\Username\AppData\Local\Programs\Python\Python312\python.exe
```

Copy the Python executable path.

---

## Step 2 — Open Task Scheduler

Press:

```text
Windows + R
```

Then enter:

```text
taskschd.msc
```

Press Enter.

---

## Step 3 — Create a New Task

In Task Scheduler:

1. Select **Create Basic Task**
2. Enter a name such as:

```text
Excel Data Automation
```

3. Add a description:

```text
Automatically processes Excel files, generates a cleaned report, calculates KPIs, and creates a backup.
```

---

## Step 4 — Configure Trigger

Choose when you want the automation to run.

For example:

```text
Daily
```

Then select the required time.

---

## Step 5 — Configure Action

Choose:

```text
Start a program
```

### Program/script

Enter the Python executable path:

```text
C:\Users\Username\AppData\Local\Programs\Python\Python312\python.exe
```

### Add arguments

Enter the full path of your Python script:

```text
"C:\Path\To\Excel-Automation\automation.py"
```

### Start in

Enter the project directory:

```text
C:\Path\To\Excel-Automation
```

The **Start in** field is important because the script uses paths relative to its own directory.

---


# 📋 Input Data Requirements

The input files should:

* Be Excel `.xlsx` files
* Be placed inside the `input` folder
* Have compatible column structures

The current KPI calculation requires these columns:

```text
price
orderid
product
```

Example:

| orderid | product  | price |
| ------- | -------- | ----: |
| 1001    | Laptop   | 55000 |
| 1002    | Mouse    |   800 |
| 1003    | Keyboard |  1500 |
| 1004    | Laptop   | 55000 |

If these columns are missing, KPI calculation may fail and the error will be recorded in the log.

---

# 🛡️ Error Handling

The main automation process is wrapped in a `try-except-finally` block:

```python
if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        logging.error(f"Automation Failed: {e}")
    finally:
        logging.info("Automation process ended")
```

This provides three important behaviors:

### Success

The automation completes all processing steps.

### Failure

The error is recorded in the log file.

### Finally

The automation always records that the process has ended.

---

# 💡 Business Use Case

This project can be used in situations where businesses receive recurring Excel reports from different sources and need to consolidate them.

Potential use cases include:

* Daily sales reporting
* Monthly business reports
* E-commerce order processing
* Inventory reporting
* Operational reporting
* MIS reporting
* Data consolidation
* Automated Excel reporting

Instead of manually processing multiple files every day, the process can be automated and scheduled.

---

# 🎯 Project Highlights

This project demonstrates practical experience with:

**Python Automation**
→ Automating repetitive business processes

**Data Cleaning**
→ Removing duplicates and handling missing values

**Data Analysis**
→ Calculating business KPIs using Pandas

**Excel Automation**
→ Creating and formatting Excel reports with OpenPyXL

**File Management**
→ Managing input, output, and backup files

**Logging & Error Handling**
→ Monitoring automation execution and failures

**Task Scheduling**
→ Running Python automation automatically using Windows Task Scheduler

---

# 👨‍💻 Author

**Mohd Junaid**

BCA / Computer Science Graduate | Data Analyst | Python | SQL | Excel | Power BI

---

## ⭐ Conclusion

This project demonstrates how Python can be used to transform a repetitive Excel reporting workflow into an automated, scheduled, and trackable process.

The combination of **Pandas, OpenPyXL, Python file handling, logging, and Windows Task Scheduler** creates a practical automation solution that can reduce manual effort and improve reporting consistency.
