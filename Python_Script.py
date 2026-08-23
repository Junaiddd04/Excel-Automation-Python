import os
from pathlib import Path
import pandas as pd
import logging
import shutil
from openpyxl import load_workbook
from openpyxl.styles import Font


base_dir = Path(__file__).resolve().parent
log_file = base_dir / "Automation Logging.log"
input_folder = base_dir / "input"
output_folder = base_dir / "output"
backup_folder = base_dir / "backup"
output_file = output_folder / "final_clean_report.xlsx"

logging.basicConfig(
    filename = log_file,
    level = logging.INFO,
    format = "%(asctime)s - %(levelname)s - %(message)s",
    force = True
    )


def get_files():
    all_files = []
    for file in input_folder.glob("*.xlsx"):
        df = pd.read_excel(file)
        all_files.append(df)
    logging.info("All files appended in the list")
    
    if not all_files:
        raise FileNotFoundError("No excel file found")
    
    final_df = pd.concat(all_files, ignore_index=True)
    logging.info("Final combined file created")
    return final_df

def clean_data(df):
    df.drop_duplicates(inplace = True)
    logging.info("Duplicates removed")
    for column in df.columns:   
        if pd.api.types.is_numeric_dtype(df[column]):
            df[column] = df[column].fillna(0)
        else:
            df[column] = df[column].fillna("NA")
            
    logging.info("Missing values filled")
    return df

def cal_kpi(df):
    total_sales = df["price"].sum()
    total_orders = df["orderid"].nunique()
    average_order_value = df["price"].mean()
    most_sold_product = df.groupby("product")["orderid"].count().idxmax()
    
    logging.info(f"Total Sales: {total_sales}")
    logging.info(f"Total Orders: {total_orders}")
    logging.info(f"Average Order Value: {average_order_value}")
    logging.info(f"Most Sold Product: {most_sold_product}")
    logging.info("KPIs Calculated")



def final_report(df):
    output_folder.mkdir(exist_ok=True)
    df.to_excel(output_file, index = False)
    logging.info("final Excel file saved")

def excel_format():
    wb = load_workbook(output_file)
    logging.info("Excel file loaded")
    ws = wb.active
    for cell in ws[1]:
        cell.font = Font(bold = True)
    logging.info("Headers converted to bold")
    
    for column in ws.columns:
        l = []
        for cell in column:
            if cell.value:
                val_len = len(str(cell.value))
            else:
                val_len = 0
            l.append(val_len)
            
        length = max(l)
        ws.column_dimensions[column[0].column_letter].width = length + 2
    logging.info("Column width adjusted")
    wb.save(output_file)
    

def backup_f():
    backup_folder.mkdir(exist_ok=True)
    
    shutil.copy(output_file, backup_folder)
    logging.info("Final report backed up successfully")
    
    
def main():
    logging.info("Automation started")
    df = get_files()
    df = clean_data(df)
    cal_kpi(df)
    final_report(df)
    excel_format()
    backup_f()
    
    logging.info("Automation Completed succesfully")
    
if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        logging.error(f"Automation Failed: {e}")
    
    finally:
        logging.info("Automation process ended")