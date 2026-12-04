# This program searches CMF products codes in the FDA MAUDE and Recall databases
# The program takes in a month and year to search 
# The program outputs an Excel sheet of the relevant MAUDE and recall information from the user
# specified year and month

# This program is meant to be used in combination with a manual search

import requests
import sys
import pandas as pd
from openpyxl import Workbook
import unicodedata
import re
from datetime import date
from pathlib import Path
from datetime import datetime

#FDA product codes map
# Cranial Product Codes: GWO, GXN, GXR
# Facial Product Codes: FWP, KKY
product_codes = 'product_code:GWO+product_code:GXN+product_code:GXR+product_code:FWP+product_code:KKY'




"""Queries FDA MAUDE database using the API

    Args:
        month: Month to search; Provided by the user
        year: Year to search; Provided by the user

    Returns:
        Dictionary of results
"""
def query_MAUDE(month: int, year:int) -> dict:
    # openFDA device endpoint: device 510(k) clearances
    BASE_URL = "https://api.fda.gov/device/event.json"

    query = 'search=' + product_codes + '&limit=100'

    url = f"{BASE_URL}?{query}"

    response = requests.get(url)
    data = response.json()

    print("Total number of adverse events:", data.get("meta", {}).get("results", {}).get("total", "None"))
    print()

    # Initialize empty dictionary
    output_dict = {}

    # Add items to output dictionary
    for i, item in enumerate(data.get("results", [])):
        output_dict[i] = {
            "Database": "FDA 510k",
            "Device Name": item.get("device_name"),
            "K Number": item.get("k_number"),
            "Applicant": item.get("applicant")
        }
        # print("Device Name:", item.get("device_name"))
        # print("K Number:", item.get("k_number"))
        # print("Applicant:", item.get("applicant"))
        # print("-" * 40)
    return output_dict



"""Queries FDA Recall database using the API

    Args:
        anatomy: Anatomic application provided by the user

    Returns:
        Nested dictionary containing search results
"""
def query_recall(anatomy: str) -> dict:
    # openFDA device endpoint: device recalls
    BASE_URL = "https://api.fda.gov/device/enforcement.json"


    # Search term; searches for all product codes in the list
    query = 'search=' + product_codes + '&limit=100'

    url = f"{BASE_URL}?{query}"

    response = requests.get(url)
    data = response.json()

    print("Total number of recall results:", data.get("meta", {}).get("results", {}).get("total", "None"))
    print()

    # Initialize empty dictionary
    output_dict = {}
    
    # Add items to output dictionary
    for i, item in enumerate(data.get("results", [])):
        output_dict[i] = {
            "Database": "FDA Recall",
            "Device Name": item.get("device_name"),
            "K Number": item.get("k_number"),
            "Applicant": item.get("applicant")
        }

    return output_dict




"""Writes data from dictionary into excel

    Args:
        results: The dictionary of results
        output_path: File path of output Excel
        month: Month to search; Provided by the user
        year: Year to search; Provided by the user

    Returns:
        None
"""
def write_to_excel(results: dict, output_path: str, month: int, year: int) -> None:

    # Create new workbook (overwrites existing file)
    output_file = Workbook()
    # Active worksheet
    worksheet = output_file.active
    # Set worksheet title
    worksheet.title = f"{month}_{year}"

    headers = ""

    # Set the value of the row to start writing data into
    row = 3

    if output_path.contains("MAUDE"):
        # Write data from MAUDE database
        headers = [
            "Product Code",
            "Database",
            "Manufacturer",
            "Brand Name", 
            "Date FDA Received", 
            "Event Description"
        ]

        # Write headers to the output Excel
        for col, header in enumerate(headers, start=1):
            output_file.active.cell(row=1, column=col, value=header)

        # Iterate through the MAUDE results and write them into the output excel file
        for device in results.values():
            # Only write studies into the file which have not yet been added
            worksheet.cell(row=row, column=1, value=device["Database"])
            worksheet.cell(row=row, column=2, value=device["Device Name"])
            worksheet.cell(row=row, column=3, value=device["K Number"])
            worksheet.cell(row=row, column=4, value=device["Applicant"])

            row += 1

    else:
        # Write data from Recall database
        headers = [
            "Product Code",
            "Database",
            "Event Date",
            "Manufacturer",
            "Brand Name", 
            "PMA/PMN Number", 
            "Date FDA Received",
            "Manufacturer Reason for Recall"
            "FDA Determined Cause"
        ]

        # Write headers to the output Excel
        for col, header in enumerate(headers, start=1):
            output_file.active.cell(row=1, column=col, value=header)

        # Iterate through the MAUDE results and write them into the output excel file
        for device in results.values():
            # Only write studies into the file which have not yet been added
            worksheet.cell(row=row, column=1, value=device["Database"])
            worksheet.cell(row=row, column=2, value=device["Device Name"])
            worksheet.cell(row=row, column=3, value=device["K Number"])
            worksheet.cell(row=row, column=4, value=device["Applicant"])

            row+=1

    # Save output to file
    output_file.save(output_path)
          






def main() -> None:
    # Get user input for year to search
    # Remain in while loop until a valid year is input
    while True:
        year = input("Enter the year for which you would like to gather data: ").strip()

        try:
            year = int(year)

            current_year = datetime.now().year

            if 2000 < year <= current_year:
                break
            else:
                print(f"Invalid year. Please enter a year between 2001 and {current_year}.")

        except ValueError:
            print("Invalid input. Please enter a numeric year.")

    # Get user input for month to search
    # Remain in while loop until a valid month is input
    while True:
            month = input("Enter the month (numeric) for which you would like to gather data: ").strip()
    
            try:
                month = int(month)
        
                if 0 < month <= 12:
                    break
                else:
                    print(f"Invalid year. Please enter a month between 1 and 12.")
    
            except ValueError:
                print("Invalid input. Please enter a numeric month between 1 and 12.")

    
    print(f"Gathering Adverse Event and Recall data from {month}/{year}.")


    MAUDE_results = query_MAUDE(month, year)

    recall_results = query_recall(month, year)



    if MAUDE_results == {}:
        print("No results found in the FDA MAUDE database")
    if recall_results == {}:
        print("No results found in the FDA Recall database")

    if MAUDE_results == {} and recall_results == {}:
        print("No results found in FDA MAUDE or FDA Recall databases")
        sys.exit()


 

    MAUDE_output_path = Path("Output") / f"{month}_{year}_MAUDE.xlsx"
    recall_output_path = Path("Output") / f"{month}_{year}_Recall.xlsx"

    # Create Output directory if it doesn't exist
    MAUDE_output_path.parent.mkdir(parents=True, exist_ok=True)

    print("\nWriting data to output folder....")

    # # Create new workbook (overwrites existing file)
    # MAUDE_output_file = Workbook()
    # recall_output_file = Workbook()
    
    # # Get active worksheet
    # MAUDE_worksheet = MAUDE_output_file.active

    
    # # Set worksheet title
    # worksheet.title = f"{month}_{year}_Recall"
    
    # Write column headers
    # headers = [
    #     "Database",
    #     "Device Name",
    #     "K Number",
    #     "Applicant",
    # ]

    # for col, header in enumerate(headers, start=1):
    #     output_file.active.cell(row=1, column=col, value=header)
    
    # row = 3

    # # Iterate through the MAUDE results and write them into the output excel file
    # for device in MAUDE_results.values():
    #     # Only write studies into the file which have not yet been added
    #     worksheet.cell(row=row, column=1, value=device["Database"])
    #     worksheet.cell(row=row, column=2, value=device["Device Name"])
    #     worksheet.cell(row=row, column=3, value=device["K Number"])
    #     worksheet.cell(row=row, column=4, value=device["Applicant"])
    


    # # Iterate through the recall results  and write them into the output excel file
    # for device in fda_pma_results.values():
    #         # Only write studies into the file which have not yet been added
    #         if device["K Number"] in new_devices:
    #             worksheet.cell(row=row, column=1, value=device["Database"])
    #             worksheet.cell(row=row, column=2, value=device["Device Name"])
    #             worksheet.cell(row=row, column=3, value=device["K Number"])
    #             worksheet.cell(row=row, column=4, value=device["Applicant"])
        
    #             row += 1

    # # Save output to file
    # output_file.save(output_path)

    # Will need to update to write EUDAMED data to output file
    
    print(f"\nExcel file successfully saved to: {output_path.resolve()}")



if __name__ == "__main__":
    main()