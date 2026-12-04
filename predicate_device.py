# This python file takes in an excel file containing predicate device data

# This program assumes that the predicate device sheet column names include: Anatomic Application, Manufacturer, and Product Name

# This program queries the following databases:
    # BfARM- This is the German database - does not query
    # MHRA PARD - Does not have an API....
    # EUDAMED
    # FDA
        # 510k
        # PMA

# This program outputs a list of predicate devices which do not already exist in existing research Excel sheet

# This program is meant to be used in combination with a manual search

# UPDATE TO PARSE FOR COMMA SEPARATED K NUMBERS

import requests
import sys
import pandas as pd
from openpyxl import Workbook
import unicodedata
import re
from datetime import date
from pathlib import Path

#FDA product codes map
product_code_map = {
    "ankle fusion":'product_code:SAI+product_code:PLF+product_code:OYR',
    # Add all other anatomical applications here
}


emdn_term_map = {
    "ankle fusion":'SAI+PLF+OYR',
    # Add all other anatomical applications here
}


"""Queries FDA 510K database using the API

    Args:
        anatomy: Anatomic application provided by the user

    Returns:
        Nested dictionary containing search results
"""
def query_510k(anatomy: str) -> dict:
    # openFDA device endpoint: device 510(k) clearances
    BASE_URL = "https://api.fda.gov/device/510k.json"

    query = 'search=' + product_code_map[anatomy] + '&limit=100'

    url = f"{BASE_URL}?{query}"

    response = requests.get(url)
    data = response.json()

    print("Total number of 510k results:", data.get("meta", {}).get("results", {}).get("total", "None"))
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



"""Queries FDA PMA database using the API

    Args:
        anatomy: Anatomic application provided by the user

    Returns:
        Nested dictionary containing search results
"""
def query_pma(anatomy: str) -> dict:
    # openFDA device endpoint: device Pre-Market Approvals
    BASE_URL = "https://api.fda.gov/device/pma.json"

    # FDA device product codes
    # product_codes = ["SAI", "PLF", "OYR"]

    # Search term; searches for all product codes in the list
    # query = 'search=' + '+'.join(['product_code:"' + code + '"' for code in product_codes]) + '&limit=100'
    query = 'search=' + product_code_map[anatomy] + '&limit=100'

    url = f"{BASE_URL}?{query}"

    response = requests.get(url)
    data = response.json()

    print("Total number of PMA results:", data.get("meta", {}).get("results", {}).get("total", "None"))
    print()

    # Initialize empty dictionary
    output_dict = {}
    
    # Add items to output dictionary
    for i, item in enumerate(data.get("results", [])):
        output_dict[i] = {
            "Database": "FDA PMA",
            "Device Name": item.get("device_name"),
            "K Number": item.get("k_number"),
            "Applicant": item.get("applicant")
        }
    # for item in data.get("results", []):
    #     print("Device Name:", item.get("device_name"))
    #     print("K Number:", item.get("k_number"))
    #     print("Applicant:", item.get("applicant"))
    #     print("-" * 40)

    return output_dict



# WORKING actors example
# BASE_URL = "https://api.datalake.sante.service.ec.europa.eu/eudamed/actors"

# query = 'ACT_COUNTRY_ISO2_CODE=BE&api-version=v1.0&format=json'

# url = BASE_URL + "?" + query

# response = requests.get(url, timeout=60)

# print("Status Code:", response.status_code)
# print("Response:", response.text[:1000])







# # This should work but the eudamed/udi API is currently unavailable due to a service disruption
"""Queries EUDAMED database using the API

    Args:
        anatomy: Anatomic application provided by the user

    Returns:
        Nested dictionary containing search results
"""
def query_eudamed(anatomy: str) -> dict:
    # Have to update this to get the key from the dictionary
    # Split by comma
    # search each term one at a time

    BASE_URL = "https://api.datalake.sante.service.ec.europa.eu/eudamed/udi"

    # # EUDAMED EMDN codes
    emdn_codes = ["P090508", "P090599"]

    # Search first EMDN code
    query1 = 'NOMENCLATURE_CODE=+' + emdn_codes[0] + '&format=json&api-version=v1.0'

    url1 = BASE_URL + "?" + query1

    response1 = requests.get(url1, timeout=60)
    response1.raise_for_status()
    data1 = response1.json()

    # Search second EMDN code
    query2 = 'NOMENCLATURE_CODE=+' + emdn_codes[1] + '&format=json&api-version=v1.0'

    url2 = BASE_URL + "?" + query2

    response2 = requests.get(url2, timeout=60)
    response2.raise_for_status()
    data2 = response2.json()

    # Combine results
    results = data1.get("value", []) + data2.get("value", [])

    print("Total records:", len(results))
    print()

    # Initialize empty dictionary
    output_dict = {}

    # Add items to output dictionary
    for i, item in enumerate(results):
        output_dict[i] = {
            "Database": "EUDAMED",
            "Device Name": item.get("DEVICE_NAME"),
            "Trade Name": item.get("TRADE_NAME"),
            "UDI-DI": item.get("PRIMARY_DI"),
            "Basic UDI": item.get("BASIC_UDI"),
            "Reference": item.get("REFERENCE"),
            "Manufacturer": item.get("MF_NAME"),
            "EMDN Code": item.get("NOMENCLATURE_CODE")
        }

    # for item in results:
    #     print("Device Name:", item.get("DEVICE_NAME"))
    #     print("Trade Name:", item.get("TRADE_NAME"))
    #     print("UDI-DI:", item.get("PRIMARY_DI"))
    #     print("Basic UDI:", item.get("BASIC_UDI"))
    #     print("Reference:", item.get("REFERENCE"))
    #     print("Manufacturer:", item.get("MF_NAME"))
    #     print("EMDN Code:", item.get("NOMENCLATURE_CODE"))
    #     print("-" * 40)

    return output_dict


"""Cleans title to standardize; remove punctuation, make lower

    Args:
        title: Original title

    Returns:
        Standardized title
"""
def format_title(title: str) -> str:
    # Convert to lowercase
    title = title.lower()

    # Normalize Unicode characters
    title = unicodedata.normalize("NFKD", title)

    # Remove punctuation and special characters
    title = re.sub(r'[^\w\s]', '', title)

    # Remove extra whitespace
    title = " ".join(title.split())

    return title


def main() -> None:

    # Get user input for file path
    # Remain in while loop until a valid file path is input
    while True:
        filepath = input("Enter the complete predicate device Excel file path: ")
        
        try:
            data = pd.read_excel(filepath, sheet_name="Products on Market")
            print(f"File path entered is: {filepath}")
            break
        except FileNotFoundError:
            print(f"File not found: {filepath}")
        except ModuleNotFoundError as e:
            print(f"Missing required library: {e}")
        except pd.errors.EmptyDataError:
            print("File is empty")
        except pd.errors.ParserError:
            print("File format is invalid")
        except (TypeError, ValueError) as e:
            print(f"Invalid argument: {e}")
        except Exception as e:
            print(f"Unexpected error: {type(e).__name__}: {e}")

    while True:
        anatomy = input("Enter the anatomic application you wish to search for: ").lower().strip()

        if anatomy in product_code_map:
            break
        else:
            print("Invalid anatomic application entered.")

    
    print(f"Gathering predicate devices for {anatomy}.")

    # Get the names of the predicate devices which have already been found
    # device_names = data.iloc[:, 1].tolist()

    # Get the K numbers of the predicate devices which have already been found
    device_names = []

    for cell in data.iloc[:, 1]:
        if pd.notna(cell):
            # Split comma-separated K numbers and remove whitespace
            k_numbers = str(cell).split(",")

            for k_num in k_numbers:
                k_num = k_num.strip().replace(" ", "")

                if k_num:
                    device_names.append(k_num)

    # Update the device names in the list to be standardized
    # device_names = [format_title(item) for item in device_names]

    fda_510k_results = query_510k(anatomy)

    fda_pma_results = query_pma(anatomy)

    # Uncomment to implement EUDAMED
    # eudamed_results = query_eudamed(anatomy)


    if fda_510k_results == {}:
        print("No results found in the FDA 510k database")
    if fda_pma_results == {}:
        print("No results found in the FDA PMA database")

    if fda_510k_results == {} and fda_pma_results == {}:
        print("No results found in FDA 510K or FDA PMA databases")
        sys.exit()

    # Uncomment to implement EUDAMED
    # if eudamed_results == {}:
    #     print("Mo results found in the EUDAMED database")


    # Create a list of all k numbers in FDA 510k database
    fda_510k_k = [
        k_num_510k["K Number"]
        for k_num_510k in fda_510k_results.values()
    ]

    # Create a list of all k numbers in FDA PMA database
    fda_pma_k = [
        k_num_pma["K Number"]
        for k_num_pma in fda_pma_results.values()
    ]

    # Initialize empty lists for the new devices
    new_devices = []

    # new_devices_formatted = []
    # for item in fda_510k_results:

    # Iterate through the list of 510k K numbers
    for item in fda_510k_k:
            # If the article title does not appear in the list of already documented devices, then add it 
            if item not in device_names:
                new_devices.append(item)
    
    # Iterate through the list of PMA k numbers
    for item in fda_pma_k:
        # If the article title does not appear in the list of already documented devices, then add it 
        if item not in device_names and item not in new_devices:
            new_devices.append(item)


    # Print the new devices
    num_new_dev = len(new_devices)
    print(f"\n{num_new_dev} new devices found. \n")


    current_date = date.today()
    output_path = Path("Output") / f"{anatomy.replace(' ', '_')}_{current_date}_PredicateDev.xlsx"

    # Create Output directory if it doesn't exist
    output_path.parent.mkdir(parents=True, exist_ok=True)

    print("\nWriting data to output folder....")

    # Create new workbook (overwrites existing file)
    output_file = Workbook()
    
    # Get active worksheet
    worksheet = output_file.active
    
    # Set worksheet title
    worksheet.title = f"{anatomy.replace(' ', '_')}_{current_date}"
    
    # Write column headers
    headers = [
        "Database",
        "Device Name",
        "K Number",
        "Applicant",
    ]

    for col, header in enumerate(headers, start=1):
            output_file.active.cell(row=1, column=col, value=header)
    
    row = 3

    # Iterate through the 510k results, select only new devices found, and write them into the output excel file
    for device in fda_510k_results.values():
        # Only write studies into the file which have not yet been added
        if device["K Number"] in new_devices:
            worksheet.cell(row=row, column=1, value=device["Database"])
            worksheet.cell(row=row, column=2, value=device["Device Name"])
            worksheet.cell(row=row, column=3, value=device["K Number"])
            worksheet.cell(row=row, column=4, value=device["Applicant"])
    
            row += 1

    # Iterate through the PMA results, select only new devices found, and write them into the output excel file
    for device in fda_pma_results.values():
            # Only write studies into the file which have not yet been added
            if device["K Number"] in new_devices:
                worksheet.cell(row=row, column=1, value=device["Database"])
                worksheet.cell(row=row, column=2, value=device["Device Name"])
                worksheet.cell(row=row, column=3, value=device["K Number"])
                worksheet.cell(row=row, column=4, value=device["Applicant"])
        
                row += 1

    # Save output to file
    output_file.save(output_path)

    # Will need to update to write EUDAMED data to output file
    
    print(f"\nExcel file successfully saved to: {output_path.resolve()}")



if __name__ == "__main__":
    main()