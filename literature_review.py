# This python file takes in an excel file containing literature review data

# This program assumes that the literature review sheet column names include: Anatomic Application, Study Name

# This program queries the following databases:
    # Pubmed/Medline
    # Embase- have to have paid account
    # Cochrane- have to have paid account
    # Google Scholar- has to use 3rd party API


# This program outputs a list of clinical reviews which do not already exist in existing research Excel sheets

# This program is meant to be used in combination with a manual search

import requests
import pandas as pd
import openpyxl
from openpyxl import Workbook
import sys
import unicodedata
import re
import serpapi
from datetime import date
from pathlib import Path

#Map of all anatomic applications to the search parameters used
# Update this to accomodate multiple search terms. Format as 'number of search terms, search term 1, search term 2, ...)
search_term_map = {
    # Add all other anatomical applications here
    "ankle fusion":'(((fusion) OR (arthrodesis)) AND ((ankle) OR (talus) OR (calcaneus) OR (tibia) OR (tibial) OR (TTC)) AND ((PEKK) OR (PEEK) OR (polymer) OR (3D print) or (3D) OR (custom))) NOT (plate) NOT (in vitro) NOT (in vivo) NOT (animal studies)',

}

# Key words: Anatomic Application, "PEKK" or "PEEK", and "Anatomy (long bone)" and "selective laser sintering" and "3D print" not "in vitro", not "in vivo", not "animal studies", not "plates"
# Article Types: Case Reports, Clinical Studies, Comparative Studies


"""Gets the search term based on the user input anatomic application

    Args:
        anatomy: Anatomic application provided by the user

    Returns:
        The cooresponding search term
"""
def get_search_term(anatomy: str) -> str:
    return search_term_map[anatomy]





"""Queries PubMed database using the API and prints results

    Args:
        anatomy: Anatomic application provided by the user
        year: The number of years to include in the search, provided by the user

    Returns:
        Nested dictionary containing search results

    Raises:
        Checks status of the query. 
"""
def query_pubmed(anatomy: str, year: int) -> dict:
    # PubMed database endpoint
    BASE_URL = "https://eutils.ncbi.nlm.nih.gov/entrez/eutils/esearch.fcgi"

    search_term = get_search_term(anatomy)

    # Search query; last user specified years and specified article types
    query = 'db=pubmed&term=' + search_term.replace(" ", "+") + f'+AND+(("last+{year}+years"[Date+-+Publication]))+AND+(Case+Reports[Publication+Type]+OR+Clinical+Study[Publication+Type]+OR+Comparative+Study[Publication+Type])&retmax=100&retmode=json'

    URL = url = BASE_URL + "?" + query

    response = requests.get(url)
    response.raise_for_status()
    data = response.json()

    # Retrieve PubMed IDs
    pmids = data.get("esearchresult", {}).get("idlist", [])

    print("\nTotal number of results in PubMed database:", data.get("esearchresult", {}).get("count", "N/A"))
    print()


    # Retrieve article details
    if pmids:
        fetch_url = "https://eutils.ncbi.nlm.nih.gov/entrez/eutils/efetch.fcgi"

        fetch_params = {
            "db": "pubmed",
            "id": ",".join(pmids),
            "retmode": "xml"
        }

        fetch_response = requests.get(fetch_url, params=fetch_params)
        fetch_response.raise_for_status()

        import xml.etree.ElementTree as ET

        root = ET.fromstring(fetch_response.content)

        # Output dictionary to compare excel sheet against
        output_dict = {}

        for i, article in enumerate(root.findall(".//PubmedArticle"), start=1):

            title = article.findtext(".//ArticleTitle", default="N/A")
            pmid = article.findtext(".//PMID", default="N/A")
            abstract = " ".join(
                element.text or ""
                for element in article.findall(".//Abstract/AbstractText")
            )


        
            # Authors
            authors = []

            for author in article.findall(".//AuthorList/Author"):

                last_name = author.findtext("LastName", default="")
                fore_name = author.findtext("ForeName", default="")
                collective_name = author.findtext("CollectiveName", default="")

                if collective_name:
                    authors.append(collective_name)

                elif last_name or fore_name:
                    authors.append(f"{fore_name} {last_name}".strip())

            authors = "; ".join(authors) if authors else "N/A"

            # Publication date
            pub_date = article.find(".//JournalIssue/PubDate")

            publication_date = "N/A"

            if pub_date is not None:

                year_value = pub_date.findtext("Year", default="")
                month_value = pub_date.findtext("Month", default="")
                day_value = pub_date.findtext("Day", default="")

                if year_value:
                    publication_date = " ".join(
                        value for value in
                        [year_value, month_value, day_value]
                        if value
                    )
                else:
                    publication_date = pub_date.findtext(
                        "MedlineDate",
                        default="N/A"
                    )

            link = f"https://pubmed.ncbi.nlm.nih.gov/{pmid}/"

            # Creates a dictionary of dictionaries
            output_dict[i] = {
                "Article Title": title,
                "PMID": pmid,
                "Abstract": abstract,
                "Authors": authors,
                "Publish Date": publication_date,
                "Link": link
            }

        return output_dict



"""Queries Google Scholar database using the API and prints results

    Args:
        anatomy: Anatomic application provided by the user
        year: The number of years to include in the search, provided by the user

    Returns:
        Nested dictionary containing search results
"""
def query_google_scholar(anatomy: str, year: int) -> dict:
    #Establish the client to connect to serpapi
    client = serpapi.Client(api_key="448f7a1fe4cfd625e68c17d08199dd27056fd706304d4128c611bfc4b15b9bfd")
    ylo = date.today().year - year

    #Get search term based on anatomy
    search_term = get_search_term(anatomy)

    # Output dictionary to compare excel sheet against
    output_dict = {}

    # Retrieve 3 pages of 20 results each
    for start in [0, 20, 40]:

        results = client.search({
            "engine": "google_scholar",
            "q": search_term,
            "as_ylo": ylo,
            "num": 20,
            "start": start
        })

        # Check for SerpApi errors
        if "error" in results:
            print("SerpApi Error:", results["error"])
            sys.exit(1)

        organic_results = results.get("organic_results") or []

        # Stop if no more results are available
        if not organic_results:
            break    

        # Add results to output dictionary
        for paper in organic_results:

            title = paper.get("title", "N/A")

            # Extract publication year
            publication_summary = paper.get("publication_info", {}).get("summary", "")
            
            year_match = re.search(r'\b(19|20)\d{2}\b', publication_summary)
            
            publication_date = year_match.group(0) if year_match else "N/A"

            # Avoid duplicate articles based on title
            if any(
                format_title(article["Article Title"]) == format_title(title)
                for article in output_dict.values()
            ):
                continue

            i = len(output_dict) + 1

            output_dict[i] = {
                "Article Title": title,
                "PMID": "N/A",
                "Abstract": "N/A",
                "Authors": paper.get("publication_info", {}).get("summary", "N/A"),
                "Publish Date": publication_date,
                "Link": paper.get("link", "N/A")
            }

            # Stop once 50 unique papers have been collected
            if len(output_dict) >= 50:
                break



    print(f"Total number of results in Google Scholar database: {len(output_dict)}")

    return(output_dict)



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
        filepath = input("Enter the complete literature review Excel file path: ")
        
        try:
            data = pd.read_excel(filepath, sheet_name="Clinical Studies")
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


    # Get user input for anatomic application
    # Remain in while loop until a valid application is input
    while True:
        anatomy = input("Enter the anatomic application you wish to search for: ").lower().strip()

        if anatomy in search_term_map:
            break
        else:
            print("Invalid anatomic application entered.")

    # Get user input for the number of years to include in the search
    # Remain in while loop until a valid number is input
    while True:
        years = input("Enter the number of years you would like to search: ")
        try:
            years = int(years)

            if years <= 0:
                print("Please a value greater than 0.")
            elif years >=100:
                print("Please a value less than 100.")
            else: 
                break
        except ValueError:
            print("Please enter a valid number.")
    
    print(f"\n\n\nGathering results for {anatomy} for the past {years} years.")


    # This line pulls all of the study names from the lit review folder
    study_names = data.iloc[:, 1].tolist()


    # Update the study names in the list to be standardized
    study_names = [format_title(item) for item in study_names]


    pubmed_results = query_pubmed(anatomy, years)
    google_scholar_results = query_google_scholar(anatomy, years)

    if pubmed_results == {}:
        print("No results found in the PubMed database")

    if google_scholar_results == {}:
        print("No results found in the Google Scholar database")

    if pubmed_results == {} and google_scholar_results == {}:
        print("No results found in Google Scholar or PubMed")
        sys.exit()

    #Create a list of all article titles in the PubMed results
    pubmed_results_titles = [
        article["Article Title"]
        for article in pubmed_results.values()
    ]

    #Create a list of all article titles in the Google Scholar results
    google_scholar_results_titles = [
        article["Article Title"]
        for article in google_scholar_results.values()
    ]

    # Initalize empty list for titles of new studies
    new_studies = []
    new_studies_pubmed = []

    formatted_pubmed_titles = []
    for item in pubmed_results_titles:
        formatted_pubmed_titles.append(format_title(item))

    # Iterate through the list of PubMed results
    for i, item in enumerate(formatted_pubmed_titles):
        # If the article title does not appear in the list of already documented clinical studies, then add it 
        if item not in study_names:
            new_studies.append(pubmed_results_titles[i])
            new_studies_pubmed.append(item)


    formatted_google_scholar_titles = []
    for item in google_scholar_results_titles:
        formatted_google_scholar_titles.append(format_title(item))
    

    # Iterate through the list of PubMed results
    for item in google_scholar_results_titles:
        item_formatted = format_title(item)
        # If the article title does not appear in the list of already documented clinical studies, then add it 
        if item_formatted not in study_names and item_formatted not in formatted_pubmed_titles:
            new_studies.append(item)

    # Print the number of new studies
    num_new_studies = len(new_studies)
    print(f"\n{num_new_studies} new studies found. \n")

    current_date = date.today()
    output_path = Path("Output") / f"{anatomy.replace(' ', '_')}_{current_date}_LitReview.xlsx"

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
        "Article Title",
        "Authors",
        "Publish Date",
        "PMID",
        "Abstract",
        "Link"
    ]

    for col, header in enumerate(headers, start=1):
        output_file.active.cell(row=1, column=col, value=header)

    row = 2

    # Iterate through the pubmed results, select only new studies found, and write them into the output excel file
    for article in pubmed_results.values():
        # Only write studies into the file which have not yet been added
        if article["Article Title"] in new_studies:

            worksheet.cell(row=row, column=1, value="PubMed")
            worksheet.cell(row=row, column=2, value=article["Article Title"])
            worksheet.cell(row=row, column=3, value=article["Authors"])
            worksheet.cell(row=row, column=4, value=article["Publish Date"])
            worksheet.cell(row=row, column=5, value=article["PMID"])
            worksheet.cell(row=row, column=6, value=article["Abstract"])
            worksheet.cell(row=row, column=7, value=article["Link"])

            row += 1
    
    # Iterate through the pubmed results, select only new studies found, and write them into the output excel file
    for article in google_scholar_results.values():
        # Only write studies into the file which have not yet been added
        if article["Article Title"] in new_studies:
    
            worksheet.cell(row=row, column=1, value="Google Scholar")
            worksheet.cell(row=row, column=2, value=article["Article Title"])
            worksheet.cell(row=row, column=3, value=article["Authors"])
            worksheet.cell(row=row, column=4, value=article["Publish Date"])
            worksheet.cell(row=row, column=5, value=article["PMID"])
            worksheet.cell(row=row, column=6, value=article["Abstract"])
            worksheet.cell(row=row, column=7, value=article["Link"])
    
            row += 1




    # Save output to file
    output_file.save(output_path)

    print(f"\nExcel file successfully saved to: {output_path.resolve()}")

if __name__ == "__main__":
    main()