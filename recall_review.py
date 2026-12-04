# Searches Recall Enforcement Reports database and Adverse Events FDA databases


#Additional info needed: 

    #Recall:
        #How do you want to filter?
        #What info do you want to print

    #Adverse Events:
        #How do you want to filter?
        #What info do you want to print

# R&D uses same product codes as CMF to search. Compare the failures to existing FMEAs. 
# Does R&D store relevant recalls/adverse events in their own excel? How is that info formatted.




import requests


# openFDA device endpoint: recall enforcement
BASE_URL_RECALL = "https://api.fda.gov/device/enforcement.json"

# Search term; searches for all product codes in the list. Product codes do not apply here. Available fields: https://open.fda.gov/apis/device/enforcement/searchable-fields/
# query_fda = 'search=' + '+'.join(['product_code:"' + code + '"' for code in product_codes]) + '&limit=100'
query_recall = 'search=' + '&limit=100'


url_recall = f"{BASE_URL_RECALL}?{query_recall}"

response_recall = requests.get(url_recall)
data_recall = response_recall.json()

print("Total records:", data_recall.get("meta", {}).get("results", {}).get("total", "N/A"))
print()

#These may be the only fields I am able to print out. Uncertain.
for item in data_recall.get("results", []):
    print("Event ID:", item.get("event_id"))
    print("Status:", item.get("status"))
    print("Initial Firm Notification:", item.get("initial_firm_notification"))
    print("Recall Initiation Date:", item.get("recall_initiation_date"))

    print("-" * 40)






# openFDA device endpoint: adverse events
BASE_URL_EVENT = "https://api.fda.gov/device/event.json"

# Search term; searches for all product codes in the list. Product codes do not apply here. Available fields: https://open.fda.gov/apis/device/enforcement/searchable-fields/
# query_fda = 'search=' + '+'.join(['product_code:"' + code + '"' for code in product_codes]) + '&limit=100'
query_event = 'search=' + '&limit=100'


url_event = f"{BASE_URL_EVENT}?{query_event}"

response_event = requests.get(url_event)
data_event = response_event.json()

print("Total records:", data_event.get("meta", {}).get("results", {}).get("total", "N/A"))
print()

#These may be the only fields I am able to print out. Uncertain.
for item in data_event.get("results", []):
    print("Report Number:", item.get("report_number"))
    print("Device:", item.get("device"))
    print("Manufacturer:", item.get("manufacturer_name"))

    print("-" * 40)