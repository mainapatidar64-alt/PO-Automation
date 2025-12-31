import pandas as pd

data = {
    "LineNumber": [6, 10],
    "LineType": ["Goods", "Goods"],
    "Description": ["HPE MSA 2052 SAN DC SFF Storage (Simplified)", "Another Item"],
    "CategoryCode": ["DATA CENTRE-HARDWARE", "HARDWARE"],
    "UOM": ["Lot", "Numbers"],
    "UOMCode": ["NOS", "NOS"],
    "Quantity": [2, 5],
    "Price": [1650000, 1000],
    "Category": ["DATA CENTRE-HARDWARE", "HARDWARE"],
    "Item": ["Q1J03A", "X123"],
    "NegotiatedFlag": ["FALSE", "TRUE"]
}

df = pd.DataFrame(data)
df.to_excel("sample_po_lines.xlsx", index=False)
print("sample_po_lines.xlsx created.")
