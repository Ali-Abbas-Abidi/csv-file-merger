import pandas as pd
import os

# Create dummy data
data1 = {
    'Name': ['Alice', 'Bob', 'Charlie'],
    'Age': [25, 30, 35],
    'City': ['New York', 'London', 'Paris']
}

data2 = {
    'Name': ['David', 'Alice'], # Alice is a duplicate
    'Age': [40, 25],
    'City': ['Berlin', 'New York']
}

data3 = {
    'Name': ['Eve'],
    'Age': [22],
    'City': ['Tokyo'],
    'Country': ['Japan'] # Extra column
}

# Ensure directory exists
os.makedirs('sample_data', exist_ok=True)

# Save files
pd.DataFrame(data1).to_csv('sample_data/file1.csv', index=False)
pd.DataFrame(data2).to_csv('sample_data/file2.csv', index=False)
pd.DataFrame(data1).to_excel('sample_data/file1_copy.xlsx', index=False) # Identical content as file1.csv
pd.DataFrame(data3).to_excel('sample_data/file3.xlsx', index=False)

print("Sample data generated in 'sample_data' folder.")
