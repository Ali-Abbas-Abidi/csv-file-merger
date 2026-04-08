import pandas as pd
import os

# Folder where your Excel files are
folder_path = r"D:\call center data 2\Dentists"

# Empty list to store data
all_data = []

# Loop through all files
for file in os.listdir(folder_path):
    if file.endswith(".csv"):
        file_path = os.path.join(folder_path, file)
        
        # Read CSV file
        df = pd.read_csv(file_path)
        
        # Add to list
        all_data.append(df)

if not all_data:
    print("No CSV files found in the folder!")
else:
    # Combine all data into one DataFrame
    combined_df = pd.concat(all_data, ignore_index=True)

    # Save to new Excel file
    combined_df.to_excel("combined_output.xlsx", index=False)
    print("All CSV files combined successfully!")
