import pandas as pd
import os

# Verbatim reference to your new file
FILE_NAME = "Detailed_AI_Knowledge_Tracker_Template_2.xlsx"

def append_to_excel():
    if not os.path.exists(FILE_NAME):
        print(f"Error: '{FILE_NAME}' not found in the current directory.")
        return

    # 1. Read the Excel file first to get the EXACT column names
    try:
        df = pd.read_excel(FILE_NAME)
        valid_columns = df.columns.tolist()
    except Exception as e:
        print(f"Error reading the excel file: {e}")
        return

    print("=========================================")
    print("🤖 AI Knowledge Tracker Automator (V2)")
    print("=========================================")
    print("Paste your information below.")
    print("Type 'DONE' on a new line and press Enter when you are finished:")
    print("-----------------------------------------")
    
    lines = []
    while True:
        try:
            line = input()
            if line.strip().upper() == 'DONE':
                break
            lines.append(line)
        except EOFError:
            break

    new_data = {col: "" for col in valid_columns}
    current_key = None
    
    for line in lines:
        stripped_line = line.strip()
        if not stripped_line:
            continue # Skip blank lines
            
        # Check if the line is exactly a column name (like "What is it?")
        if stripped_line in valid_columns:
            current_key = stripped_line
            continue
            
        # Check if the line starts with a column name followed by a colon (like "Date: 28-Jun-2026")
        found_key = False
        for col in valid_columns:
            if stripped_line.startswith(col + ":"):
                current_key = col
                # Extract the value part after the colon
                value = stripped_line[len(col)+1:].strip()
                if value:
                    new_data[current_key] = value
                found_key = True
                break
                
        if found_key:
            continue
            
        # If it's not a new heading, append the text to the current heading
        if current_key:
            if new_data[current_key]:
                new_data[current_key] += "\n" + stripped_line
            else:
                new_data[current_key] = stripped_line
        else:
            # If no heading has been found yet, we just skip the random text at the top
            pass

    # Clean up empty strings to None (so Excel leaves them blank instead of empty text)
    new_row = {k: (v if v != "" else None) for k, v in new_data.items()}

    # Append the new row to the dataframe
    new_df = pd.DataFrame([new_row])
    # Drop completely empty/all-NA columns before concatenation to avoid Pandas warnings
    df = pd.concat([df, new_df.dropna(axis=1, how='all')], ignore_index=True)
    
    # Save back to Excel
    try:
        df.to_excel(FILE_NAME, index=False)
        print(f"\n✅ Success! Information successfully added to {FILE_NAME}.")
        
        # Quick summary of what was found
        print("\nFound data for the following headings:")
        for k, v in new_row.items():
            if v is not None:
                print(f"  - {k}")
                
    except Exception as e:
        print(f"\n❌ Error saving to the excel file. Make sure the file is CLOSED in Excel! Error: {e}")

if __name__ == "__main__":
    append_to_excel()