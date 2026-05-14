import pandas as pd

files = [
    "file1.xlsx",
    "file2.xlsx"
]

search_id = input("Enter ID to search: ").strip()
all_matches = []
for file in files:
    print(f"Searching in {file}...")
    excel = pd.ExcelFile(file)
    for sheet_name in excel.sheet_names:
        df = pd.read_excel(
            file,
            sheet_name=sheet_name,
            dtype=str
        )
        id_column = "id"
        if id_column not in df.columns:
            print(f"ID column not found in {sheet_name}")
            continue
        matches = df[
            df[id_column].str.strip() == search_id
        ]
        if not matches.empty:
            matches = matches.copy()
            matches["Source File"] = file
            matches["Source Sheet"] = sheet_name
            all_matches.append(matches)

if all_matches:
    result = pd.concat(
        all_matches,
        ignore_index=True
    )

    result.to_excel(
        "search_results.xlsx",
        index=False
    )
    print("\nMatching rows saved in search_results.xlsx")

else:
    print("\nNo matching ID found.")