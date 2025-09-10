import pandas as pd

def check_unmatched_paths(path_matrix_excel, merged_excel):
    df_path = pd.read_excel(path_matrix_excel, sheet_name="Path Matrix")
    df_merged = pd.read_excel(merged_excel, sheet_name="Merged Output")

    path_values = set(df_path["PATH"].dropna().astype(str).str.strip().str.lower())
    task_values = set(df_merged["Process / Task"].dropna().astype(str).str.strip().str.lower())

    unmatched = sorted(p for p in path_values if p not in task_values)

    print("\nVerifica corrispondenza PATH:")
    if unmatched:
        print(f"{len(unmatched)} PATH non trovati nella colonna 'Process / Task':")
        for p in unmatched:
            print(f" - {p}")
    else:
        print("Tutti i PATH hanno una corrispondenza in 'Process / Task'")
