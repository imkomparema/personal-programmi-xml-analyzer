from analyzer.path_parser import parse_paths_from_folder
from analyzer.export_csv import export_path_matrix_to_csv
from analyzer.export_excel import export_path_matrix_to_excel
from analyzer.merge_excel import merge_with_services_decomposition
from analyzer.check_path import check_unmatched_paths

def main():
    folder = "XML"
    path_map = parse_paths_from_folder(folder)

    # Raccolta e ordinamento dei file
    all_files_set = set()
    for paths in path_map.values():
        for f in paths:
            all_files_set.add(f)
    all_files = sorted(list(all_files_set), key=str.lower)

    # Ordinamento dei path
    all_paths = sorted(path_map.keys(), key=str.lower)

    # Log a console: mappa path → file
    print("\nPATH MAP")
    for path in all_paths:
        print(f"\n {path}")
        for filename in sorted(path_map[path], key=str.lower):
            print(f"   - {filename}")
    print("\nFINE LOG\n")

    # Controllo path presenti in tutti i file
    print("PATH PRESENTI IN TUTTI I FILE")
    paths_in_all_files = []
    for path in all_paths:
        files_for_path = path_map[path]
        if all(f in files_for_path for f in all_files):
            paths_in_all_files.append(path)
            print(f"✓ {path}")

    if not paths_in_all_files:
        print("Nessun path è presente in tutti i file.")
    print("")

    # Esportazione CSV ed Excel
    export_path_matrix_to_csv(path_map, all_files, "output.csv")
    export_path_matrix_to_excel(path_map, all_files, all_paths, "output.xlsx")

    merge_with_services_decomposition(
        path_matrix_excel="output.xlsx",
        decomposition_excel="services decomposition.xlsx",
        output_excel_path="merged_output.xlsx"
    )

    check_unmatched_paths("output.xlsx", "merged_output.xlsx")

if __name__ == "__main__":
    main()

