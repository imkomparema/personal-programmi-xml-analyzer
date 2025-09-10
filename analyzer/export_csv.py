import csv

def export_path_matrix_to_csv(path_to_files: dict, all_files: list, output_file: str):
    all_paths = sorted(path_to_files.keys())
    all_files = sorted(all_files)

    with open(output_file, mode='w', newline='') as csvfile:
        writer = csv.writer(csvfile)

        header = ["PATH"] + all_files
        writer.writerow(header)

        for path in all_paths:
            row = [path]
            for f in all_files:
                row.append("✓" if f in path_to_files[path] else "")
            writer.writerow(row)

    print(f"File CSV generato: {output_file}")
