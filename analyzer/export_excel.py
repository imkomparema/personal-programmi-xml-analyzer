from openpyxl import Workbook
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter
import re
import pandas as pd

def export_path_matrix_to_excel(path_to_files: dict, all_files: list, all_paths: list, output_file: str):

    # Estrazione dinamica della città dal nome file (ultima parola maiuscola)
    def extract_city_dynamic(filename):
        tokens = re.findall(r'[A-Z]{4,}', filename.upper())
        return tokens[-1] if tokens else "ZZZ"

    # Estrazione tipo programma (es. 'mmi', 'qs', 'rdm', ecc.)
    def extract_program_type(filename):
        match = re.search(r'programmi-([a-z]+)', filename.lower())
        return match.group(1) if match else "altro"

    # Ordinamento dei file per città, poi per nome file
    all_files = sorted(all_files, key=lambda f: (extract_city_dynamic(f), f.lower()))

    # Costruzione dell’elenco di tutti i tipi di programma presenti
    program_types = sorted({extract_program_type(f) for f in all_files})

    wb = Workbook()
    ws = wb.active
    ws.title = "Path Matrix"

    header_font = Font(bold=True, size=12)
    vertical_alignment = Alignment(textRotation=90, horizontal="center", vertical="bottom")

    # Intestazioni
    ws.cell(row=1, column=1, value="PATH").font = header_font
    ws.cell(row=1, column=2, value="Totale impianti").font = header_font
    ws.column_dimensions["A"].width = max(len(p) for p in all_paths) + 4
    ws.column_dimensions["B"].width = 18

    # Intestazioni colonne per tipo programma
    for i, prog_type in enumerate(program_types):
        cell = ws.cell(row=1, column=3 + i, value=prog_type.upper())
        cell.font = header_font
        ws.column_dimensions[get_column_letter(3 + i)].width = len(prog_type) + 4

    start_file_col = 3 + len(program_types)

    # Intestazioni file (ruotate)
    for col_idx, filename in enumerate(all_files, start=start_file_col):
        cell = ws.cell(row=1, column=col_idx, value=filename)
        cell.font = header_font
        cell.alignment = vertical_alignment
        ws.column_dimensions[get_column_letter(col_idx)].width = 4

    # Imposta altezza riga 1 per testi verticali
    max_len = max(len(f) for f in all_files)
    ws.row_dimensions[1].height = max(70, max_len * 6.5)  

    # Dati
    for row_idx, path in enumerate(all_paths, start=2):
        ws.cell(row=row_idx, column=1, value=path)
        file_hits = {f for f in all_files if f in path_to_files.get(path, [])}
        count = len(file_hits)

        # Totale impianti centrato
        total_cell = ws.cell(row=row_idx, column=2, value=count)
        total_cell.alignment = Alignment(horizontal="center", vertical="center")

        # per i tipi di programma
        hits_by_type = {ptype: False for ptype in program_types}
        for f in file_hits:
            ptype = extract_program_type(f)
            hits_by_type[ptype] = True

        for i, ptype in enumerate(program_types):
            if hits_by_type[ptype]:
                ws.cell(row=row_idx, column=3 + i, value="✓")

        # ✓ per ogni file
        for col_idx, filename in enumerate(all_files, start=start_file_col):
            if filename in file_hits:
                ws.cell(row=row_idx, column=col_idx, value="✓")

    # Secondo foglio: Path con un solo impianto
    ws_single = wb.create_sheet("Path singoli")

    # Intestazioni
    ws_single["A1"] = "PATH"
    ws_single["B1"] = "File"
    ws_single["A1"].font = header_font
    ws_single["B1"].font = header_font
    ws_single.column_dimensions["A"].width = max(len(p) for p in all_paths) + 4
    ws_single.column_dimensions["B"].width = 40

    row_idx = 2
    for path in all_paths:
        files_present = [f for f in all_files if f in path_to_files.get(path, [])]
        if len(files_present) == 1:
            ws_single.cell(row=row_idx, column=1, value=path)
            ws_single.cell(row=row_idx, column=2, value=files_present[0])
            row_idx += 1
    
    # Terzo foglio: Top 5 PATH più usati
    ws_top5 = wb.create_sheet("Top 5 PATH")

    # Intestazioni
    ws_top5["A1"] = "PATH"
    ws_top5["B1"] = "Totale impianti"
    ws_top5["A1"].font = header_font
    ws_top5["B1"].font = header_font
    ws_top5.column_dimensions["A"].width = max(len(p) for p in all_paths) + 4
    ws_top5.column_dimensions["B"].width = 20

    # Calcolo totali
    path_totals = []
    for path in all_paths:
        count = len(path_to_files.get(path, []))
        path_totals.append((path, count))

    # Ordina decrescente e prendi i primi 5
    top5 = sorted(path_totals, key=lambda x: x[1], reverse=True)[:5]

    # Scrivi i dati
    for row_idx, (path, total) in enumerate(top5, start=2):
        ws_top5.cell(row=row_idx, column=1, value=path)
        ws_top5.cell(row=row_idx, column=2, value=total)

    # Salvataggio file
    wb.save(output_file)
    print(f"File Excel generato: {output_file}")