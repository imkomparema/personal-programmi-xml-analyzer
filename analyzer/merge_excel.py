import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter

def merge_with_services_decomposition(path_matrix_excel, decomposition_excel, output_excel_path):
    # Carica i dati
    df_main = pd.read_excel(path_matrix_excel, sheet_name="Path Matrix")
    df_decomp = pd.read_excel(decomposition_excel)

    # Merge
    df_merged = pd.merge(df_decomp, df_main, how="left", left_on="Process / Task", right_on="PATH")
    df_merged.drop(columns=["PATH"], inplace=True)

    # se colonna C = "NEW (2.0)", azzera le colonne aggiuntive
    decomp_columns = df_decomp.columns.tolist()
    new_rows_mask = df_decomp.iloc[:, 2] == "NEW (2.0)"
    for col in df_merged.columns:
        if col not in decomp_columns:
            df_merged.loc[new_rows_mask, col] = pd.NA

    # Aggiunta "MMI" in 'Component Allocation' se la colonna 'MMI' non è vuota
    if "MMI" in df_merged.columns and "Component Allocation" in df_merged.columns:
        for idx, val in df_merged["MMI"].items():
            if pd.notna(val) and str(val).strip() != "":
                current = str(df_merged.at[idx, "Component Allocation"]).strip()
                if current.lower() in ["", "nan"]:
                    df_merged.at[idx, "Component Allocation"] = "MMI"
                elif "mmi" not in current.lower():
                    df_merged.at[idx, "Component Allocation"] = f"{current}, MMI"

    # Scrivi file Excel
    df_merged.to_excel(output_excel_path, index=False, sheet_name="Merged Output")
    print(f"File Excel finale unificato: {output_excel_path}")

    # Rotazione e stile intestazioni
    wb = load_workbook(output_excel_path)
    ws = wb["Merged Output"]

    # Font intestazione
    header_font = Font(bold=True, size=12)

    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        cell = ws.cell(row=1, column=col_idx)
        cell.font = header_font

        if col_idx >= 17:
            # Testo in verticale: colonna stretta
            ws.column_dimensions[col_letter].width = 4
            cell.alignment = Alignment(textRotation=90, vertical="bottom", horizontal="center")
        else:
            # Colonna normale: calcolo larghezza adattiva
            max_length = 0
            for row in ws.iter_rows(min_col=col_idx, max_col=col_idx):
                for c in row:
                    try:
                        val = str(c.value) if c.value is not None else ""
                        if len(val) > max_length:
                            max_length = len(val)
                    except:
                        pass
            ws.column_dimensions[col_letter].width = max(max_length + 2, 10)

    # Altezza intestazione
    ws.row_dimensions[1].height = 200
    wb.save(output_excel_path)