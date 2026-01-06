import tkinter as tk
from tkinter import filedialog, simpledialog, messagebox

import win32com.client as win32


def is_number(v) -> bool:
    try:
        if v is None:
            return False
        if isinstance(v, bool):  # evita True/False virar número
            return False
        float(v)
        return True
    except Exception:
        return False


def somar_sem_atraso(ws, start_row=19, end_row=1913) -> float:
    soma = 0.0
    for r in range(start_row, end_row + 1):
        vL = ws.Cells(r, "L").Value
        if is_number(vL) and float(vL) == 0.0:
            cellE = ws.Cells(r, "E")
            vE = cellE.Value
            # No Excel COM, Font.Bold pode ser True/False/None
            boldE = bool(cellE.Font.Bold)
            if is_number(vE) and not boldE:
                soma += float(vE)
    return soma


def somar_com_atraso(ws, start_row=19, end_row=1913) -> float:
    soma = 0.0
    for r in range(start_row, end_row + 1):
        vL = ws.Cells(r, "L").Value
        if is_number(vL) and float(vL) > 0.0:
            cellE = ws.Cells(r, "E")
            vE = cellE.Value
            boldE = bool(cellE.Font.Bold)
            if is_number(vE) and not boldE:
                soma += float(vE)
    return soma


def main():
    root = tk.Tk()
    root.withdraw()

    path = filedialog.askopenfilename(
        title="Selecione a planilha (.xlsm)",
        filetypes=[("Excel", "*.xlsm *.xlsx *.xls"), ("Todos os arquivos", "*.*")]
    )
    if not path:
        return

    excel = win32.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False

    wb = None
    try:
        wb = excel.Workbooks.Open(path, ReadOnly=True)

        # lista abas
        sheet_names = [wb.Worksheets(i).Name for i in range(1, wb.Worksheets.Count + 1)]
        sheet_name = simpledialog.askstring(
            "Aba",
            "Digite o nome da aba:\n\n" + "\n".join(sheet_names)
        )
        if not sheet_name:
            return

        ws = wb.Worksheets(sheet_name)

        # intervalo (padrão igual ao seu)
        start_row = simpledialog.askinteger("Linha inicial", "Linha inicial (padrão 19):", initialvalue=19)
        end_row = simpledialog.askinteger("Linha final", "Linha final (padrão 1913):", initialvalue=1913)

        if not start_row or not end_row or end_row < start_row:
            messagebox.showerror("Erro", "Intervalo inválido.")
            return

        sem_atraso = somar_sem_atraso(ws, start_row, end_row)
        com_atraso = somar_com_atraso(ws, start_row, end_row)

        texto = (
            f"Arquivo: {path}\n"
            f"Aba: {ws.Name}\n"
            f"Intervalo: E{start_row}:E{end_row} e L{start_row}:L{end_row}\n\n"
            f"Soma SEM atraso (L=0, E não-negrito): {sem_atraso:,.2f}\n"
            f"Soma COM atraso (L>0, E não-negrito): {com_atraso:,.2f}\n"
        )

        messagebox.showinfo("Resultados", texto)

    except Exception as e:
        messagebox.showerror("Erro", f"Falha ao processar:\n\n{e}")
    finally:
        try:
            if wb is not None:
                wb.Close(SaveChanges=False)
        except Exception:
            pass
        excel.Quit()


if __name__ == "__main__":
    main()
