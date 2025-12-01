import pandas as pd
from datetime import datetime
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
import tkinter as tk
from tkinter import filedialog, messagebox
from tkcalendar import DateEntry

uids_plaza = [7, 14, 23, 34, 61, 63, 320, 354, 361, 371, 380, 381, 383, 388, 403, 408, 455, 489, 538, 590, 603, 694, 703, 748, 781, 715, 782, 804, 817, 823, 825, 841, 842, 843, 850, 848, 851, 854, 857]

uids_guardias = [591,555,558,575,607,611,621,622,630,643,675,683,696,720,722,739,740,
                 747,760,785,796,800,803,807,809,810,818,830,707,778,713,721,746,662,
                 500,5001,5009,815,816,646,5015,5017,5019]

uid_especial = 449
uids_plaza_set = set(uids_plaza)
uids_guardias_set = set(uids_guardias)

def generar_excel(path, fecha_inicio, fecha_fin):
    df = pd.read_excel(path, sheet_name="Nomina")
    df.columns = df.columns.str.strip()
    df['FechaHora'] = pd.to_datetime(df['Fecha'])
    df = df[(df['FechaHora'] >= fecha_inicio) & (df['FechaHora'] < fecha_fin + pd.Timedelta(days=1))]
    df['Fecha'] = df['FechaHora'].dt.date

    def clasificar_uid(uid):
        if uid == uid_especial:
            return "Especial"
        elif uid in uids_plaza_set:
            return "Plaza"
        elif uid in uids_guardias_set:
            return "Guardias"
        else:
            return "No Clasificados"

    df['Grupo'] = df['UID'].apply(clasificar_uid)
    fechas_ordenadas = sorted(df['Fecha'].unique())
    fechas_formateadas = [f.strftime('%d/%m/%Y') for f in pd.to_datetime(fechas_ordenadas)]

    resultados = {}

    for grupo in ['Plaza', 'Guardias', 'Especial', 'No Clasificados']:
        df_g = df[df['Grupo'] == grupo].copy()
        uids_esperados = (
            uids_plaza if grupo == 'Plaza' else
            uids_guardias if grupo == 'Guardias' else
            [uid_especial] if grupo == 'Especial' else
            df_g['UID'].drop_duplicates().tolist()
        )

        group = df_g.groupby(['UID', 'Nombre', 'Fecha'])['FechaHora'].apply(lambda x: sorted(x)).reset_index()
        nombres_por_uid = df_g.groupby('UID')['Nombre'].first().to_dict()
        filas = []

        for uid in uids_esperados:
            nombre = nombres_por_uid.get(uid, "Sin registro")
            df_emp = group[group['UID'] == uid]
            checadas_por_fecha = {f: [] for f in fechas_ordenadas}

            for _, r in df_emp.iterrows():
                checadas_por_fecha[r['Fecha']].extend(r['FechaHora'])

            max_checada_count = max((len(checadas) for checadas in checadas_por_fecha.values()), default=0)

            for i in range(max_checada_count):
                fila = {
                    'UID': uid if i == 0 else None,
                    'Nombre': nombre if i == 0 else None,
                }
                for fecha in fechas_ordenadas:
                    checadas = checadas_por_fecha[fecha]
                    fila[fecha.strftime('%d/%m/%Y')] = (
                        checadas[i].strftime('%H:%M') if i < len(checadas) else None
                    )
                filas.append(fila)

            for _ in range(4):
                filas.append({col: None for col in ['UID', 'Nombre'] + fechas_formateadas})

        resultados[grupo] = pd.DataFrame(filas)

    wb = Workbook()
    wb.remove(wb.active)

    def agregar_hoja(nombre, df):
        ws = wb.create_sheet(title=nombre)
        ws.append(df.columns.tolist())
        for r in dataframe_to_rows(df, index=False, header=False):
            ws.append(r)

    for grupo, df_res in resultados.items():
        if df_res.empty:
            df_res = pd.DataFrame(columns=['UID', 'Nombre'] + fechas_formateadas)
        agregar_hoja(grupo, df_res)

    wb.save("prenomina_resultado.xlsx")

# INTERFAZ
def seleccionar_archivo():
    filepath = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx")])
    if filepath:
        ruta_archivo.set(filepath)

def ejecutar():
    if not ruta_archivo.get():
        messagebox.showerror("Error", "Selecciona un archivo de nómina.")
        return
    try:
        fecha_inicio = pd.to_datetime(entrada_inicio.get_date())
        fecha_fin = pd.to_datetime(entrada_fin.get_date())
        generar_excel(ruta_archivo.get(), fecha_inicio, fecha_fin)
        messagebox.showinfo("Éxito", "✅ Archivo 'prenomina_resultado.xlsx' creado correctamente.")
    except Exception as e:
        messagebox.showerror("Error", str(e))

ventana = tk.Tk()
ventana.title("Generador de Prenómina")
ventana.geometry("450x250")

ruta_archivo = tk.StringVar()

tk.Label(ventana, text="Archivo de Nómina:").pack(pady=5)
tk.Entry(ventana, textvariable=ruta_archivo, width=50).pack()
tk.Button(ventana, text="Seleccionar archivo", command=seleccionar_archivo).pack(pady=5)

tk.Label(ventana, text="Fecha de inicio:").pack(pady=5)
entrada_inicio = DateEntry(ventana, width=12, background='darkblue', foreground='white', borderwidth=2)
entrada_inicio.pack()

tk.Label(ventana, text="Fecha de fin:").pack(pady=5)
entrada_fin = DateEntry(ventana, width=12, background='darkblue', foreground='white', borderwidth=2)
entrada_fin.pack()

tk.Button(ventana, text="Generar Excel", command=ejecutar, bg='green', fg='white').pack(pady=15)

ventana.mainloop()
