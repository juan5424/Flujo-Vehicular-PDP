import customtkinter as ctk
from tkinter import filedialog, messagebox
import pandas as pd
import xml.etree.ElementTree as ET
import re
from collections import defaultdict

ctk.set_appearance_mode("system")  # opciones: "light", "dark", "system"
ctk.set_default_color_theme("blue")  # puedes cambiar el tema

def procesar_xml_por_dia(xml_file, tipo_movimiento, columna_equipo):
    datos = defaultdict(lambda: defaultdict(lambda: [0] * 24))
    tree = ET.parse(xml_file)
    root = tree.getroot()
    
    for detalle in root.findall("DETAIL"):
        nodo_fecha = detalle.find("column1")
        nodo_equipo = detalle.find(columna_equipo)
        
        if nodo_fecha is None or nodo_equipo is None:
            continue
        
        fecha_hora = nodo_fecha.text
        equipo_texto = nodo_equipo.text

        if not fecha_hora or not equipo_texto:
            continue
        
        partes = fecha_hora.split(" ")
        if len(partes) < 2:
            continue
        
        fecha = partes[0]
        hora_str = partes[1][:2]
        if not hora_str.isdigit():
            continue
        
        hora = int(hora_str)
        if not 0 <= hora < 24:
            continue

        match = re.search(r"(\d+)", equipo_texto)
        if match:
            equipo = int(match.group(1))
            datos[fecha][equipo][hora] += 1

    return datos, tipo_movimiento

def procesar_archivos(xml_tarjeta, xml_abonados):
    datos_tarjeta, tipo_tarjeta = procesar_xml_por_dia(xml_tarjeta, "Tarjeta de sistema", "column10")
    datos_abonados, tipo_abonados = procesar_xml_por_dia(xml_abonados, "Abonados", "column8")

    horas = [f"{str(h).zfill(2)}" for h in range(24)]
    columnas = ["Fecha", "Entrada/Salida", "Tipo de Movimiento"] + horas + ["Total"]
    df = pd.DataFrame(columns=columnas)

    todas_fechas = sorted(set(datos_tarjeta.keys()) | set(datos_abonados.keys()))

    for fecha in todas_fechas:
        equipos = set(datos_tarjeta.get(fecha, {}).keys()) | set(datos_abonados.get(fecha, {}).keys())
        for equipo in sorted(equipos):
            datos_t = datos_tarjeta.get(fecha, {}).get(equipo, [0]*24)
            datos_a = datos_abonados.get(fecha, {}).get(equipo, [0]*24)
            
            fila_tarjeta = [fecha, f"Entrada {equipo}" if equipo <= 24 else f"Salida {equipo}", tipo_tarjeta] + datos_t + [sum(datos_t)]
            fila_abonados = [fecha, f"Entrada {equipo}" if equipo <= 24 else f"Salida {equipo}", tipo_abonados] + datos_a + [sum(datos_a)]
            fila_total = [fecha, f"Entrada {equipo}" if equipo <= 24 else f"Salida {equipo}", "Total"] + [sum(x) for x in zip(datos_t, datos_a)] + [sum(datos_t) + sum(datos_a)]

            df.loc[len(df)] = fila_tarjeta
            df.loc[len(df)] = fila_abonados
            df.loc[len(df)] = fila_total

    df.to_excel("movimientos_por_dia.xlsx", index=False)

# ---------------------- Interfaz ----------------------
class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Procesar XML de Movimientos")
        self.geometry("500x300")
        
        self.xml_tarjeta = None
        self.xml_abonados = None

        self.label = ctk.CTkLabel(self, text="Procesar XML de Tarjetas y Abonados", font=("Arial", 18))
        self.label.pack(pady=20)

        self.btn_tarjeta = ctk.CTkButton(self, text="1. Seleccionar XML de Tarjeta de sistema", command=self.seleccionar_tarjeta)
        self.btn_tarjeta.pack(pady=10)

        self.btn_abonados = ctk.CTkButton(self, text="2. Seleccionar XML de Abonados", command=self.seleccionar_abonados, state="disabled")
        self.btn_abonados.pack(pady=10)

        self.btn_procesar = ctk.CTkButton(self, text="3. Procesar Archivos", command=self.procesar, state="disabled")
        self.btn_procesar.pack(pady=20)

    def seleccionar_tarjeta(self):
        archivo = filedialog.askopenfilename(title="Selecciona el XML de Tarjeta de sistema")
        if archivo:
            self.xml_tarjeta = archivo
            self.btn_abonados.configure(state="normal")
            messagebox.showinfo("Archivo cargado", "XML de tarjeta cargado correctamente.")

    def seleccionar_abonados(self):
        archivo = filedialog.askopenfilename(title="Selecciona el XML de Abonados")
        if archivo:
            self.xml_abonados = archivo
            self.btn_procesar.configure(state="normal")
            messagebox.showinfo("Archivo cargado", "XML de abonados cargado correctamente.")

    def procesar(self):
        try:
            procesar_archivos(self.xml_tarjeta, self.xml_abonados)
            messagebox.showinfo("Éxito", "El archivo Excel fue generado correctamente como 'movimientos_por_dia.xlsx'.")
        except Exception as e:
            messagebox.showerror("Error", f"Ocurrió un error al procesar los archivos:\n{e}")

# Iniciar app
if __name__ == "__main__":
    app = App()
    app.mainloop()
