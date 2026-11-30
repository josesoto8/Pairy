import os
import sys
import pandas as pd
import openpyxl
from openpyxl.chart import LineChart, Reference
from tkinter import filedialog, messagebox
import customtkinter as ctk
from PIL import Image, ImageTk

BG_COLOR = "#121212"          
SIDEBAR_COLOR = "#080808"     
CARD_COLOR = "#181818"        
CARD_BORDER = "#262626"       
ACCENT_YELLOW = "#ffffff"     
TEXT_MUTED_YELLOW = "#fffbea" 
ACTIVE_BTN_BG = "#242424"     
ACTIVE_TEXT = "#ebebeb"       
INPUT_BG = "#1e1e1e"          
INPUT_BORDER = "#ffffff"      
TEXT_LIGHT = "#ffffff"        
TEXT_MUTED = "#7a7a7a"

#Configuración del tema
ctk.set_appearance_mode("Dark") 
ctk.set_default_color_theme("blue") 

#Titulo, tamaño de la ventana e iconos.
class AppComparador(ctk.CTkFrame):
    def __init__(self, master, **kwargs):
        super().__init__(master, **kwargs)
        self.root = self
        self.configure(fg_color="transparent")
        self.ruta_prom = ""
        self.ruta_caseta = ""
        self.eq_entries = {}
        
        #Seleccion de archivos.
        frame_files = ctk.CTkFrame(
            self,
            fg_color=CARD_COLOR,
            border_color=CARD_BORDER,
            border_width=1,
            corner_radius=15
        )
        frame_files.pack(fill="x", padx=12, pady=(6, 6))

        lbl_title1 = ctk.CTkLabel(
            frame_files, 
            text="Archivos de entrada", 
            font=("Arial", 22, "bold"),
            text_color="White",
            justify="center"
        )
        lbl_title1.pack(anchor="center", pady=(10, 6))

        files_inner = ctk.CTkFrame(frame_files, fg_color="transparent")
        files_inner.pack(anchor="center", pady=(0, 12))
        
        #Configuración de botones
        btn_prom = ctk.CTkButton(
            files_inner, 
            text="Datos Safewill PROMEDIADOS", 
            command=self.cargar_prom, 
            width=230, 
            height=32,
            corner_radius=8,
            font=("Arial", 12, "bold"),
            fg_color=ACTIVE_BTN_BG,
            hover_color="#424242",
            text_color=ACTIVE_TEXT,
            border_color=INPUT_BORDER,
            border_width=1
        )
        btn_prom.grid(row=0, column=0, padx=8, pady=4)

        self.lbl_prom = ctk.CTkLabel(
            files_inner, 
            text="No seleccionado", 
            text_color=TEXT_MUTED, 
            font=("Arial", 12),
            width=200,
            anchor="center"
        )
        self.lbl_prom.grid(row=0, column=1, padx=8, pady=4)

        btn_caseta = ctk.CTkButton(
            files_inner, 
            text="Datos de caseta LIMPIOS", 
            command=self.cargar_caseta, 
            width=230, 
            height=32,
            corner_radius=8,
            font=("Arial", 12, "bold"),
            fg_color=ACTIVE_BTN_BG,
            hover_color="#424242",
            text_color=ACTIVE_TEXT,
            border_color=INPUT_BORDER,
            border_width=1
        )
        btn_caseta.grid(row=1, column=0, padx=8, pady=4)

        self.lbl_caseta = ctk.CTkLabel(
            files_inner, 
            text="No seleccionado", 
            text_color=TEXT_MUTED, 
            font=("Arial", 12),
            width=200,
            anchor="center"
        )
        self.lbl_caseta.grid(row=1, column=1, padx=8, pady=4)

        #Formulas para modificar el resultado del Safewill.
        frame_eq = ctk.CTkFrame(
            self, 
            fg_color=CARD_COLOR,
            border_color=CARD_BORDER,
            border_width=1,
            corner_radius=15
        )
        frame_eq.pack(fill="x", padx=12, pady=6)

        lbl_title3 = ctk.CTkLabel(
            frame_eq, 
            text="Fórmulas Safewill (Opcional, ej: +1.5, *1.05, x-0.5)", 
            font=("Arial", 14, "bold"),
            text_color=ACCENT_YELLOW,
            justify="center"
        )
        lbl_title3.pack(anchor="center", pady=(10, 6))
        
        eq_inner = ctk.CTkFrame(frame_eq, fg_color="transparent")
        eq_inner.pack(anchor="center", pady=(0,12))

        #Parametros que considera
        parametros_gui = [
            ("O3", "NO2"),
            ("SO2", "CO"),
            ("PM10", "PM2.5"),
            ("HUM", "TEMPER"),
            ("WD", "WS")
        ]

        for r, (p1, p2) in enumerate(parametros_gui):
            #Creacion de la columna izquiera (Datos de limpios de la caseta)
            lbl1 = ctk.CTkLabel(
                eq_inner, 
                text=f"{p1}:", 
                font=("Arial", 12, "bold"),
                text_color=TEXT_LIGHT,
                width=55,
                anchor="e"
            )
            lbl1.grid(row=r, column=0, padx=(10, 6), pady=3)
            
            ent1 = ctk.CTkEntry(
                eq_inner, 
                width=125, 
                height=28, 
                corner_radius=8, 
                placeholder_text="ej. *1.05", 
                font=("Arial", 12),
                fg_color=INPUT_BG,
                border_color=INPUT_BORDER,
                border_width=1,
                text_color=TEXT_LIGHT,
                justify="center"
            )
            ent1.grid(row=r, column=1, padx=(0, 20), pady=3)
            self.eq_entries[p1] = ent1

            #Creación de la columna derecha (Datos promediados del Safewill)
            lbl2 = ctk.CTkLabel(
                eq_inner, 
                text=f"{p2}:", 
                font=("Arial", 12, "bold"),
                text_color=TEXT_LIGHT,
                width=65,
                anchor="e"
            )
            lbl2.grid(row=r, column=2, padx=(10, 6), pady=3)
            
            ent2 = ctk.CTkEntry(
                eq_inner, 
                width=125, 
                height=28, 
                corner_radius=8, 
                placeholder_text="ej. +1.5", 
                placeholder_text_color=TEXT_MUTED,
                font=("Arial", 12),
                fg_color=INPUT_BG,
                border_color=INPUT_BORDER,
                border_width=1,
                text_color=TEXT_LIGHT,
                justify="center"
            )
            ent2.grid(row=r, column=3, padx=(0, 10), pady=3)
            self.eq_entries[p2] = ent2

        #Botón de procesamiento de datos
        btn_procesar = ctk.CTkButton(
            self, 
            text="Procesar y generar archivo .xlsx comparativo", 
            text_color="#000000",
            command=self.procesar, 
            fg_color="#E0E0E0", 
            hover_color="#ffffff",
            font=("Arial", 14, "bold"), 
            height=40,
            width=420, 
            corner_radius=10
        )
        btn_procesar.pack(anchor="center", padx=12, pady=8)

        #Imitación de una terminal tipo UNIX, solamente muestra que procesos se realizaron bien y los errores que pudieron pasar.
        frame_log = ctk.CTkFrame(self, corner_radius=10)
        frame_log.pack(fill="both", expand=True, padx=12, pady=(2, 10))

        lbl_title_log = ctk.CTkLabel(
            frame_log, 
            text="Estado del Proceso", 
            font=("Arial", 12, "bold")
        )
        lbl_title_log.pack(anchor="center", padx=10, pady=(6, 4))

        #Caja de texto con la misma imitacion de terminal UNIX.
        self.log_text = ctk.CTkTextbox(
            frame_log, 
            font=("Consola", 12, "bold"), 
            corner_radius=6,
            fg_color="#0D0D0D",     
            text_color="#00FF66"     
        )
        self.log_text.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self.log_text.configure(state="disabled")

        #Configuración de colores para alertas específicas.
        try:
            self.log_text._textbox.tag_config("warning", foreground="#FFCC00") 
            self.log_text._textbox.tag_config("error", foreground="#FF3333") 
            self.log_text._textbox.tag_config("normal", foreground="#00FF66") 
        except Exception:
            pass

    def log(self, msj, tipo="normal"):
        self.log_text.configure(state="normal")
        
        #Clasifica según el contenido para resaltar errores o avisos
        tag_to_use = tipo
        if "Error" in msj or "EVALUANDO" in msj.upper():
            tag_to_use = "error"
        elif "⚠" in msj or "Atención" in msj:
            tag_to_use = "warning"

        try:
            self.log_text._textbox.insert("end", msj + "\n", tag_to_use)
        except Exception:
            self.log_text.insert("end", msj + "\n")
            
        self.log_text.see("end")
        self.log_text.configure(state="disabled")
        self.root.update_idletasks()

    def cargar_prom(self):
        f = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx *.xls")])
        if f:
            self.ruta_prom = f
            self.lbl_prom.configure(text=os.path.basename(f), text_color=("gray10", "gray90"))

    def cargar_caseta(self):
        f = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx *.xls")])
        if f:
            self.ruta_caseta = f
            self.lbl_caseta.configure(text=os.path.basename(f), text_color=("gray10", "gray90"))

    def aplicar_ecuacion(self, serie, eq_str):
        if not eq_str or not eq_str.strip():
            return serie
        eq_str = eq_str.strip()
        try:
            if eq_str.startswith(('+', '-', '*', '/')):
                return eval(f"serie {eq_str}")
            elif 'x' in eq_str.lower():
                return eval(eq_str.lower().replace('x', 'serie'))
            else:
                return eval(f"serie + {float(eq_str)}")
        except Exception as e:
            self.log(f" Error evaluando fórmula '{eq_str}': {e}", tipo="error")
            return serie

    #El programa solo sirve con archivos tipo .xlsx, cualquier otro intento dara error :l
    def procesar(self):
        if not self.ruta_prom or not self.ruta_caseta:
            messagebox.showwarning("Atención", "Por favor selecciona ambos archivos de Excel.")
            return

        ruta_guardar = filedialog.asksaveasfilename(
            title="Guardar archivo comparativo...",
            defaultextension=".xlsx",
            initialfile="Resultado_Comparativo_10_Parametros.xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")]
        )
        if not ruta_guardar:
            return

        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

        self.log("=== INICIANDO PROCESO DE COMPARACIÓN ===")

        try:
            #Lectura e identificación de columnas en datos PROMEDIADOS
            raw_p = pd.read_excel(self.ruta_prom, header=None)
            cols_p = []
            for c in range(raw_p.shape[1]):
                r0, r1 = str(raw_p.iloc[0, c]).strip(), str(raw_p.iloc[1, c]).strip()
                if r1.lower() == 'date': cols_p.append('Date')
                elif r1.lower() == 'time': cols_p.append('Time')
                elif r0 != 'nan' and r0 != '': cols_p.append(r0)
                else: cols_p.append(r1)

            df_prom = raw_p.iloc[2:].copy().reset_index(drop=True)
            df_prom.columns = cols_p

            #Lectura e identificación de columnas de datos de caseta LIMPIOS
            xls_caseta = pd.ExcelFile(self.ruta_caseta)
            sheet_caseta = 'Crudo' if 'Crudo' in xls_caseta.sheet_names else xls_caseta.sheet_names[0]
            raw_c = pd.read_excel(self.ruta_caseta, sheet_name=sheet_caseta, header=None)

            r_hdr = next((r for r in range(min(10, raw_c.shape[0])) if any('date' in str(x).lower() for x in raw_c.iloc[r])), None)
            if r_hdr is None:
                raise ValueError("No se encontró encabezado con fecha en la Caseta.")

            df_caseta = raw_c.iloc[r_hdr+2:].copy().reset_index(drop=True)
            df_caseta.columns = [str(x).strip() for x in raw_c.iloc[r_hdr]]

            # 3. Preparación de Claves Temporales
            df_prom['Hora_str'] = df_prom['Time'].astype(str).str.zfill(2)
            df_prom['Fecha_dt'] = pd.to_datetime(df_prom['Date'], dayfirst=True, errors='coerce')
            df_prom['Clave_Fecha'] = df_prom['Fecha_dt'].dt.strftime('%m-%d') + ' ' + df_prom['Hora_str']

            col_tc = [c for c in df_caseta.columns if 'date' in c.lower()][0]
            df_caseta['Fecha_dt'] = pd.to_datetime(df_caseta[col_tc], dayfirst=True, errors='coerce')
            df_caseta['Clave_Fecha'] = df_caseta['Fecha_dt'].dt.strftime('%m-%d %H')

            # 4.    Definición explícita de equivalencias de variables
            mapa_vars = [
                ('O3', ['O3'], ['O3_Limpio', 'O3']),
                ('NO2', ['NO2'], ['NO2_Limpio', 'NO2']),
                ('SO2', ['SO2'], ['SO2_Limpio', 'SO2']),
                ('CO', ['CO'], ['CO_Limpio', 'CO']),
                ('PM2.5', ['PM2.5', 'PM25', 'PM2_5'], ['PM2_5_Limpio', 'PM2.5_Limpio', 'PM2_5', 'PM2.5']),
                ('PM10', ['PM10'], ['PM10_Limpio', 'PM10']),
                ('HUM', ['HUM', 'HR'], ['HR_Limpio', 'HUM_Limpio', 'HR', 'HUM']),
                ('TEMPER', ['TEMPER', 'TEMP'], ['Temp_Limpio', 'TEMPER_Limpio', 'Temp', 'TEMPER']),
                ('WD', ['WD', 'DV'], ['DV_Limpio', 'WD_Limpio', 'DV', 'WD']),
                ('WS', ['WS', 'VV'], ['VV_Limpio', 'WS_Limpio', 'VV', 'WS'])
            ]

            wb = openpyxl.Workbook()
            wb.remove(wb.active)
            hojas_creadas = 0

            # 5. Generación hoja por hoja
            for tag, p_list, c_list in mapa_vars:
                # Búsqueda directa en Promediados
                col_p = None
                for p in p_list:
                    found = [c for c in df_prom.columns if c.strip().upper() == p.upper()]
                    if found:
                        col_p = found[0]
                        break

                # Búsqueda directa en Caseta
                col_c = None
                for c_pref in c_list:
                    found = [c for c in df_caseta.columns if c.strip().upper() == c_pref.upper()]
                    if found:
                        col_c = found[0]
                        break
                if not col_c:
                    for c_pref in c_list:
                        found = [c for c in df_caseta.columns if c_pref.upper() in c.strip().upper()]
                        if found:
                            col_c = found[0]
                            break

                if col_p and col_c:
                    # Extracción de subconjuntos
                    sub_p = df_prom[['Clave_Fecha', col_p]].dropna(subset=['Clave_Fecha'])
                    sub_c = df_caseta[['Clave_Fecha', col_c]].dropna(subset=['Clave_Fecha'])

                    # Alineación directa por Mes-Día y Hora
                    m = pd.merge(sub_p, sub_c, on='Clave_Fecha', how='inner')

                    if not m.empty:
                        ws = wb.create_sheet(title=tag)
                        hojas_creadas += 1

                        s_prom = pd.to_numeric(m[col_p].astype(str).str.replace(',', '.'), errors='coerce')
                        s_cas = pd.to_numeric(m[col_c].astype(str).str.replace(',', '.'), errors='coerce')

                        # Aplicar fórmula
                        eq_entry = self.eq_entries.get(tag)
                        eq_str = eq_entry.get() if eq_entry else ""
                        if eq_str and eq_str.strip():
                            s_prom = self.aplicar_ecuacion(s_prom, eq_str)
                            self.log(f"Fórmula '{eq_str}' aplicada a {tag}")

                        ws.append(['Referencia', f'Caseta_{tag}', f'Promediado_{tag}'])

                        for i in range(len(m)):
                            lbl = str(m['Clave_Fecha'].iloc[i]) if 'Clave_Fecha' in m.columns else str(i)
                            v_c = None if pd.isna(s_cas.iloc[i]) else float(s_cas.iloc[i])
                            v_p = None if pd.isna(s_prom.iloc[i]) else float(s_prom.iloc[i])
                            ws.append([lbl, v_c, v_p])

                        # Gráfico comparativo por parámetro
                        chart = LineChart()
                        chart.title = f'Comparativa {tag} (Caseta vs Promediados)'
                        chart.style = 13
                        chart.y_axis.title = 'Valor'
                        chart.x_axis.title = 'Fecha / Hora'
                        chart.width = 18
                        chart.height = 10

                        tot_r = len(m) + 1
                        data = Reference(ws, min_col=2, min_row=1, max_col=3, max_row=tot_r)
                        cats = Reference(ws, min_col=1, min_row=2, max_row=tot_r)
                        chart.add_data(data, titles_from_data=True)
                        chart.set_categories(cats)
                        ws.add_chart(chart, 'E2')

                        self.log(f"✓ Hoja generada: {tag} ({col_p} vs {col_c}) - {len(m)} registros")
                else:
                    self.log(f"⚠ No se encontró coincidencia para {tag}", tipo="warning")

            if hojas_creadas > 0:
                wb.save(ruta_guardar)
                self.log(f"\n¡ÉXITO! Se generó el archivo con {hojas_creadas} pestañas en:\n{ruta_guardar}")
                messagebox.showinfo("Proceso Completado", f"Se generaron las {hojas_creadas} hojas de comparación correctamente.")
            else:
                messagebox.showwarning("Atención", "No se lograron mapear columnas para generar el libro.")

        except Exception as e:
            self.log(f"Error general: {str(e)}", tipo="error")
            messagebox.showerror("Error de Ejecución", str(e))

if __name__ == "__main__":
    root = ctk.CTk()
    app = AppComparador(root)
    root.mainloop()