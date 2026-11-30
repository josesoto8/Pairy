import customtkinter as ctk
from customtkinter import filedialog
import pandas as pd
import threading

CARD_COLOR = "#1C1C1E"
BTN_COLOR = "#0A0A0C"
TEXT_LIGHT = "#ffffff"
YELLOW_ACCENT = "#FFFFFF"
CONSOLE_BG = "#000000"
CONSOLE_FG = "#00FF00"

class IncidentesApp(ctk.CTkFrame):
    def __init__(self, master, **kwargs):
        super().__init__(master, **kwargs)
        
        # Variables para almacenar las rutas
        self.ruta_csv = ctk.StringVar()
        self.ruta_excel = ctk.StringVar()
        
        self.path_csv_completo = ""
        self.path_excel_completo = ""
        
        self.grid_columnconfigure(0, weight=1)
        self.grid_columnconfigure(1, weight=0)
        self.grid_rowconfigure(3, weight=1)
        
        # Encabezado
        title = ctk.CTkLabel(self, text="Comparador de incidentes \nregistrados",
                             font=("Arial", 32, "bold"), text_color=TEXT_LIGHT, justify="left")
        title.grid(row=0, column=0, padx=(30, 20), pady=(30, 10), sticky="nw")
        
        separador = ctk.CTkFrame(self, fg_color=YELLOW_ACCENT, height=4, width=450, corner_radius=0)
        separador.grid(row=1, column=0, padx=(30, 20), pady=(10, 20), sticky="nw")
        
        subtitle = ctk.CTkLabel(self, text="ESP32-Reinciden",
                                font=("Arial", 32, "bold"), text_color=TEXT_LIGHT)
        subtitle.grid(row=2, column=0, padx=(30, 20), pady=(0, 20), sticky="nw")
        
        right_frame = ctk.CTkFrame(self, fg_color="transparent")
        right_frame.grid(row=0, column=1, rowspan=3, padx=30, pady=30, sticky="ne")
        
        # Contenedor de selección de archivos
        frame_files = ctk.CTkFrame(right_frame, fg_color=CARD_COLOR, corner_radius=15)
        frame_files.pack(fill="x", pady=(0, 12))
        
        # Selección Excel
        btn_excel = ctk.CTkButton(frame_files, text="Seleccionar Excel \n(Crudo)", command=self.select_excel,
                                  font=("Arial", 14), fg_color=BTN_COLOR, hover_color="#1F1F1F",
                                  corner_radius=25, height=50, width=200)
        btn_excel.pack(padx=20, pady=(15, 6))
        
        self.lbl_excel = ctk.CTkLabel(frame_files, textvariable=self.ruta_excel, text_color="#888888", font=("Arial", 10))
        
        #Selección CSV
        btn_csv = ctk.CTkButton(frame_files, text="Seleccionar CSV \n(Incidentes)", command=self.select_csv,
                                    font=("Arial", 14), fg_color=BTN_COLOR, hover_color="#1F1F1F",
                                    corner_radius=25, height=50, width=200)
        btn_csv.pack(padx=20, pady=(6, 15))
                
        self.lbl_csv = ctk.CTkLabel(frame_files, textvariable=self.ruta_csv, text_color="#888888", font=("Arial", 10))
        
        # Botón de Procesamiento
        self.btn_process = ctk.CTkButton(right_frame, text="Procesar y comparar", command=self.ejecutar_comparacion, 
                                         font=("Arial", 14, "bold"), fg_color="#C5C5C5", text_color="#000000", 
                                         hover_color="#ffffff", height=45, corner_radius=25)
        self.btn_process.pack(fill="x")
        
        # Consola de salida
        self.textbox = ctk.CTkTextbox(self, fg_color=CONSOLE_BG, text_color=CONSOLE_FG, font=("Consolas", 13),  corner_radius=10)
        self.textbox.grid(row=3, column=0, columnspan=2, padx=30, pady=(10, 30), sticky="nsew")

    def select_excel(self):
        path = filedialog.askopenfilename(filetypes=[("Archivos Excel", "*.xlsx *.xls")])
        if path:
            self.path_excel_completo = path
            self.ruta_excel.set(path.split("/")[-1])
            self.lbl_excel.pack(after=self.nametowidget(self.lbl_excel.winfo_parent()).winfo_children()[0], padx=20, pady=(0, 4))
    
    def select_csv(self):
        path = filedialog.askopenfilename(filetypes=[("Archivos CSV", "*.csv")])
        if path:
            self.path_csv_completo = path
            self.ruta_csv.set(path.split("/")[-1])
            self.lbl_csv.pack(padx=20, pady=(0, 10))

    def imprimir_salida(self, texto):
        self.after(0, self._insert_text, texto)

    def _insert_text(self, texto):
        self.textbox.insert(ctk.END, texto + "\n")
        self.textbox.see(ctk.END)

    def is_covered(self, dt, intervalos):
        for start, end in intervalos:
            if start <= dt <= end:
                return True
        return False

    def ejecutar_comparacion(self):
        csv_path = self.path_csv_completo
        excel_path = self.path_excel_completo
        
        if not csv_path or not excel_path:
            self.imprimir_salida("Error: Por favor selecciona ambos archivos para continuar.\n")
            return
            
        self.textbox.delete("1.0", ctk.END)
        self.imprimir_salida("Procesando datos en segundo plano...\n")
        self.btn_process.configure(state="disabled", text="Procesando...")
        
        # Ejecutar en un hilo separado para no congelar la interfaz
        hilo = threading.Thread(target=self._procesar_datos_background, args=(csv_path, excel_path), daemon=True)
        hilo.start()

    def _procesar_datos_background(self, csv_path, excel_path):
        try:
            # 1. Cargar archivos
            df_inc = pd.read_csv(csv_path)
            df_cmca = pd.read_excel(excel_path, sheet_name='Sheet1', header=2)

            df_inc['Parsed_Inicio'] = pd.to_datetime(df_inc['Fecha inicio'], format='%d/%m/%Y %H:%M', errors='coerce')
            df_inc['Parsed_Fin'] = pd.to_datetime(df_inc['Fecha fin'], format='%d/%m/%Y %H:%M', errors='coerce')
            df_cmca['DateTime_Parsed'] = pd.to_datetime(df_cmca['Date & Time'], format='%d/%m/%Y %H:%M', errors='coerce')

            # Pre-calcular intervalos de incidentes en una lista de tuplas (mucho más rápido que iterrows repetidos)
            intervalos_incidentes = []
            for _, inc in df_inc.iterrows():
                start = inc['Parsed_Inicio']
                fin = inc['Parsed_Fin']
                if pd.isna(start):
                    continue
                if pd.isna(fin) or 'Por definir' in str(inc['Fecha fin']):
                    intervalos_incidentes.append((start, start))
                else:
                    intervalos_incidentes.append((start, fin))

            # 2. Mapear columnas de Status
            status_cols = [col for col in df_cmca.columns if 'Status' in str(col)]
            param_status_map = {}
            for col in status_cols:
                col_idx = df_cmca.columns.get_loc(col)
                param_name = df_cmca.columns[col_idx - 1]
                param_status_map[param_name] = col

            # PARTE A: Encontrar y agrupar rangos continuos
            unreported_records = []
            for param, col in param_status_map.items():
                mask = df_cmca[col].notna() & (~df_cmca[col].isin(['Ok', '---']))
                sub = df_cmca.loc[mask, ['DateTime_Parsed', col]].sort_values('DateTime_Parsed')
                
                dts = sub['DateTime_Parsed'].tolist()
                sts = sub[col].tolist()
                
                for dt, st in zip(dts, sts):
                    if pd.notna(dt) and not self.is_covered(dt, intervalos_incidentes):
                        unreported_records.append({'Parametro': param, 'DateTime': dt, 'Estatus': st})

            df_unrep = pd.DataFrame(unreported_records)

            self.imprimir_salida("=== 1. RANGOS DE BANDERAS NO REPORTADAS EN EL CSV ===")
            if df_unrep.empty:
                self.imprimir_salida("No hay banderas anómalas fuera de tus incidentes registrados.\n")
            else:
                df_unrep['Grupo'] = (df_unrep['DateTime'] != df_unrep['DateTime'].shift(1) + pd.Timedelta(hours=1)).cumsum()
                rangos = []
                for (param, estatus, grupo), group in df_unrep.groupby(['Parametro', 'Estatus', 'Grupo']):
                    inicio = group['DateTime'].min().strftime('%d/%m/%Y %H:%M')
                    fin = group['DateTime'].max().strftime('%d/%m/%Y %H:%M')
                    horas_totales = len(group)
                    rangos.append({
                        'Parámetro': param,
                        'Bandera / Estatus': estatus,
                        'Inicio': inicio,
                        'Fin': fin,
                        'Total Horas': horas_totales
                    })
                df_rangos = pd.DataFrame(rangos)
                self.imprimir_salida(df_rangos.to_string(index=False) + "\n")

            # PARTE B: Validar si coinciden
            self.imprimir_salida("\n=== 2. VALIDACIÓN DE COINCIDENCIA DE BANDERAS ===")
            validacion_resultados = []

            for _, inc in df_inc.iterrows():
                n_inc = inc['N°']
                inicio = inc['Parsed_Inicio']
                fin = inc['Parsed_Fin']
                bandera_csv = str(inc['Bandera del SAD'])
                
                if pd.isna(inicio):
                    continue
                    
                if pd.isna(fin) or 'Por definir' in str(inc['Fecha fin']):
                    mask_inc = (df_cmca['DateTime_Parsed'] == inicio)
                else:
                    mask_inc = (df_cmca['DateTime_Parsed'] >= inicio) & (df_cmca['DateTime_Parsed'] <= fin)
                    
                df_sub_inc = df_cmca[mask_inc]
                
                if df_sub_inc.empty:
                    validacion_resultados.append({
                        'Incidente N°': n_inc,
                        'Estado': 'Sin datos en Excel en ese rango'
                    })
                    continue
                    
                banderas_en_excel = set()
                for param, col in param_status_map.items():
                    vals = df_sub_inc[col].dropna().unique()
                    for v in vals:
                        if v != '---':
                            banderas_en_excel.add(str(v).strip())
                            
                validacion_resultados.append({
                    'Incidente N°': n_inc,
                    'Periodo': f"{inc['Fecha inicio']} a {inc['Fecha fin']}",
                    'CSV': bandera_csv,
                    'Reales Excel': list(banderas_en_excel)
                })

            df_val = pd.DataFrame(validacion_resultados)
            self.imprimir_salida(df_val.to_string(index=False) + "\n")
            self.imprimir_salida("--------------------------------------------------\nProceso completado exitosamente.")

        except Exception as e:
            self.imprimir_salida(f"\nError procesando los archivos: {str(e)}")
            
        finally:
            # Rehabilitar el botón al finalizar
            self.after(0, lambda: self.btn_process.configure(state="normal", text="Procesar y Comparar"))