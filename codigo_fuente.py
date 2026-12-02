# Librerias
import customtkinter as ctk
from tkinter import filedialog, messagebox
import pandas as pd
import numpy as np
from decimal import Decimal, ROUND_HALF_UP
import openpyxl
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.chart import LineChart, Reference
import datetime
import threading
import os
from tkinterdnd2 import DND_FILES
from utils import obtener_ruta_recurso

# Configuración visual de la ventana
CARD_COLOR = "#080808"
PURPLE = "#ffffff"
TEXT_LIGHT = "#FFFFFF"
TEXT_MUTED = "#8C9D98"

def redondear_excel(valor, decimales=0):
    """Replica la función REDONDEAR de Excel (ROUND_HALF_UP) exigida por la NOM."""
    if pd.isna(valor):
        return np.nan
    d = Decimal(str(valor))
    if decimales == 0:
        return int(d.quantize(Decimal('1'), rounding=ROUND_HALF_UP))
    else:
        formato = '0.' + '0' * decimales
        return float(d.quantize(Decimal(formato), rounding=ROUND_HALF_UP))

class ProcesadorApp(ctk.CTkFrame):
    def __init__(self, master=None, **kwargs):
        super().__init__(master, **kwargs)
        
        self.ruta_crudo = None
        self.ruta_ref = obtener_ruta_recurso("base.xlsx")
        
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=1)

        # Contenedor central
        card = ctk.CTkFrame(self, fg_color=CARD_COLOR, corner_radius=20)
        card.grid(row=0, column=0, padx=100, pady=50, sticky="nsew")
        card.grid_columnconfigure(0, weight=1)
        card.grid_rowconfigure(2, weight=1)

        # Encabezado
        lbl_encabezado = ctk.CTkLabel(card, text="Cargar archivo", font=("Arial", 28, "bold"), text_color=TEXT_LIGHT)
        lbl_encabezado.grid(row=0, column=0, padx=40, pady=(40, 5), sticky="ew")

        lbl_desc = ctk.CTkLabel(card, text="Sube tu archivo crudo (.xlsx).", 
                                font=("Arial", 14), text_color=TEXT_MUTED)
        lbl_desc.grid(row=1, column=0, padx=40, pady=(0, 20), sticky="ew")

        # Área de subida
        self.drop_area = ctk.CTkButton(
            card, text="+\n\nHaz clic para buscar tu archivo \no súbelo aquí", 
            font=("Arial", 20), text_color=TEXT_MUTED, fg_color="transparent", 
            border_color=PURPLE, border_width=2, hover_color="#2c3d35", corner_radius=20,
            command=self.cargar_crudo
        )
        self.drop_area.grid(row=2, column=0, padx=40, pady=10, sticky="nsew")
        self.drop_area.drop_target_register(DND_FILES)
        self.drop_area.dnd_bind('<<Drop>>', self.soltar_archivo)
        
        # Vista Previa / Estado del archivo
        vista_frame = ctk.CTkFrame(card, fg_color="transparent")
        vista_frame.grid(row=3, column=0, padx=40, pady=10, sticky="ew")
        
        self.lbl_archivo = ctk.CTkLabel(vista_frame, text="Ningún archivo seleccionado", font=("Arial", 14), text_color=TEXT_MUTED)
        self.lbl_archivo.pack(side="left")

        # Opcional VSAFE Checkbox
        self.crear_vsafe_var = ctk.BooleanVar(value=False)
        self.chk_vsafe = ctk.CTkCheckBox(card, text="Crear hoja VSAFE", variable=self.crear_vsafe_var, text_color=TEXT_LIGHT)
        self.chk_vsafe.grid(row=4, column=0, padx=40, pady=(0, 10), sticky="w")

        # Botón de Procesar inferior
        self.btn_procesar = ctk.CTkButton(
            card, text="Crear Documento", font=("Arial", 16, "bold"),
            fg_color=PURPLE, hover_color="#00f134", text_color="black", height=50, corner_radius=10,
            command=self.iniciar_procesamiento
        )
        self.btn_procesar.grid(row=5, column=0, padx=40, pady=(10, 40), sticky="ew")
        
        self.lbl_estado = ctk.CTkLabel(card, text="", font=("Arial", 12), text_color=TEXT_LIGHT)
        self.lbl_estado.grid(row=6, column=0, pady=(0, 20))

    def cargar_crudo(self):
        ruta = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
        if ruta:
            self.ruta_crudo = ruta
            nombre_archivo = os.path.basename(ruta)
            self.lbl_archivo.configure(text=f"Archivo cargado: {nombre_archivo}", text_color=TEXT_LIGHT)
            self.drop_area.configure(text="+\n\nArchivo cargado correctamente.\nclick para cambiar de archivo.", 
                                     border_color="#4caf50", text_color="#4caf50")

    def soltar_archivo(self, event):
        ruta = event.data.strip('{}')
        if ruta.endswith(('.xlsx', '.xls')):
            self.ruta_crudo = ruta
            nombre_archivo = os.path.basename(ruta)
            self.lbl_archivo.configure(text=f"Archivo cargado: {nombre_archivo}", text_color=TEXT_LIGHT)
            self.drop_area.configure(text="+\n\nArchivo cargado correctamente.\nclick para cambiar.", 
                                     border_color="#4caf50", text_color="#4caf50")
        else:
            messagebox.showerror("Archivo no válido", "Por favor, arrastra únicamente archivos Excel (.xlsx, .xls)")
            
    def iniciar_procesamiento(self):
        if not self.ruta_crudo:
            messagebox.showwarning("Falta archivo", "Por favor selecciona el archivo crudo haciendo clic en el recuadro punteado.")
            return
            
        if not os.path.exists(self.ruta_ref):
            messagebox.showerror("Error de Plantilla", f"No se encontró la plantilla base: {self.ruta_ref}\nAsegúrate de que este archivo exista en la misma carpeta del programa.")
            return
            
        ruta_salida = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile="Resultado_Final.xlsx",
            title="Guardar archivo como",
            filetypes=[("Excel files", "*.xlsx")]
        )
        
        if not ruta_salida:
            return 
            
        self.btn_procesar.configure(state="disabled", text="Procesando...")
        self.lbl_estado.configure(text="Generando documento y tablas normativas...", text_color="yellow")
        
        crear_vsafe = self.crear_vsafe_var.get()
        hilo = threading.Thread(target=self.procesar_datos, args=(self.ruta_crudo, self.ruta_ref, ruta_salida, crear_vsafe))
        hilo.start()

    def procesar_datos(self, entrada, referencia, salida, crear_vsafe):
        try:
            # --- 1. LÓGICA DE PROCESAMIENTO CRUDO ---
            df_raw = pd.read_excel(entrada, header=2)
            df_datos = df_raw.iloc[1:].reset_index(drop=True)
            
            columnas_crudo = []
            parametros = []
            
            for i, col in enumerate(df_raw.columns):
                col_str = str(col)
                serie = df_datos[col].copy()

                if col_str.lower().startswith("status"):
                    serie.name = "Status"
                else:
                    serie.name = col

                columnas_crudo.append(serie)

                if str(col).lower().startswith("status") and i > 0:
                    param_name = df_raw.columns[i-1]
                    parametros.append(param_name)
                    
                    status_series = df_datos[col].astype(str).str.lower().str.strip()
                    valores_param = df_datos[param_name]
                    valores_numericos = pd.to_numeric(valores_param, errors='coerce')
                    condicion_valida = (status_series == 'ok') & (valores_numericos >= 0)
                    limpio_series = np.where(condicion_valida, valores_numericos, np.nan)
                    
                    col_limpio_nombre = f"{param_name}_Limpio"
                    columnas_crudo.append(pd.Series(limpio_series, name=col_limpio_nombre))
                    
            df_crudo = pd.concat(columnas_crudo, axis=1)
            
            df_ver = pd.DataFrame()
            df_ver['Date & Time'] = df_datos['Date & Time']
            dt = pd.to_datetime(df_datos['Date & Time'], format='%d/%m/%Y %H:%M', errors='coerce')
            df_ver['Date'] = dt.dt.strftime('%d/%m/%Y')
            df_ver['Hora'] = dt.dt.hour
            df_ver['Mes'] = dt.dt.month
            
            col_idx = 5 
            letras_valorvalidado = {} 
            
            for param in parametros:
                col_limpio = f"{param}_Limpio"
                col_val = f"{param}_validacion"
                col_validado = f"{param}_valorvalidado"
                
                df_ver[col_limpio] = df_crudo[col_limpio]
                letra_limpio = get_column_letter(col_idx)
                col_idx += 1
                
                df_ver[col_val] = ""
                letra_val = get_column_letter(col_idx)
                col_idx += 1
                
                letra_validado = get_column_letter(col_idx)
                letras_valorvalidado[param] = letra_validado
                col_idx += 1
                
                formulas_validado = []
                for row in range(2, len(df_datos) + 2):
                    formula = f'=IF({letra_limpio}{row}="","",IF({letra_val}{row}="IO","",{letra_limpio}{row}))'
                    formulas_validado.append(formula)
                df_ver[col_validado] = formulas_validado

            # --- 2. ESCRITURA EN EXCEL ---
            self.lbl_estado.configure(text="Cargando...", text_color="orange")
            
            with pd.ExcelWriter(salida, engine='openpyxl') as writer:
                df_crudo.to_excel(writer, sheet_name='Crudo', index=False)
                try:
                    df_flags = pd.read_excel(referencia, sheet_name='FLAGS')
                    df_flags.to_excel(writer, sheet_name='FLAGS', index=False)
                except Exception:
                    pass
                df_ver.to_excel(writer, sheet_name='Verificación', index=False)
                
                if crear_vsafe:
                    pd.DataFrame().to_excel(writer, sheet_name='VSAFE', index=False)
                
                workbook = writer.book
                negrita = Font(bold=True)

                # Perfiles en hoja Verificación
                ws_ver = workbook['Verificación']
                col_horario_v = 62
                ws_ver.cell(row=1, column=col_horario_v, value="Perfil horario").font = negrita
                ws_ver.cell(row=2, column=col_horario_v, value="Hora").font = negrita
                
                df_horario_v = df_crudo[[f"{p}_Limpio" for p in parametros]].copy()
                df_horario_v['Hora'] = df_ver['Hora']
                df_horario_mean_v = df_horario_v.groupby('Hora').mean(numeric_only=True).reset_index()
                
                for r_idx, hora in enumerate(df_horario_mean_v['Hora']):
                    c = ws_ver.cell(row=r_idx+3, column=col_horario_v, value=datetime.time(hour=int(hora)))
                    c.number_format = 'hh:mm'
                    
                for i, p in enumerate(parametros):
                    col_p = col_horario_v + 1 + i
                    ws_ver.cell(row=2, column=col_p, value=p).font = negrita
                    for r_idx, val in enumerate(df_horario_mean_v[f"{p}_Limpio"]):
                        if not pd.isna(val):
                            ws_ver.cell(row=r_idx+3, column=col_p, value=val)

                # --- 3. CREAR HOJA NOM ---
                ws = workbook.create_sheet(title='NOM')
                
                variantes_param = {
                    'PM10': ['PM10', 'PM_10'],
                    'PM25': ['PM2_5', 'PM2.5', 'PM25'],
                    'O3': ['O3', 'OZONO'],
                    'SO2': ['SO2'],
                    'CO': ['CO', 'CO_PPM', 'CO(PPM)'],
                    'NO2': ['NO2', 'NO_2', 'NO2_PPM', 'NO2(PPM)', 'NOX']
                }
                letras_nom_ver = {}
                for nom_key, lista_posibles in variantes_param.items():
                    for p_posible in lista_posibles:
                        if p_posible in letras_valorvalidado:
                            letras_nom_ver[nom_key] = letras_valorvalidado[p_posible]
                            break
                        match_ok = False
                        for k in letras_valorvalidado:
                            if k.upper().replace(" ", "").replace("_", "").replace(".", "") == p_posible.upper().replace(" ", "").replace("_", "").replace(".", ""):
                                letras_nom_ver[nom_key] = letras_valorvalidado[k]
                                match_ok = True
                                break
                        if match_ok or nom_key in letras_nom_ver:
                            break

                try:
                    anio = int(dt.dt.year.mode()[0])
                except Exception:
                    anio = 2025

                num_filas_horarias = len(df_ver)
                max_row_h = num_filas_horarias + 1

                # =========================================================================
                # 3.1 PRIMERA TABLA: BASE HORARIA COMPLETA (COLUMNAS A H: 1 A 8)
                # Incluye Fecha, Hora, PM10, PM25, O3, SO2, CO y NO2
                # =========================================================================
                encabezados_primera_tabla = ['Fecha', 'Hora', 'PM10', 'PM25', 'O3', 'SO2', 'CO', 'NO2']
                for col_i, texto in enumerate(encabezados_primera_tabla, start=1):
                    ws.cell(row=1, column=col_i, value=texto).font = negrita

                for r_idx in range(num_filas_horarias):
                    fila_excel = r_idx + 2
                    ws.cell(row=fila_excel, column=1, value=df_ver['Date'].iloc[r_idx])
                    hora_val = df_ver['Hora'].iloc[r_idx]
                    ws.cell(row=fila_excel, column=2, value=int(hora_val) if not pd.isna(hora_val) else 0)
                    
                    for c_i, nombre_col in enumerate(['PM10', 'PM25', 'O3', 'SO2', 'CO', 'NO2'], start=3):
                        if nombre_col in letras_nom_ver:
                            letra_ver = letras_nom_ver[nombre_col]
                            ws.cell(row=fila_excel, column=c_i, value=f'=IF(\'Verificación\'!{letra_ver}{fila_excel}="","",\'Verificación\'!{letra_ver}{fila_excel})')

                fechas_unicas = df_ver['Date'].dropna().unique()
                num_dias = len(fechas_unicas)
                max_row_d = num_dias + 1

                # =========================================================================
                # 3.2 EVALUACIÓN PM10 Y PM2.5 (COLUMNAS J M: 10 A 13)
                # =========================================================================
                ws['J1'], ws['J2'], ws['J3'], ws['J6'] = "Evaluación PM10 y PM2.5", "NOM-025-SSA1-2014", "PM10", "PM2.5"
                for celda in ['J1', 'J2', 'J3', 'J6']: ws[celda].font = negrita
                ws['J4'], ws['K4'], ws['J5'], ws['K5'] = "24 horas", 75, "anual", 40
                ws['J7'], ws['K7'], ws['J8'], ws['K8'] = "24 horas", 45, "anual", 12

                ws['L3'], ws['M3'] = f"Año {anio} (promedio)", "Evaluación"
                ws['L3'].font, ws['M3'].font = negrita, negrita
                
                ws['L4'] = f'=MAX(S2:S{max_row_d})'
                ws['M4'] = '=IF(L4>K4, "Incumple", "Cumple")'
                ws['L5'] = '=AA8'
                ws['M5'] = '=IF(L5="", "Cumple", IF(L5>K5, "Incumple", "Cumple"))'
                
                ws['L7'] = f'=MAX(T2:T{max_row_d})'
                ws['M7'] = '=IF(L7>K7, "Incumple", "Cumple")'
                ws['L8'] = '=AD8'
                ws['M8'] = '=IF(L8="", "Cumple", IF(L8>K8, "Incumple", "Cumple"))'

                ws['J10'], ws['J11'] = "PM10", f'=IF(OR(M4="Incumple", M5="Incumple"), "Incumple en {anio}", "Cumple en {anio}")'
                ws['J13'], ws['J14'] = "PM2.5", f'=IF(OR(M7="Incumple", M8="Incumple"), "Incumple en {anio}", "Cumple en {anio}")'
                ws['J10'].font, ws['J13'].font = negrita, negrita

                # =========================================================================
                # 3.3 PROMEDIO DE 24 HR (COLUMNAS O U: 15 A 21)
                # =========================================================================
                ws['O1'] = "Promedio de 24 hr"
                ws['O1'].font = negrita
                for offset, texto in enumerate(['Fecha', 'Mes', 'Trimestre', 'PM10', 'PM25', 'SO2_24h']):
                    ws.cell(row=1, column=16 + offset, value=texto).font = negrita

                for r_idx, fecha_str in enumerate(fechas_unicas):
                    fila_d = r_idx + 2
                    try:
                        mes = int(pd.to_datetime(fecha_str, format='%d/%m/%Y').month)
                    except Exception:
                        mes = 1
                    trim = 1 if mes <= 3 else (2 if mes <= 6 else (3 if mes <= 9 else 4))

                    ws.cell(row=fila_d, column=16, value=fecha_str) 
                    ws.cell(row=fila_d, column=17, value=mes)       
                    ws.cell(row=fila_d, column=18, value=trim)      

                    ws.cell(row=fila_d, column=19, value=f'=IF(COUNTIFS($A$2:$A${max_row_h}, P{fila_d}, $C$2:$C${max_row_h}, ">=0")>=18, ROUND(AVERAGEIFS($C$2:$C${max_row_h}, $A$2:$A${max_row_h}, P{fila_d}, $C$2:$C${max_row_h}, ">=0"), 0), "")')
                    ws.cell(row=fila_d, column=20, value=f'=IF(COUNTIFS($A$2:$A${max_row_h}, P{fila_d}, $D$2:$D${max_row_h}, ">=0")>=18, ROUND(AVERAGEIFS($D$2:$D${max_row_h}, $A$2:$A${max_row_h}, P{fila_d}, $D$2:$D${max_row_h}, ">=0"), 0), "")')
                    ws.cell(row=fila_d, column=21, value=f'=IF(COUNTIFS($A$2:$A${max_row_h}, P{fila_d}, $F$2:$F${max_row_h}, ">=0")>=18, ROUND(AVERAGEIFS($F$2:$F${max_row_h}, $A$2:$A${max_row_h}, P{fila_d}, $F$2:$F${max_row_h}, ">=0"), 0), "")')

                # =========================================================================
                # 3.4 PROMEDIOS TRIMESTRALES (COLUMNAS V AD: 22 A 30)
                # =========================================================================
                ws['V1'], ws['V2'], ws['X2'] = "Promedios trimestrales", "Conteo esperado", "trimestre"
                ws['V1'].font = negrita
                ws['Y1'], ws['Y2'], ws['Z2'], ws['AA2'] = "PM10", "promedio", "conteo", "Promedio con 75%"
                ws['AB1'], ws['AB2'], ws['AC2'], ws['AD2'] = "PM2.5", "promedio", "conteo", "Promedio con 75%"
                for c_hdr in ['Y1', 'Y2', 'Z2', 'AA2', 'AB1', 'AB2', 'AC2', 'AD2']: ws[c_hdr].font = negrita

                dias_esperados = {1: 90, 2: 91, 3: 92, 4: 92}
                nombres_trim = {1: 'Ene-Mar', 2: 'Abr-Jun', 3: 'Jul-Sep', 4: 'Oct-Dic'}

                for idx, t in enumerate([1, 2, 3, 4]):
                    r = idx + 3
                    ws.cell(row=r, column=22, value=dias_esperados[t]) 
                    ws.cell(row=r, column=23, value=t)                 
                    ws.cell(row=r, column=24, value=nombres_trim[t])   

                    ws.cell(row=r, column=25, value=f'=IF(Z{r}>0, ROUND(AVERAGEIFS($S$2:$S${max_row_d}, $R$2:$R${max_row_d}, W{r}, $S$2:$S${max_row_d}, ">=0"), 1), "")')
                    ws.cell(row=r, column=26, value=f'=COUNTIFS($R$2:$R${max_row_d}, W{r}, $S$2:$S${max_row_d}, ">0")')
                    ws.cell(row=r, column=27, value=f'=IF(Z{r}>=0.75*V{r}, Y{r}, "")')

                    ws.cell(row=r, column=28, value=f'=IF(AC{r}>0, ROUND(AVERAGEIFS($T$2:$T${max_row_d}, $R$2:$R${max_row_d}, W{r}, $T$2:$T${max_row_d}, ">=0"), 1), "")')
                    ws.cell(row=r, column=29, value=f'=COUNTIFS($R$2:$R${max_row_d}, W{r}, $T$2:$T${max_row_d}, ">0")')
                    ws.cell(row=r, column=30, value=f'=IF(AC{r}>=0.75*V{r}, AB{r}, "")')

                ws['X8'] = "Promedio anual"
                ws['X8'].font = negrita
                ws['AA8'] = '=IF(COUNT(AA3:AA6)>=3, ROUND(AVERAGE(AA3:AA6), 1), "")'
                ws['AA8'].font = negrita
                ws['AD8'] = '=IF(COUNT(AD3:AD6)>=3, ROUND(AVERAGE(AD3:AD6), 1), "")'
                ws['AD8'].font = negrita

                # =========================================================================
                # 3.5 EVALUACIÓN Y PROMEDIO MÓVIL 8H DE O3 (COLUMNAS AH AO: 34 A 41)
                # =========================================================================
                ws['AH1'], ws['AI1'], ws['AJ1'] = "Evaluación O3", "Máx", "Evaluación"
                ws['AH1'].font, ws['AI1'].font, ws['AJ1'].font = negrita, negrita, negrita
                ws['AH2'], ws['AH3'] = "1hr", 95
                ws['AI2'] = f'=IF(OR(IF(COUNT(E2:E{max_row_h})>0, ROUND(MAX(E2:E{max_row_h}), 0), 0)>AH3, COUNT(E2:E{max_row_h})>=6570), IF(COUNT(E2:E{max_row_h})>0, ROUND(MAX(E2:E{max_row_h}), 0), 0), "DI")'
                ws['AJ2'] = '=IF(AI2="DI", "DI", IF(AI2>AH3, "Incumple", "Cumple"))'

                ws['AH4'], ws['AH5'] = "móvil de 8 hr", 70
                ws['AI5'] = f'=IF(OR(MAX(AO2:AO{max_row_h})>AH5, COUNT(AO2:AO{max_row_h})>=6570), MAX(AO2:AO{max_row_h}), "DI")'
                ws['AJ5'] = '=IF(AI5="DI", "DI", IF(AI5>AH5, "Incumple", "Cumple"))'

                ws['AH7'], ws['AH8'] = "Evaluación", f'=IF(OR(AJ2="Incumple", AJ5="Incumple"), "O3 incumple en el año {anio}", "O3 cumple en el año {anio}")'
                ws['AH7'].font = negrita

                ws['AL1'], ws['AM1'], ws['AN1'], ws['AO1'] = "Promedio móvil de 8h", "Fecha", "Hora", "O3"
                ws['AL1'].font = negrita
                for c_hdr in [38, 39, 41]: ws.cell(row=2, column=c_hdr).font = negrita

                for r_idx in range(num_filas_horarias):
                    fila_excel = r_idx + 2
                    ws.cell(row=fila_excel, column=38, value=f'=A{fila_excel}') 
                    ws.cell(row=fila_excel, column=39, value=f'=B{fila_excel}') 

                    if r_idx >= 5:
                        inicio_ventana = max(2, fila_excel - 7)
                        ws.cell(row=fila_excel, column=41, value=f'=IF(COUNT(E{inicio_ventana}:E{fila_excel})>=6, ROUND(AVERAGE(E{inicio_ventana}:E{fila_excel}), 0), "")')

                # =========================================================================
                # 3.6 EVALUACIÓN Y PROMEDIO MÓVIL 8H DE SO2 (COLUMNAS AR AY: 44 A 51)
                # =========================================================================
                ws['AR1'], ws['AS1'], ws['AT1'] = "Evaluación SO2", "Promedio", "Evaluación"
                ws['AR1'].font, ws['AS1'].font, ws['AT1'].font = negrita, negrita, negrita
                ws['AR2'], ws['AR3'] = "8 hr", 200
                ws['AS3'] = f'=IF(OR(MAX(AY2:AY{max_row_h})>AR3, COUNT(AY2:AY{max_row_h})>=6570), MAX(AY2:AY{max_row_h}), "DI")'
                ws['AT3'] = '=IF(AS3="DI", "DI", IF(AS3>AR3, "Incumple", "Cumple"))'

                ws['AR4'], ws['AR5'] = "24 hrs", 110
                ws['AS5'] = f'=IF(OR(MAX(U2:U{max_row_d})>AR5, COUNT(U2:U{max_row_d})>=273.75), MAX(U2:U{max_row_d}), "DI")'
                ws['AT5'] = '=IF(AS5="DI", "DI", IF(AS5>AR5, "Incumple", "Cumple"))'

                ws['AR6'], ws['AR7'] = "anual", 25
                ws['AS7'] = f'=IF(COUNT(F2:F{max_row_h})>=6570, ROUND(AVERAGE(F2:F{max_row_h}), 0), "DI")'
                ws['AT7'] = '=IF(AS7="DI", "DI", IF(AS7>AR7, "Incumple", "Cumple"))'

                ws['AV1'], ws['AW1'], ws['AX1'], ws['AY1'] = "Promedio móvil de 8 hrs", "Fecha", "Hora", "SO2"
                ws['AV1'].font = negrita
                for c_hdr in [48, 49, 51]: ws.cell(row=2, column=c_hdr).font = negrita

                for r_idx in range(num_filas_horarias):
                    fila_excel = r_idx + 2
                    ws.cell(row=fila_excel, column=48, value=f'=A{fila_excel}') 
                    ws.cell(row=fila_excel, column=49, value=f'=B{fila_excel}') 

                    if r_idx >= 5:
                        inicio_ventana = max(2, fila_excel - 7)
                        ws.cell(row=fila_excel, column=51, value=f'=IF(COUNT(F{inicio_ventana}:F{fila_excel})>=6, ROUND(AVERAGE(F{inicio_ventana}:F{fila_excel}), 0), "")')

                # =========================================================================
                # 3.7 EVALUACIÓN Y PROMEDIO MÓVIL 8H DE CO (NOM-034) (COLUMNAS BA BH: 53 A 60)
                # Lee directamente de la Columna G (primera tabla)
                # =========================================================================
                ws['BA1'], ws['BB1'], ws['BC1'] = "Evaluación CO", "Límite (ppm)", "Evaluación"
                ws['BA1'].font, ws['BB1'].font, ws['BC1'].font = negrita, negrita, negrita
                ws['BA2'] = "NOM-034 / NOM-021"
                ws['BA2'].font = negrita

                ws['BA3'], ws['BB3'] = "1 hr", 26.0
                ws['BC3'] = f'=IF(COUNT(G2:G{max_row_h})>0, IF(MAX(G2:G{max_row_h})>BB3, "Incumple", "Cumple"), "DI")'

                ws['BA4'], ws['BB4'] = "móvil de 8 hr", 11.0
                ws['BC4'] = f'=IF(COUNT(BH2:BH{max_row_h})>0, IF(MAX(BH2:BH{max_row_h})>BB4, "Incumple", "Cumple"), "DI")'

                ws['BA6'], ws['BA7'] = "Evaluación", f'=IF(OR(BC3="Incumple", BC4="Incumple"), "CO incumple en el año {anio}", "CO cumple en el año {anio}")'
                ws['BA6'].font = negrita

                ws['BA9'], ws['BB9'] = "Máximo 1 hr:", f'=IF(COUNT(G2:G{max_row_h})>0, ROUND(MAX(G2:G{max_row_h}), 2), "DI")'
                ws['BA10'], ws['BB10'] = "Máximo móvil 8 hr:", f'=IF(COUNT(BH2:BH{max_row_h})>0, ROUND(MAX(BH2:BH{max_row_h}), 2), "DI")'
                ws['BA9'].font, ws['BA10'].font = negrita, negrita

                ws['BE1'] = "Promedio móvil de 8h CO"
                ws['BE1'].font = negrita
                ws['BE2'], ws['BF2'], ws['BG2'], ws['BH2'] = "Fecha", "Hora", "", "CO móvil 8h"
                ws['BE2'].font, ws['BF2'].font, ws['BH2'].font = negrita, negrita, negrita

                for r_idx in range(num_filas_horarias):
                    fila_excel = r_idx + 2
                    ws.cell(row=fila_excel, column=57, value=f'=A{fila_excel}')
                    ws.cell(row=fila_excel, column=58, value=f'=B{fila_excel}')

                    if r_idx >= 5:
                        inicio_ventana = max(2, fila_excel - 7)
                        ws.cell(row=fila_excel, column=60, value=f'=IF(COUNT(G{inicio_ventana}:G{fila_excel})>=6, ROUND(AVERAGE(G{inicio_ventana}:G{fila_excel}), 2), "")')

                # =========================================================================
                # 3.8 EVALUACIÓN Y MÁXIMO DEL DÍA DE NO2 (NOM-037) (COLUMNAS BJ BO: 62 A 67)
                # Lee directamente de la Columna H (primera tabla)
                # =========================================================================
                ws['BJ1'], ws['BK1'], ws['BL1'] = "Evaluación NO2", "Límite (ppm)", "Evaluación"
                ws['BJ1'].font, ws['BK1'].font, ws['BL1'].font = negrita, negrita, negrita
                ws['BJ2'] = "NOM-037 / NOM-023"
                ws['BJ2'].font = negrita

                ws['BJ3'], ws['BK3'] = "1 hr / Máx del día", 0.210
                ws['BL3'] = f'=IF(COUNT(H2:H{max_row_h})>0, IF(MAX(H2:H{max_row_h})>BK3, "Incumple", "Cumple"), "DI")'

                ws['BJ4'], ws['BK4'] = "anual", 0.021
                ws['BL4'] = f'=IF(COUNT(H2:H{max_row_h})>=6570, IF(ROUND(AVERAGE(H2:H{max_row_h}), 3)>BK4, "Incumple", "Cumple"), "DI")'

                ws['BJ6'], ws['BJ7'] = "Evaluación", f'=IF(OR(BL3="Incumple", BL4="Incumple"), "NO2 incumple en el año {anio}", "NO2 cumple en el año {anio}")'
                ws['BJ6'].font = negrita

                ws['BJ9'], ws['BK9'] = "Máximo horario anual:", f'=IF(COUNT(H2:H{max_row_h})>0, ROUND(MAX(H2:H{max_row_h}), 3), "DI")'
                ws['BJ10'], ws['BK10'] = "Promedio anual:", f'=IF(COUNT(H2:H{max_row_h})>=6570, ROUND(AVERAGE(H2:H{max_row_h}), 3), "DI")'
                ws['BJ9'].font, ws['BJ10'].font = negrita, negrita

                ws['BN1'] = "Máximo del día (NO2)"
                ws['BN1'].font = negrita
                ws['BN2'], ws['BO2'] = "Fecha", "NO2 Máx del día"
                ws['BN2'].font, ws['BO2'].font = negrita, negrita

                # Cálculo directo con pandas para evitar incompatibilidades de fórmulas
                df_no2_calc = df_ver.copy()
                letra_ver_no2 = letras_nom_ver.get('NO2', None)
                if letra_ver_no2 and f'{letra_ver_no2}' in df_crudo.columns:
                  df_no2_calc['val_no2'] = pd.to_numeric(
                      df_crudo[f'{letra_ver_no2}'], errors='coerce'
                  )
                else:
                  df_no2_calc['val_no2'] = np.nan

                for r_idx, fecha_str in enumerate(fechas_unicas):
                  fila_d_no2 = r_idx + 3
                  ws.cell(row=fila_d_no2, column=66, value=fecha_str)

                # Si prefieres la fórmula dinámica con compatibilidad:
                  ws.cell(
                      row=fila_d_no2,
                      column=67,
                      value=(
                          f'=IF(COUNTIFS($A$2:$A${max_row_h}, BN{fila_d_no2},'
                          f' $H$2:$H${max_row_h}, ">=0")>=18,'
                          f' ROUND(_xlfn.MAXIFS($H$2:$H${max_row_h}, $A$2:$A${max_row_h},'
                          f' BN{fila_d_no2}), 3), "")'
                      ),
                  )
                # =========================================================================
                # 3.9 PERFIL HORARIO Y PERFIL MENSUAL (COLUMNA BQ EN ADELANTE: 69+)
                # Integra los 6 contaminantes directamente desde la primera tabla
                # =========================================================================
                contaminantes_candidatos = [
                    ('PM10', 3, 'PM10'),
                    ('PM25', 4, 'PM25'),
                    ('O3', 5, 'O3'),
                    ('SO2', 6, 'SO2'),
                    ('CO', 7, 'CO'),
                    ('NO2', 8, 'NO2')
                ]
                contaminantes_activos = [
                    (col_src, nom_label) for nom_key, col_src, nom_label in contaminantes_candidatos
                    if nom_key in letras_nom_ver
                ]
                if not contaminantes_activos:
                    contaminantes_activos = [(3, 'PM10'), (4, 'PM25'), (5, 'O3'), (6, 'SO2'), (7, 'CO'), (8, 'NO2')]

                # PERFIL HORARIO
                col_h_nom = 69  # Columna BQ
                ws.cell(row=1, column=col_h_nom, value="Perfil horario").font = negrita
                ws.cell(row=2, column=col_h_nom, value="Hora").font = negrita
                
                for idx_p, (_, nom_p) in enumerate(contaminantes_activos):
                    ws.cell(row=2, column=col_h_nom + 1 + idx_p, value=nom_p).font = negrita

                for h in range(24):
                    r_h = h + 3
                    ws.cell(row=r_h, column=col_h_nom, value=h)
                    letra_hora_crit = get_column_letter(col_h_nom)
                    
                    for idx_p, (col_src, _) in enumerate(contaminantes_activos):
                        letra_src = get_column_letter(col_src)
                        decimales_red = 2 if col_src in [7, 8] else 1
                        ws.cell(row=r_h, column=col_h_nom + 1 + idx_p, 
                                value=f'=IFERROR(ROUND(AVERAGEIFS(${letra_src}$2:${letra_src}${max_row_h}, $B$2:$B${max_row_h}, ${letra_hora_crit}{r_h}), {decimales_red}), "")')

                # Gráfica Perfil Horario
                try:
                    chart_h = LineChart()
                    chart_h.title = f"Perfil Horario ({anio})"
                    chart_h.style = 13
                    chart_h.y_axis.title = "Concentración"
                    chart_h.x_axis.title = "Hora"
                    chart_h.width = 18
                    chart_h.height = 10

                    data_h = Reference(ws, min_col=col_h_nom + 1, min_row=2, max_col=col_h_nom + len(contaminantes_activos), max_row=26)
                    cats_h = Reference(ws, min_col=col_h_nom, min_row=3, max_row=26)
                    chart_h.add_data(data_h, titles_from_data=True)
                    chart_h.set_categories(cats_h)
                    ws.add_chart(chart_h, f"{get_column_letter(col_h_nom)}28")
                except Exception:
                    pass

                # PERFIL MENSUAL
                col_m_nom = col_h_nom + len(contaminantes_activos) + 2
                ws.cell(row=1, column=col_m_nom, value="Perfil mensual").font = negrita
                ws.cell(row=2, column=col_m_nom, value="Mes").font = negrita
                ws.cell(row=2, column=col_m_nom + 1, value="N° MES").font = negrita
                ws.cell(row=2, column=col_m_nom + 2, value="Datos esp. Por mes").font = negrita

                for idx_p, (_, nom_p) in enumerate(contaminantes_activos):
                    base_c = col_m_nom + 3 + (idx_p * 3)
                    ws.cell(row=2, column=base_c, value=f"{nom_p} Promedio").font = negrita
                    ws.cell(row=2, column=base_c + 1, value="Datos válidos por mes").font = negrita
                    ws.cell(row=2, column=base_c + 2, value="% Datos Validos").font = negrita

                nombres_meses = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]
                letra_num_mes = get_column_letter(col_m_nom + 1)
                letra_esp_mes = get_column_letter(col_m_nom + 2)

                for m in range(1, 13):
                    r_m = m + 2
                    ws.cell(row=r_m, column=col_m_nom, value=nombres_meses[m-1])
                    ws.cell(row=r_m, column=col_m_nom + 1, value=m)

                    try:
                        dias_en_mes = pd.Period(f"{anio}-{m:02d}").days_in_month
                    except Exception:
                        dias_en_mes = 31 if m in [1, 3, 5, 7, 8, 10, 12] else (28 if m == 2 else 30)
                    datos_esperados = dias_en_mes * 24
                    ws.cell(row=r_m, column=col_m_nom + 2, value=datos_esperados)

                    for idx_p, (col_src, _) in enumerate(contaminantes_activos):
                        base_c = col_m_nom + 3 + (idx_p * 3)
                        letra_src = get_column_letter(col_src)
                        letra_val_count = get_column_letter(base_c + 1)
                        decimales_red = 2 if col_src in [7, 8] else 1

                        # Promedio mensual
                        ws.cell(row=r_m, column=base_c, 
                                value=f'=IFERROR(ROUND(AVERAGEIFS(${letra_src}$2:${letra_src}${max_row_h}, \'Verificación\'!$D$2:$D${max_row_h}, ${letra_num_mes}{r_m}), {decimales_red}), "")')
                        
                        # Conteo de datos válidos (>= 0)
                        ws.cell(row=r_m, column=base_c + 1, 
                                value=f'=COUNTIFS(${letra_src}$2:${letra_src}${max_row_h}, ">=0", \'Verificación\'!$D$2:$D${max_row_h}, ${letra_num_mes}{r_m})')
                        
                        # % Datos válidos
                        c_pct = ws.cell(row=r_m, column=base_c + 2, 
                                        value=f'=IF(${letra_esp_mes}{r_m}>0, {letra_val_count}{r_m}/${letra_esp_mes}{r_m}, 0)')
                        c_pct.number_format = '0.00%'

                # Gráfica Perfil Mensual
                try:
                    chart_m = LineChart()
                    chart_m.title = f"Perfil Mensual ({anio})"
                    chart_m.style = 13
                    chart_m.y_axis.title = "Concentración"
                    chart_m.x_axis.title = "Mes"
                    chart_m.width = 18
                    chart_m.height = 10

                    cats_m = Reference(ws, min_col=col_m_nom, min_row=3, max_row=14)
                    chart_m.set_categories(cats_m)

                    for idx_p in range(len(contaminantes_activos)):
                        base_c = col_m_nom + 3 + (idx_p * 3)
                        data_serie = Reference(ws, min_col=base_c, min_row=2, max_row=14)
                        chart_m.add_data(data_serie, titles_from_data=True)

                    ws.add_chart(chart_m, f"{get_column_letter(col_m_nom)}16")
                except Exception:
                    pass

                # Formato encabezados generales
                for sheet in workbook.worksheets:
                    for cell in sheet[1]:
                        cell.font = Font(bold=True)
                        cell.alignment = Alignment(horizontal='center', vertical='center')

            self.lbl_estado.configure(text=f"¡Completado! Guardado en:\n{os.path.basename(salida)}", text_color="green")
            messagebox.showinfo("Éxito", "¡El archivo se ha creado correctamente!")
            
        except Exception as e:
            self.lbl_estado.configure(text="Ocurrió un error.", text_color="red")
            messagebox.showerror("Error", f"Detalle del error:\n{str(e)}")
            
        finally:
            self.btn_procesar.configure(state="normal", text="Crear Documento")

if __name__ == "__main__":
    app = ProcesadorApp()
    app.mainloop()