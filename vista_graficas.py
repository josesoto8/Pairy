import customtkinter as ctk
import tkinter.filedialog as fd
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
from matplotlib.gridspec import GridSpec
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import os
from generador_r import crear_script_r_modificado
from utils import obtener_ruta_recurso

# --- PALETA GUI (Escala neutra: negros, grises y blanco) ---
BG_COLOR = "#121212"
CARD_COLOR = "#181818"
CARD_BORDER = "#262626"
BTN_BG = "#222222"
BTN_HOVER = "#303030"
BTN_TEXT = "#ffffff"
BTN_ACCENT_BG = "#f5f5f5"
BTN_ACCENT_HOVER = "#d8d8d8"
BTN_ACCENT_TEXT = "#121212"
TEXT_LIGHT = "#ffffff"
TEXT_MUTED = "#888888"

class GraficasApp(ctk.CTkFrame):
    def __init__(self, master, **kwargs):
        super().__init__(master, **kwargs)
        
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)
        
        self.df_ppp = None
        self.df_plot = None
        self.current_plot_index = 0
        
        self.graficas_disponibles = [
            ("1/8 - timeVariation (O3 Completo)", self.plot_time_variation_o3_full),
            ("2/8 - timeVariation (O3, NO2, TMP)", self.plot_time_variation_multi_full),
            ("3/8 - timeVariation (Panel Hora)", self.plot_time_variation_hour),
            ("4/8 - windRose (Anual)", self.plot_wind_rose),
            ("5/8 - windRose (Por Estación)", self.plot_wind_rose_season),
            ("6/8 - pollutionRose (PM10)", self.plot_pollution_rose),
            ("7/8 - scatterPlot (PM10 vs PM2.5)", self.plot_scatter),
            ("8/8 - hist (Histograma O3)", self.plot_histograma)
        ]
        
        # --- HEADER ---
        header = ctk.CTkFrame(self, fg_color="transparent")
        header.grid(row=0, column=0, sticky="ew", pady=(4, 8))
        header.grid_columnconfigure(1, weight=1)
        
        title_frame = ctk.CTkFrame(header, fg_color="transparent")
        title_frame.grid(row=0, column=0, sticky="w")
        ctk.CTkLabel(title_frame, text="Gráficas analíticas", font=("Arial", 22, "bold"), text_color=TEXT_LIGHT).pack(anchor="w")
        self.lbl_estado = ctk.CTkLabel(title_frame, text="Sube tu archivo Excel o CSV.", font=("Arial", 12), text_color=TEXT_MUTED)
        self.lbl_estado.pack(anchor="w")
        
        btn_frame = ctk.CTkFrame(header, fg_color="transparent")
        btn_frame.grid(row=0, column=1, sticky="e")
        
        self.btn_cargar = ctk.CTkButton(
            btn_frame, text="Cargar Excel", fg_color=BTN_ACCENT_BG, hover_color=BTN_ACCENT_HOVER,
            command=self.cargar_y_convertir_a_ppp, font=("Arial", 13, "bold"), text_color=BTN_ACCENT_TEXT, height=34
        )
        self.btn_cargar.pack(side="left", padx=(0, 8))
        
        self.btn_descargar_r = ctk.CTkButton(
            btn_frame, text="Exportar R", fg_color=BTN_BG, hover_color=BTN_HOVER, text_color=BTN_TEXT,
            border_width=1, border_color=CARD_BORDER, command=self.descargar_formato_r,
            font=("Arial", 13, "bold"), height=34, state="disabled"
        )
        self.btn_descargar_r.pack(side="left", padx=(0, 8))
        
        self.btn_generar_script = ctk.CTkButton(
            btn_frame, text="Script R", fg_color=BTN_BG, hover_color=BTN_HOVER, text_color=BTN_TEXT,
            border_width=1, border_color=CARD_BORDER, command=self.generar_script_r,
            font=("Arial", 13, "bold"), height=34, state="disabled"
        )
        self.btn_generar_script.pack(side="left", padx=(0, 8))
        
        self.btn_descargar_png = ctk.CTkButton(
            btn_frame, text="Descargar PNG", fg_color=BTN_BG, hover_color=BTN_HOVER, text_color=BTN_TEXT,
            border_width=1, border_color=CARD_BORDER, command=self.descargar_grafica_png,
            font=("Arial", 13, "bold"), height=34, state="disabled"
        )
        self.btn_descargar_png.pack(side="left")
        
        # --- CARRUSEL ---
        carrusel_frame = ctk.CTkFrame(self, fg_color="transparent")
        carrusel_frame.grid(row=1, column=0, sticky="nsew", pady=(0, 5))
        carrusel_frame.grid_columnconfigure(0, weight=0)
        carrusel_frame.grid_columnconfigure(1, weight=1)
        carrusel_frame.grid_columnconfigure(2, weight=0)
        carrusel_frame.grid_rowconfigure(0, weight=1)
        carrusel_frame.grid_rowconfigure(1, weight=0)
        
        self.btn_prev = ctk.CTkButton(
            carrusel_frame, text="◀", text_color=TEXT_LIGHT, width=44, height=100,
            fg_color=BTN_BG, hover_color=BTN_HOVER, border_width=1, border_color=CARD_BORDER,
            corner_radius=10, font=("Arial", 18, "bold"), command=self.grafica_anterior
        )
        self.btn_prev.grid(row=0, column=0, padx=(0, 10))
        
        self.btn_next = ctk.CTkButton(
            carrusel_frame, text="▶", text_color=TEXT_LIGHT, width=44, height=100,
            fg_color=BTN_BG, hover_color=BTN_HOVER, border_width=1, border_color=CARD_BORDER,
            corner_radius=10, font=("Arial", 18, "bold"), command=self.grafica_siguiente
        )
        self.btn_next.grid(row=0, column=2, padx=(10, 0))
        
        self.graficas_frame = ctk.CTkFrame(
            carrusel_frame, fg_color=CARD_COLOR, border_color=CARD_BORDER,
            border_width=1, corner_radius=14
        )
        self.graficas_frame.grid(row=0, column=1, sticky="nsew")
        self.graficas_frame.grid_columnconfigure(0, weight=1)
        self.graficas_frame.grid_rowconfigure(0, weight=1)
        
        self.lbl_carrusel = ctk.CTkLabel(
            carrusel_frame, text="Sin datos cargados",
            font=("Arial", 13, "bold"), text_color=TEXT_LIGHT
        )
        self.lbl_carrusel.grid(row=1, column=1, pady=(8, 0))
        
        plt.rcParams.update({
            'figure.facecolor': CARD_COLOR,
            'axes.facecolor': CARD_COLOR,
            'text.color': TEXT_LIGHT,
            'axes.labelcolor': TEXT_MUTED,
            'xtick.color': TEXT_MUTED,
            'ytick.color': TEXT_MUTED,
            'font.family': 'sans-serif'
        })
        
        # Figura con proporción equilibrada
        self.fig = plt.figure(figsize=(10.0, 5.8))
        self.canvas = FigureCanvasTkAgg(self.fig, master=self.graficas_frame)
        self.canvas.get_tk_widget().grid(row=0, column=0, sticky="nsew", padx=6, pady=6)
        
        self.actualizar_vista()

    def cargar_y_convertir_a_ppp(self):
        ruta = fd.askopenfilename(filetypes=[("Archivos Excel o CSV", "*.xlsx *.xls *.csv")])
        if not ruta:
            return
            
        try:
            if ruta.endswith('.csv'):
                df_origen = pd.read_csv(ruta)
                hoja_usada = "CSV"
            else:
                xls = pd.ExcelFile(ruta)
                hoja_usada = None
                for s in xls.sheet_names:
                    if "verificac" in s.lower() or "verific" in s.lower():
                        hoja_usada = s
                        break
                if hoja_usada is None:
                    hoja_usada = xls.sheet_names[0]
                    
                df_origen = pd.read_excel(ruta, sheet_name=hoja_usada)

            df_origen.columns = [str(c).strip() for c in df_origen.columns]
            mapa_cols_upper = {c.upper(): c for c in df_origen.columns}

            mapeo_columnas = {
                'ws':    ['VV_valorvalidado', 'VV_Limpio', 'VV', 'ws'],
                'wd':    ['DV_valorvalidado', 'DV_Limpio', 'DV', 'wd'],
                'HR':    ['HR_valorvalidado', 'HR_Limpio', 'HR'],
                'PB':    ['PB_valorvalidado', 'PB_Limpio', 'PB'],
                'Prec':  ['Precip_valorvalidado', 'Precip_Limpio', 'Precip', 'Prec'],
                'UVB':   ['UVB_valorvalidado', 'UVB_Limpio', 'UVB'],
                'UVI':   ['UVI_valorvalidado', 'UVI_Limpio', 'UVI'],
                'TMP':   ['Temp_valorvalidado', 'Temp_Limpio', 'Temp', 'TMP'],
                'O3':    ['O3_valorvalidado', 'O3_Limpio', 'O3', 'O3'],
                'NO':    ['NO_valorvalidado', 'NO_Limpio', 'NO'],
                'NO2':   ['NO2_valorvalidado', 'NO2_Limpio', 'NO2', 'NO2'],
                'NOX':   ['NOX_valorvalidado', 'NOX_Limpio', 'NOX'],
                'CO':    ['CO_valorvalidado', 'CO_Limpio', 'CO'],
                'PM10':  ['PM10_valorvalidado', 'PM10_Limpio', 'PM10', 'PM10'],
                'PM2.5': ['PM2_5_valorvalidado', 'PM2.5_valorvalidado', 'PM2_5_Limpio', 'PM2.5_Limpio', 'PM2.5', 'PM2_5', 'PM2.5'],
                'SO2':   ['SO2_valorvalidado', 'SO2_Limpio', 'SO2', 'SO2']
            }

            df_ppp = pd.DataFrame()

            col_fecha = None
            for candidato_fecha in ['Date & Time', 'date', 'Date', 'Fecha']:
                if candidato_fecha.upper() in mapa_cols_upper:
                    col_fecha = mapa_cols_upper[candidato_fecha.upper()]
                    break
            
            if col_fecha is None:
                col_fecha = df_origen.columns[0]

            df_ppp['date'] = pd.to_datetime(df_origen[col_fecha], dayfirst=True, errors='coerce')

            columnas_con_datos = []
            for col_destino, lista_candidatos in mapeo_columnas.items():
                serie_final = None
                for cand in lista_candidatos:
                    if cand.upper() in mapa_cols_upper:
                        col_real = mapa_cols_upper[cand.upper()]
                        s_num = pd.to_numeric(df_origen[col_real], errors='coerce')
                        if s_num.notna().any() and (s_num.dropna() > -90).any():
                            serie_final = s_num
                            break
                        elif serie_final is None:
                            serie_final = s_num
                            
                if serie_final is not None:
                    df_ppp[col_destino] = serie_final.fillna(-99)
                    if (df_ppp[col_destino] > -90).any():
                        columnas_con_datos.append(col_destino)
                else:
                    df_ppp[col_destino] = -99

            df_ppp = df_ppp.dropna(subset=['date']).reset_index(drop=True)
            
            if not df_ppp.empty:
                anio = df_ppp['date'].dt.year.mode()[0]
                rango_completo = pd.date_range(
                    start=f"{anio}-01-01 00:00:00",
                    end=f"{anio}-12-31 23:00:00",
                    freq='h'
                )
                df_ppp = df_ppp.set_index('date')
                df_ppp = df_ppp[~df_ppp.index.duplicated(keep='first')]
                df_ppp = df_ppp.reindex(rango_completo)
                df_ppp = df_ppp.fillna(-99)
                df_ppp = df_ppp.rename_axis('date').reset_index()

            self.df_ppp = df_ppp.copy()
            self.btn_descargar_r.configure(state="normal")
            self.btn_descargar_png.configure(state="normal")
            self.btn_generar_script.configure(state="normal")

            df_para_graficar = self.df_ppp.copy()
            for col in df_para_graficar.columns:
                if col != 'date':
                    df_para_graficar.loc[df_para_graficar[col] <= -90, col] = np.nan
            
            self.df_plot = df_para_graficar

            if columnas_con_datos:
                self.lbl_estado.configure(
                    text="Archivo procesado correctamente.",
                    text_color=TEXT_LIGHT
                )
            else:
                self.lbl_estado.configure(
                    text=f"Aviso: Se leyó '{hoja_usada}' sin columnas válidas.",
                    text_color=TEXT_MUTED
                )

            self.current_plot_index = 0
            self.actualizar_vista()

        except Exception as e:
            self.lbl_estado.configure(text=f"Error al procesar: {e}", text_color="#ff6b6b")

    def descargar_formato_r(self):
        if self.df_ppp is None:
            return
            
        ruta = fd.asksaveasfilename(
            defaultextension=".xlsx", 
            initialfile="formato_para_r.xlsx", 
            title="Guardar archivo para R",
            filetypes=[("Archivo Excel", "*.xlsx"), ("Archivo CSV", "*.csv")]
        )
        
        if ruta:
            try:
                df_salida = self.df_ppp.copy()
                if ruta.endswith('.csv'):
                    df_salida.to_csv(ruta, index=False)
                else:
                    df_salida.to_excel(ruta, index=False)
                self.lbl_estado.configure(text=f"Guardado: {os.path.basename(ruta)}", text_color=TEXT_LIGHT)
            except Exception as e:
                self.lbl_estado.configure(text=f"Error al guardar: {e}", text_color="#ff6b6b")

    def descargar_grafica_png(self):
        if self.df_plot is None:
            return
            
        titulo_carrusel, _ = self.graficas_disponibles[self.current_plot_index]
        nombre_limpio = (titulo_carrusel.replace("/", "_")
                                        .replace(" - ", "_")
                                        .replace(" ", "_")
                                        .replace("(", "")
                                        .replace(")", "")
                                        .replace(",", ""))
        
        ruta = fd.asksaveasfilename(
            defaultextension=".png",
            initialfile=f"grafica_{nombre_limpio}.png",
            title="Guardar gráfica actual como imagen",
            filetypes=[("Imagen PNG", "*.png"), ("Imagen JPG", "*.jpg"), ("Documento PDF", "*.pdf")]
        )
        
        if ruta:
            try:
                self.fig.savefig(ruta, dpi=300, facecolor=self.fig.get_facecolor(), edgecolor='none', bbox_inches='tight')
                self.lbl_estado.configure(text=f"Imagen guardada: {os.path.basename(ruta)}", text_color=TEXT_LIGHT)
            except Exception as e:
                self.lbl_estado.configure(text=f"Error al guardar imagen: {e}", text_color="#ff6b6b")
    
    def grafica_anterior(self):
        if self.df_plot is not None:
            self.current_plot_index = (self.current_plot_index - 1) % len(self.graficas_disponibles)
            self.actualizar_vista()

    def grafica_siguiente(self):
        if self.df_plot is not None:
            self.current_plot_index = (self.current_plot_index + 1) % len(self.graficas_disponibles)
            self.actualizar_vista()

    def actualizar_vista(self):
        self.fig.clf()
        
        if self.df_plot is not None:
            titulo_carrusel, funcion_graficar = self.graficas_disponibles[self.current_plot_index]
            self.lbl_carrusel.configure(text=f"◀   {titulo_carrusel}   ▶")
            try:
                funcion_graficar()
            except Exception as e:
                ax = self.fig.add_subplot(111)
                ax.text(0.5, 0.5, f"Error dibujando esta gráfica:\n{e}", ha='center', va='center', color="#ff6b6b")
                ax.axis('off')
        else:
            ax = self.fig.add_subplot(111)
            ax.text(0.5, 0.5, '1. Carga un archivo Excel o CSV.\n2. Recorre las 8 gráficas con las flechas laterales.\n3. Exporta a R o descarga en PNG.', 
                    ha='center', va='center', color=TEXT_MUTED, fontsize=12, linespacing=1.8)
            ax.axis('off')
            
        self.canvas.draw()

    def aplicar_estilo(self, ax, is_polar=False):
        if is_polar:
            ax.set_facecolor(CARD_COLOR)
            ax.grid(color='#333333', linestyle='--', linewidth=0.6, alpha=0.7)
            ax.tick_params(colors=TEXT_LIGHT, labelsize=8)
            ax.spines['polar'].set_color('#333333')
        else:
            ax.set_facecolor(CARD_COLOR)
            for spine in ax.spines.values():
                spine.set_color('#333333')
                spine.set_linewidth(0.8)
            ax.grid(color='#282828', linestyle='-', linewidth=0.5, alpha=0.5)
            ax.tick_params(axis='both', colors=TEXT_LIGHT, labelsize=7.5)

    # =========================================================================
    # LAS 8 GRÁFICAS - ACOMODO Y PROPORCIONES
    # =========================================================================

    def _helper_time_variation_4panels(self, cols_info, titulo_comando):
        df = self.df_plot.copy()
        df['hour'] = df['date'].dt.hour
        df['month'] = df['date'].dt.month
        df['weekday'] = df['date'].dt.dayofweek

        # top=0.77 para darle 15% de espacio vertical al título y la leyenda
        # hspace=0.48 para separar la fila superior de la inferior
        gs = GridSpec(2, 21, figure=self.fig, hspace=0.48, wspace=0.18, left=0.07, right=0.97, top=0.77, bottom=0.10)
        dias_nombres = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday']

        # --- Fila Superior: 7 días ---
        ax_days = []
        for d in range(7):
            ax_d = self.fig.add_subplot(gs[0, d*3:(d+1)*3], sharey=ax_days[0] if d > 0 else None)
            ax_days.append(ax_d)
            self.aplicar_estilo(ax_d)
            df_d = df[df['weekday'] == d]
            
            for col, color, label in cols_info:
                if col in df_d.columns and not df_d[col].dropna().empty:
                    grp = df_d.groupby('hour')[col]
                    mean = grp.mean()
                    sem = grp.sem().fillna(0)
                    ax_d.plot(mean.index, mean.values, color=color, linewidth=1.6, label=label if d == 0 else "")
                    ax_d.fill_between(mean.index, (mean - 1.96*sem).values, (mean + 1.96*sem).values, color=color, alpha=0.2)
            
            # Título del día compacto con fondo gris oscuro
            ax_d.set_title(dias_nombres[d], fontsize=7.5, color=TEXT_LIGHT, pad=3, 
                           bbox=dict(facecolor='#262626', edgecolor='none', pad=2))
            
            # Solo [0, 6, 12, 18] para que el último número no choque con el 0 del siguiente panel
            ax_d.set_xticks([0, 6, 12, 18])
            ax_d.set_xlim(0, 23)
            ax_d.tick_params(axis='x', labelsize=7)
            
            if d > 0:
                plt.setp(ax_d.get_yticklabels(), visible=False)
            if d == 3:
                ax_d.set_xlabel("hour", fontsize=8.5, color=TEXT_LIGHT, labelpad=2)

        if ax_days:
            ax_days[0].set_ylabel(", ".join([c[2] for c in cols_info]), fontsize=8, color=TEXT_LIGHT)

        # --- Fila Inferior: Hora (hour) ---
        ax_hr = self.fig.add_subplot(gs[1, 0:6])
        self.aplicar_estilo(ax_hr)
        for col, color, label in cols_info:
            if col in df.columns and not df[col].dropna().empty:
                grp = df.groupby('hour')[col]
                mean, sem = grp.mean(), grp.sem().fillna(0)
                ax_hr.plot(mean.index, mean.values, color=color, linewidth=1.8, label=label)
                ax_hr.fill_between(mean.index, (mean - 1.96*sem).values, (mean + 1.96*sem).values, color=color, alpha=0.2)
        ax_hr.set_xlabel("hour", fontsize=8.5, color=TEXT_LIGHT)
        ax_hr.set_xticks([0, 4, 8, 12, 16, 20, 23])
        ax_hr.set_xlim(0, 23)

        # --- Fila Inferior: Mes (month) ---
        ax_mo = self.fig.add_subplot(gs[1, 7:14])
        self.aplicar_estilo(ax_mo)
        for col, color, label in cols_info:
            if col in df.columns and not df[col].dropna().empty:
                grp = df.groupby('month')[col]
                mean, sem = grp.mean(), grp.sem().fillna(0)
                ax_mo.plot(mean.index, mean.values, color=color, marker='o', markersize=3.5, linewidth=1.8)
                ax_mo.fill_between(mean.index, (mean - 1.96*sem).values, (mean + 1.96*sem).values, color=color, alpha=0.2)
        ax_mo.set_xlabel("month", fontsize=8.5, color=TEXT_LIGHT)
        ax_mo.set_xticks(range(1, 13))
        ax_mo.set_xticklabels(['J', 'F', 'M', 'A', 'M', 'J', 'J', 'A', 'S', 'O', 'N', 'D'], fontsize=7.5)
        ax_mo.set_xlim(1, 12)

        # --- Fila Inferior: Día de la semana (weekday) ---
        ax_wk = self.fig.add_subplot(gs[1, 15:21])
        self.aplicar_estilo(ax_wk)
        for col, color, label in cols_info:
            if col in df.columns and not df[col].dropna().empty:
                grp = df.groupby('weekday')[col]
                mean, sem = grp.mean(), grp.sem().fillna(0)
                ax_wk.plot(mean.index, mean.values, color=color, marker='s', markersize=3.5, linewidth=1.8)
                ax_wk.fill_between(mean.index, (mean - 1.96*sem).values, (mean + 1.96*sem).values, color=color, alpha=0.2)
        ax_wk.set_xlabel("weekday", fontsize=8.5, color=TEXT_LIGHT)
        ax_wk.set_xticks(range(7))
        ax_wk.set_xticklabels(['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'], fontsize=7.5)
        ax_wk.set_xlim(0, 6)

        # Título arriba del todo y leyenda justo abajo con suficiente margen
        self.fig.suptitle(titulo_comando, color=TEXT_LIGHT, fontsize=11, fontweight='bold', y=0.96)
        handles, labels = ax_hr.get_legend_handles_labels()
        if handles:
            self.fig.legend(handles, labels, loc='upper center', bbox_to_anchor=(0.5, 0.89), 
                            ncol=len(cols_info), frameon=False, labelcolor=TEXT_LIGHT, fontsize=9)

    def plot_time_variation_o3_full(self):
        self._helper_time_variation_4panels(
            [('O3', '#ff6b6b', 'O3')],
            'timeVariation(archivo, pollutant = "O3")'
        )

    def plot_time_variation_multi_full(self):
        self._helper_time_variation_4panels(
            [('O3', '#ff6b6b', 'O3'), ('NO2', '#00e676', 'NO2'), ('TMP', '#4dabf7', 'TMP')],
            'timeVariation(archivo, pollutant = c("O3", "NO2", "TMP"))'
        )

    def plot_time_variation_hour(self):
        # Márgenes acotados para no dejar la gráfica aplanada ni hiper-estirada
        self.fig.subplots_adjust(left=0.12, right=0.88, top=0.86, bottom=0.16)
        ax = self.fig.add_subplot(111)
        self.aplicar_estilo(ax)
        df = self.df_plot
        hour = df['date'].dt.hour
        
        cols_info = [('O3', '#ff6b6b', 'O3'), ('NO2', '#00e676', 'NO2'), ('TMP', '#4dabf7', 'TMP')]
        for col, color, label in cols_info:
            if col in df.columns and not df[col].dropna().empty:
                grp = df.groupby(hour)[col]
                mean, sem = grp.mean(), grp.sem().fillna(0)
                ax.plot(mean.index, mean.values, color=color, linewidth=2.2, label=label)
                ax.fill_between(mean.index, (mean - 1.96*sem).values, (mean + 1.96*sem).values, color=color, alpha=0.25)

        ax.set_title('timeVariation(archivo, pollutant = c("O3", "NO2", "TMP"), panels=c("hour"))', 
                     color=TEXT_LIGHT, pad=12, fontsize=11, fontweight='bold')
        ax.set_xticks(range(0, 24, 4))
        ax.set_xlim(0, 23)
        ax.set_xlabel("hour", fontsize=10)
        ax.set_ylabel("O3, NO2, TMP", fontsize=10)
        
        handles, labels = ax.get_legend_handles_labels()
        if handles:
            ax.legend(facecolor='#1e1e1e', edgecolor=CARD_BORDER, labelcolor=TEXT_LIGHT)

    def _dibujar_rosa_en_ax(self, ax, df_sub, val_col, val_bins, colores, labels, angle=30, show_legend=True):
        self.aplicar_estilo(ax, is_polar=True)
        ax.set_aspect('equal', adjustable='box')
        
        df_wr = df_sub[['wd', val_col]].dropna()
        if df_wr.empty:
            ax.text(0, 0, f"Sin datos válidos de\n'wd' y '{val_col}'", ha='center', va='center', color=TEXT_MUTED, fontsize=9)
            return

        bins = np.arange(0, 360 + angle, angle)
        ax.set_theta_zero_location("N")
        ax.set_theta_direction(-1)
        
        theta_centers = np.deg2rad(bins[:-1])
        width = np.deg2rad(angle * 0.85)
        bottoms = np.zeros(len(theta_centers))
        
        for i in range(len(val_bins)-1):
            mask = (df_wr[val_col] >= val_bins[i]) & (df_wr[val_col] < val_bins[i+1])
            wd_filt = df_wr.loc[mask, 'wd'] % 360
            counts, _ = np.histogram(wd_filt, bins=bins)
            counts = (counts / len(df_wr)) * 100
                
            ax.bar(theta_centers, counts, width=width, bottom=bottoms, 
                   color=colores[i], edgecolor='#121212', linewidth=0.5, alpha=0.95, label=labels[i])
            bottoms += counts
            
        ax.set_xticks(np.deg2rad([0, 90, 180, 270]))
        ax.set_xticklabels(['N', 'E', 'S', 'W'], fontweight='bold')
        
        media_val = df_wr[val_col].mean()
        calma_pct = (df_wr[val_col] == 0).sum() / len(df_wr) * 100
        ax.text(0.95, 0.02, f"mean = {media_val:.2f}\ncalm = {calma_pct:.1f}%", transform=ax.transAxes, 
                color='#00e676', fontsize=8, ha='right', va='bottom', fontweight='bold')

        if show_legend:
            handles, _ = ax.get_legend_handles_labels()
            if handles:
                ax.legend(loc='center left', bbox_to_anchor=(1.14, 0.5), facecolor='#1e1e1e', 
                          edgecolor=CARD_BORDER, labelcolor=TEXT_LIGHT, title="m s⁻¹" if val_col=='ws' else val_col, title_fontsize=9)

    def plot_wind_rose(self):
        self.fig.subplots_adjust(left=0.12, right=0.82, top=0.88, bottom=0.10)
        ax = self.fig.add_subplot(111, projection='polar')
        bins = [0, 2, 4, 6, 100]
        colores = ['#4f5bd5', '#b8e986', '#f5a623', '#9b111e']
        labels = ['0 to 2', '2 to 4', '4 to 6', '6 to max']
        self._dibujar_rosa_en_ax(ax, self.df_plot, 'ws', bins, colores, labels, angle=30, show_legend=True)
        ax.set_title("windRose", color=TEXT_LIGHT, pad=18, fontsize=12, fontweight='bold')

    def plot_wind_rose_season(self):
        self.fig.subplots_adjust(left=0.08, right=0.84, top=0.88, bottom=0.08, wspace=0.30, hspace=0.30)
        df = self.df_plot.copy()
        mes = df['date'].dt.month
        
        estaciones = [
            ('spring (MAM)', [3, 4, 5]),
            ('summer (JJA)', [6, 7, 8]),
            ('autumn (SON)', [9, 10, 11]),
            ('winter (DJF)', [12, 1, 2])
        ]
        bins = [0, 2, 4, 6, 100]
        colores = ['#4f5bd5', '#b8e986', '#f5a623', '#9b111e']
        labels = ['0 to 2', '2 to 4', '4 to 6', '6 to max']

        for idx, (nombre_est, meses_est) in enumerate(estaciones):
            ax = self.fig.add_subplot(2, 2, idx + 1, projection='polar')
            df_est = df[mes.isin(meses_est)]
            self._dibujar_rosa_en_ax(ax, df_est, 'ws', bins, colores, labels, angle=30, show_legend=(idx == 1))
            ax.set_title(nombre_est, color=TEXT_LIGHT, pad=8, fontsize=9, fontweight='bold',
                         bbox=dict(facecolor='#262626', edgecolor='none', pad=2.5))

        self.fig.suptitle('windRose(archivo, ws="ws", wd="wd", angle=30, type="season")', 
                          color=TEXT_LIGHT, fontsize=11, fontweight='bold', y=0.97)

    def plot_pollution_rose(self):
        self.fig.subplots_adjust(left=0.12, right=0.82, top=0.88, bottom=0.10)
        ax = self.fig.add_subplot(111, projection='polar')
        bins = [0, 10, 20, 30, 40, 50, 60, 1000]
        colores = ['#5e4fa2', '#4898b5', '#b2df8a', '#ffffbf', '#fdae61', '#ea5839', '#9e0142']
        labels = ['0 to 10', '10 to 20', '20 to 30', '30 to 40', '40 to 50', '50 to 60', '60 to max']
        self._dibujar_rosa_en_ax(ax, self.df_plot, 'PM10', bins, colores, labels, angle=30, show_legend=True)
        ax.set_title('pollutionRose(archivo, pollutant = "PM10")', color=TEXT_LIGHT, pad=18, fontsize=12, fontweight='bold')

    def plot_scatter(self):
        # Cuadramos márgenes laterales (left=0.18, right=0.82) para que el scatter no se estire horizontalmente
        self.fig.subplots_adjust(left=0.18, right=0.82, top=0.88, bottom=0.15)
        ax = self.fig.add_subplot(111)
        self.aplicar_estilo(ax)
        df = self.df_plot
        
        if 'PM10' in df.columns and 'PM2.5' in df.columns:
            df_clean = df[['PM10', 'PM2.5']].dropna()
            if not df_clean.empty:
                x, y = df_clean['PM10'], df_clean['PM2.5']
                ax.scatter(x, y, color='#ff6b6b', alpha=0.65, s=18)
                if len(x) > 1:
                    z = np.polyfit(x, y, 1)
                    p = np.poly1d(z)
                    x_line = np.linspace(x.min(), x.max(), 100)
                    ax.plot(x_line, p(x_line), color=TEXT_LIGHT, linestyle="--", linewidth=2.0)
                    
                    ss_tot = np.sum((y - np.mean(y))**2)
                    r_squared = 1 - (np.sum((y - p(x))**2) / ss_tot) if ss_tot != 0 else 0
                    eq = f"PM2.5 = {z[0]:.2f}[PM10] + {z[1]:.2f}   R²={r_squared:.2f}"
                    ax.text(0.04, 0.90, eq, transform=ax.transAxes, color=TEXT_LIGHT, fontsize=10, fontweight='bold')
            else:
                ax.text(0.5, 0.5, "No hay datos simultáneos de PM10 y PM2.5", ha='center', va='center', color=TEXT_MUTED)
                
        ax.set_title('scatterPlot(archivo, x="PM10", y="PM2.5", linear = TRUE)', color=TEXT_LIGHT, pad=12, fontsize=11, fontweight='bold')
        ax.set_xlabel("PM10", fontsize=10)
        ax.set_ylabel("PM2.5", fontsize=10)

    def plot_histograma(self):
        # Centrado y acotado para mantener proporción rectangular estética
        self.fig.subplots_adjust(left=0.18, right=0.82, top=0.88, bottom=0.15)
        ax = self.fig.add_subplot(111)
        self.aplicar_estilo(ax)
        df = self.df_plot
        
        if 'O3' in df.columns and not df['O3'].dropna().empty:
            ax.hist(df['O3'].dropna(), bins=18, color='#888888', edgecolor='#121212', linewidth=1.0)
        else:
            ax.text(0.5, 0.5, "Sin datos válidos en la columna O3", ha='center', va='center', color=TEXT_MUTED)
            
        ax.set_title("Histograma de niveles de O3", color=TEXT_LIGHT, pad=12, fontsize=11, fontweight='bold')
        ax.set_xlabel("O3", fontsize=10)
        ax.set_ylabel("Frecuencia", fontsize=10)
        
    def generar_script_r(self):
        if self.df_ppp is None or self.df_ppp.empty:
            return

        anio_detectado = self.df_ppp['date'].dt.year.mode()[0]
        ruta_salida = fd.asksaveasfilename(
            defaultextension=".r",
            initialfile=f"codigo_r_{anio_detectado}.r",
            title="Guardar script R modificado",
            filetypes=[("Script R", "*.r")]
        )

        if ruta_salida:
            exito, mensaje = crear_script_r_modificado(
                ruta_plantilla=obtener_ruta_recurso("codigo_r.r"), 
                ruta_salida=ruta_salida, 
                anio_objetivo=int(anio_detectado),
                ruta_json=obtener_ruta_recurso("auxiliares.json")
            )
            if exito:
                self.lbl_estado.configure(text=f"Script R generado: {os.path.basename(ruta_salida)}", text_color=TEXT_LIGHT)
            else:
                self.lbl_estado.configure(text=mensaje, text_color="#ff6b6b")