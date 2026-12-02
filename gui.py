import os
import sys
import customtkinter as ctk
import ctypes
from tkinterdnd2 import TkinterDnD
from PIL import Image

from codigo_fuente import ProcesadorApp
from safewilldata import CSVFixerAndMergerApp
from vsdata import AppComparador
from vista_graficas import GraficasApp
from vista_incidentes import IncidentesApp

# --- 1. LOCALIZADOR ROBUSTO DE RECURSOS ---
def obtener_ruta_recurso(ruta_relativa):
    """Busca el archivo en _internal (PyInstaller), junto al .exe o en la raíz."""
    if hasattr(sys, '_MEIPASS'):
        ruta = os.path.join(sys._MEIPASS, ruta_relativa)
        if os.path.exists(ruta):
            return ruta

    base_dir = os.path.dirname(os.path.abspath(sys.argv[0]))
    ruta = os.path.join(base_dir, ruta_relativa)
    if os.path.exists(ruta):
        return ruta

    return os.path.join(os.path.abspath("."), ruta_relativa)

# Identificador para que Windows muestre el icono en la barra de tareas
try:
    ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("pairy.app.calidadaire.1")
except Exception:
    pass

ruta_fuente = obtener_ruta_recurso("PlusJakartaDisplay-Bold.otf")
if os.name == "nt" and os.path.exists(ruta_fuente):
    ctypes.windll.gdi32.AddFontResourceExW(ruta_fuente, 0x10, 0)

# Paletas de colores
BG_COLOR = "#121212"
SIDEBAR_COLOR = "#080808"
CARD_COLOR = "#181818"        
CARD_BORDER = "#262626"       
ACCENT_YELLOW = "#ffffff"
TEXT_MUTED_YELLOW = "#b8b8b8"
ACTIVE_BTN_BG = "#231f10"
ACTIVE_TEXT = "#fffefc"       
INPUT_BG = "#1e1e1e"          
INPUT_BORDER = "#fff8e2"      
TEXT_LIGHT = "#ffffff"        
TEXT_MUTED = "#7a7a7a"        

class Dashboard(ctk.CTk, TkinterDnD.DnDWrapper):
    def __init__(self):  
        super().__init__()
        self.TkdndVersion = TkinterDnD._require(self)
        
        self.title("Pairy")
        self.geometry("1150x720")
        self.configure(fg_color=BG_COLOR)
        
        # Cierra por completo el hilo de fondo y TkinterDnD al dar clic a la X
        self.protocol("WM_DELETE_WINDOW", self.cerrar_aplicacion)
        
        # --- CARGA DEL ÍCONO CORREGIDA ---
        ruta_ico = obtener_ruta_recurso("logo.ico")
        if os.path.exists(ruta_ico):
            try:
                self.iconbitmap(ruta_ico)
                self.after(200, lambda: self.iconbitmap(ruta_ico))
            except Exception:
                pass
        
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)
        
        self.main_container = ctk.CTkFrame(self, fg_color="transparent")
        self.main_container.grid(row=0, column=1, sticky="nsew", padx=(10, 20), pady=15)
        self.main_container.grid_columnconfigure(0, weight=1)
        self.main_container.grid_rowconfigure(0, weight=1)
        
        self.botones_menu = {}
        self.indicadores_menu = {}
        self.frames_menu = {}
        self.vista_actual = None
        
        self.crear_sidebar()
        
        self.vista_crear = ProcesadorApp(self.main_container, fg_color="transparent")
        self.vista_safewill = CSVFixerAndMergerApp(self.main_container, fg_color="transparent")
        self.vista_vsdata = AppComparador(self.main_container, fg_color="transparent")
        self.vista_graficas = GraficasApp(self.main_container, fg_color="transparent")
        self.vista_incidentes = IncidentesApp(self.main_container, fg_color="transparent")
        
        self.mostrar_vista("Crear +", self.vista_crear)

    def cerrar_aplicacion(self):
        """Finaliza el proceso por completo evitando que quede colgado en segundo plano."""
        try:
            self.quit()
            self.destroy()
        except Exception:
            pass
        os._exit(0)

    def mostrar_vista(self, nombre_boton, vista_activa):
        self.vista_actual = nombre_boton
        
        for nombre, btn in self.botones_menu.items():
            if nombre == nombre_boton:
                self.frames_menu[nombre].configure(fg_color=BG_COLOR)
                btn.configure(text_color=ACCENT_YELLOW)
                self.indicadores_menu[nombre].configure(fg_color=ACCENT_YELLOW)
            else:
                self.frames_menu[nombre].configure(fg_color="transparent")
                btn.configure(text_color=TEXT_MUTED_YELLOW)
                self.indicadores_menu[nombre].configure(fg_color="transparent")

        vistas = [
            getattr(self, 'vista_crear', None),
            getattr(self, 'vista_safewill', None),
            getattr(self, 'vista_vsdata', None),
            getattr(self, 'vista_graficas', None),
            getattr(self, 'vista_incidentes', None)
        ]
        for v in vistas:
            if v is not None:
                v.grid_forget()
        
        vista_activa.grid(row=0, column=0, sticky="nsew")

    def crear_sidebar(self):
        sidebar = ctk.CTkFrame(self, fg_color=SIDEBAR_COLOR, corner_radius=20, width=220)
        sidebar.grid(row=0, column=0, sticky="nsew", padx=(15, 0), pady=15)
        sidebar.grid_propagate(False)
        sidebar.grid_columnconfigure(0, weight=1)
        sidebar.grid_rowconfigure(6, weight=1)
        
        logo_frame = ctk.CTkFrame(sidebar, fg_color="transparent")
        logo_frame.grid(row=0, column=0, padx=25, pady=(28, 35))
        
        # --- CARGA DEL LOGO CORREGIDA ---
        ruta_logo = obtener_ruta_recurso("logo.png")
        ruta_logo2 = obtener_ruta_recurso("logo2.png")
        
        # Usamos las variables de ruta resuelta, NO cadenas fijas
        if os.path.exists(ruta_logo):
            img_logo = Image.open(ruta_logo)
            self.logo_img = ctk.CTkImage(light_image=img_logo, dark_image=img_logo, size=(120, 120))
            
            if os.path.exists(ruta_logo2):
                img_logo2 = Image.open(ruta_logo2)
                self.logo_img_hover = ctk.CTkImage(light_image=img_logo2, dark_image=img_logo2, size=(120, 120))
            else:
                self.logo_img_hover = self.logo_img
            
            logo_label = ctk.CTkLabel(logo_frame, image=self.logo_img, text="")
            logo_label.pack(anchor="center")
            
            logo_label.bind("<Enter>", lambda e: logo_label.configure(image=self.logo_img_hover))
            logo_label.bind("<Leave>", lambda e: logo_label.configure(image=self.logo_img))
            
            titulo_label = ctk.CTkLabel(
                logo_frame,
                text=".pairy",
                font=ctk.CTkFont(family="Plus Jakarta Display", size=36),
                text_color=TEXT_LIGHT
            )
            titulo_label.pack(anchor="center", pady=(3, 0))
        else:
            logo_icon = ctk.CTkLabel(logo_frame, text="🐼", font=("Arial", 22), text_color=ACCENT_YELLOW)
            logo_icon.pack(side="left", padx=(0, 8))
            logo_text = ctk.CTkLabel(logo_frame, text=".pairy", font=("Arial", 22, "bold"), text_color=TEXT_LIGHT)
            logo_text.pack(side="left")
        
        menu_items = [
            ("Crear +", "＋ Crear"),
            ("Incidentes", "⚠ Incidentes"),
            ("Safewill Data", "🔗 Safewill Data"),
            ("VSData", "📊 VSData"),
            ("Graficas", "📈 Graficas")
        ]
        
        for i, (clave, texto_mostrar) in enumerate(menu_items):
            item_frame = ctk.CTkFrame(sidebar, fg_color="transparent", corner_radius=0)
            item_frame.grid(row=i+1, column=0, sticky="ew", padx=0, pady=4)
            item_frame.grid_columnconfigure(0, weight=1)
            
            self.frames_menu[clave] = item_frame
            
            indicador = ctk.CTkFrame(item_frame, width=4, height=38, corner_radius=2, fg_color="transparent")
            indicador.grid(row=0, column=0, padx=(15, 0))
            
            btn = ctk.CTkButton(
                item_frame,
                text=texto_mostrar,
                fg_color="transparent",
                hover=False, 
                text_color=TEXT_MUTED_YELLOW,
                font=("Arial", 14, "bold"),
                anchor="center", 
                height=40
            )
            btn.grid(row=0, column=0, sticky="ew", padx=0)
            
            btn._current_pad = 0
            btn._current_font = 14.0
            btn._anim_id = None

            def animar_hover(b, obj_pad, obj_font):
                if b._anim_id is not None:
                    b.after_cancel(b._anim_id)
                    
                def step():
                    animando = False
                    if b._current_pad < obj_pad:
                        b._current_pad += 1
                        animando = True
                    elif b._current_pad > obj_pad:
                        b._current_pad -= 1
                        animando = True
                        
                    if b._current_font < obj_font:
                        b._current_font += 1.0
                        animando = True
                    elif b._current_font > obj_font:
                        b._current_font -= 1.0
                        animando = True
                        
                    if animando:
                        b.grid_configure(padx=(int(b._current_pad), 0))
                        b.configure(font=("Arial", int(b._current_font), "bold"))
                        b._anim_id = b.after(15, step) 
                        
                step()
            
            def on_enter(e, b=btn, key=clave):
                if self.vista_actual != key:
                    b.configure(text_color=ACCENT_YELLOW)
                animar_hover(b, 10, 18) 

            def on_leave(e, b=btn, key=clave):
                if self.vista_actual != key:
                    b.configure(text_color=TEXT_MUTED_YELLOW)
                animar_hover(b, 0, 13) 

            btn.bind("<Enter>", on_enter)
            btn.bind("<Leave>", on_leave)
            
            self.botones_menu[clave] = btn
            self.indicadores_menu[clave] = indicador
            
        self.botones_menu["Crear +"].configure(command=lambda: self.mostrar_vista("Crear +", self.vista_crear))
        self.botones_menu["Incidentes"].configure(command=lambda: self.mostrar_vista("Incidentes", self.vista_incidentes))
        self.botones_menu["Safewill Data"].configure(command=lambda: self.mostrar_vista("Safewill Data", self.vista_safewill))
        self.botones_menu["VSData"].configure(command=lambda: self.mostrar_vista("VSData", self.vista_vsdata))
        self.botones_menu["Graficas"].configure(command=lambda: self.mostrar_vista("Graficas", self.vista_graficas))

    def notificar_cambio_usuario(self):
        pass

if __name__ == "__main__":
    app = Dashboard()
    app.mainloop()