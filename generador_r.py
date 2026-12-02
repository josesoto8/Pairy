import json
import re
import calendar
from utils import obtener_ruta_recurso

def crear_script_r_modificado(ruta_plantilla, ruta_salida, anio_objetivo, ruta_json="auxiliares.json"):
    # 1. Leer JSON de valores anteriores
    
    if not os.path.isabs(ruta_json):
        ruta_json = obtener_ruta_recurso(ruta_json)
    if not os.path.isabs(ruta_plantilla):
        ruta_plantilla = obtener_ruta_recurso(ruta_plantilla)
    
    try:
        with open(ruta_json, "r", encoding="utf-8") as f:
            auxiliares = json.load(f)
    except Exception as e:
        return False, f"Error al leer JSON: {e}"
    
    anio_previo = str(anio_objetivo - 1)
    if anio_previo not in auxiliares:
        return False, f"Faltan datos de {anio_previo} en {ruta_json}."
    
    # 2. Cálculos para años bisiestos
    is_leap = calendar.isleap(anio_objetivo)
    horas_totales = 8784 if is_leap else 8760
    minimo_anual = int(horas_totales * 0.75)
    minimo_dias_o3 = 275 if is_leap else 274

    # 3. Leer plantilla R original
    with open(ruta_plantilla, "r", encoding="utf-8") as f:
        codigo = f.read()

    # 4. Flexibilizar carga para aceptar archivos incompletos (forzar left/right join)
    regex_stop = r'if\s*\(\s*anyNA\(cmca\$date\)[^{]+stop\([^}]+\)\s*\}'
    reemplazo_join = (
        '# Rellenar fechas para permitir datos incompletos (ej. hasta septiembre)\n'
        '  cmca <- dplyr::right_join(cmca, data.frame(date = fechas_esperadas), by = "date") %>%\n'
        '    dplyr::arrange(date)'
    )
    codigo = re.sub(regex_stop, reemplazo_join, codigo)

    # 5. Deshabilitar stopifnot hardcodeados (usando conteo de paréntesis)
    lineas = codigo.split('\n')
    dentro_stopifnot = False
    parentesis = 0
    for i in range(len(lineas)):
        if 'stopifnot' in lineas[i] and not dentro_stopifnot:
            dentro_stopifnot = True
        
        if dentro_stopifnot:
            # Contamos cuántos paréntesis abren y cierran en esta línea
            parentesis += lineas[i].count('(') - lineas[i].count(')')
            lineas[i] = '# ' + lineas[i]  # Comentamos la línea para R
            
            # Si los paréntesis llegan a 0, terminó el bloque stopifnot
            if parentesis <= 0:
                dentro_stopifnot = False
                parentesis = 0
                
    codigo = '\n'.join(lineas)

    # 6. Insertar valores del JSON en las variables auxiliares
    valores_co = ", ".join(map(str, auxiliares[anio_previo].get("CO_ppm", [])))
    valores_o3 = ", ".join(map(str, auxiliares[anio_previo].get("O3_ppb", [])))
    codigo = re.sub(r'CO_ppm\s*=\s*c\([^)]+\)', f'CO_ppm = c({valores_co})', codigo)
    codigo = re.sub(r'O3_ppb\s*=\s*c\([^)]+\)', f'O3_ppb = c({valores_o3})', codigo)

    # 7. Reemplazo secuencial de años (inverso para evitar colisiones)
    codigo = codigo.replace("2026", str(anio_objetivo + 1))
    codigo = codigo.replace("2025", str(anio_objetivo))
    codigo = codigo.replace("2024", str(anio_previo))

    # 8. Reemplazo de constantes temporales (8760, 8767, etc.)
    codigo = codigo.replace("8760L", f"{horas_totales}L")
    codigo = codigo.replace("8760", str(horas_totales))
    codigo = codigo.replace("8767L", f"{horas_totales + 7}L")
    codigo = codigo.replace("8767", str(horas_totales + 7))
    codigo = codigo.replace("6570L", f"{minimo_anual}L")
    codigo = codigo.replace("274L", f"{minimo_dias_o3}L")

    # 9. Guardar nuevo script
    with open(ruta_salida, "w", encoding="utf-8") as f:
        f.write(codigo)
        
    return True, "Script generado exitosamente."