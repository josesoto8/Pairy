# =============================================================================
# CMCA LA PAZ | MONOXIDO DE CARBONO (CO) | 2025
# SCRIPT METODOLOGICO DEPURADO Y REPRODUCIBLE
# Base: Inf_CA_2025.xlsx, hoja 1; columna CO en ppm.
# Norma: NOM-021-SSA1-2021, apartados 3.3-3.4 y 5.1-5.2.
# Fuente: https://sidof.segob.gob.mx/notas/docFuente/5634084
# Registros auxiliares: 31/12/2024 17:00-23:00, solo para ventanas 8 h.
# Salidas: controles (.xlsx) y dos figuras en PDF y PNG.
# Los datos horarios ya fueron validados por la estacion; los registros
# ausentes (-99) NO se interpolan ni se sustituyen por cero.
# =============================================================================

# 0. PAQUETES Y RUTAS -------------------------------------------------------
# Configurar opciones para que la instalación sea completamente desatendida
options(
  repos = c(CRAN = "https://cloud.r-project.org"), 
  install.packages.compile.from.source = "never" # Evita que pregunte si deseas compilar
)

paquetes <- c("readxl", "dplyr", "lubridate", "zoo", "ggplot2", "patchwork", "writexl")
pendientes <- setdiff(paquetes, rownames(installed.packages()))

# Instalar de forma silenciosa y con dependencias
if (length(pendientes) > 0) {
  install.packages(pendientes, dependencies = TRUE, quiet = TRUE)
}

# Cargar paquetes sin imprimir mensajes en la consola
suppressPackageStartupMessages({
  invisible(lapply(paquetes, require, character.only = TRUE))
})

ruta <- file.choose() # Seleccionar formato_para_r.xlsx
salida <- file.path(dirname(ruta), "CMCA_Resultados_2025", "CO")
dir.create(salida, showWarnings = FALSE, recursive = TRUE)
tz_local <- "America/Mazatlan"
limite_1h <- 26.0 # ppm
limite_8h <- 9.0  # ppm
minimo_anual <- 6570L # 75% de 8760 horas

# Redondeo positivo a UN decimal (5 sube). Usar precision completa para
# estadistica descriptiva, pero concentraciones horarias redondeadas para NOM.
redondeo_co <- function(x) floor(x * 10 + 0.5 + 1e-10) / 10

# 1. IMPORTACION Y CONTROL TEMPORAL -----------------------------------------
cmca <- readxl::read_excel(ruta, sheet = 1, na = c("", "NA", "-99"))
if (!all(c("date", "CO") %in% names(cmca))) {
  stop("La hoja 1 debe contener las columnas 'date' y 'CO'.")
}
# Excel: la etiqueta horaria corresponde al inicio del intervalo, por ejemplo
# 13:00 representa de 13:00:00 a 13:59:59. readxl puede leer las fechas en
# UTC: reinterpretar la etiqueta como hora local SIN desplazar la hora impresa.
if (inherits(cmca$date, "POSIXt")) {
  cmca$date <- lubridate::force_tz(cmca$date, tzone = tz_local)
} else if (is.numeric(cmca$date)) {
  tmp <- as.POSIXct(cmca$date * 86400, origin = "1899-12-30", tz = "UTC")
  cmca$date <- lubridate::force_tz(tmp, tzone = tz_local)
} else {
  cmca$date <- as.POSIXct(as.character(cmca$date),
                          format = "%Y-%m-%d %H:%M:%S", tz = tz_local)
}
cmca <- dplyr::arrange(cmca, date)
fechas_esperadas <- seq(
  as.POSIXct("2025-01-01 00:00:00", tz = tz_local),
  as.POSIXct("2025-12-31 23:00:00", tz = tz_local), by = "hour")
if (anyNA(cmca$date) || nrow(cmca) != 8760L || anyDuplicated(cmca$date) ||
    !identical(as.numeric(cmca$date), as.numeric(fechas_esperadas))) {
  stop("La columna date no contiene las 8760 horas locales consecutivas de 2025.")
}
if (!is.numeric(cmca$CO)) stop("La columna CO debe ser numerica.")
cmca$CO[!is.na(cmca$CO) & cmca$CO == -99] <- NA_real_
if (any(cmca$CO < 0, na.rm = TRUE)) {
  warning("Hay valores negativos de CO; verificar el tratamiento de validacion.")
}

# 2. COBERTURA HORARIA Y MENSUAL: SOLO 2025 -------------------------------
cobertura_anual_co <- cmca %>% dplyr::summarise(
  horas_esperadas = dplyr::n(),
  horas_validas = sum(!is.na(CO)),
  cobertura_pct = round(100 * horas_validas / horas_esperadas, 2),
  suficiencia_anual = horas_validas >= minimo_anual)
cobertura_mensual_co <- cmca %>%
  dplyr::mutate(mes = lubridate::month(date)) %>%
  dplyr::group_by(mes) %>%
  dplyr::summarise(horas_esperadas = dplyr::n(),
                   horas_validas = sum(!is.na(CO)),
                   cobertura_pct = round(100 * horas_validas / horas_esperadas, 2),
                   .groups = "drop")
cobertura_horaria_co <- cmca %>%
  dplyr::mutate(hora = lubridate::hour(date)) %>%
  dplyr::group_by(hora) %>%
  dplyr::summarise(horas_esperadas = dplyr::n(),
                   horas_validas = sum(!is.na(CO)),
                   cobertura_pct = round(100 * horas_validas / horas_esperadas, 2),
                   .groups = "drop")
cat("\nDISPONIBILIDAD HORARIA DE CO, 2025:\n")
print(as.data.frame(cobertura_anual_co))
print(as.data.frame(cobertura_mensual_co), row.names = FALSE)

# 3. INDICADOR NOM DE UNA HORA ---------------------------------------------
# CO ya esta expresado en ppm. No aplicar percentiles (p. ej. P99).
co_horario_2025 <- cmca %>%
  dplyr::transmute(date, CO_ppm = CO, CO_nom = redondeo_co(CO)) %>%
  dplyr::arrange(date)
resumen_co_1h <- co_horario_2025 %>% dplyr::summarise(
  registros_esperados = dplyr::n(),
  horas_validas = sum(!is.na(CO_nom)),
  cobertura_pct = round(100 * horas_validas / registros_esperados, 2),
  maximo_1h = max(CO_nom, na.rm = TRUE),
  horas_superacion = sum(CO_nom > limite_1h, na.rm = TRUE),
  cumple_suficiencia = horas_validas >= minimo_anual)

# 4. AUXILIARES DE 2024 Y SERIE CONTINUA -----------------------------------
# Valores aportados con bandera Ok por el usuario. NO sumar estas horas
# al denominador anual, ni a perfiles horarios/mensuales de 2025.
co_aux_2024 <- data.frame(
  date = as.POSIXct(paste("2024-12-31", sprintf("%02d:00:00", 17:23)),
                    format = "%Y-%m-%d %H:%M:%S", tz = tz_local),
  CO_ppm = c(0.5249, 0.5815, 0.5059, 0.5518, 1.1700, 0.9672, 1.0921))
co_serie <- dplyr::bind_rows(co_aux_2024,
                             dplyr::select(co_horario_2025, date, CO_ppm)) %>%
  dplyr::arrange(date)
if (nrow(co_serie) != 8767L || anyDuplicated(co_serie$date) ||
    !all(as.numeric(diff(co_serie$date), units = "hours") == 1)) {
  stop("Datos auxiliares y base 2025 sin continuidad horaria completa.")
}

# 5. INDICADOR NOM DE OCHO HORAS -------------------------------------------
# Cada ventana utiliza la hora de interes y siete anteriores. Minimo 6 de 8
# valores horarios validos; los faltantes NO cuentan como 0.
promedio_co_8h <- function(x) {
  if (sum(!is.na(x)) >= 6L) mean(x, na.rm = TRUE) else NA_real_
}
co_movil_8h <- co_serie %>%
  dplyr::mutate(
    CO_nom = redondeo_co(CO_ppm),
    promedio_8h = zoo::rollapply(CO_nom, width = 8,
                                 FUN = promedio_co_8h, align = "right", fill = NA_real_),
    promedio_8h_nom = redondeo_co(promedio_8h)) %>%
  dplyr::filter(date >= as.POSIXct("2025-01-01 00:00:00", tz = tz_local),
                date < as.POSIXct("2026-01-01 00:00:00", tz = tz_local))
resumen_co_8h <- co_movil_8h %>% dplyr::summarise(
  registros_esperados = dplyr::n(),
  promedios_validos = sum(!is.na(promedio_8h_nom)),
  promedios_insuficientes = sum(is.na(promedio_8h_nom)),
  cobertura_pct = round(100 * promedios_validos / registros_esperados, 2),
  suficiencia_anual = promedios_validos >= minimo_anual,
  maximo_8h = max(promedio_8h_nom, na.rm = TRUE),
  ventanas_superiores_9ppm = sum(promedio_8h_nom > limite_8h, na.rm = TRUE))
co_cobertura_movil_mensual <- co_movil_8h %>%
  dplyr::mutate(mes = lubridate::month(date)) %>%
  dplyr::group_by(mes) %>%
  dplyr::summarise(registros_esperados = dplyr::n(),
                   promedios_validos = sum(!is.na(promedio_8h_nom)),
                   promedios_insuficientes = sum(is.na(promedio_8h_nom)),
                   cobertura_pct = round(100 * promedios_validos / registros_esperados, 2),
                   .groups = "drop")

# Función de decision para cada indicador: cumplimiento si cobertura >=75%
# y maximo <= limite; incumplimiento ante valor superior al limite incluso
# con cobertura insuficiente; de otro modo: indeterminable por suficiencia.
evaluar_co <- function(n_validos, maximo, limite) {
  if (!is.finite(maximo)) return("Sin datos validos")
  if (maximo > limite) return("No cumple")
  if (n_validos >= minimo_anual) return("Cumple")
  "No determinable: suficiencia inferior al 75%"
}
resultados_nom_co <- data.frame(
  indicador = c("CO 1 hora", "CO 8 horas"),
  registros_esperados = c(8760L, 8760L),
  registros_validos = c(resumen_co_1h$horas_validas,
                        resumen_co_8h$promedios_validos),
  cobertura_pct = c(resumen_co_1h$cobertura_pct,
                    resumen_co_8h$cobertura_pct),
  maximo_ppm = c(resumen_co_1h$maximo_1h, resumen_co_8h$maximo_8h),
  limite_ppm = c(limite_1h, limite_8h),
  registros_sobre_limite = c(resumen_co_1h$horas_superacion,
                             resumen_co_8h$ventanas_superiores_9ppm)) %>%
  dplyr::mutate(evaluacion = mapply(evaluar_co, registros_validos,
                                    maximo_ppm, limite_ppm))
cat("\nRESULTADOS NORMATIVOS (maximos anuales):\n")
print(as.data.frame(resultados_nom_co), row.names = FALSE)

# 6. MAXIMOS DIARIOS OBSERVADOS (DESCRIPTIVOS, SIN CRITERIO 18 H) ----------
# Son valores observados para la grafica, NO un reemplazo de la NOM.
co_diario_1h <- co_horario_2025 %>%
  dplyr::mutate(fecha = as.Date(date, tz = tz_local)) %>%
  dplyr::group_by(fecha) %>%
  dplyr::summarise(horas_validas = sum(!is.na(CO_nom)),
                   maximo_1h = if (sum(!is.na(CO_nom)) > 0) max(CO_nom, na.rm = TRUE)
                   else NA_real_, .groups = "drop")
co_diario_8h <- co_movil_8h %>%
  dplyr::mutate(fecha = as.Date(date, tz = tz_local)) %>%
  dplyr::group_by(fecha) %>%
  dplyr::summarise(promedios_validos = sum(!is.na(promedio_8h_nom)),
                   maximo_8h = if (sum(!is.na(promedio_8h_nom)) > 0)
                     max(promedio_8h_nom, na.rm = TRUE) else NA_real_,
                   .groups = "drop")
resumen_maximos_co <- data.frame(
  indicador = c("1 hora", "8 horas"),
  dias_con_datos = c(sum(!is.na(co_diario_1h$maximo_1h)),
                     sum(!is.na(co_diario_8h$maximo_8h))),
  dias_sin_datos = c(sum(is.na(co_diario_1h$maximo_1h)),
                     sum(is.na(co_diario_8h$maximo_8h))),
  maximo_anual = c(max(co_diario_1h$maximo_1h, na.rm = TRUE),
                   max(co_diario_8h$maximo_8h, na.rm = TRUE)))

# 7. PERFILES DESCRIPTIVOS: SOLO 2025 --------------------------------------
# Criterio de >=18 horas/dia SOLO DESCRIPTIVO; no es criterio de NOM CO.
co_diario_descriptivo <- cmca %>%
  dplyr::mutate(fecha = as.Date(date, tz = tz_local)) %>%
  dplyr::group_by(fecha) %>%
  dplyr::summarise(horas_validas = sum(!is.na(CO)),
                   promedio_diario = if (sum(!is.na(CO)) >= 18)
                     mean(CO, na.rm = TRUE) else NA_real_, .groups = "drop") %>%
  dplyr::mutate(dia_valido = horas_validas >= 18,
                mes = lubridate::month(fecha))
co_cobertura_diaria_mensual <- co_diario_descriptivo %>%
  dplyr::group_by(mes) %>%
  dplyr::summarise(dias_esperados = dplyr::n(),
                   dias_validos = sum(dia_valido),
                   cobertura_pct = round(100 * dias_validos / dias_esperados, 2),
                   .groups = "drop")
# Conservar explicitamente los 12 meses, incluso Sep y Oct con NA.
co_perfil_mensual <- co_diario_descriptivo %>%
  dplyr::group_by(mes) %>%
  dplyr::summarise(dias_validos = sum(dia_valido),
                   promedio_mensual = if (sum(dia_valido) > 0)
                     mean(promedio_diario, na.rm = TRUE) else NA_real_,
                   .groups = "drop")
co_horas <- cmca %>%
  dplyr::mutate(fecha = as.Date(date, tz = tz_local),
                hora = lubridate::hour(date)) %>%
  dplyr::left_join(dplyr::select(co_diario_descriptivo, fecha, dia_valido),
                   by = "fecha")
co_perfil_horario <- co_horas %>%
  dplyr::group_by(hora) %>%
  dplyr::summarise(n_validos = sum(!is.na(CO)),
                   promedio_horario = mean(CO, na.rm = TRUE),
                   promedio_dias_validos = mean(CO[dia_valido], na.rm = TRUE),
                   .groups = "drop") %>%
  dplyr::mutate(diferencia = promedio_horario - promedio_dias_validos)
sensibilidad_co <- co_perfil_horario %>%
  dplyr::summarise(diferencia_max_abs = max(abs(diferencia)),
                   diferencia_media_abs = mean(abs(diferencia)))
cat("\nCOBERTURA DE DIAS (DESCRIPTIVA):\n")
print(as.data.frame(co_cobertura_diaria_mensual), row.names = FALSE)
cat("\nSENSIBILIDAD PERFIL HORARIO:\n")
print(as.data.frame(sensibilidad_co))

# 8. GRAFICA 1: MAXIMOS DIARIOS OBSERVADOS DE UNA Y OCHO HORAS -------------
# No graficar limites de 26 y 9 ppm para no comprimir las variaciones.
# No conectar dias sin datos; sin eje Y interrumpido.
co_plot_1h <- co_diario_1h %>% dplyr::arrange(fecha) %>%
  dplyr::mutate(tramo = cumsum(is.na(maximo_1h)))
co_plot_8h <- co_diario_8h %>% dplyr::arrange(fecha) %>%
  dplyr::mutate(tramo = cumsum(is.na(maximo_8h)))
eje_meses <- seq(as.Date("2025-01-01"), as.Date("2025-12-01"), by = "month")
limites_2025 <- as.Date(c("2025-01-01", "2025-12-31"))

estilo_co <- ggplot2::theme_minimal(base_size = 11) +
  ggplot2::theme(plot.title = ggplot2::element_text(face = "bold"),
                 panel.grid.minor = ggplot2::element_blank())
grafica_co_1h <- ggplot2::ggplot(co_plot_1h,
                                 ggplot2::aes(x = fecha, y = maximo_1h)) +
  ggplot2::geom_line(ggplot2::aes(group = tramo), color = "#376E91",
                     linewidth = 0.55, na.rm = TRUE) +
  ggplot2::scale_x_date(breaks = eje_meses, date_labels = "%b",
                        limits = limites_2025,
                        expand = ggplot2::expansion(mult = c(0.01, 0.01))) +
  ggplot2::scale_y_continuous(limits = c(0, 4.5), breaks = seq(0, 4, by = 1)) +
  ggplot2::labs(title = "A. Máximos diarios de 1 hora", x = NULL,
                y = "CO (ppm)") + estilo_co

grafica_co_8h <- ggplot2::ggplot(co_plot_8h,
                                 ggplot2::aes(x = fecha, y = maximo_8h)) +
  ggplot2::geom_line(ggplot2::aes(group = tramo), color = "#376E91",
                     linewidth = 0.55, na.rm = TRUE) +
  ggplot2::scale_x_date(breaks = eje_meses, date_labels = "%b",
                        limits = limites_2025,
                        expand = ggplot2::expansion(mult = c(0.01, 0.01))) +
  ggplot2::scale_y_continuous(limits = c(0, 1.8),
                              breaks = seq(0, 1.8, by = 0.3)) +
  ggplot2::labs(title = "B. Máximos diarios de 8 horas",
                x = "Mes de 2025", y = "CO (ppm)") + estilo_co

grafica_co <- (grafica_co_1h / grafica_co_8h) +
  patchwork::plot_annotation(
    title = "Concentraciones máximas diarias de CO de 1 y 8 horas",
    subtitle = "CMCA La Paz, Baja California Sur | 2025")

# 9. GRAFICA 2: VARIACION HORARIA Y MENSUAL ---------------------------------
# Escalas comparables; septiembre y octubre sin observaciones mensuales.
meses_co <- c("Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago",
              "Sep", "Oct", "Nov", "Dic")
co_plot_mensual <- co_perfil_mensual %>% dplyr::arrange(mes) %>%
  dplyr::mutate(tramo = cumsum(is.na(promedio_mensual)))
grafica_co_horaria <- ggplot2::ggplot(co_perfil_horario,
                                      ggplot2::aes(x = hora, y = promedio_horario)) +
  ggplot2::geom_line(color = "#376E91", linewidth = 0.85) +
  ggplot2::geom_point(color = "#376E91", size = 1.5) +
  ggplot2::scale_x_continuous(breaks = seq(0, 23, by = 2), limits = c(0, 23)) +
  ggplot2::scale_y_continuous(limits = c(0, 1), breaks = seq(0, 1, by = 0.2)) +
  ggplot2::labs(title = "A. Variación horaria", x = "Hora del día",
                y = "CO (ppm)") + estilo_co

grafica_co_mensual <- ggplot2::ggplot(co_plot_mensual,
                                      ggplot2::aes(x = mes, y = promedio_mensual)) +
  ggplot2::geom_line(ggplot2::aes(group = tramo), color = "#376E91",
                     linewidth = 0.85, na.rm = TRUE) +
  ggplot2::geom_point(color = "#376E91", size = 1.5, na.rm = TRUE) +
  ggplot2::scale_x_continuous(breaks = 1:12, labels = meses_co,
                              limits = c(1, 12)) +
  ggplot2::scale_y_continuous(limits = c(0, 1), breaks = seq(0, 1, by = 0.2)) +
  ggplot2::labs(title = "B. Variación mensual", x = "Mes de 2025",
                y = "CO (ppm)") + estilo_co

grafica_perfiles_co <- (grafica_co_horaria | grafica_co_mensual) +
  patchwork::plot_annotation(title = "Variación horaria y mensual de CO",
                             subtitle = "CMCA La Paz, Baja California Sur | 2025")

# 10. COMPROBACIONES DE REPRODUCIBILIDAD -----------------------------------
# Si cambia formalmente la base validada, revisar primero estos controles.
stopifnot(
  nrow(co_movil_8h) == 8760L,
  cobertura_anual_co$horas_validas == 6718L,
  sum(!is.na(co_movil_8h$promedio_8h_nom)) == 6473L,
  abs(resumen_co_1h$maximo_1h - 4.1) < 1e-9,
  abs(resumen_co_8h$maximo_8h - 1.6) < 1e-9,
  sum(!is.na(co_diario_1h$maximo_1h)) == 309L,
  sum(!is.na(co_diario_8h$maximo_8h)) == 298L,
  sum(co_diario_descriptivo$dia_valido) == 259L,
  sum(is.na(co_perfil_mensual$promedio_mensual)) == 2L,
  all(is.na(co_perfil_mensual$promedio_mensual[c(9, 10)])),
  resultados_nom_co$evaluacion[1] == "Cumple",
  resultados_nom_co$evaluacion[2] ==
    "No determinable: suficiencia inferior al 75%"
)
cat("\nControles CO coincidentes con los resultados revisados.\n")

# 11. EXPORTACION DE TABLAS DE AUDITORIA Y FIGURAS -------------------------
# Excel como respaldo de auditoria, no como tablas adicionales del informe.
writexl::write_xlsx(list(
  CO_resultados_NOM = resultados_nom_co,
  CO_disponibilidad = cobertura_anual_co,
  CO_cobertura_mensual = cobertura_mensual_co,
  CO_cobertura_horaria = cobertura_horaria_co,
  CO_auxiliar_2024 = co_aux_2024,
  CO_serie_movil_8h = co_movil_8h,
  CO_cobertura_movil_mes = co_cobertura_movil_mensual,
  CO_maximos_1h_diarios = co_diario_1h,
  CO_maximos_8h_diarios = co_diario_8h,
  CO_maximos_resumen = resumen_maximos_co,
  CO_diario_descriptivo = co_diario_descriptivo,
  CO_cobertura_dias_mes = co_cobertura_diaria_mensual,
  CO_perfil_horario = co_perfil_horario,
  CO_perfil_mensual = co_perfil_mensual,
  CO_sensibilidad = sensibilidad_co
), path = file.path(salida, "CMCA_CO_resultados_y_controles_2025.xlsx"))

ggplot2::ggsave(file.path(salida, "CMCA_2025_CO_maximos_diarios.pdf"),
                plot = grafica_co, width = 11, height = 6.5, units = "in")
ggplot2::ggsave(file.path(salida, "CMCA_2025_CO_maximos_diarios.png"),
                plot = grafica_co, width = 11, height = 6.5, units = "in", dpi = 300)
ggplot2::ggsave(file.path(salida, "CMCA_2025_CO_variacion_horaria_mensual.pdf"),
                plot = grafica_perfiles_co, width = 11, height = 5.5, units = "in")
ggplot2::ggsave(file.path(salida, "CMCA_2025_CO_variacion_horaria_mensual.png"),
                plot = grafica_perfiles_co, width = 11, height = 5.5, units = "in", dpi = 300)
cat("\nArchivos guardados en: ", normalizePath(salida), "\n", sep = "")
# FIN

# =============================================================================
# CMCA LA PAZ | DIOXIDO DE NITROGENO (NO2) | AÑO 2025
# SCRIPT METODOLOGICO DEPURADO Y REPRODUCIBLE
# Base: Inf_CA_2025.xlsx, hoja 1; NO2 (ppb).
# Norma: NOM-023-SSA1-2021, numerales 5.1 y 5.2.
# https://sidof.segob.gob.mx/notas/docFuente/5633854
# NO y NOX NO se utilizan para determinar el cumplimiento de esta NOM.
# Dias con >=18 horas: umbral EXCLUSIVAMENTE descriptivo, no normativo.
# Datos -99 se consideran faltantes; no se imputan.
# =============================================================================

# 0. PAQUETES Y RUTAS -------------------------------------------------------
salida <- file.path(dirname(ruta), "CMCA_Resultados_2025", "NO2")
dir.create(salida, showWarnings = FALSE, recursive = TRUE)
tz_local <- "America/Mazatlan"
limite_1h <- 0.106 # ppm
limite_anual <- 0.021 # ppm
minimo_anual <- 6570L # 75 % de 8760 registros horarios
redondeo_no2 <- function(x) floor(x * 1000 + 0.5 + 1e-10) / 1000

# 1. IMPORTACION Y CONTROL DE FECHAS ----------------------------------------
cmca <- readxl::read_excel(ruta, sheet = 1, na = c("", "NA", "-99"))
if (!all(c("date", "NO2") %in% names(cmca))) {
  stop("Se requieren las columnas 'date' y 'NO2' en la primera hoja.")
}
# La fecha de Excel indica el INICIO del intervalo horario local.
# Reinterpretar el reloj de readxl sin desplazar la hora que figura en Excel.
if (inherits(cmca$date, "POSIXt")) {
  cmca$date <- lubridate::force_tz(cmca$date, tzone = tz_local)
} else if (is.numeric(cmca$date)) {
  origen <- as.POSIXct(cmca$date * 86400,
                       origin = "1899-12-30", tz = "UTC")
  cmca$date <- lubridate::force_tz(origen, tzone = tz_local)
} else {
  cmca$date <- as.POSIXct(as.character(cmca$date),
                          format = "%Y-%m-%d %H:%M:%S", tz = tz_local)
}
cmca <- dplyr::arrange(cmca, date)
fechas_esperadas <- seq(
  as.POSIXct("2025-01-01 00:00:00", tz = tz_local),
  as.POSIXct("2025-12-31 23:00:00", tz = tz_local), by = "hour")
if (anyNA(cmca$date) || nrow(cmca) != 8760L || anyDuplicated(cmca$date) ||
    !identical(as.numeric(cmca$date), as.numeric(fechas_esperadas))) {
  stop("Revisar columna date: no coinciden las 8760 horas locales de 2025.")
}
if (!is.numeric(cmca$NO2)) stop("NO2 debe ser numerica.")
cmca$NO2[!is.na(cmca$NO2) & cmca$NO2 == -99] <- NA_real_
if (any(cmca$NO2 < 0, na.rm = TRUE)) {
  warning("Hay NO2 negativo: revisar criterios de validacion de la estacion.")
}

# 2. CONVERSION ppb A ppm Y COBERTURA ---------------------------------------
no2_2025 <- cmca %>%
  dplyr::transmute(date, NO2_ppb = NO2, NO2_ppm = NO2 / 1000) %>%
  dplyr::arrange(date)
cobertura_anual_no2 <- no2_2025 %>% dplyr::summarise(
  horas_esperadas = dplyr::n(),
  horas_validas = sum(!is.na(NO2_ppm)),
  cobertura_pct = round(100 * horas_validas / horas_esperadas, 2),
  suficiencia_anual = horas_validas >= minimo_anual)
cobertura_mensual_no2 <- no2_2025 %>%
  dplyr::mutate(mes = lubridate::month(date)) %>%
  dplyr::group_by(mes) %>%
  dplyr::summarise(horas_esperadas = dplyr::n(),
                   horas_validas = sum(!is.na(NO2_ppm)),
                   cobertura_pct = round(100 * horas_validas / horas_esperadas, 2),
                   .groups = "drop")
cobertura_horaria_no2 <- no2_2025 %>%
  dplyr::mutate(hora = lubridate::hour(date)) %>%
  dplyr::group_by(hora) %>%
  dplyr::summarise(horas_esperadas = dplyr::n(),
                   horas_validas = sum(!is.na(NO2_ppm)),
                   cobertura_pct = round(100 * horas_validas / horas_esperadas, 2),
                   .groups = "drop")

# 3. EVALUACION NORMATIVA NOM-023-SSA1-2021 -------------------------------
# Redondear cada concentracion horaria a 0.001 ppm (numeral 5.2.1).
# El promedio anual se obtiene de las concentraciones horarias redondeadas;
# el promedio de las originales se conserva como prueba de sensibilidad.
# La suficiencia anual exige >=75% de horas validas (numeral 5.2.2).
no2_normativo <- no2_2025 %>%
  dplyr::mutate(NO2_horario_nom = redondeo_no2(NO2_ppm))
comparacion_no2_anual <- no2_normativo %>% dplyr::summarise(
  promedio_original = mean(NO2_ppm, na.rm = TRUE),
  promedio_horario_redondeado = mean(NO2_horario_nom, na.rm = TRUE),
  resultado_original_redondeado = redondeo_no2(promedio_original),
  resultado_normativo = redondeo_no2(promedio_horario_redondeado))
resumen_normativo_no2 <- no2_normativo %>% dplyr::summarise(
  horas_esperadas = dplyr::n(),
  horas_validas = sum(!is.na(NO2_horario_nom)),
  cobertura_pct = round(100 * horas_validas / horas_esperadas, 2),
  suficiencia_anual = horas_validas >= minimo_anual,
  maximo_1h = max(NO2_horario_nom, na.rm = TRUE),
  promedio_anual_sin_redondear = mean(NO2_horario_nom, na.rm = TRUE),
  promedio_anual_nom = redondeo_no2(promedio_anual_sin_redondear),
  horas_superiores_0106 = sum(NO2_horario_nom > limite_1h, na.rm = TRUE)) %>%
  dplyr::mutate(
    evaluacion_1h = dplyr::case_when(
      maximo_1h > limite_1h ~ "No cumple",
      suficiencia_anual ~ "Cumple", TRUE ~ "No determinable"),
    evaluacion_anual = dplyr::case_when(
      !suficiencia_anual ~ "No determinable",
      promedio_anual_nom <= limite_anual ~ "Cumple",
      TRUE ~ "No cumple"))

# Tabla principal de OCHO indicadores (formato homogeneo del informe).
# Se conserva el orden: disponibilidad/suficiencia/valores/limites/
# superaciones/evaluacion. Los datos descriptivos van en tablas auxiliares.
tabla_informe_no2 <- data.frame(
  Indicador = c("Disponibilidad horaria anual", "Suficiencia anual",
                "Maximo anual de 1 hora", "Limite normativo de 1 hora",
                "Promedio anual", "Limite normativo anual",
                "Horas superiores al limite de 1 hora", "Evaluacion NOM-023-SSA1-2021"),
  Resultado_2025 = c(
    sprintf("%.2f %% (%s de 8,760 registros)",
            cobertura_anual_no2$cobertura_pct,
            format(cobertura_anual_no2$horas_validas, big.mark = ",", scientific = FALSE)),
    if (cobertura_anual_no2$suficiencia_anual) "Cumple (minimo 75 %)"
    else "Insuficiente (minimo 75 %)",
    sprintf("%.3f ppm", resumen_normativo_no2$maximo_1h),
    sprintf("%.3f ppm", limite_1h),
    sprintf("%.3f ppm", resumen_normativo_no2$promedio_anual_nom),
    sprintf("%.3f ppm", limite_anual),
    as.character(resumen_normativo_no2$horas_superiores_0106),
    if (resumen_normativo_no2$evaluacion_1h == "Cumple" &&
        resumen_normativo_no2$evaluacion_anual == "Cumple")
      "Cumple ambos limites" else
        paste("1 hora:", resumen_normativo_no2$evaluacion_1h,
              "; anual:", resumen_normativo_no2$evaluacion_anual)),
  stringsAsFactors = FALSE)
cat("\nTABLA NORMATIVA NO2 (INFORME):\n")
print(tabla_informe_no2, row.names = FALSE)
cat("\nEFECTO DEL REDONDEO:\n")
print(as.data.frame(comparacion_no2_anual))

# 4. MAXIMOS DIARIOS HORARIOS OBSERVADOS -----------------------------------
# No aplicar aqui filtro de 18 h; cada valor es el maximo OBSERVADO del dia.
no2_diario_maximos <- no2_normativo %>%
  dplyr::mutate(fecha = as.Date(date, tz = tz_local)) %>%
  dplyr::group_by(fecha) %>%
  dplyr::summarise(horas_validas = sum(!is.na(NO2_horario_nom)),
                   maximo_1h = if (sum(!is.na(NO2_horario_nom)) > 0)
                     max(NO2_horario_nom, na.rm = TRUE) else NA_real_, .groups = "drop")
resumen_maximos_no2 <- no2_diario_maximos %>% dplyr::summarise(
  dias_esperados = dplyr::n(),
  dias_con_datos = sum(!is.na(maximo_1h)),
  dias_sin_datos = sum(is.na(maximo_1h)),
  maximo_anual = max(maximo_1h, na.rm = TRUE))
no2_dias_escasos <- no2_diario_maximos %>%
  dplyr::filter(horas_validas > 0, horas_validas < 18)
no2_top10 <- no2_diario_maximos %>%
  dplyr::filter(!is.na(maximo_1h)) %>%
  dplyr::arrange(dplyr::desc(maximo_1h)) %>% utils::head(10)

# 5. SUFICIENCIA DESCRIPTIVA DE DIAS Y PERFIL MENSUAL -----------------------
# >=18 de 24 horas es un criterio descriptivo del informe, NO un umbral
# de suficiencia para determinar cumplimiento de la NOM-023.
no2_diario_descriptivo <- no2_2025 %>%
  dplyr::mutate(fecha = as.Date(date, tz = tz_local)) %>%
  dplyr::group_by(fecha) %>%
  dplyr::summarise(horas_validas = sum(!is.na(NO2_ppm)),
                   promedio_diario = if (sum(!is.na(NO2_ppm)) >= 18)
                     mean(NO2_ppm, na.rm = TRUE) else NA_real_, .groups = "drop") %>%
  dplyr::mutate(dia_valido = horas_validas >= 18,
                mes = lubridate::month(fecha))
no2_cobertura_diaria_mensual <- no2_diario_descriptivo %>%
  dplyr::group_by(mes) %>%
  dplyr::summarise(dias_esperados = dplyr::n(),
                   dias_validos = sum(dia_valido),
                   cobertura_pct = round(100 * dias_validos / dias_esperados, 2),
                   .groups = "drop")
no2_perfil_mensual <- no2_diario_descriptivo %>%
  dplyr::group_by(mes) %>%
  dplyr::summarise(dias_validos = sum(dia_valido),
                   promedio_mensual = if (sum(dia_valido) > 0)
                     mean(promedio_diario, na.rm = TRUE) else NA_real_,
                   .groups = "drop")

# 6. PERFIL HORARIO Y PRUEBA DE SENSIBILIDAD -------------------------------
# A diferencia del perfil mensual, el horario utiliza TODAS las horas
# validas; la variante con dias suficientes permite cuantificar sensibilidad.
no2_horas <- no2_2025 %>%
  dplyr::mutate(fecha = as.Date(date, tz = tz_local),
                hora = lubridate::hour(date)) %>%
  dplyr::left_join(
    dplyr::select(no2_diario_descriptivo, fecha, dia_valido), by = "fecha")
no2_perfil_horario <- no2_horas %>%
  dplyr::group_by(hora) %>%
  dplyr::summarise(n_validos = sum(!is.na(NO2_ppm)),
                   promedio_horario = mean(NO2_ppm, na.rm = TRUE),
                   promedio_dias_validos = mean(NO2_ppm[dia_valido], na.rm = TRUE),
                   .groups = "drop") %>%
  dplyr::mutate(diferencia = promedio_horario - promedio_dias_validos)
sensibilidad_no2 <- no2_perfil_horario %>% dplyr::summarise(
  diferencia_max_abs = max(abs(diferencia)),
  diferencia_media_abs = mean(abs(diferencia)))
cat("\nDISPONIBILIDAD DIARIA POR MES:\n")
print(as.data.frame(no2_cobertura_diaria_mensual), row.names = FALSE)
cat("\nSENSIBILIDAD HORARIA:\n")
print(as.data.frame(sensibilidad_no2))

# 7. GRAFICA 1: MAXIMOS DIARIOS OBSERVADOS ----------------------------------
# Sin linea de 0.106 ppm: comprimiria la variabilidad de la serie.
# Mantener los dias sin datos como NA y no unir tramos separados.
meses_no2 <- c("Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago",
               "Sep", "Oct", "Nov", "Dic")
fechas_no2 <- seq(as.Date("2025-01-01"),
                  as.Date("2025-12-01"), by = "month")
estilo_no2 <- ggplot2::theme_minimal(base_size = 11) +
  ggplot2::theme(plot.title = ggplot2::element_text(face = "bold"),
                 panel.grid.minor = ggplot2::element_blank())
no2_plot_maximos <- no2_diario_maximos %>% dplyr::arrange(fecha) %>%
  dplyr::mutate(tramo = cumsum(is.na(maximo_1h)))
grafica_no2_maximos <- ggplot2::ggplot(no2_plot_maximos,
                                       ggplot2::aes(x = fecha, y = maximo_1h)) +
  ggplot2::geom_line(ggplot2::aes(group = tramo), color = "#376E91",
                     linewidth = 0.65, na.rm = TRUE) +
  ggplot2::geom_point(color = "#376E91", size = 0.65, na.rm = TRUE) +
  ggplot2::scale_x_date(breaks = fechas_no2, labels = meses_no2,
                        limits = as.Date(c("2025-01-01", "2025-12-31")),
                        expand = ggplot2::expansion(mult = c(0.01, 0.01))) +
  ggplot2::scale_y_continuous(limits = c(0, 0.050),
                              breaks = seq(0, 0.050, by = 0.010),
                              labels = function(x) sprintf("%.3f", x)) +
  ggplot2::labs(
    title = expression("Concentraciones máximas diarias de " * NO[2] * " de 1 hora"),
    subtitle = "CMCA La Paz, Baja California Sur | 2025",
    x = "Mes de 2025", y = expression(NO[2] ~ "(ppm)")) + estilo_no2

# 8. GRAFICA 2: VARIACION HORARIA Y MENSUAL ---------------------------------
# Comparar con el mismo eje Y en ambos paneles.
grafica_no2_horaria <- ggplot2::ggplot(no2_perfil_horario,
                                       ggplot2::aes(x = hora, y = promedio_horario)) +
  ggplot2::geom_line(color = "#376E91", linewidth = 0.85) +
  ggplot2::geom_point(color = "#376E91", size = 1.5) +
  ggplot2::scale_x_continuous(breaks = seq(0, 23, by = 2), limits = c(0, 23)) +
  ggplot2::scale_y_continuous(limits = c(0, 0.018),
                              breaks = seq(0, 0.018, by = 0.003),
                              labels = function(x) sprintf("%.3f", x)) +
  ggplot2::labs(title = "A. Variación horaria", x = "Hora del día",
                y = expression(NO[2] ~ "(ppm)")) + estilo_no2
no2_plot_mensual <- no2_perfil_mensual %>% dplyr::arrange(mes) %>%
  dplyr::mutate(tramo = cumsum(is.na(promedio_mensual)))
grafica_no2_mensual <- ggplot2::ggplot(no2_plot_mensual,
                                       ggplot2::aes(x = mes, y = promedio_mensual)) +
  ggplot2::geom_line(ggplot2::aes(group = tramo),
                     color = "#376E91", linewidth = 0.85, na.rm = TRUE) +
  ggplot2::geom_point(color = "#376E91", size = 1.5, na.rm = TRUE) +
  ggplot2::scale_x_continuous(breaks = 1:12, labels = meses_no2,
                              limits = c(1, 12)) +
  ggplot2::scale_y_continuous(limits = c(0, 0.018),
                              breaks = seq(0, 0.018, by = 0.003),
                              labels = function(x) sprintf("%.3f", x)) +
  ggplot2::labs(title = "B. Variación mensual", x = "Mes de 2025",
                y = expression(NO[2] ~ "(ppm)")) + estilo_no2
grafica_perfiles_no2 <- (grafica_no2_horaria | grafica_no2_mensual) +
  patchwork::plot_annotation(
    title = expression("Variación horaria y mensual de " * NO[2]),
    subtitle = "CMCA La Paz, Baja California Sur | 2025")

# 9. CONTROLES DE REPRODUCIBILIDAD -----------------------------------------
# Si se actualiza la base validada, investigar diferencias antes de retirar
# las verificaciones: no alterar cifras para forzar su coincidencia.
stopifnot(
  nrow(no2_2025) == 8760L,
  cobertura_anual_no2$horas_validas == 7737L,
  abs(cobertura_anual_no2$cobertura_pct - 88.32) < 1e-9,
  abs(resumen_normativo_no2$maximo_1h - 0.044) < 1e-9,
  abs(resumen_normativo_no2$promedio_anual_nom - 0.009) < 1e-9,
  abs(comparacion_no2_anual$resultado_original_redondeado - 0.008) < 1e-9,
  resumen_normativo_no2$horas_superiores_0106 == 0L,
  resumen_normativo_no2$evaluacion_1h == "Cumple",
  resumen_normativo_no2$evaluacion_anual == "Cumple",
  resumen_maximos_no2$dias_con_datos == 336L,
  sum(no2_diario_descriptivo$dia_valido) == 313L,
  nrow(no2_dias_escasos) == 23L,
  no2_cobertura_diaria_mensual$dias_validos[9] == 10L,
  abs(sensibilidad_no2$diferencia_max_abs - 0.0001795584) < 1e-7
)
cat("\nControles NO2 coincidentes con los resultados revisados.\n")

# 10. EXPORTACION DE RESPALDOS Y FIGURAS ----------------------------------
writexl::write_xlsx(list(
  NO2_tabla_informe = tabla_informe_no2,
  NO2_resultados_NOM = resumen_normativo_no2,
  NO2_comparacion_redondeo = comparacion_no2_anual,
  NO2_cobertura_anual = cobertura_anual_no2,
  NO2_cobertura_mensual = cobertura_mensual_no2,
  NO2_cobertura_horaria = cobertura_horaria_no2,
  NO2_maximos_diarios = no2_diario_maximos,
  NO2_resumen_maximos = resumen_maximos_no2,
  NO2_dias_escasos = no2_dias_escasos,
  NO2_top10_maximos = no2_top10,
  NO2_diario_descriptivo = no2_diario_descriptivo,
  NO2_cobertura_dias_mes = no2_cobertura_diaria_mensual,
  NO2_perfil_mensual = no2_perfil_mensual,
  NO2_perfil_horario = no2_perfil_horario,
  NO2_sensibilidad = sensibilidad_no2
), path = file.path(salida, "CMCA_NO2_resultados_y_controles_2025.xlsx"))
ggplot2::ggsave(file.path(salida, "CMCA_2025_NO2_maximos_diarios.pdf"),
                plot = grafica_no2_maximos, width = 11, height = 5.5, units = "in")
ggplot2::ggsave(file.path(salida, "CMCA_2025_NO2_maximos_diarios.png"),
                plot = grafica_no2_maximos, width = 11, height = 5.5, units = "in", dpi = 300)
ggplot2::ggsave(file.path(salida, "CMCA_2025_NO2_variacion_horaria_mensual.pdf"),
                plot = grafica_perfiles_no2, width = 11, height = 5.5, units = "in")
ggplot2::ggsave(file.path(salida, "CMCA_2025_NO2_variacion_horaria_mensual.png"),
                plot = grafica_perfiles_no2, width = 11, height = 5.5, units = "in", dpi = 300)
cat("\nArchivos guardados en: ", normalizePath(salida), "\n", sep = "")
# FIN

# =============================================================================
# CMCA LA PAZ | OZONO (O3) | AÑO 2025
# SCRIPT METODOLOGICO DEPURADO Y REPRODUCIBLE
# Base: Inf_CA_2025.xlsx, hoja 1, columnas date y O3 (ppb).
# Norma: NOM-020-SSA1-2021, definicion 3.5 y numerales 5.1 y 5.2.
# Salidas: controles de auditoria (.xlsx), resumen de consola, 2 figuras PDF/PNG.
# Datos auxiliares: 31/dic/2024 17:00-23:00, EXCLUSIVOS de ventanas de 8 h.
# NO sustituye la validacion instrumental/operativa de la estacion.
# =============================================================================

# 0. PAQUETES Y RUTAS -------------------------------------------------------
salida <- file.path(dirname(ruta), "CMCA_Resultados_2025", "O3")
dir.create(salida, showWarnings = FALSE, recursive = TRUE)
tz_local <- "America/Mazatlan"
limite_1h <- 0.090  # ppm, 2025
limite_8h <- 0.060  # ppm, 2025

# Redondeo NOM-020: al decimal superior cuando el siguiente digito es 5-9.
# Valido para las concentraciones no negativas de ozono.
redondeo_o3 <- function(x) floor(x * 1000 + 0.5 + 1e-10) / 1000

# 1. IMPORTACION Y CONTROL DE CALIDAD TEMPORAL -------------------------------
cmca <- readxl::read_excel(ruta, sheet = 1, na = c("", "NA", "-99"))
if (!all(c("date", "O3") %in% names(cmca))) {
  stop("Se requieren las columnas 'date' y 'O3' en hoja 1.")
}
# El Excel etiqueta el INICIO del intervalo (p. ej. 13:00 = 13:00-13:59).
# readxl puede crear POSIXct en UTC; reinterpretamos las etiquetas como hora
# local sin desplazarlas. NO sumar horas a una fecha ya reinterpretada.
if (inherits(cmca$date, "POSIXt")) {
  cmca$date <- lubridate::force_tz(cmca$date, tzone = tz_local)
} else if (is.numeric(cmca$date)) {
  tmp <- as.POSIXct(cmca$date * 86400, origin = "1899-12-30", tz = "UTC")
  cmca$date <- lubridate::force_tz(tmp, tzone = tz_local)
} else {
  cmca$date <- as.POSIXct(as.character(cmca$date),
                          format = "%Y-%m-%d %H:%M:%S", tz = tz_local)
}
cmca <- dplyr::arrange(cmca, date)
fechas_esperadas <- seq(
  as.POSIXct("2025-01-01 00:00:00", tz = tz_local),
  as.POSIXct("2025-12-31 23:00:00", tz = tz_local), by = "hour")
if (anyNA(cmca$date) || nrow(cmca) != 8760L || anyDuplicated(cmca$date) ||
    !identical(as.numeric(cmca$date), as.numeric(fechas_esperadas))) {
  stop("Las fechas no representan las 8760 horas locales consecutivas de 2025.")
}
if (!is.numeric(cmca$O3)) stop("O3 debe ser numerico (ppb).")
cmca$O3[!is.na(cmca$O3) & cmca$O3 == -99] <- NA_real_
if (any(cmca$O3 < 0, na.rm = TRUE)) {
  warning("Existen concentraciones negativas: revisar su validacion.")
}
cmca <- cmca %>% dplyr::mutate(O3_ppm = O3 / 1000)
cat("BASE 2025: ", nrow(cmca), " horas; O3 validas: ",
    sum(!is.na(cmca$O3_ppm)), "\n", sep = "")

# 2. DISPONIBILIDAD MENSUAL Y HORARIA (EXCLUSIVAMENTE 2025) ------------------
disponibilidad <- data.frame(
  indicador = "O3", horas_esperadas = 8760L,
  horas_validas = sum(!is.na(cmca$O3_ppm))) %>%
  dplyr::mutate(cobertura_pct = round(100 * horas_validas / horas_esperadas, 2))
cobertura_mensual_o3 <- cmca %>%
  dplyr::mutate(mes = lubridate::month(date)) %>%
  dplyr::group_by(mes) %>%
  dplyr::summarise(horas_esperadas = dplyr::n(),
                   horas_validas = sum(!is.na(O3_ppm)),
                   cobertura_pct = round(100 * horas_validas / horas_esperadas, 2),
                   .groups = "drop")
cobertura_horaria_o3 <- cmca %>%
  dplyr::mutate(hora = lubridate::hour(date)) %>%
  dplyr::group_by(hora) %>%
  dplyr::summarise(horas_esperadas = dplyr::n(),
                   horas_validas = sum(!is.na(O3_ppm)),
                   cobertura_pct = round(100 * horas_validas / horas_esperadas, 2),
                   .groups = "drop")
print(disponibilidad)
print(cobertura_mensual_o3, n = 12)

# 3. INDICADOR NORMATIVO DE 1 HORA ------------------------------------------
# >=18 horas validas por dia; >=274 maximos diarios validos en 2025.
# Datos horarios en ppm expresados a 3 decimales antes de evaluar maximos.
o3_diario_1h <- cmca %>%
  dplyr::mutate(fecha = as.Date(date, tz = tz_local),
                O3_horario_nom = redondeo_o3(O3_ppm)) %>%
  dplyr::group_by(fecha) %>%
  dplyr::summarise(
    horas_validas = sum(!is.na(O3_horario_nom)),
    maximo_1h_nom = if (sum(!is.na(O3_horario_nom)) >= 18) {
      max(O3_horario_nom, na.rm = TRUE)
    } else NA_real_,
    .groups = "drop") %>%
  dplyr::mutate(dia_valido = horas_validas >= 18)

# 4. DATOS AUXILIARES Y PROMEDIOS MOVILES DE 8 HORAS ------------------------
# Registros validados y marcados como 'Ok' en respaldo aportado por usuario.
# La hora corresponde al INICIO del intervalo horario (17:00-17:59, etc.).
# Se registra 17:00-23:00 del 31/dic/2024: 7 horas inmediatamente anteriores.
# 16:00 del respaldo no es necesario para ventanas asignadas a 2025.
o3_aux_2024 <- data.frame(
  date = as.POSIXct(paste("2024-12-31", sprintf("%02d:00:00", 17:23)),
                    format = "%Y-%m-%d %H:%M:%S", tz = tz_local),
  O3_ppb = c(23.3, 19.0, 4.1, 5.1, 3.0, 3.8, 3.5)) %>%
  dplyr::mutate(O3_ppm = O3_ppb / 1000)
o3_2025 <- cmca %>%
  dplyr::transmute(date, O3_ppb = O3, O3_ppm)
o3_serie <- dplyr::bind_rows(o3_aux_2024, o3_2025) %>%
  dplyr::arrange(date)
if (nrow(o3_serie) != 8767L || anyDuplicated(o3_serie$date) ||
    any(as.numeric(diff(o3_serie$date), units = "hours") != 1)) {
  stop("Serie 2024-2025 con huecos temporales o fechas duplicadas.")
}

# Cada ventana termina en la ETIQUETA de su ultima hora (inicio del intervalo);
# su cobertura fisica incluye los minutos 00-59 de esa ultima hora.
# NOM: 6 de 8 horas validas. No se interpola ni se imputan valores ausentes.
promedio_o3_8h <- function(x) {
  if (sum(!is.na(x)) >= 6L) mean(x, na.rm = TRUE) else NA_real_
}
o3_movil_8h <- o3_serie %>%
  dplyr::mutate(
    O3_horario_nom = redondeo_o3(O3_ppm),
    promedio_8h_original = zoo::rollapply(O3_ppm, width = 8,
                                          FUN = promedio_o3_8h, align = "right", fill = NA_real_),
    promedio_8h_sin_redondear = zoo::rollapply(O3_horario_nom, width = 8,
                                               FUN = promedio_o3_8h, align = "right", fill = NA_real_),
    promedio_8h_nom = redondeo_o3(promedio_8h_sin_redondear)) %>%
  dplyr::filter(date >= fechas_esperadas[1],
                date <= fechas_esperadas[length(fechas_esperadas)])
stopifnot(nrow(o3_movil_8h) == 8760L,
          sum(!is.na(o3_movil_8h$promedio_8h_nom)) ==
            sum(!is.na(o3_movil_8h$promedio_8h_original)))

o3_diario_8h_nom <- o3_movil_8h %>%
  dplyr::mutate(fecha = as.Date(date, tz = tz_local)) %>%
  dplyr::group_by(fecha) %>%
  dplyr::summarise(
    promedios_validos = sum(!is.na(promedio_8h_nom)),
    maximo_8h_nom = if (sum(!is.na(promedio_8h_nom)) >= 18) {
      max(promedio_8h_nom, na.rm = TRUE)
    } else NA_real_,
    .groups = "drop") %>%
  dplyr::mutate(dia_valido = promedios_validos >= 18)

# 5. RESULTADOS NORMATIVOS DE 1 Y 8 HORAS ---------------------------------
resumen_o3 <- data.frame(
  indicador = c("O3_1h", "O3_8h"),
  dias_esperados = c(365L, 365L),
  dias_validos = c(sum(o3_diario_1h$dia_valido),
                   sum(o3_diario_8h_nom$dia_valido)),
  limite_ppm = c(limite_1h, limite_8h),
  maximo_anual_ppm = c(max(o3_diario_1h$maximo_1h_nom, na.rm = TRUE),
                       max(o3_diario_8h_nom$maximo_8h_nom, na.rm = TRUE)),
  dias_superacion = c(sum(o3_diario_1h$maximo_1h_nom > limite_1h,
                          na.rm = TRUE),
                      sum(o3_diario_8h_nom$maximo_8h_nom > limite_8h,
                          na.rm = TRUE))) %>%
  dplyr::mutate(
    dias_insuficientes = dias_esperados - dias_validos,
    suficiencia_pct = round(100 * dias_validos / dias_esperados, 2),
    cumple_suficiencia = dias_validos >= 274L,
    cumple_limite = cumple_suficiencia & maximo_anual_ppm <= limite_ppm)
cat("\nINDICADORES NORMATIVOS NOM-020-SSA1-2021 (2025):\n")
print(as.data.frame(resumen_o3), row.names = FALSE)

superaciones_1h <- o3_diario_1h %>%
  dplyr::filter(dia_valido, maximo_1h_nom > limite_1h)
superaciones_8h <- o3_diario_8h_nom %>%
  dplyr::filter(dia_valido, maximo_8h_nom > limite_8h)
cat("\nSUPERACIONES DIARIAS 1 HORA:\n"); print(superaciones_1h)
cat("\nSUPERACIONES DIARIAS 8 HORAS:\n"); print(superaciones_8h)

# 6. PROMEDIOS DIARIOS DESCRIPTIVOS Y PERFIL MENSUAL ------------------------
# Distintos de los MAXIMOS diarios normativos. >=18 horas por dia.
o3_diario_descriptivo <- cmca %>%
  dplyr::mutate(fecha = as.Date(date, tz = tz_local)) %>%
  dplyr::group_by(fecha) %>%
  dplyr::summarise(
    horas_validas = sum(!is.na(O3_ppm)),
    promedio_diario = if (sum(!is.na(O3_ppm)) >= 18) {
      mean(O3_ppm, na.rm = TRUE)
    } else NA_real_, .groups = "drop") %>%
  dplyr::mutate(dia_valido = horas_validas >= 18,
                mes = lubridate::month(fecha))
o3_cobertura_diaria_mensual <- o3_diario_descriptivo %>%
  dplyr::group_by(mes) %>%
  dplyr::summarise(dias_esperados = dplyr::n(),
                   dias_validos = sum(dia_valido),
                   cobertura_pct = round(100 * dias_validos / dias_esperados, 2),
                   .groups = "drop")
o3_perfil_mensual <- o3_diario_descriptivo %>%
  dplyr::filter(dia_valido) %>%
  dplyr::group_by(mes) %>%
  dplyr::summarise(dias_validos = dplyr::n(),
                   promedio_mensual = mean(promedio_diario), .groups = "drop")

# 7. PERFIL HORARIO Y SENSIBILIDAD A REGISTROS VE ---------------------------
# VE (validos con evento extraordinario) se CONSERVAN para resultados finales.
# Solo en una comparacion de sensibilidad se omiten las 02:00 y 03:00 del
# 25/sep/2025. No imputar ni usar resultados alternativos para cumplimiento.
o3_horas <- cmca %>%
  dplyr::mutate(fecha = as.Date(date, tz = tz_local),
                hora = lubridate::hour(date)) %>%
  dplyr::left_join(o3_diario_descriptivo %>%
                     dplyr::select(fecha, dia_valido), by = "fecha") %>%
  dplyr::mutate(episodio_atipico =
                  fecha == as.Date("2025-09-25") & hora %in% c(2, 3))
o3_perfil_horario <- o3_horas %>%
  dplyr::group_by(hora) %>%
  dplyr::summarise(
    n_validos = sum(!is.na(O3_ppm)),
    promedio_horario = mean(O3_ppm, na.rm = TRUE),
    promedio_dias_validos = mean(O3_ppm[dia_valido], na.rm = TRUE),
    promedio_sin_atipicos = mean(O3_ppm[!episodio_atipico], na.rm = TRUE),
    .groups = "drop")
sensibilidad_horaria <- o3_perfil_horario %>%
  dplyr::summarise(
    diferencia_max_dias_validos = max(abs(promedio_horario - promedio_dias_validos)),
    diferencia_max_atipicos = max(abs(promedio_horario - promedio_sin_atipicos)))
sensibilidad_sep <- o3_horas %>%
  dplyr::filter(lubridate::month(fecha) == 9, dia_valido) %>%
  dplyr::group_by(fecha) %>%
  dplyr::summarise(
    promedio_original = mean(O3_ppm, na.rm = TRUE),
    promedio_sin_atipicos = mean(O3_ppm[!episodio_atipico], na.rm = TRUE),
    .groups = "drop") %>%
  dplyr::summarise(
    septiembre_original = mean(promedio_original),
    septiembre_sin_atipicos = mean(promedio_sin_atipicos),
    diferencia = septiembre_original - septiembre_sin_atipicos)
cat("\nSENSIBILIDAD HORARIA:\n"); print(sensibilidad_horaria)
cat("\nSENSIBILIDAD SEPTIEMBRE:\n"); print(sensibilidad_sep)

# 8. FIGURA 1: MAXIMOS DIARIOS DE 1 Y 8 HORAS -------------------------------
# Agrupar tramos contiguos impide unir lineas a traves de dias insuficientes.
# No se incluyen leyendas o notas dentro de la figura, como en PM10 y PM2.5.
meses <- c("Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago",
           "Sep", "Oct", "Nov", "Dic")
limites_2025 <- as.Date(c("2025-01-01", "2025-12-31"))
eje_meses <- seq(as.Date("2025-01-01"), as.Date("2025-12-01"), by = "month")
o3_plot_1h <- o3_diario_1h %>% dplyr::arrange(fecha) %>%
  dplyr::mutate(tramo = cumsum(is.na(maximo_1h_nom)))
o3_plot_8h <- o3_diario_8h_nom %>% dplyr::arrange(fecha) %>%
  dplyr::mutate(tramo = cumsum(is.na(maximo_8h_nom)))

grafica_o3_1h <- ggplot2::ggplot(o3_plot_1h,
                                 ggplot2::aes(x = fecha, y = maximo_1h_nom)) +
  ggplot2::geom_line(ggplot2::aes(group = tramo), color = "#376E91",
                     linewidth = 0.55, na.rm = TRUE) +
  ggplot2::geom_hline(yintercept = limite_1h, linetype = "dashed",
                      color = "#C62828", linewidth = 0.7) +
  ggplot2::geom_point(data = dplyr::filter(o3_plot_1h, dia_valido,
                                           maximo_1h_nom > limite_1h),
                      color = "#C62828", size = 2.4) +
  ggplot2::scale_x_date(breaks = eje_meses, labels = meses,
                        limits = limites_2025, expand = c(0, 0)) +
  ggplot2::labs(title = "A. Máximos diarios de 1 hora", x = NULL,
                y = expression(O[3]~"(ppm)")) +
  ggplot2::theme_minimal(base_size = 11) +
  ggplot2::theme(plot.title = ggplot2::element_text(face = "bold"),
                 panel.grid.minor = ggplot2::element_blank())

grafica_o3_8h <- ggplot2::ggplot(o3_plot_8h,
                                 ggplot2::aes(x = fecha, y = maximo_8h_nom)) +
  ggplot2::geom_line(ggplot2::aes(group = tramo), color = "#376E91",
                     linewidth = 0.55, na.rm = TRUE) +
  ggplot2::geom_hline(yintercept = limite_8h, linetype = "dashed",
                      color = "#C62828", linewidth = 0.7) +
  ggplot2::geom_point(data = dplyr::filter(o3_plot_8h, dia_valido,
                                           maximo_8h_nom > limite_8h),
                      color = "#C62828", size = 2.4) +
  ggplot2::scale_x_date(breaks = eje_meses, labels = meses,
                        limits = limites_2025, expand = c(0, 0)) +
  ggplot2::labs(title = "B. Máximos diarios de 8 horas", x = "Mes de 2025",
                y = expression(O[3]~"(ppm)")) +
  ggplot2::theme_minimal(base_size = 11) +
  ggplot2::theme(plot.title = ggplot2::element_text(face = "bold"),
                 panel.grid.minor = ggplot2::element_blank())
grafica_o3 <- (grafica_o3_1h / grafica_o3_8h) +
  patchwork::plot_annotation(
    title = expression("Concentraciones máximas diarias de " * O[3] * " de 1 y 8 horas"),
    subtitle = "CMCA La Paz, Baja California Sur | 2025")

# 9. FIGURA 2: VARIACION HORARIA Y MENSUAL ---------------------------------
# ESCALA COMPARTIDA; datos descriptivos validos, no limites NOM.
grafica_o3_horaria <- ggplot2::ggplot(o3_perfil_horario,
                                      ggplot2::aes(x = hora, y = promedio_horario)) +
  ggplot2::geom_line(color = "#376E91", linewidth = 0.85) +
  ggplot2::geom_point(color = "#376E91", size = 1.5) +
  ggplot2::scale_x_continuous(breaks = seq(0, 23, by = 2), limits = c(0, 23)) +
  ggplot2::scale_y_continuous(limits = c(0, 0.045),
                              breaks = seq(0, 0.045, by = 0.01)) +
  ggplot2::labs(title = "A. Variación horaria", x = "Hora del día",
                y = expression(O[3]~"(ppm)")) +
  ggplot2::theme_minimal(base_size = 11) +
  ggplot2::theme(plot.title = ggplot2::element_text(face = "bold"),
                 panel.grid.minor = ggplot2::element_blank())

grafica_o3_mensual <- ggplot2::ggplot(o3_perfil_mensual,
                                      ggplot2::aes(x = mes, y = promedio_mensual)) +
  ggplot2::geom_line(color = "#376E91", linewidth = 0.85) +
  ggplot2::geom_point(color = "#376E91", size = 1.5) +
  ggplot2::scale_x_continuous(breaks = 1:12, labels = meses,
                              limits = c(1, 12)) +
  ggplot2::scale_y_continuous(limits = c(0, 0.045),
                              breaks = seq(0, 0.045, by = 0.01)) +
  ggplot2::labs(title = "B. Variación mensual", x = "Mes de 2025",
                y = expression(O[3]~"(ppm)")) +
  ggplot2::theme_minimal(base_size = 11) +
  ggplot2::theme(plot.title = ggplot2::element_text(face = "bold"),
                 panel.grid.minor = ggplot2::element_blank())
grafica_perfiles_o3 <- (grafica_o3_horaria | grafica_o3_mensual) +
  patchwork::plot_annotation(
    title = expression("Variación horaria y mensual de " * O[3]),
    subtitle = "CMCA La Paz, Baja California Sur | 2025")

# 10. VALIDACIONES AUTOMATICAS DE RESULTADOS YA REVISADOS -------------------
# Estas comprobaciones detienen el script si se selecciona otra base.
# Si se corrige formalmente la validacion de datos, actualizar los valores
# esperados con trazabilidad antes de generar un nuevo informe.
stopifnot(
  disponibilidad$horas_validas == 8024L,
  all(resumen_o3$dias_validos == 327L),
  identical(resumen_o3$dias_superacion, c(1L, 2L)),
  all(abs(resumen_o3$maximo_anual_ppm - c(0.291, 0.083)) < 1e-9),
  all(!resumen_o3$cumple_limite),
  sum(!is.na(o3_movil_8h$promedio_8h_nom)) == 8010L
)
cat("\nControles coincidentes con el analisis 2025 revisado.\n")

# 11. EXPORTACION -----------------------------------------------------------
# El archivo Excel es respaldo de auditoria, NO tablas adicionales del informe.
writexl::write_xlsx(list(
  O3_resultados_NOM = resumen_o3,
  O3_disponibilidad = disponibilidad,
  O3_cobertura_mensual = cobertura_mensual_o3,
  O3_cobertura_horaria = cobertura_horaria_o3,
  O3_diario_1h = o3_diario_1h,
  O3_diario_8h = o3_diario_8h_nom,
  O3_superaciones_1h = superaciones_1h,
  O3_superaciones_8h = superaciones_8h,
  O3_auxiliar_2024 = o3_aux_2024,
  O3_promedios_moviles = o3_movil_8h,
  O3_cobertura_dias_mes = o3_cobertura_diaria_mensual,
  O3_perfil_horario = o3_perfil_horario,
  O3_perfil_mensual = o3_perfil_mensual,
  O3_sensibilidad_hora = sensibilidad_horaria,
  O3_sensibilidad_sep = sensibilidad_sep
), path = file.path(salida, "CMCA_O3_resumen_y_controles_2025.xlsx"))

ggplot2::ggsave(file.path(salida, "CMCA_2025_O3_maximos_diarios.pdf"),
                plot = grafica_o3, width = 11, height = 6.5, units = "in")
ggplot2::ggsave(file.path(salida, "CMCA_2025_O3_maximos_diarios.png"),
                plot = grafica_o3, width = 11, height = 6.5, units = "in", dpi = 300)
ggplot2::ggsave(file.path(salida, "CMCA_2025_O3_variacion_horaria_mensual.pdf"),
                plot = grafica_perfiles_o3, width = 11, height = 5.5, units = "in")
ggplot2::ggsave(file.path(salida, "CMCA_2025_O3_variacion_horaria_mensual.png"),
                plot = grafica_perfiles_o3, width = 11, height = 5.5, units = "in", dpi = 300)
cat("\nArchivos guardados en: ", normalizePath(salida), "\n", sep = "")
# FIN

# ============================================================================
# CMCA LA PAZ - PM2.5 - AÑO 2025
# SCRIPT METODOLOGICO DEPURADO Y REPRODUCIBLE
# Entrada: Inf_CA_2025.xlsx, hoja 1; variables date y PM2.5
# Salida: controles Excel, resumen normativo y 2 figuras PNG/PDF
# Base legal: NOM-025-SSA1-2021, numerales 4.1 y 4.2 (limites de 2025).
# Notas: base validada por el responsable; -99 = dato ausente; no interpola.
# Los controles detallados NO son tablas adicionales para el informe.
# ============================================================================

# 0. PAQUETES ---------------------------------------------------------------
salida <- file.path(dirname(ruta), "CMCA_Resultados_2025", "PM25")
dir.create(salida, showWarnings = FALSE, recursive = TRUE)

cmca <- readxl::read_excel(ruta, sheet = 1, na = c("", "NA", "-99"))
necesarias <- c("date", "PM2.5")
if (!all(necesarias %in% names(cmca))) {
  stop("Columnas inexistentes: ", paste(setdiff(necesarias, names(cmca)), collapse = ", "))
}

# La fecha Excel es la HORA LOCAL registrada en La Paz. readxl suele producir
# POSIXct en UTC; force_tz interpreta la etiqueta de reloj como hora local SIN
# desplazarla 7 h. NO aplicar +hours(7) ni volver a forzar la zona horaria.
if (inherits(cmca$date, "POSIXt")) {
  cmca$date <- lubridate::force_tz(cmca$date, tzone = "America/Mazatlan")
} else if (is.numeric(cmca$date)) {
  f_utc <- as.POSIXct(cmca$date * 86400, origin = "1899-12-30", tz = "UTC")
  cmca$date <- lubridate::force_tz(f_utc, tzone = "America/Mazatlan")
} else {
  cmca$date <- as.POSIXct(as.character(cmca$date),
                          format = "%Y-%m-%d %H:%M:%S", tz = "America/Mazatlan")
}
cmca <- dplyr::arrange(cmca, date)

# Verificaciones estrictas: secuencia horaria completa de 2025 en hora local.
fechas_esperadas <- seq(
  as.POSIXct("2025-01-01 00:00:00", tz = "America/Mazatlan"),
  as.POSIXct("2025-12-31 23:00:00", tz = "America/Mazatlan"), by = "hour"
)
if (anyNA(cmca$date) || nrow(cmca) != 8760L || anyDuplicated(cmca$date) ||
    !identical(as.numeric(cmca$date), as.numeric(fechas_esperadas))) {
  stop("La fecha/hora no coincide con las 8,760 horas locales de 2025. Revise importacion.")
}
# Validar que PM2.5 sea numerico, sin codigos -99 remanentes.
if (!is.numeric(cmca[["PM2.5"]])) stop("PM2.5 debe ser numerico.")
cmca[["PM2.5"]][cmca[["PM2.5"]] == -99] <- NA_real_
cat("Fechas verificadas: ", format(min(cmca$date)), " a ", format(max(cmca$date)), "\n", sep = "")

# 2. TABLA GENERAL DE DISPONIBILIDAD DE LOS 6 CONTAMINANTES -----------------
variables <- c("PM10", "PM2.5", "O3", "CO", "NO2", "SO2")
if (!all(variables %in% names(cmca))) {
  stop("Faltan columnas para tabla general de disponibilidad.")
}
# Asegura que -99 se trate como ausente en TODAS las columnas de contaminantes.
cmca <- cmca %>% dplyr::mutate(dplyr::across(
  dplyr::all_of(variables), ~ replace(.x, !is.na(.x) & .x == -99, NA_real_)
))
disponibilidad <- data.frame(
  Contaminante = c("PM10", "PM2.5", "O3", "CO", "NO2", "SO2"),
  Registros_esperados = rep(8760L, length(variables)),
  Registros_validos = vapply(cmca[variables], function(x) sum(!is.na(x)), integer(1))
) %>% dplyr::mutate(Disponibilidad_pct = round(100 * Registros_validos / Registros_esperados, 2))
print(disponibilidad)

# 3. PROMEDIOS DIARIOS PM2.5 ------------------------------------------------
# NOM-025-SSA1-2021 4.2.2: >=18 concentraciones horarias validas entre 00-23.
# La media sin redondear se reserva para perfiles descriptivos.
# Los valores diarios normativos se expresan como enteros (4.2.1).
redondeo_nom <- function(x) floor(x + 0.5) # 0.5 sube (no round() de R)
pm25_diario <- cmca %>%
  dplyr::mutate(fecha = as.Date(date, tz = "America/Mazatlan")) %>%
  dplyr::group_by(fecha) %>%
  dplyr::summarise(
    horas_validas = sum(!is.na(`PM2.5`)),
    promedio_24h = if (sum(!is.na(`PM2.5`)) >= 18) {
      mean(`PM2.5`, na.rm = TRUE)
    } else NA_real_,
    .groups = "drop"
  ) %>%
  dplyr::mutate(
    mes_num = lubridate::month(fecha), trimestre = lubridate::quarter(fecha),
    dia_valido = horas_validas >= 18,
    promedio_24h_nom = redondeo_nom(promedio_24h)
  )
stopifnot(nrow(pm25_diario) == 365L)

# 4. SUFICIENCIA TRIMESTRAL --------------------------------------------------
# Cada trimestre valido requiere >=75% de dias validos; para emitir evaluacion
# anual se requieren al menos 3 trimestres validos (4.2.2).
pm25_trimestral <- pm25_diario %>% dplyr::group_by(trimestre) %>%
  dplyr::summarise(
    dias_esperados = dplyr::n(), dias_validos = sum(dia_valido),
    suficiencia_pct = round(100 * dias_validos / dias_esperados, 2),
    trimestre_valido = dias_validos / dias_esperados >= 0.75,
    .groups = "drop"
  )
trimestres_validos <- sum(pm25_trimestral$trimestre_valido)
print(pm25_trimestral)

# 5. INDICADORES NORMATIVOS PM2.5 2025 --------------------------------------
# P99 no equivale al quantile() predeterminado: se toma una posicion de la
# serie descendente segun Tabla 4 de la NOM (301-366 dias => cuarto mayor).
valores <- pm25_diario$promedio_24h_nom
valores <- valores[!is.na(valores)]
n_dias <- length(valores)
if (n_dias == 0) stop("No se encontraron promedios diarios validos.")
posicion_p99 <- ceiling(n_dias / 100)
p99 <- sort(valores, decreasing = TRUE)[posicion_p99]

# Media aritmetica anual de los promedios diarios normativos y redondeo final.
media_anual_sin_redondear <- mean(valores)
promedio_anual <- redondeo_nom(media_anual_sin_redondear)
# Verificacion complementaria: calculo desde promedios diarios sin redondear.
media_anual_desde_diarios_crudos <- mean(pm25_diario$promedio_24h, na.rm = TRUE)
dias_superiores_33 <- sum(valores > 33)
evaluable <- trimestres_validos >= 3

evaluacion <- if (!evaluable) "No evaluable (suficiencia insuficiente)" else
  if (p99 <= 33 && promedio_anual <= 10) "Cumple ambos limites" else "No cumple al menos un limite"

resultado_pm25 <- data.frame(
  Contaminante = "PM2.5", Anio = 2025,
  Registros_validos = sum(!is.na(cmca[["PM2.5"]])),
  Disponibilidad_horaria_pct = round(100 * sum(!is.na(cmca[["PM2.5"]])) / 8760, 2),
  Dias_validos = n_dias, Trimestres_validos = trimestres_validos,
  Posicion_P99 = posicion_p99, P99_24h_ug_m3 = p99, Limite_P99_2025_ug_m3 = 33,
  Promedio_anual_ug_m3 = promedio_anual, Limite_anual_2025_ug_m3 = 10,
  Media_anual_no_redondeada = media_anual_sin_redondear,
  Dias_mayores_33 = dias_superiores_33, Evaluacion = evaluacion
)
print(resultado_pm25)
cat(sprintf("CONTROL PM2.5: horas=%d, dias=%d, trimestres=%d, P99=%g, anual=%g, dias>33=%d\n",
            sum(!is.na(cmca[["PM2.5"]])), n_dias, trimestres_validos,
            p99, promedio_anual, dias_superiores_33))
# Control concordancia con el archivo CMCA 2025 examinado durante el analisis.
# Solo sirve para detectar cambios en este archivo de entrada, no es una
# exigencia normativa ni impide procesar otros archivos.
esperados <- c(horas = 7247, dias = 313, trimestres = 4, p99 = 21, anual = 10, supera = 1)
observados <- c(horas = sum(!is.na(cmca[["PM2.5"]])), dias = n_dias,
                trimestres = trimestres_validos, p99 = p99,
                anual = promedio_anual, supera = dias_superiores_33)
if (!isTRUE(all.equal(unname(observados), unname(esperados)))) {
  warning("Los indicadores difieren del control historico de Inf_CA_2025.xlsx; revisar el archivo.")
}

# 6. COBERTURA MENSUAL Y PERFIL MENSUAL DESCRIPTIVO --------------------------
# Media mensual de promedios diarios validos >=18h; no es indicador NOM.
meses <- c("ene.","feb.","mar.","abr.","may.","jun.",
           "jul.","ago.","sep.","oct.","nov.","dic.")
pm25_mensual <- pm25_diario %>% dplyr::group_by(mes_num) %>%
  dplyr::summarise(
    dias_esperados = dplyr::n(), dias_validos = sum(dia_valido),
    cobertura_dias_pct = round(100 * dias_validos / dias_esperados, 2),
    promedio_mensual = if (any(dia_valido)) mean(promedio_24h[dia_valido]) else NA_real_,
    .groups = "drop"
  ) %>% dplyr::mutate(mes = factor(mes_num, levels = 1:12, labels = meses))

# Cobertura horaria total (hora especifica a lo largo de los 365 dias).
pm25_horario <- cmca %>% dplyr::mutate(hora = lubridate::hour(date)) %>%
  dplyr::group_by(hora) %>% dplyr::summarise(
    registros_esperados = dplyr::n(), registros_validos = sum(!is.na(`PM2.5`)),
    cobertura_pct = round(100 * registros_validos / registros_esperados, 2),
    concentracion_promedio = mean(`PM2.5`, na.rm = TRUE),
    .groups = "drop"
  )
print(pm25_mensual)
print(pm25_horario, n = 24)

# 7. SENSIBILIDAD PERFIL HORARIO ---------------------------------------------
# Comparar todos los datos horarios vs. solo dias que cumplen >=18 horas.
# Es un control descriptivo, NO un umbral normativo adicional.
pm25_horas <- cmca %>%
  dplyr::mutate(fecha = as.Date(date, tz = "America/Mazatlan"),
                hora = lubridate::hour(date)) %>%
  dplyr::left_join(pm25_diario %>% dplyr::select(fecha, dia_valido), by = "fecha")
perfil_dias_validos <- pm25_horas %>% dplyr::filter(dia_valido) %>%
  dplyr::group_by(hora) %>% dplyr::summarise(
    promedio_dias_validos = mean(`PM2.5`, na.rm = TRUE),
    .groups = "drop"
  )
comparacion_perfiles <- pm25_horario %>%
  dplyr::select(hora, promedio_total = concentracion_promedio) %>%
  dplyr::left_join(perfil_dias_validos, by = "hora") %>%
  dplyr::mutate(diferencia = promedio_dias_validos - promedio_total)
cat("Maxima diferencia absoluta de perfiles horarios (ug/m3): ",
    max(abs(comparacion_perfiles$diferencia), na.rm = TRUE), "\n", sep = "")

# 8. FIGURA 1: SERIE DIARIA (SIN UNIR VACIOS) -------------------------------
# Crear grupos de tramos contiguos evita conectar dias sin mediciones validas.
pm25_grafica <- pm25_diario %>% dplyr::arrange(fecha) %>%
  dplyr::mutate(grupo = cumsum(is.na(promedio_24h_nom) |
                                 dplyr::lag(is.na(promedio_24h_nom), default = FALSE)))
grafica_pm25 <- ggplot2::ggplot(pm25_grafica,
                                ggplot2::aes(x = fecha, y = promedio_24h_nom)) +
  ggplot2::geom_line(ggplot2::aes(group = grupo), color = "#376C83",
                     linewidth = 0.6, na.rm = TRUE) +
  ggplot2::geom_point(data = dplyr::filter(pm25_grafica, promedio_24h_nom > 33),
                      color = "#B34A46", size = 1.8) +
  ggplot2::geom_hline(yintercept = 33, color = "#B34A46",
                      linetype = "dashed", linewidth = 0.7) +
  ggplot2::scale_x_date(
    limits = as.Date(c("2025-01-01", "2025-12-31")),
    date_breaks = "1 month",
    labels = function(x) meses[as.integer(format(x, "%m"))],
    expand = c(0, 0)
  ) +
  ggplot2::labs(
    title = expression("Concentraciones diarias de PM"[2.5]),
    subtitle = "CMCA La Paz, Baja California Sur, 2025", x = "Mes",
    y = expression("Concentración de PM"[2.5]~"(µg/m³)")
  ) +
  ggplot2::theme_minimal(base_size = 12) +
  ggplot2::theme(plot.title = ggplot2::element_text(face = "bold", size = 14),
                 plot.subtitle = ggplot2::element_text(size = 11),
                 panel.grid.minor = ggplot2::element_blank(),
                 panel.grid.major.x = ggplot2::element_blank())

# 9. FIGURA 2: VARIACION HORARIA Y MENSUAL (ESCALA COMUN) -------------------
g_horaria_pm25 <- ggplot2::ggplot(pm25_horario,
                                  ggplot2::aes(x = hora, y = concentracion_promedio)) +
  ggplot2::geom_line(color = "#376C83", linewidth = 0.9) +
  ggplot2::geom_point(color = "#376C83", size = 1.8) +
  ggplot2::scale_x_continuous(breaks = seq(0, 23, 3), limits = c(0, 23)) +
  ggplot2::scale_y_continuous(limits = c(0, 20), breaks = seq(0, 20, 5)) +
  ggplot2::labs(title = "A. Variación horaria", x = "Hora del día",
                y = expression("Concentración promedio de PM"[2.5]~"(µg/m³)")) +
  ggplot2::theme_minimal(base_size = 12) +
  ggplot2::theme(plot.title = ggplot2::element_text(face = "bold", size = 12),
                 panel.grid.minor = ggplot2::element_blank())
g_mensual_pm25 <- ggplot2::ggplot(pm25_mensual,
                                  ggplot2::aes(x = mes, y = promedio_mensual, group = 1)) +
  ggplot2::geom_line(color = "#376C83", linewidth = 0.9) +
  ggplot2::geom_point(color = "#376C83", size = 1.8) +
  ggplot2::scale_y_continuous(limits = c(0, 20), breaks = seq(0, 20, 5)) +
  ggplot2::labs(title = "B. Variación mensual", x = "Mes", y = NULL) +
  ggplot2::theme_minimal(base_size = 12) +
  ggplot2::theme(plot.title = ggplot2::element_text(face = "bold", size = 12),
                 panel.grid.minor = ggplot2::element_blank())
grafica_perfiles_pm25 <- g_horaria_pm25 + g_mensual_pm25 +
  patchwork::plot_annotation(
    title = "Variación temporal de PM₂.₅",
    subtitle = "CMCA La Paz, Baja California Sur, 2025"
  )

# 10. EXPORTAR RESPALDOS Y FIGURAS ------------------------------------------
# Excel es respaldo metodologico, no una propuesta de tablas para el informe.
writexl::write_xlsx(list(
  Disponibilidad_general = disponibilidad,
  PM25_evaluacion = resultado_pm25,
  PM25_suficiencia_trimestral = pm25_trimestral,
  PM25_cobertura_mensual = pm25_mensual,
  PM25_cobertura_horaria = pm25_horario,
  PM25_sensibilidad_horaria = comparacion_perfiles
), file.path(salida, "CMCA_PM25_resumen_y_controles_2025.xlsx"))

ggplot2::ggsave(file.path(salida, "PM25_Concentraciones_Diarias_2025.png"),
                grafica_pm25, width = 10, height = 5, units = "in", dpi = 300)
ggplot2::ggsave(file.path(salida, "PM25_Concentraciones_Diarias_2025.pdf"),
                grafica_pm25, width = 10, height = 5, units = "in")
ggplot2::ggsave(file.path(salida, "PM25_Variacion_Horaria_Mensual_2025.png"),
                grafica_perfiles_pm25, width = 11, height = 5, units = "in", dpi = 300)
ggplot2::ggsave(file.path(salida, "PM25_Variacion_Horaria_Mensual_2025.pdf"),
                grafica_perfiles_pm25, width = 11, height = 5, units = "in")
cat("Archivos guardados en: ", normalizePath(salida), "\n", sep = "")

# =============================================================================
# CMCA LA PAZ | DIOXIDO DE AZUFRE (SO2) | AÑO 2025
# SCRIPT METODOLOGICO DEPURADO Y REPRODUCIBLE
# Fuente: Inf_CA_2025.xlsx, hoja 1, columna SO2 (ppb)
# Referencia: NOM-022-SSA1-2019, Apendice A
# https://sidof.segob.gob.mx/notas/docFuente/5568395
# CONCLUSIONES: el indicador de 24 h admite evaluacion con un año completo
# bajo A.1.2.2.1.1 inciso c) si maximo de 24 h < 0.020 ppm.
# El indicador de 1 h precisa tres años consecutivos (pendiente).
# NO se clasifican ni excluyen eventos excepcionales: faltan evidencias.
# -99 = faltante; no se imputan datos; horas = inicio del intervalo local.
# =============================================================================

# 0. PAQUETES Y RUTAS -------------------------------------------------------
salida <- file.path(dirname(ruta), "CMCA_Resultados_2025", "SO2")
dir.create(salida, showWarnings = FALSE, recursive = TRUE)
tz_local <- "America/Mazatlan"
limite_1h_trianual <- 0.075
limite_24h <- 0.040
umbral_un_anio_24h <- 0.020  # Condicion de suficiencia, NO limite de aire.
redondeo_so2 <- function(x) floor(x * 1000 + 0.5 + 1e-10) / 1000

# 1. IMPORTACION Y VALIDACIONES ---------------------------------------------
cmca <- readxl::read_excel(ruta, sheet = 1, na = c("", "NA", "-99"))
if (!all(c("date", "SO2") %in% names(cmca))) {
  stop("Se requieren las columnas 'date' y 'SO2' en la hoja 1.")
}
# readxl puede entregar fechas POSIXct en UTC aunque la celda Excel expresa
# hora local. Con force_tz se conserva la hora mostrada, sin desplazarla.
if (inherits(cmca$date, "POSIXt")) {
  cmca$date <- lubridate::force_tz(cmca$date, tzone = tz_local)
} else if (is.numeric(cmca$date)) {
  origen <- as.POSIXct(cmca$date * 86400, origin = "1899-12-30", tz = "UTC")
  cmca$date <- lubridate::force_tz(origen, tzone = tz_local)
} else {
  cmca$date <- as.POSIXct(as.character(cmca$date),
                          format = "%Y-%m-%d %H:%M:%S", tz = tz_local)
}
cmca <- dplyr::arrange(cmca, date)
fechas_esperadas <- seq(as.POSIXct("2025-01-01 00:00:00", tz = tz_local),
                        as.POSIXct("2025-12-31 23:00:00", tz = tz_local),
                        by = "hour")
if (anyNA(cmca$date) || nrow(cmca) != 8760L ||
    anyDuplicated(cmca$date) ||
    !identical(as.numeric(cmca$date), as.numeric(fechas_esperadas))) {
  stop("Revisar fechas: deben existir las 8760 horas locales consecutivas de 2025.")
}
if (!is.numeric(cmca$SO2)) stop("SO2 debe ser numerica.")
cmca$SO2[!is.na(cmca$SO2) & cmca$SO2 == -99] <- NA_real_
if (any(cmca$SO2 < 0, na.rm = TRUE)) {
  warning("Existen registros negativos: revisar validacion instrumental.")
}
so2_2025 <- cmca %>% dplyr::transmute(
  date, SO2_ppb = SO2, SO2_ppm = SO2 / 1000) %>%
  dplyr::arrange(date)

# 2. COBERTURA HORARIA -------------------------------------------------------
cobertura_anual_so2 <- so2_2025 %>% dplyr::summarise(
  horas_esperadas = dplyr::n(),
  horas_validas = sum(!is.na(SO2_ppm)),
  horas_faltantes = sum(is.na(SO2_ppm)),
  cobertura_pct = round(100 * horas_validas / horas_esperadas, 2))
cobertura_mensual_so2 <- so2_2025 %>%
  dplyr::mutate(mes = lubridate::month(date)) %>%
  dplyr::group_by(mes) %>%
  dplyr::summarise(horas_esperadas = dplyr::n(),
                   horas_validas = sum(!is.na(SO2_ppm)),
                   cobertura_pct = round(100 * horas_validas / horas_esperadas, 2),
                   .groups = "drop")
cobertura_horaria_so2 <- so2_2025 %>%
  dplyr::mutate(hora = lubridate::hour(date)) %>%
  dplyr::group_by(hora) %>%
  dplyr::summarise(horas_esperadas = dplyr::n(),
                   horas_validas = sum(!is.na(SO2_ppm)),
                   cobertura_pct = round(100 * horas_validas / horas_esperadas, 2),
                   .groups = "drop")

# 3. SUFICIENCIA DIARIA Y TRIMESTRAL ----------------------------------------
# NOM: cada maximo de 1 h o promedio de 24 h diario requiere >=18 horas.
# Un trimestre completo exige 75% de dias con indicador diario valido.
# Tabla A.1: umbrales especificos para 2025 (año NO bisiesto): 67,68,69,69.
so2_diario <- so2_2025 %>%
  dplyr::mutate(fecha = as.Date(date, tz = tz_local),
                mes = lubridate::month(fecha),
                trimestre = lubridate::quarter(fecha)) %>%
  dplyr::group_by(fecha, mes, trimestre) %>%
  dplyr::summarise(horas_validas = sum(!is.na(SO2_ppm)),
                   dia_valido = horas_validas >= 18L,
                   .groups = "drop")
so2_resumen_diario <- so2_diario %>% dplyr::summarise(
  dias_esperados = dplyr::n(), dias_validos = sum(dia_valido),
  dias_insuficientes = sum(!dia_valido),
  cobertura_pct = round(100 * dias_validos / dias_esperados, 2))
so2_cobertura_mensual_dias <- so2_diario %>%
  dplyr::group_by(mes) %>%
  dplyr::summarise(dias_esperados = dplyr::n(),
                   dias_validos = sum(dia_valido),
                   cobertura_pct = round(100 * dias_validos / dias_esperados, 2),
                   .groups = "drop")
so2_cobertura_trimestral <- so2_diario %>%
  dplyr::group_by(trimestre) %>%
  dplyr::summarise(dias_esperados = dplyr::n(),
                   dias_validos = sum(dia_valido),
                   minimo_requerido = c(67L, 68L, 69L, 69L)[dplyr::first(trimestre)],
                   cobertura_pct = round(100 * dias_validos / dias_esperados, 2),
                   trimestre_completo = dias_validos >= minimo_requerido,
                   .groups = "drop")
anio_2025_completo <- all(so2_cobertura_trimestral$trimestre_completo)

# 4. INDICADORES DIARIOS Y ANUALES CONFORME A LA NOM ------------------------
# Redondeo horario primero, luego indicadores diarios, ambos a 0.001 ppm.
# NO se excluye ningun episodio elevado ni dato previamente validado.
so2_normativo <- so2_2025 %>% dplyr::mutate(
  SO2_horario_nom = redondeo_so2(SO2_ppm),
  fecha = as.Date(date, tz = tz_local))
so2_indicadores_diarios <- so2_normativo %>%
  dplyr::group_by(fecha) %>%
  dplyr::summarise(
    horas_validas = sum(!is.na(SO2_horario_nom)),
    maximo_1h = if (sum(!is.na(SO2_horario_nom)) >= 18L)
      max(SO2_horario_nom, na.rm = TRUE) else NA_real_,
    promedio_24h = if (sum(!is.na(SO2_horario_nom)) >= 18L)
      redondeo_so2(mean(SO2_horario_nom, na.rm = TRUE)) else NA_real_,
    .groups = "drop")
so2_maximos_ordenados <- so2_indicadores_diarios %>%
  dplyr::filter(!is.na(maximo_1h)) %>%
  dplyr::arrange(dplyr::desc(maximo_1h))
n_maximos_so2 <- nrow(so2_maximos_ordenados)
if (n_maximos_so2 < 1L) stop("No hay maximos diarios validos.")
# Tabla A.2: 1-100=>1; 101-200=>2; 201-300=>3; 301-366=>4.
posicion_p99_so2 <- if (n_maximos_so2 <= 100L) 1L else
  if (n_maximos_so2 <= 200L) 2L else
    if (n_maximos_so2 <= 300L) 3L else 4L
p99_so2_2025 <- so2_maximos_ordenados$maximo_1h[posicion_p99_so2]
maximo_24h_so2_2025 <- max(so2_indicadores_diarios$promedio_24h,
                           na.rm = TRUE)
condicion_inciso_c <- isTRUE(anio_2025_completo) &&
  maximo_24h_so2_2025 < umbral_un_anio_24h
resultado_24h <- if (condicion_inciso_c &&
                     maximo_24h_so2_2025 <= limite_24h) {
  "Cumple: aplicacion inciso c) con un anio completo"
} else if (condicion_inciso_c) {
  "No cumple el limite de 24 h"
} else {
  "No determinable con un anio por inciso c)"
}
resultado_1h <- "Pendiente: requiere 3 anios consecutivos"
resumen_so2_2025 <- data.frame(
  horas_validas = cobertura_anual_so2$horas_validas,
  cobertura_horaria_pct = cobertura_anual_so2$cobertura_pct,
  dias_validos = n_maximos_so2,
  trimestres_completos = sum(so2_cobertura_trimestral$trimestre_completo),
  posicion_p99 = posicion_p99_so2,
  p99_anual_1h_ppm = p99_so2_2025,
  maximo_24h_ppm = maximo_24h_so2_2025,
  umbral_inciso_c_ppm = umbral_un_anio_24h,
  condicion_inciso_c = condicion_inciso_c,
  registros_excluidos = 0L,
  evaluacion_1h = resultado_1h,
  evaluacion_24h = resultado_24h)

# 5. TABLA PRINCIPAL PARA INFORME -------------------------------------------
# Mantener el mismo orden general que los otros contaminantes,
# con indicadores particulares a la NOM-022-SSA1-2019.
tabla_informe_so2 <- data.frame(
  Indicador = c(
    "Disponibilidad horaria anual", "Dias validos", "Suficiencia trimestral",
    "Percentil 99 anual de 1 hora", "Limite normativo de 1 hora",
    "Maximo anual de 24 horas", "Limite normativo de 24 horas",
    "Condicion del inciso c) para 24 horas",
    "Evaluacion NOM-022-SSA1-2019"),
  Resultado_2025 = c(
    "91.06 % (7,977 de 8,760 registros)", "322 de 365 (88.22 %)",
    "Cumple (4 de 4 trimestres completos)",
    "0.075 ppm", "0.075 ppm (promedio de tres anios)",
    "0.013 ppm", "0.040 ppm",
    "Cumple (maximo inferior a 0.020 ppm)",
    "24 horas: cumple conforme al inciso c). Una hora: pendiente de evaluacion trianual."),
  stringsAsFactors = FALSE)

# 6. EPISODIOS ELEVADOS: EXPLORACION SIN EXCLUSION --------------------------
# Umbrales >=20 y >=40 ppb son EXPLORATORIOS, NO criterios normativos.
fechas_extremas_so2 <- as.Date(c("2025-01-03", "2025-02-21",
                                 "2025-04-17", "2025-12-22"))
so2_eventos_diarios <- so2_normativo %>%
  dplyr::mutate(hora = lubridate::hour(date)) %>%
  dplyr::filter(fecha %in% fechas_extremas_so2) %>%
  dplyr::select(fecha, hora, SO2_ppb, SO2_horario_nom)
so2_resumen_episodios <- so2_eventos_diarios %>%
  dplyr::group_by(fecha) %>%
  dplyr::summarise(horas_validas = sum(!is.na(SO2_ppb)),
                   maximo_ppb = max(SO2_ppb, na.rm = TRUE),
                   promedio_ppb = mean(SO2_ppb, na.rm = TRUE),
                   horas_sobre_75ppb = sum(SO2_ppb > 75, na.rm = TRUE),
                   .groups = "drop")
so2_revision_horaria <- so2_2025 %>%
  dplyr::mutate(hora = lubridate::hour(date)) %>%
  dplyr::group_by(hora) %>%
  dplyr::summarise(registros_validos = sum(!is.na(SO2_ppb)),
                   promedio_ppb = mean(SO2_ppb, na.rm = TRUE),
                   mediana_ppb = median(SO2_ppb, na.rm = TRUE),
                   maximo_ppb = max(SO2_ppb, na.rm = TRUE),
                   horas_20ppb = sum(SO2_ppb >= 20, na.rm = TRUE),
                   horas_40ppb = sum(SO2_ppb >= 40, na.rm = TRUE),
                   .groups = "drop")
so2_registros_elevados <- so2_2025 %>%
  dplyr::filter(!is.na(SO2_ppb), SO2_ppb >= 40) %>%
  dplyr::mutate(fecha = as.Date(date, tz = tz_local),
                hora = lubridate::hour(date)) %>%
  dplyr::select(fecha, hora, SO2_ppb) %>%
  dplyr::arrange(fecha, hora)
so2_frecuencia_elevados <- so2_registros_elevados %>%
  dplyr::count(hora, name = "registros_40ppb")
so2_top10_maximos <- so2_maximos_ordenados %>% dplyr::slice_head(n = 10)
so2_top10_24h <- so2_indicadores_diarios %>%
  dplyr::filter(!is.na(promedio_24h)) %>%
  dplyr::arrange(dplyr::desc(promedio_24h)) %>%
  dplyr::slice_head(n = 10)

# 7. PERFILES DESCRIPTIVOS Y PRUEBA DE SENSIBILIDAD -------------------------
# Graficas: usar concentraciones originales sin redondeo intermedio.
# 18 horas/dia: requisito normativo para los indicadores diarios de SO2;
# aqui tambien se emplea para construir promedios mensuales descriptivos.
so2_diario_descriptivo <- so2_2025 %>%
  dplyr::mutate(fecha = as.Date(date, tz = tz_local),
                mes = lubridate::month(fecha)) %>%
  dplyr::group_by(fecha, mes) %>%
  dplyr::summarise(horas_validas = sum(!is.na(SO2_ppm)),
                   promedio_diario = if (sum(!is.na(SO2_ppm)) >= 18L)
                     mean(SO2_ppm, na.rm = TRUE) else NA_real_,
                   .groups = "drop") %>%
  dplyr::mutate(dia_valido = horas_validas >= 18L)
so2_cobertura_diaria_mensual <- so2_diario_descriptivo %>%
  dplyr::group_by(mes) %>%
  dplyr::summarise(dias_esperados = dplyr::n(), dias_validos = sum(dia_valido),
                   cobertura_pct = round(100 * dias_validos / dias_esperados, 2),
                   .groups = "drop")
so2_perfil_mensual <- so2_diario_descriptivo %>%
  dplyr::group_by(mes) %>%
  dplyr::summarise(dias_validos = sum(dia_valido),
                   promedio_mensual = if (sum(dia_valido) > 0)
                     mean(promedio_diario, na.rm = TRUE) else NA_real_,
                   .groups = "drop")
so2_horas <- so2_2025 %>%
  dplyr::mutate(fecha = as.Date(date, tz = tz_local),
                hora = lubridate::hour(date)) %>%
  dplyr::left_join(so2_diario_descriptivo %>%
                     dplyr::select(fecha, dia_valido), by = "fecha")
so2_perfil_horario <- so2_horas %>%
  dplyr::group_by(hora) %>%
  dplyr::summarise(n_validos = sum(!is.na(SO2_ppm)),
                   promedio_horario = mean(SO2_ppm, na.rm = TRUE),
                   promedio_dias_validos = mean(SO2_ppm[dia_valido],
                                                na.rm = TRUE),
                   .groups = "drop") %>%
  dplyr::mutate(diferencia = promedio_horario - promedio_dias_validos)
so2_sensibilidad <- so2_perfil_horario %>%
  dplyr::summarise(diferencia_max_abs = max(abs(diferencia)),
                   diferencia_media_abs = mean(abs(diferencia)))

# 8. FIGURA 1: VARIACION HORARIA Y MENSUAL ----------------------------------
meses_so2 <- c("Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago",
               "Sep", "Oct", "Nov", "Dic")
fechas_so2 <- seq(as.Date("2025-01-01"), as.Date("2025-12-01"),
                  by = "month")
limites_fechas <- as.Date(c("2025-01-01", "2025-12-31"))
estilo_so2 <- ggplot2::theme_minimal(base_size = 11) +
  ggplot2::theme(plot.title = ggplot2::element_text(face = "bold"),
                 panel.grid.minor = ggplot2::element_blank())
grafica_so2_horaria <- ggplot2::ggplot(so2_perfil_horario,
                                       ggplot2::aes(x = hora, y = promedio_horario)) +
  ggplot2::geom_line(color = "#376E91", linewidth = 0.85) +
  ggplot2::geom_point(color = "#376E91", size = 1.5) +
  ggplot2::scale_x_continuous(breaks = seq(0, 23, by = 2), limits = c(0, 23)) +
  ggplot2::scale_y_continuous(limits = c(0, 0.008),
                              breaks = seq(0, 0.008, by = 0.002),
                              labels = function(x) sprintf("%.3f", x)) +
  ggplot2::labs(title = "A. Variación horaria", x = "Hora del día",
                y = expression(SO[2] ~ "(ppm)")) + estilo_so2
so2_plot_mensual <- so2_perfil_mensual %>% dplyr::arrange(mes) %>%
  dplyr::mutate(tramo = cumsum(is.na(promedio_mensual)))
grafica_so2_mensual <- ggplot2::ggplot(so2_plot_mensual,
                                       ggplot2::aes(x = mes, y = promedio_mensual)) +
  ggplot2::geom_line(ggplot2::aes(group = tramo), color = "#376E91",
                     linewidth = 0.85, na.rm = TRUE) +
  ggplot2::geom_point(color = "#376E91", size = 1.5, na.rm = TRUE) +
  ggplot2::scale_x_continuous(breaks = 1:12, labels = meses_so2,
                              limits = c(1, 12)) +
  ggplot2::scale_y_continuous(limits = c(0, 0.008),
                              breaks = seq(0, 0.008, by = 0.002),
                              labels = function(x) sprintf("%.3f", x)) +
  ggplot2::labs(title = "B. Variación mensual", x = "Mes de 2025",
                y = expression(SO[2] ~ "(ppm)")) + estilo_so2
grafica_perfiles_so2 <- (grafica_so2_horaria | grafica_so2_mensual) +
  patchwork::plot_annotation(
    title = expression("Variación horaria y mensual de " * SO[2]),
    subtitle = "CMCA La Paz, Baja California Sur | 2025")

# 9. FIGURA 2: MAXIMOS DE 1 H Y PROMEDIOS DE 24 H ---------------------------
# Escalas deliberadamente adaptadas: no lineas normativas, para preservar
# variacion temporal; limite y umbral inciso c) constan en tabla de informe.
# Los dias invalidos permanecen NA, sin conectar tramos no consecutivos.
so2_plot_diarios <- so2_indicadores_diarios %>% dplyr::arrange(fecha) %>%
  dplyr::mutate(tramo_1h = cumsum(is.na(maximo_1h)),
                tramo_24h = cumsum(is.na(promedio_24h)))
grafica_so2_1h <- ggplot2::ggplot(so2_plot_diarios,
                                  ggplot2::aes(x = fecha, y = maximo_1h)) +
  ggplot2::geom_line(ggplot2::aes(group = tramo_1h),
                     color = "#376E91", linewidth = 0.65, na.rm = TRUE) +
  ggplot2::scale_x_date(breaks = fechas_so2, labels = meses_so2,
                        limits = limites_fechas,
                        expand = ggplot2::expansion(mult = c(0.01, 0.01))) +
  ggplot2::scale_y_continuous(limits = c(0, 0.090),
                              breaks = seq(0, 0.090, by = 0.015),
                              labels = function(x) sprintf("%.3f", x)) +
  ggplot2::labs(title = "A. Máximos diarios de 1 hora", x = NULL,
                y = expression(SO[2] ~ "(ppm)")) + estilo_so2
grafica_so2_24h <- ggplot2::ggplot(so2_plot_diarios,
                                   ggplot2::aes(x = fecha, y = promedio_24h)) +
  ggplot2::geom_line(ggplot2::aes(group = tramo_24h),
                     color = "#376E91", linewidth = 0.65, na.rm = TRUE) +
  ggplot2::scale_x_date(breaks = fechas_so2, labels = meses_so2,
                        limits = limites_fechas,
                        expand = ggplot2::expansion(mult = c(0.01, 0.01))) +
  ggplot2::scale_y_continuous(limits = c(0, 0.015),
                              breaks = seq(0, 0.015, by = 0.003),
                              labels = function(x) sprintf("%.3f", x)) +
  ggplot2::labs(title = "B. Promedios diarios de 24 horas", x = "Mes de 2025",
                y = expression(SO[2] ~ "(ppm)")) + estilo_so2
grafica_so2_diarios <- (grafica_so2_1h / grafica_so2_24h) +
  patchwork::plot_annotation(
    title = expression("Concentraciones diarias de " * SO[2] *
                         " de 1 y 24 horas"),
    subtitle = "CMCA La Paz, Baja California Sur | 2025")

# 10. CONTROLES AUTOMATICOS DE REPRODUCIBILIDAD ----------------------------
# Si los datos validados cambian, detener ejecucion y revisar discrepancias;
# nunca modificar cifras de la fuente para ajustarlas a resultados previos.
stopifnot(
  nrow(so2_2025) == 8760L,
  cobertura_anual_so2$horas_validas == 7977L,
  abs(cobertura_anual_so2$cobertura_pct - 91.06) < 1e-9,
  so2_resumen_diario$dias_validos == 322L,
  all(so2_cobertura_trimestral$trimestre_completo),
  identical(as.integer(so2_cobertura_trimestral$dias_validos),
            c(78L, 79L, 76L, 89L)),
  posicion_p99_so2 == 4L,
  abs(p99_so2_2025 - 0.075) < 1e-9,
  abs(maximo_24h_so2_2025 - 0.013) < 1e-9,
  isTRUE(condicion_inciso_c),
  nrow(so2_registros_elevados) == 23L,
  sum(so2_registros_elevados$hora == 17L) == 12L,
  abs(so2_sensibilidad$diferencia_max_abs - 0.0001581776) < 1e-7,
  sum(so2_diario_descriptivo$dia_valido) == 322L,
  abs(max(so2_perfil_mensual$promedio_mensual) - 0.005663306) < 1e-6,
  abs(max(so2_perfil_horario$promedio_horario) - 0.007177679) < 1e-6
)
cat("\nControles SO2 coincidentes con resultados revisados.\n")
cat("\nRESUMEN NORMATIVO:\n")
print(resumen_so2_2025)
cat("\nSUFICIENCIA TRIMESTRAL:\n")
print(as.data.frame(so2_cobertura_trimestral), row.names = FALSE)
cat("\nTABLA PARA INFORME:\n")
print(tabla_informe_so2, row.names = FALSE)

# 11. EXPORTACION DE TABLAS Y FIGURAS --------------------------------------
writexl::write_xlsx(list(
  SO2_tabla_informe = tabla_informe_so2,
  SO2_resultados_NOM = resumen_so2_2025,
  SO2_cobertura_anual = cobertura_anual_so2,
  SO2_cobertura_mensual = cobertura_mensual_so2,
  SO2_cobertura_horaria = cobertura_horaria_so2,
  SO2_resumen_diario = so2_resumen_diario,
  SO2_cobertura_dias_mes = so2_cobertura_mensual_dias,
  SO2_trimestres = so2_cobertura_trimestral,
  SO2_indicadores_diarios = so2_indicadores_diarios,
  SO2_top10_maximos = so2_top10_maximos,
  SO2_top10_24h = so2_top10_24h,
  SO2_eventos_horarios = so2_eventos_diarios,
  SO2_resumen_episodios = so2_resumen_episodios,
  SO2_revision_horaria = so2_revision_horaria,
  SO2_registros_40ppb = so2_registros_elevados,
  SO2_frecuencia_40ppb = so2_frecuencia_elevados,
  SO2_diario_descriptivo = so2_diario_descriptivo,
  SO2_perfil_mensual = so2_perfil_mensual,
  SO2_perfil_horario = so2_perfil_horario,
  SO2_sensibilidad = so2_sensibilidad
), path = file.path(salida, "CMCA_SO2_resultados_y_controles_2025.xlsx"))
ggplot2::ggsave(file.path(salida, "CMCA_2025_SO2_variacion_horaria_mensual.pdf"),
                plot = grafica_perfiles_so2, width = 11, height = 5.5, units = "in")
ggplot2::ggsave(file.path(salida, "CMCA_2025_SO2_variacion_horaria_mensual.png"),
                plot = grafica_perfiles_so2, width = 11, height = 5.5, units = "in", dpi = 300)
ggplot2::ggsave(file.path(salida, "CMCA_2025_SO2_concentraciones_diarias.pdf"),
                plot = grafica_so2_diarios, width = 11, height = 6.5, units = "in")
ggplot2::ggsave(file.path(salida, "CMCA_2025_SO2_concentraciones_diarias.png"),
                plot = grafica_so2_diarios, width = 11, height = 6.5, units = "in", dpi = 300)
cat("\nArchivos guardados en: ", normalizePath(salida), "\n", sep = "")
# FIN
