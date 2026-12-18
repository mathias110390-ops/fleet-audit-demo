# =====================================================================
# LIMPIEZA DE LANCES (coordenadas de Sirena)
# Entrada: LANCES.xlsx (junto a SIRENA.xlsx y correr.bat), descarga de Sirena con los lances.
# Lo ejecuta correr.bat despues de la auditoria. NO modifica los 4 archivos de la auditoria.
#
# Que hace:
#  1) Guarda una copia con fecha de LANCES.xlsx en entrada/historial.
#  2) Lee las coordenadas escritas en cualquier formato (10 5 0 N, 104010, 11,39, 11°31¨N, ...)
#     y las pasa a grados decimales.
#  3) Corrige solo: hemisferio mal puesto (N/E en la longitud), latitud y longitud invertidas,
#     y usa la posicion de recogida cuando falta la de inicio.
#  4) Marca como atipicos: lances en tierra, latitud imposible y lances a mas de 150 millas
#     de cualquier otro lance de su faena. Marca lances con fecha fuera de su faena.
#  5) Une cada lance a su faena (barco + fecha de salida) y clasifica la faena en Caribe, Atlantico o Mixta (al menos un lance util en cada zona).
# Salidas:
#  entrada/lances_limpios.csv          todos los lances con coordenada decimal y estado
#  entrada/zonas_faena.csv             zona de pesca de cada faena (para las fichas)
#  salida/lances/Lances_para_revisar_<fecha>.xlsx   lo que hay que corregir en Sirena
# =====================================================================
PAQ <- c("readxl", "openxlsx")
falta_paq <- PAQ[!vapply(PAQ, requireNamespace, logical(1), quietly = TRUE)]
if (length(falta_paq)) install.packages(falta_paq, repos = "https://cloud.r-project.org")
suppressPackageStartupMessages({library(readxl); library(openxlsx)})

# ---------------- CONFIGURACION -------------------------------------
ARCHIVO_LANCES <- "LANCES.xlsx"
MAX_MILLAS     <- 150     # lance a mas de estas millas de cualquier otro de su faena = atipico
LAT_RANGO      <- c(0.5, 18)    # grados Norte aceptados
LON_RANGO      <- c(40, 75)     # grados Oeste aceptados
args <- commandArgs(trailingOnly = FALSE)
f <- sub("--file=", "", args[grep("--file=", args)])
DIR <- if (length(f)) dirname(normalizePath(f)) else if (requireNamespace("rstudioapi", quietly = TRUE) && rstudioapi::isAvailable())
  dirname(rstudioapi::getSourceEditorContext()$path) else getwd()
E <- file.path(DIR, "entrada"); H <- file.path(E, "historial"); SL <- file.path(DIR, "salida", "lances")
for (d in c(H, SL)) dir.create(d, showWarnings = FALSE, recursive = TRUE)

ARCH <- file.path(DIR, ARCHIVO_LANCES)
if (!file.exists(ARCH)) {
  cat("\nAVISO: no encuentro", ARCHIVO_LANCES, "en la carpeta. Se mantiene la ultima limpieza de lances",
      if (file.exists(file.path(E, "lances_limpios.csv"))) paste0("(del ", format(file.mtime(file.path(E, "lances_limpios.csv")), "%d/%m/%Y"), ").") else "(no hay ninguna).", "\n")
} else {

file.copy(ARCH, file.path(H, paste0("LANCES_", format(file.mtime(ARCH), "%Y%m%d_%H%M"), ".xlsx")), overwrite = TRUE)
cat("Lances:", ARCHIVO_LANCES, "guardado el", format(file.mtime(ARCH), "%d/%m/%Y %H:%M"), "\n")

# ---------------- FUNCIONES ------------------------------------------
norm <- function(x) {
  x <- toupper(chartr("áéíóúüñÁÉÍÓÚÜÑ", "aeiouunAEIOUUN", enc2utf8(as.character(x))))
  x <- gsub("[^A-Z0-9 ]", " ", x); trimws(gsub("\\s+", " ", x))
}
buscar_col <- function(nombres, patron) {
  i <- grep(patron, norm(nombres))
  if (length(i) < 1) stop("LANCES.xlsx: no encuentro la columna '", patron, "'. Revisa que la descarga de Sirena traiga esa columna.")
  nombres[i[1]]
}
fecha_x <- function(x) {                       # numero de serie de Excel o texto -> fecha-hora
  out <- rep(as.POSIXct(NA, tz = "UTC"), length(x))
  n <- suppressWarnings(as.numeric(x)); k <- !is.na(n)
  out[k] <- as.POSIXct(round(n[k] * 86400), origin = "1899-12-30", tz = "UTC")
  for (fm in c("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%d/%m/%Y")) {
    k <- is.na(out) & !is.na(x)
    if (any(k)) out[k] <- as.POSIXct(x[k], format = fm, tz = "UTC")
  }
  out
}
rellenar <- function(v) {                      # rellena hacia abajo (como "fill down")
  idx <- cumsum(!is.na(v)); out <- v[!is.na(v)][pmax(idx, 1)]; out[idx == 0] <- NA; out
}
millas <- function(a, b, c, e) {               # distancia en millas nauticas
  r <- pi / 180; a <- a * r; b <- b * r; c <- c * r; e <- e * r
  3440.065 * 2 * asin(sqrt(sin((c - a) / 2)^2 + cos(a) * cos(c) * sin((e - b) / 2)^2))
}

# Todas las lecturas posibles de una coordenada escrita a mano
candidatos <- function(s) {
  if (is.na(s)) return(NULL)
  s <- trimws(s); if (s %in% c("", "False", "FALSE", "false")) return(NULL)
  g <- regmatches(s, gregexpr("[0-9]+(?:[.,][0-9]+)?", s, perl = TRUE))[[1]]
  if (!length(g)) return(NULL)
  v <- numeric(0); r <- character(0)
  add <- function(x, why) if (length(x) == 1 && is.finite(x)) { v <<- c(v, x); r <<- c(r, why) }
  if (length(g) == 1) {
    t <- g
    if (grepl("[.,]", t)) {
      p <- strsplit(t, "[.,]")[[1]]; a <- p[1]; b <- p[2]
      if (nchar(b) == 2 && as.integer(b) < 60 && nchar(a) <= 3) add(as.integer(a) + as.integer(b) / 60, "grados y minutos con coma o punto")
      else add(as.numeric(paste0(a, ".", b)), "grados decimales")
      if (nchar(a) >= 4) add(as.integer(substr(a, 1, nchar(a) - 2)) + as.numeric(paste0(substr(a, nchar(a) - 1, nchar(a)), ".", b)) / 60, "grados y minutos pegados")
    } else {
      n <- nchar(t)
      if (n <= 3) add(as.numeric(t), "solo grados")
      for (dl in c(2, 3, 1)) {
        if (n - dl < 2) next
        if (dl == 1 && (substr(t, 1, 1) == "0" || n %% 2 == 0)) next   # 1 digito de grados solo si Excel quito el 0 inicial (largo impar)
        D <- as.integer(substr(t, 1, dl)); M <- as.integer(substr(t, dl + 1, dl + 2)); R <- if (n > dl + 2) substr(t, dl + 3, n) else ""
        if (M >= 60) next
        if (R == "") add(D + M / 60, "pegado GGMM")
        else {
          if (nchar(R) == 2 && as.integer(R) < 60) add(D + M / 60 + as.integer(R) / 3600, "pegado GGMMSS")
          add(D + (M + as.numeric(paste0("0.", R))) / 60, "pegado GGMM.mmm (minutos decimales)")
        }
      }
    }
  } else {
    D <- as.numeric(sub(",", ".", g[1])); Ms <- sub(",", ".", g[2]); Mv <- as.numeric(Ms)
    if (Mv >= 60) { if (nchar(Ms) == 3 && substr(Ms, 1, 1) == "0") Mv <- as.numeric(substr(Ms, 2, 3)) else return(NULL) }
    if (length(g) < 3) add(D + Mv / 60, "grados y minutos")
    else {
      Ss <- sub(",", ".", g[3]); Sv <- as.numeric(Ss); Sd <- gsub("\\.", "", Ss)
      if (grepl("\\.", Ms)) add(D + Mv / 60, "minutos decimales")
      else if (nchar(Sd) >= 3 || Sv >= 60) add(D + (Mv + as.numeric(paste0("0.", Sd))) / 60, "segundos >= 60: leido como minutos decimales")
      else add(D + Mv / 60 + Sv / 3600, "grados-minutos-segundos")
    }
  }
  if (!length(v)) return(NULL)
  data.frame(v = v, r = r, stringsAsFactors = FALSE)
}
en_rango <- function(v, es_lat) if (es_lat) v >= LAT_RANGO[1] & v <= LAT_RANGO[2] else v >= LON_RANGO[1] & v <= LON_RANGO[2]
elegir <- function(cl, ref, es_lat) {          # lectura valida mas cercana a los demas lances de la faena
  if (is.null(cl)) return(list(v = NA_real_, r = NA_character_))
  cl <- cl[en_rango(cl$v, es_lat), , drop = FALSE]
  if (!nrow(cl)) return(list(v = NA_real_, r = NA_character_))
  i <- if (is.na(ref) || nrow(cl) == 1) 1 else which.min(abs(cl$v - ref))
  list(v = cl$v[i], r = cl$r[i])
}
unica <- function(cl, es_lat) {
  if (is.null(cl)) return(NA_real_)
  v <- cl$v[en_rango(cl$v, es_lat)]; if (length(v) == 1) v else NA_real_
}

# ---------------- LECTURA ---------------------------------------------
d <- as.data.frame(read_excel(ARCH, col_types = "text"), stringsAsFactors = FALSE)
cn <- names(d)
col <- list(emb = buscar_col(cn, "^EMBARCACION$"), zarpe = buscar_col(cn, "^FECHA DE SALIDA$"), lleg = buscar_col(cn, "^FECHA DE LLEGADA$"),
  lat_i = buscar_col(cn, "LATITUD DE INICIO"), lon_i = buscar_col(cn, "LONGITUD DE INICIO"),
  lat_r = buscar_col(cn, "LATITUD INICIO RECOGIDA"), lon_r = buscar_col(cn, "LONGITUD FINAL RECOGIDA"),
  nl = buscar_col(cn, "N DE LANCE"), f_cierre = buscar_col(cn, "FECHA FIN DEL LANCE"),
  f_fin = buscar_col(cn, "FECHA FIN DE PESCA"), f_rec = buscar_col(cn, "FECHA INICIO RECOGIDA"),
  kg = buscar_col(cn, "KILOS APROXIMADOS"))
x <- data.frame(fila = seq_len(nrow(d)) + 1, lapply(col, function(k) d[[k]]), stringsAsFactors = FALSE)
for (k in names(col)) x[[k]][x[[k]] %in% c("False", "FALSE", "false", "")] <- NA

hdr <- !is.na(x$emb)
x$faena <- rellenar(ifelse(hdr, cumsum(hdr), NA))
x <- x[!is.na(x$faena), ]
for (k in c("emb", "zarpe", "lleg")) x[[k]] <- ave(x[[k]], x$faena, FUN = function(v) rep(v[1], length(v)))
x$emb <- toupper(trimws(x$emb))
x$zarpe <- as.Date(fecha_x(x$zarpe)); x$lleg <- as.Date(fecha_x(x$lleg))

es_lance <- !is.na(x$nl) | !is.na(x$lat_i) | !is.na(x$lon_i) | !is.na(x$lat_r) | !is.na(x$lon_r) | !is.na(x$f_cierre) | !is.na(x$f_fin) | !is.na(x$f_rec)
x$lance <- ave(ifelse(es_lance, cumsum(es_lance), NA), x$faena, FUN = rellenar)
x$kg_num <- suppressWarnings(as.numeric(gsub(",", ".", x$kg)))
kg_lance <- tapply(x$kg_num, x$lance, function(v) if (all(is.na(v))) NA else sum(v, na.rm = TRUE))
L <- x[es_lance, ]
L$kg_lance <- as.numeric(kg_lance[as.character(L$lance)])
if (!nrow(L)) stop("LANCES.xlsx no trae ningun lance.")

# ---------------- COORDENADAS -----------------------------------------
ci_la <- lapply(L$lat_i, candidatos); ci_lo <- lapply(L$lon_i, candidatos)
cr_la <- lapply(L$lat_r, candidatos); cr_lo <- lapply(L$lon_r, candidatos)
u_la <- mapply(function(a, b) { u <- unica(a, TRUE); if (is.na(u)) unica(b, TRUE) else u }, ci_la, cr_la)
u_lo <- mapply(function(a, b) { u <- unica(a, FALSE); if (is.na(u)) unica(b, FALSE) else u }, ci_lo, cr_lo)
ref_la <- ave(u_la, L$faena, FUN = function(v) rep(median(v, na.rm = TRUE), length(v)))
ref_lo <- ave(u_lo, L$faena, FUN = function(v) rep(median(v, na.rm = TRUE), length(v)))

n <- nrow(L); lat <- lon <- rep(NA_real_, n); r_la <- r_lo <- rep(NA_character_, n); fuente <- rep("inicio", n)
for (i in seq_len(n)) {
  a <- elegir(ci_la[[i]], ref_la[i], TRUE); b <- elegir(ci_lo[[i]], ref_lo[i], FALSE)
  if (is.na(a$v) && is.na(b$v)) {             # latitud y longitud invertidas?
    a2 <- elegir(ci_lo[[i]], ref_la[i], TRUE); b2 <- elegir(ci_la[[i]], ref_lo[i], FALSE)
    if (!is.na(a2$v) && !is.na(b2$v)) { a <- list(v = a2$v, r = "latitud y longitud invertidas"); b <- list(v = b2$v, r = "latitud y longitud invertidas") }
  }
  if (is.na(a$v) || is.na(b$v)) {             # sin inicio valido: usar recogida
    a3 <- elegir(cr_la[[i]], ref_la[i], TRUE); b3 <- elegir(cr_lo[[i]], ref_lo[i], FALSE)
    if (!is.na(a3$v) && !is.na(b3$v)) { a <- a3; b <- b3; fuente[i] <- "recogida" }
  }
  lat[i] <- a$v; lon[i] <- -b$v; r_la[i] <- a$r; r_lo[i] <- b$r
}
L$lat <- lat; L$lon <- lon; L$regla_lat <- r_la; L$regla_lon <- r_lo; L$fuente <- fuente
L$nota_hem <- ifelse(grepl("E\\b|E$|N\\b|N$", toupper(ifelse(is.na(L$lon_i), "", L$lon_i)), perl = TRUE), "hemisferio corregido a W",
               ifelse(grepl("\\bS\\b|S$", toupper(ifelse(is.na(L$lat_i), "", L$lat_i)), perl = TRUE), "hemisferio corregido a N", NA))

# tierra: costa de la bateria marmap (Caribe) y tierra firme al oeste de Paria
TIERRA <- character(0)
# batimetria publica de NOAA (marmap). Si no esta en la carpeta, se intenta bajar una vez; sin red se sigue sin ella.
MARCA_NOAA <- file.path(DIR, ".noaa_no_disponible")   # si NOAA fallo hace menos de 7 dias, no se reintenta
reintentar <- !file.exists(MARCA_NOAA) || difftime(Sys.time(), file.mtime(MARCA_NOAA), units = "days") > 7
if (!length(list.files(DIR, pattern = "^marmap_coord.*\\.csv$")) && requireNamespace("marmap", quietly = TRUE) && reintentar) {
  cat("Descargando la batimetria de NOAA (solo la primera vez, maximo 60 s)...\n")
  ok <- tryCatch({ suppressWarnings(suppressMessages(capture.output(
    marmap::getNOAA.bathy(-68.2, -59.8, 10, 14.7, resolution = 1, keep = TRUE, path = DIR)))); TRUE },
    error = function(e) FALSE)
  if (file.exists(file.path(DIR, "tmp.tif"))) unlink(file.path(DIR, "tmp.tif"))
  if (!ok) { writeLines(format(Sys.time()), MARCA_NOAA)
    cat("AVISO: NOAA no respondio. Se usa solo la regla de tierra firme; se reintenta en 7 dias.\n") }
}
fb <- list.files(DIR, pattern = "^marmap_coord.*\\.csv$", full.names = TRUE)
if (length(fb)) { B <- read.csv(fb[1]); B <- B[B[[3]] >= 0, ]; TIERRA <- paste(round(B[[2]] * 30), round(B[[1]] * 30)); rm(B) }
BB <- if (length(fb)) { b <- as.numeric(strsplit(sub("^marmap_coord_(.*)_res.*$", "\\1", basename(fb[1])), ";")[[1]]); b } else c(0, 0, 0, 0)
en_tierra <- function(la, lo) {
  if (is.na(la) || is.na(lo)) return(FALSE)
  if (la < 10.3 && lo < -62.6) return(TRUE)
  if (length(TIERRA) && la >= BB[2] && la <= BB[4] && lo >= BB[1] && lo <= BB[3]) return(paste(round(la * 30), round(lo * 30)) %in% TIERRA)
  FALSE
}
L$tierra <- mapply(en_tierra, L$lat, L$lon)

# distancia al lance mas cercano de la misma faena
L$dist_vecino <- NA_real_
for (fz in unique(L$faena)) {
  k <- which(L$faena == fz & !is.na(L$lat) & !is.na(L$lon))
  if (length(k) == 1) L$dist_vecino[k] <- 0
  if (length(k) > 1) for (i in k) { dd <- millas(L$lat[i], L$lon[i], L$lat[k], L$lon[k]); dd[k == i] <- NA; L$dist_vecino[i] <- min(dd, na.rm = TRUE) }
}

# fecha del lance y si cae fuera de la faena
L$fecha_lance <- fecha_x(L$f_cierre); k <- is.na(L$fecha_lance); L$fecha_lance[k] <- fecha_x(L$f_fin[k])
k <- is.na(L$fecha_lance); L$fecha_lance[k] <- fecha_x(L$f_rec[k])
fd <- as.Date(L$fecha_lance)
L$fuera <- !is.na(fd) & !is.na(L$zarpe) & (fd < L$zarpe - 1 | (!is.na(L$lleg) & fd > L$lleg + 1))

std <- c("grados-minutos-segundos", "grados y minutos", "minutos decimales")
L$estado <- with(L, ifelse(is.na(lat) | is.na(lon), "Sin coordenada valida",
  ifelse(tierra, "Atipico (cae en tierra)",
  ifelse(lat < 4, "Atipico (latitud fuera de la zona de pesca)",
  ifelse(!is.na(dist_vecino) & dist_vecino > MAX_MILLAS, paste0("Atipico (a mas de ", MAX_MILLAS, " millas de cualquier otro lance de la faena)"),
  ifelse(regla_lat %in% "latitud y longitud invertidas", "Corregido: latitud y longitud invertidas",
  ifelse(!is.na(nota_hem), "Corregido: hemisferio",
  ifelse(fuente == "recogida", "Corregido: se uso la posicion de recogida",
  ifelse(regla_lat %in% std & regla_lon %in% std, "OK", "OK (formato no estandar, leido)")))))))))
L$util <- grepl("^OK|^Corregido", L$estado)

# ---------------- ZONA POR FAENA --------------------------------------
U <- L[L$util, ]
if (nrow(U)) {
  # Cada lance se clasifica por su propia posicion (antes se usaba el punto medio de la faena, que fallaba
  # cuando el barco pescaba en las dos zonas: el promedio caia frente a Trinidad). 06/12/2026.
  U$atl <- U$lon > -61.8 & U$lat < 10.6
  Z <- aggregate(cbind(lat, lon, atl) ~ faena + emb + zarpe, data = U, FUN = mean)   # atl = fraccion de lances en el Atlantico
  Z$n_lances_utiles <- as.integer(table(U$faena)[as.character(Z$faena)])
  Z$atl <- round(Z$atl, 6)   # evita errores de coma flotante en los limites 0,3 y 0,7
  Z$zona <- ifelse(Z$atl > 0 & Z$atl < 1, "Mixta", ifelse(Z$atl >= 1, "Atlantico", "Caribe"))   # al menos un lance en cada zona = Mixta
  Z <- Z[order(Z$emb, Z$zarpe), c("emb", "zarpe", "n_lances_utiles", "lat", "lon", "zona")]
  names(Z) <- c("Embarcacion", "Fecha_salida", "Lances_utiles", "Lat_centro", "Lon_centro", "Zona")
  Z$Lat_centro <- round(Z$Lat_centro, 4); Z$Lon_centro <- round(Z$Lon_centro, 4)
  write.csv(Z, file.path(E, "zonas_faena.csv"), row.names = FALSE, fileEncoding = "UTF-8")
}

# ---------------- SALIDAS ---------------------------------------------
fmt_f <- function(p) ifelse(is.na(p), "", format(p, "%d/%m/%Y %H:%M"))
Tb <- data.frame(`Fila en LANCES.xlsx` = L$fila, Embarcacion = L$emb, `Fecha de salida` = L$zarpe, `Fecha de llegada` = L$lleg,
  `N de lance` = L$nl, `Fecha del lance` = fmt_f(L$fecha_lance), `Latitud original` = L$lat_i, `Longitud original` = L$lon_i,
  Latitud = round(L$lat, 5), Longitud = round(L$lon, 5), `Coordenada usada` = L$fuente,
  `Como se leyo la latitud` = L$regla_lat, `Como se leyo la longitud` = L$regla_lon, `Nota hemisferio` = L$nota_hem,
  `Distancia al lance mas cercano (mn)` = round(L$dist_vecino), `Fecha fuera de la faena` = ifelse(L$fuera, "Si", ""),
  `Kg del lance` = L$kg_lance, Estado = L$estado, check.names = FALSE, stringsAsFactors = FALSE)
write.csv(data.frame(Tb, Zona = NA, check.names = FALSE), file.path(E, "lances_limpios.csv"), row.names = FALSE, fileEncoding = "UTF-8", na = "")
if (exists("Z")) {                            # agrega la zona de su faena a cada lance
  kz <- paste(Z$Embarcacion, Z$Fecha_salida); kt <- paste(Tb$Embarcacion, Tb$`Fecha de salida`)
  zfa <- Z$Zona[match(kt, kz)]; zfa[zfa %in% "Mixta"] <- NA     # zona de la faena (para lances sin posicion util)
  zla <- ifelse(L$util & !is.na(L$lat) & !is.na(L$lon), ifelse(L$lon > -61.8 & L$lat < 10.6, "Atlantico", "Caribe"), zfa)   # zona del propio lance
  T2 <- data.frame(Tb, Zona = zla, check.names = FALSE)
  write.csv(T2, file.path(E, "lances_limpios.csv"), row.names = FALSE, fileEncoding = "UTF-8", na = "")
}

que_hacer <- function(e, fuera) ifelse(grepl("^Sin", e), "Escribir la coordenada en Sirena (esta vacia o no se puede leer).",
  ifelse(grepl("tierra", e), "Revisar: la posicion cae en tierra; probablemente error al escribir grados o minutos.",
  ifelse(grepl("latitud fuera", e), "Revisar: latitud muy baja; probablemente falta un digito (ej. 1 en vez de 11).",
  ifelse(grepl("^Atipico", e), "Revisar: posicion muy lejos de los demas lances de la faena.",
  ifelse(grepl("hemisferio", e), "Cambiar N/E por W en la longitud (ya se corrigio aqui).",
  ifelse(grepl("recogida", e), "Falta la posicion de inicio; se uso la de recogida.",
  ifelse(grepl("invertidas", e), "Latitud y longitud estaban cambiadas (ya se corrigio aqui).",
  ifelse(fuera, "La fecha del lance cae fuera del periodo zarpe-llegada.", ""))))))))
Rv <- Tb[!grepl("^OK", Tb$Estado) | L$fuera, ]
Rv <- data.frame(`Que hacer` = que_hacer(Rv$Estado, Rv$`Fecha fuera de la faena` == "Si"), Rv, check.names = FALSE)
fid <- paste(L$emb, L$zarpe)
res <- data.frame(Concepto = c("Lances en el archivo", "Utilizables tal como vienen (OK)", "Utilizables, leidos de un formato no estandar",
  "Utilizables, corregidos automaticamente", "No utilizables (atipicos o sin coordenada)", "Lances con fecha fuera de su faena",
  "Faenas con lances", "Faenas con al menos un lance utilizable"),
  Valor = c(nrow(L), sum(L$estado == "OK"), sum(grepl("^OK \\(", L$estado)), sum(grepl("^Corregido", L$estado)),
  sum(!L$util), sum(L$fuera), length(unique(fid)), length(unique(fid[L$util]))))
tb_ <- sort(table(Rv$Embarcacion), decreasing = TRUE); porb <- data.frame(Embarcacion = names(tb_), `Lances a revisar` = as.integer(tb_), check.names = FALSE)   # funciona tambien con 0 o 1 buque

wb <- createWorkbook(); cab <- createStyle(textDecoration = "bold", fgFill = "#D9D9D9", wrapText = TRUE, valign = "center")
addWorksheet(wb, "Resumen"); writeData(wb, "Resumen", paste("Revision del archivo LANCES.xlsx -", format(file.mtime(ARCH), "%d/%m/%Y %H:%M")), startRow = 1)
addStyle(wb, "Resumen", createStyle(textDecoration = "bold", fontSize = 12), 1, 1)
writeData(wb, "Resumen", res, startRow = 3, headerStyle = cab); setColWidths(wb, "Resumen", 1:2, widths = c(48, 12))
for (h in c("Para revisar", "Por embarcacion", "Lances")) addWorksheet(wb, h)
writeData(wb, "Para revisar", Rv, headerStyle = cab, withFilter = TRUE); freezePane(wb, "Para revisar", firstRow = TRUE)
writeData(wb, "Por embarcacion", porb, headerStyle = cab); setColWidths(wb, "Por embarcacion", 1:2, widths = c(28, 16))
writeData(wb, "Lances", Tb, headerStyle = cab, withFilter = TRUE); freezePane(wb, "Lances", firstRow = TRUE)
setColWidths(wb, "Para revisar", 1:ncol(Rv), widths = c(55, rep(16, ncol(Rv) - 1)))
setColWidths(wb, "Lances", 1:ncol(Tb), widths = 16)
salida_x <- file.path(SL, paste0("Lances_para_revisar_", format(Sys.Date(), "%Y%m%d"), ".xlsx"))
saveWorkbook(wb, salida_x, overwrite = TRUE)

cat("Lances:", nrow(L), "| utilizables:", sum(L$util), "| a revisar en Sirena:", nrow(Rv),
    "| faenas con posicion:", length(unique(fid[L$util])), "de", length(unique(fid)), "\n")
cat("Listo:", salida_x, "\n")
}
