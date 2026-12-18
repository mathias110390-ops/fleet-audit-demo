# =====================================================================
# AUDITORIA FLOTAS LL (PA, palangre atunero) y PO (polivalentes)
# Sirena (lances, dias, combustible, categoria)  +  HOJA BASE (solo kg descargados)
# Ejecutar:  doble clic en correr.bat   (o  Rscript auditoria_PA.R)
#
# Entradas (carpeta entrada/):
#   SIRENA.xlsx (junto a correr.bat)  Excel descargado de Sirena, se reemplaza cada semana
#   hoja_base_kg.csv       Pestana HOJA BASE descargada como CSV (en la demo viene ya generada)
#   catalogo_buques.csv    EMBARCACION, FLOTA, ESTADO
#   categorias_buques.csv  respaldo cuando Sirena trae "False" en la categoria
#   categoria_forzada.csv  buques cuya categoria se fuerza (tiene prioridad sobre todo)
#   categoria_hp_buques.csv categoria por HP totales (la genera hp_totales.R; manda sobre Sirena)
#   alias_buques.csv       nombre en Sirena -> nombre oficial
#   metas.csv              FLOTA, CATEGORIA, INDICADOR, META, MEJOR_ES
#   kg_manual.csv          (opcional) kg conocidos de otras listas
# Salida (carpeta salida/): Excel con fecha. La hoja "Maestra" tiene la columna
# KG_MANUAL (amarilla): lo que escribas ahi recalcula TODAS las demas hojas, y
# se conserva solo en las corridas siguientes (el script lo lee de la salida anterior).
# =====================================================================
PAQ <- c("readxl", "dplyr", "openxlsx", "officer", "flextable", "ggplot2", "base64enc", "scales")
falta_paq <- PAQ[!vapply(PAQ, requireNamespace, logical(1), quietly = TRUE)]
if (length(falta_paq)) { cat("Instalando paquetes (solo la primera vez):", paste(falta_paq, collapse = ", "), "\n")
  install.packages(falta_paq, repos = "https://cloud.r-project.org") }
suppressPackageStartupMessages({library(readxl); library(dplyr); library(openxlsx)})
invisible(suppressWarnings(try(Sys.setlocale("LC_CTYPE", "C.UTF-8"), silent = TRUE)))  # solo Linux

# ---------------- CONFIGURACION -------------------------------------
ANIO     <- 2026
FLOTAS   <- c("LL", "PO")
TOL_DIAS <- 3          # tolerancia fecha de zarpe Sirena vs HOJA BASE
MIN_L_KG <- 1          # menos de 1 L/kg = sospechoso (se evalua igual, se avisa en Revision)
GSHEET_ID     <- ""   # id de la hoja de Google Sheets con la HOJA BASE. Vacio = solo copia local (modo demo)
TAB_HOJA_BASE <- "HOJA BASE"
TAB_CATALOGO  <- "CATALOGO BUQUES"
CORREO_GOOGLE <- NA   # cuenta de Google con acceso a la hoja (solo si se usa GSHEET_ID)
ARCHIVO_SIRENA <- "SIRENA.xlsx"   # nombre con el que guardas el Excel de Sirena en esta carpeta
args <- commandArgs(trailingOnly = FALSE)
f <- sub("--file=", "", args[grep("--file=", args)])
DIR <- if (length(f)) dirname(normalizePath(f)) else getwd()
E <- file.path(DIR, "entrada"); S <- file.path(DIR, "salida"); H <- file.path(E, "historial")
for (d in c(S, H)) dir.create(d, showWarnings = FALSE, recursive = TRUE)

# ---------------- FUNCIONES ------------------------------------------
norm <- function(x) {
  x <- toupper(chartr("\u00e1\u00e9\u00ed\u00f3\u00fa\u00fc\u00f1\u00c1\u00c9\u00cd\u00d3\u00da\u00dc\u00d1", "aeiouunAEIOUUN", enc2utf8(as.character(x))))
  x <- gsub("\\(.*?\\)", "", x); x <- gsub("[^A-Z0-9 ]", " ", x)
  trimws(gsub("\\s+", " ", x))
}
num_es <- function(x) { x <- trimws(as.character(x)); x[x == ""] <- NA
  suppressWarnings(as.numeric(gsub(",", ".", gsub("\\.", "", x)))) }
fecha <- function(x) {
  if (inherits(x, "POSIXt") || inherits(x, "Date")) return(as.Date(x))
  x <- as.character(x); d <- as.Date(x, format = "%d/%m/%Y")
  d2 <- suppressWarnings(as.Date(as.numeric(x), origin = "1899-12-30"))
  as.Date(ifelse(is.na(d), d2, d), origin = "1970-01-01")
}
buscar_col <- function(nombres, patron) {          # diccionario de columnas de Sirena
  i <- grep(patron, norm(nombres))
  if (length(i) != 1) stop("Sirena: no encuentro (o hay varias) columna(s) para '", patron, "'. Editar el diccionario en el script.")
  nombres[i]
}
leer <- function(nm, ...) read.csv(file.path(E, nm), fileEncoding = "UTF-8-BOM", colClasses = "character", ...)
pos <- function(x) !is.na(x) & x > 0

# ---------------- LECTURA ---------------------------------------------
# Sirena: el Excel descargado se guarda en esta carpeta (junto a correr.bat) con el nombre SIRENA.xlsx
ARCH_SIRENA <- file.path(DIR, ARCHIVO_SIRENA)
if (!file.exists(ARCH_SIRENA)) stop("No encuentro ", ARCHIVO_SIRENA, " en la carpeta ", DIR,
  ". Descarga el Excel de Sirena, guardalo en esa carpeta con el nombre ", ARCHIVO_SIRENA, " y vuelve a correr.")
invisible(file.copy(ARCH_SIRENA, file.path(H, paste0("SIRENA_", format(file.mtime(ARCH_SIRENA), "%Y%m%d_%H%M"), ".xlsx")), overwrite = TRUE))
fuente_sirena <- format(file.mtime(ARCH_SIRENA), "%d/%m/%Y %H:%M")
cat("Sirena:", ARCHIVO_SIRENA, "guardado el", fuente_sirena, "\n")
sir_raw <- read_excel(ARCH_SIRENA); cn <- names(sir_raw)

# Google Sheets -> copia local en entrada/ (si no hay internet se usa la ultima copia)
a_texto <- function(v) {
  if (inherits(v, "POSIXt") || inherits(v, "Date")) return(format(as.Date(v), "%d/%m/%Y"))
  if (is.numeric(v)) return(ifelse(is.na(v), NA, sub(".", ",", format(v, scientific = FALSE, trim = TRUE, drop0trailing = TRUE), fixed = TRUE)))
  if (is.list(v)) return(vapply(v, function(e) if (is.null(e) || length(e) == 0 || all(is.na(e))) NA_character_ else a_texto(e)[1], ""))
  as.character(v) }
baja_google <- function(tab, archivo) {
  if (!nzchar(GSHEET_ID)) return(NA)   # sin hoja de Google: se usa la copia local de entrada/
  ok <- tryCatch({
    options(gargle_oauth_cache = file.path(DIR, ".google_token"))
    googlesheets4::gs4_auth(email = if (is.na(CORREO_GOOGLE)) TRUE else CORREO_GOOGLE, cache = file.path(DIR, ".google_token"),
                            scopes = "https://www.googleapis.com/auth/spreadsheets.readonly")
    pest <- googlesheets4::sheet_names(GSHEET_ID)               # busca la pestana aunque cambien espacios o acentos
    k <- which(gsub(" ", "", norm(pest)) == gsub(" ", "", norm(tab)))
    if (!length(k)) stop("no existe la pestana '", tab, "'. Pestanas del archivo: ", paste(pest, collapse = " | "))
    x <- googlesheets4::read_sheet(GSHEET_ID, sheet = pest[k[1]], col_types = NULL, .name_repair = "minimal")
    x <- as.data.frame(lapply(x, a_texto), check.names = FALSE, stringsAsFactors = FALSE)
    write.csv(x, file.path(E, archivo), row.names = FALSE, fileEncoding = "UTF-8", na = "")
    cat("Google Sheets:", tab, "leida (", nrow(x), "filas )\n"); TRUE
  }, error = function(e) { cat("AVISO: no pude leer", tab, "de Google Sheets (", strsplit(conditionMessage(e), "\n")[[1]][1], "). Uso la ultima copia local.\n   Revisa GSHEET_ID y CORREO_GOOGLE al inicio del script.\n"); FALSE })
  ok }
g_hb <- baja_google(TAB_HOJA_BASE, "hoja_base_kg.csv")
g_cat <- baja_google(TAB_CATALOGO, "catalogo_google.csv")
MODO_LOCAL <- is.na(g_hb); if (MODO_LOCAL) { g_hb <- TRUE; cat("HOJA BASE: copia local entrada/hoja_base_kg.csv (sin Google Sheets)\n") }
fuente_hb <- if (MODO_LOCAL) paste("Copia local de la HOJA BASE,", format(file.mtime(file.path(E, "hoja_base_kg.csv")), "%d/%m/%Y")) else if (g_hb) paste("Google Sheets en vivo,", format(Sys.time(), "%d/%m/%Y %H:%M")) else paste("ATENCION: SIN CONEXION A GOOGLE. Kg de la copia local del", format(file.mtime(file.path(E, "hoja_base_kg.csv")), "%d/%m/%Y"))
if (!g_hb) cat("\n#################################################################\n",
  "  ATENCION: NO SE PUDO LEER LA HOJA BASE EN GOOGLE SHEETS.\n",
  "  Los kg salen de la copia del", format(file.mtime(file.path(E, "hoja_base_kg.csv")), "%d/%m/%Y"), "y pueden estar desactualizados.\n",
  "  Solucion: revisar GSHEET_ID y CORREO_GOOGLE al inicio de auditoria_PA.R.\n",
  "#################################################################\n\n")
col <- list(buque = buscar_col(cn, "^EMBARCACION$"), zarpe = buscar_col(cn, "FECHA DE SALIDA"),
            dias = buscar_col(cn, "^DIAS DE FAENA$"), comb = buscar_col(cn, "TOTAL COMBUSTIBLE .*CAMPANA"),
            kgcap = buscar_col(cn, "TOTAL KG CAPTURADOS"), lanc = buscar_col(cn, "LANCES$"), llegada = buscar_col(cn, "FECHA DE LLEGADA"),
            cat = buscar_col(cn, "CATEGORIA"))
alias <- leer("alias_buques.csv"); alias$a <- norm(alias$NOMBRE_SIRENA); alias$o <- norm(alias$NOMBRE_OFICIAL)
sir <- tibble(buque = sir_raw[[col$buque]], zarpe = fecha(sir_raw[[col$zarpe]]), llegada = fecha(sir_raw[[col$llegada]]),
  dias = suppressWarnings(as.numeric(sir_raw[[col$dias]])), lances = suppressWarnings(as.numeric(sir_raw[[col$lanc]])),
  comb = suppressWarnings(as.numeric(sir_raw[[col$comb]])), kg_cap = suppressWarnings(as.numeric(sir_raw[[col$kgcap]])),
  cat_sirena = as.character(sir_raw[[col$cat]])) |>
  mutate(b = norm(buque), b = ifelse(b %in% alias$a, alias$o[match(b, alias$a)], b))
# combustible de la campana leido con el punto de miles como decimal (58,686 en vez de 58.686): se corrige y se anota en Revision
sir$comb_miles <- !is.na(sir$comb) & sir$comb > 0 & sir$comb < 1000
sir$comb[sir$comb_miles] <- sir$comb[sir$comb_miles] * 1000
n_sirena_filas <- nrow(sir)
numcols <- vapply(sir_raw, is.numeric, logical(1))
sin_fecha_con_datos <- which(is.na(sir$zarpe) & !is.na(sir$buque) & rowSums(abs(as.matrix(sir_raw[, numcols])), na.rm = TRUE) > 0)
sir_sin_fecha <- if (length(sin_fecha_con_datos)) data.frame(Embarcacion = sir$buque[sin_fecha_con_datos],
  Detalle = apply(sir_raw[sin_fecha_con_datos, numcols], 1, function(v) { v <- v[!is.na(v) & v != 0]; paste(paste0(names(v), ": ", v), collapse = " | ") })) else NULL
sir_sin_llegada <- tryCatch({ cl <- buscar_col(cn, "FECHA DE LLEGADA"); which(!is.na(sir$zarpe) & is.na(sir_raw[[cl]])) }, error = function(e) integer(0))

cata <- leer("catalogo_buques.csv") |> mutate(b = norm(EMBARCACION))
if (file.exists(file.path(E, "catalogo_google.csv"))) {   # el catalogo de Google manda; el local completa buques historicos
  cg <- leer("catalogo_google.csv"); names(cg) <- norm(names(cg))
  cg <- data.frame(EMBARCACION = cg$EMBARCACION, FLOTA = cg$`TIPO DE FLOTA`, ESTADO = cg$ESTADO) |> filter(!is.na(EMBARCACION), EMBARCACION != "") |> mutate(b = norm(EMBARCACION))
  cata <- rbind(cg, cata[!cata$b %in% cg$b, names(cg)]) }
cata <- cata[!duplicated(cata$b), c("b", "FLOTA", "ESTADO")]
cat_resp <- leer("categorias_buques.csv") |> mutate(b = norm(EMBARCACION)); cat_resp <- cat_resp[!duplicated(cat_resp$b), c("b", "CATEGORIA")]
cat_hp <- if (file.exists(file.path(E, "categoria_hp_buques.csv"))) {     # categoria por HP totales (hp_totales.R)
  x <- leer("categoria_hp_buques.csv"); x <- data.frame(b = norm(x$EMBARCACION), cat_hp = x$CATEGORIA_HP)
  x$b <- ifelse(x$b %in% alias$a, alias$o[match(x$b, alias$a)], x$b); x$cat_hp[x$cat_hp == ""] <- NA
  x$b <- as.character(x$b); x$cat_hp <- as.character(x$cat_hp)
  x <- x[!is.na(x$cat_hp), ]; x[!duplicated(x$b), ] } else data.frame(b = character(0), cat_hp = character(0))
cat_forz <- leer("categoria_forzada.csv") |> transmute(b = norm(EMBARCACION), b = ifelse(b %in% alias$a, alias$o[match(b, alias$a)], b), cat_f = CATEGORIA)
cat_forz$b <- as.character(cat_forz$b); cat_forz$cat_f <- as.character(cat_forz$cat_f)   # por si la lista esta vacia
metas <- leer("metas.csv") |> mutate(META = as.numeric(META))
hb <- leer("hoja_base_kg.csv"); names(hb) <- norm(names(hb))
if (!"FECHA LLEGADA" %in% names(hb)) hb$`FECHA LLEGADA` <- NA
hb <- hb |> transmute(b = norm(EMBARCACION), zarpe_hb = fecha(`FECHA ZARPE`), llegada_hb = fecha(`FECHA LLEGADA`), kg = num_es(`DESCARGA TOTAL KG`)) |>
  filter(!is.na(zarpe_hb), !is.na(kg), kg > 0)

# ---------------- LIMPIEZA con registro de lo descartado ---------------
revision <- list()
anota <- function(d, motivo) if (nrow(d)) revision[[length(revision) + 1]] <<-
  data.frame(Embarcacion = d$buque, Zarpe = d$zarpe, Motivo = motivo)
d0 <- sir
anota(d0 |> filter(is.na(zarpe)), "Sin fecha de salida (fila vacia / no es faena)"); d0 <- d0 |> filter(!is.na(zarpe))
anota(d0 |> filter(format(zarpe, "%Y") != as.character(ANIO)), paste0("Zarpe fuera de ", ANIO))
d0 <- d0 |> filter(format(zarpe, "%Y") == as.character(ANIO)) |> left_join(cata, by = "b")
anota(d0 |> filter(is.na(FLOTA)), "Buque no esta en el catalogo (flota desconocida)")
anota(d0 |> filter(!is.na(FLOTA), !FLOTA %in% FLOTAS), paste0("Flota fuera de ", paste(FLOTAS, collapse = "/")))
d0 <- d0 |> filter(FLOTA %in% FLOTAS) |> mutate(ESTADO = ifelse(is.na(ESTADO) | ESTADO == "", "SIN ESTADO", ESTADO),
         ESTADO = ifelse(ESTADO == "SUCRE-GUIRIA", "SUCRE", ESTADO))   # Sucre-Guiria se suma a Sucre

# Sirena a veces repite una faena (mismo buque, salida y llegada): se unen las filas si no se contradicen
campos <- c("dias", "lances", "comb", "kg_cap")
quitar <- integer(0); unidas <- integer(0); dudosas <- integer(0)
for (i in split(seq_len(nrow(d0)), paste(d0$b, d0$zarpe, d0$llegada))) {
  if (length(i) < 2) next
  if (any(vapply(campos, function(k) { v <- d0[[k]][i]; length(unique(v[pos(v)])) > 1 }, logical(1)))) { dudosas <- c(dudosas, i); next }
  for (k in campos) { v <- d0[[k]][i]; if (any(pos(v))) d0[[k]][i[1]] <- v[pos(v)][1] }
  d0$comb_miles[i[1]] <- any(d0$comb_miles[i])
  unidas <- c(unidas, i[1]); quitar <- c(quitar, i[-1]) }
anota(d0[unidas, ], "Faena repetida en Sirena: las filas se unieron en una; confirmar en Sirena")
anota(d0[dudosas, ], "Faena repetida en Sirena con datos distintos: no se unieron; revisar en Sirena")
if (length(quitar)) d0 <- d0[-quitar, ]

# ---------------- KG: HOJA BASE (oficial) -------------------------------
d0$kg_hb <- NA_real_; usado <- rep(FALSE, nrow(hb))
for (i in seq_len(nrow(d0))) {
  j <- which(hb$b == d0$b[i] & hb$zarpe_hb == d0$zarpe[i] & !usado)
  if (length(j)) { d0$kg_hb[i] <- hb$kg[j[1]]; usado[j[1]] <- TRUE }
}
for (i in which(is.na(d0$kg_hb))) {          # tolerancia, solo si es unica
  j <- which(hb$b == d0$b[i] & abs(as.numeric(hb$zarpe_hb - d0$zarpe[i])) <= TOL_DIAS & !usado)
  if (length(j) == 1) { d0$kg_hb[i] <- hb$kg[j]; usado[j] <- TRUE }
}
# 3) misma faena con fechas de zarpe distintas: los periodos (zarpe-llegada) de Sirena y HOJA BASE se solapan
d0$nota_kg <- NA_character_; varias <- list()
fin_s <- function(i) if (!is.na(d0$llegada[i])) d0$llegada[i] else d0$zarpe[i] + ifelse(pos(d0$dias[i]), d0$dias[i], 0)
for (i in which(is.na(d0$kg_hb))) {
  j <- which(hb$b == d0$b[i] & !usado & hb$zarpe_hb <= fin_s(i) & coalesce(hb$llegada_hb, hb$zarpe_hb) >= d0$zarpe[i])
  if (length(j) == 1) { d0$kg_hb[i] <- hb$kg[j]; usado[j] <- TRUE
    d0$nota_kg[i] <- sprintf("Fechas distintas: Sirena %s-%s / HOJA BASE %s-%s", format(d0$zarpe[i], "%d/%m"), format(d0$llegada[i], "%d/%m"), format(hb$zarpe_hb[j], "%d/%m"), format(hb$llegada_hb[j], "%d/%m"))
  } else if (length(j) > 1) varias[[length(varias) + 1]] <- data.frame(Embarcacion = d0$buque[i], Zarpe = d0$zarpe[i],
    Caso = sprintf("Una faena de Sirena (%s-%s, %s dias) abarca %d descargas de la HOJA BASE: Sirena probablemente unio varias faenas en una", format(d0$zarpe[i], "%d/%m"), format(d0$llegada[i], "%d/%m"), d0$dias[i], length(j)),
    Detalle = paste(sprintf("HB %s-%s: %s kg", format(hb$zarpe_hb[j], "%d/%m"), format(hb$llegada_hb[j], "%d/%m"), hb$kg[j]), collapse = " | "))
}
if (length(varias)) for (v in varias) revision[[length(revision) + 1]] <- data.frame(Embarcacion = v$Embarcacion, Zarpe = v$Zarpe, Motivo = v$Caso)
hb_sin_faena <- hb[!usado & hb$b %in% cata$b[cata$FLOTA %in% FLOTAS] & format(hb$zarpe_hb, "%Y") == as.character(ANIO), ]

# ---------------- KG MANUAL: csv + lo escrito en la salida anterior ------
d0$kg_manual <- NA_real_; d0$nota <- d0$nota_kg
aplica_manual <- function(km) for (k in seq_len(nrow(km))) {
  i <- which(d0$b == km$b[k] & abs(as.numeric(d0$zarpe - km$zarpe[k])) <= TOL_DIAS)
  if (length(i) >= 1) { i <- i[which.min(abs(as.numeric(d0$zarpe[i] - km$zarpe[k])))]
    d0$kg_manual[i] <<- km$kg[k]; d0$nota[i] <<- km$nota[k] } }
fm <- file.path(E, "kg_manual.csv")
if (file.exists(fm)) aplica_manual(leer("kg_manual.csv") |>
  transmute(b = norm(EMBARCACION), zarpe = fecha(FECHA.ZARPE), kg = num_es(KG), nota = FUENTE))
prev <- list.files(S, pattern = "^Auditoria_.*\\.xlsx$", full.names = TRUE)
if (length(prev)) { prev <- prev[which.max(file.mtime(prev))]
  pm <- tryCatch(read_excel(prev, sheet = "Maestra"), error = function(e) NULL)
  if (!is.null(pm) && all(c("Embarcacion", "Zarpe", "KG_MANUAL") %in% names(pm))) {
    pm <- pm |> filter(!is.na(suppressWarnings(as.numeric(KG_MANUAL)))) |>
      transmute(b = norm(Embarcacion), b = ifelse(b %in% alias$a, alias$o[match(b, alias$a)], b), zarpe = fecha(Zarpe),
                kg = as.numeric(KG_MANUAL), nota = if ("Nota_kg" %in% names(pm)) Nota_kg else NA_character_)
    if (nrow(pm)) { aplica_manual(pm); cat("Kg manuales recuperados de la salida anterior:", nrow(pm), "\n") } } }

# ---------------- DATOS COMPLETADOS A MANO (hoja "Lo que falta" de la salida anterior) ----
d0$dias_m <- NA_real_; d0$lances_m <- NA_real_; d0$comb_m <- NA_real_; d0$obs <- NA_character_
if (length(prev)) { pf <- tryCatch(suppressWarnings(read_excel(prev, sheet = "Lo que falta", skip = 3)), error = function(e) NULL)
  if (!is.null(pf) && all(c("Embarcacion", "Zarpe", "COMPLETAR_Dias", "COMPLETAR_Lances", "COMPLETAR_Comb_L") %in% names(pf))) {
    nn <- function(v) suppressWarnings(as.numeric(v))
    pf <- pf |> mutate(z = suppressWarnings(fecha(Zarpe)), d = nn(COMPLETAR_Dias), l = nn(COMPLETAR_Lances), c = nn(COMPLETAR_Comb_L),
                       o = if ("Observacion" %in% names(pf)) as.character(Observacion) else NA_character_) |>
      filter(!is.na(Embarcacion), !is.na(z), pos(d) | pos(l) | pos(c) | !is.na(o))
    for (k in seq_len(nrow(pf))) { bk <- norm(pf$Embarcacion[k]); bk <- ifelse(bk %in% alias$a, alias$o[match(bk, alias$a)], bk)
      i <- which(d0$b == bk & abs(as.numeric(d0$zarpe - pf$z[k])) <= TOL_DIAS); if (!length(i)) next
      i <- i[which.min(abs(as.numeric(d0$zarpe[i] - pf$z[k])))]
      if (pos(pf$d[k])) d0$dias_m[i] <- pf$d[k]; if (pos(pf$l[k])) d0$lances_m[i] <- pf$l[k]
      if (pos(pf$c[k])) d0$comb_m[i] <- pf$c[k]; if (!is.na(pf$o[k])) d0$obs[i] <- pf$o[k] }
    if (nrow(pf)) cat("Datos completados a mano recuperados:", nrow(pf), "faenas\n") } }
d0$dias_s <- d0$dias; d0$lances_s <- d0$lances; d0$comb_s <- d0$comb          # lo que trae Sirena
d0$dias <- ifelse(pos(d0$dias_m), d0$dias_m, d0$dias); d0$lances <- ifelse(pos(d0$lances_m), d0$lances_m, d0$lances)
d0$comb <- ifelse(pos(d0$comb_m), d0$comb_m, d0$comb)                           # lo que se usa (manual manda)

# ---------------- CATEGORIA ----------------------------------------------
d0 <- d0 |> left_join(cat_forz, by = "b") |> left_join(cat_hp, by = "b") |> left_join(cat_resp, by = "b") |>
  mutate(cat_s = ifelse(grepl("^Categor", cat_sirena), sub("^Categor[^ ]* ", "", cat_sirena), NA),
         categoria = coalesce(cat_f, cat_hp, cat_s, CATEGORIA))     # forzada > HP totales > Sirena > respaldo
cambio_cat <- d0 |> filter(is.na(cat_f), !is.na(cat_hp), !is.na(cat_s), cat_hp != cat_s)
for (k in unique(paste(cambio_cat$cat_s, cambio_cat$cat_hp))) { kk <- strsplit(k, " ")[[1]]
  anota(cambio_cat |> filter(cat_s == kk[1], cat_hp == kk[2]), paste0("Categoria segun HP totales: ", kk[2], " (en Sirena: ", kk[1], ")")) }
cat("Categoria por HP totales:", sum(is.na(d0$cat_f) & !is.na(d0$cat_hp)), "faenas | distinta a Sirena:", nrow(cambio_cat), "faenas\n")
anota(d0 |> filter(is.na(categoria)), "Sin categoria (ni en Sirena ni en los archivos de respaldo)")
ok_meta <- paste(d0$FLOTA, d0$categoria) %in% paste(metas$FLOTA, metas$CATEGORIA)
anota(d0[!is.na(d0$categoria) & !ok_meta, ], "Categoria sin meta definida para esa flota")
d0 <- d0[!is.na(d0$categoria) & ok_meta, ] |> arrange(FLOTA, ESTADO, categoria, buque, zarpe)
sosp <- d0 |> filter(pos(kg_hb) | pos(kg_manual)) |> mutate(k = coalesce(kg_hb, kg_manual)) |> filter(pos(comb), comb / k < MIN_L_KG)
anota(sosp, paste0("Combustible sospechoso (<", MIN_L_KG, " L/kg), se evalua igual"))
anota(d0 |> filter(comb_miles), "Combustible de Sirena con punto de miles mal leido (menos de 1.000 L): se multiplico por 1.000; confirmar en Sirena")

# ---------------- LIBRO EXCEL -------------------------------------------
M <- d0; n <- nrow(M); last <- n + 1; rr <- 2:last
fr <- function(t) vapply(rr, function(r) gsub("\\{r\\}", r, t, fixed = FALSE), "")
cab <- createStyle(textDecoration = "bold", fgFill = "#1F3864", fontColour = "white", wrapText = TRUE, halign = "center", valign = "center")
verde <- createStyle(fgFill = "#C6EFCE", fontColour = "#006100"); rojo <- createStyle(fgFill = "#FFC7CE", fontColour = "#9C0006")
amar <- createStyle(fgFill = "#FFEB9C", fontColour = "#7F6000"); entrada <- createStyle(fgFill = "#FFF2CC", border = "TopBottomLeftRight")
pct <- createStyle(numFmt = "0.0%"); fch <- createStyle(numFmt = "dd/mm/yyyy"); miles <- createStyle(numFmt = "#,##0"); dec1 <- createStyle(numFmt = "#,##0.0"); dec2 <- createStyle(numFmt = "0.00")
sema <- function(wb, hoja, cols, rows) for (cc in cols) {
  conditionalFormatting(wb, hoja, cols = cc, rows = rows, rule = '=="CUMPLE"', style = verde)
  conditionalFormatting(wb, hoja, cols = cc, rows = rows, rule = '=="NO CUMPLE"', style = rojo)
  conditionalFormatting(wb, hoja, cols = cc, rows = rows, type = "beginsWith", rule = "Falta", style = amar) }
wb <- createWorkbook()
for (h in c("Resumen", "Lo que falta", "Maestra", "Por flota", "Por estado", "Flota-Categoria", "Estado-Flota-Cat", "Todos juntos", "Comparar estados", "Metas", "Revision")) addWorksheet(wb, h)

# --- Metas
writeData(wb, "Metas", metas[, c("FLOTA", "CATEGORIA", "INDICADOR", "META", "MEJOR_ES")])
addStyle(wb, "Metas", cab, 1, 1:5, gridExpand = TRUE); setColWidths(wb, "Metas", 1:5, widths = 14)

# --- Maestra
est <- data.frame(Flota = M$FLOTA, Estado = M$ESTADO, Categoria = M$categoria, Embarcacion = M$buque, Zarpe = M$zarpe,
                  Dias = M$dias, Lances = M$lances, Combustible_L = M$comb, Kg_HOJA_BASE = M$kg_hb)
writeData(wb, "Maestra", est)
writeData(wb, "Maestra", data.frame(KG_MANUAL = M$kg_manual), startCol = 10)
M$ID <- sprintf("F%03d", seq_len(n))
writeData(wb, "Maestra", data.frame(ID = M$ID, Dias_Sirena = M$dias_s, Lances_Sirena = M$lances_s, Comb_Sirena = M$comb_s), startCol = 32)
LF_ <- "'Lo que falta'!"
for (cc in list(c(6, "K", "AG"), c(7, "L", "AH"), c(8, "M", "AI")))
  writeFormula(wb, "Maestra", fr(sprintf('IF(SUMIFS(%s$%s:$%s,%s$A:$A,$AF{r})>0,SUMIFS(%s$%s:$%s,%s$A:$A,$AF{r}),IF(N($%s{r})>0,$%s{r},""))',
    LF_, cc[2], cc[2], LF_, LF_, cc[2], cc[2], LF_, cc[3], cc[3])), startCol = as.integer(cc[1]), startRow = 2)
writeFormula(wb, "Maestra", fr('IF(ISNUMBER(I{r}),I{r},IF(ISNUMBER(J{r}),J{r},""))'), startCol = 11, startRow = 2)
writeFormula(wb, "Maestra", fr('IF(ISNUMBER(I{r}),"HOJA BASE",IF(ISNUMBER(J{r}),"MANUAL","PENDIENTE DE KG"))'), startCol = 12, startRow = 2)
writeData(wb, "Maestra", data.frame(Nota_kg = M$nota, Kg_estimado_capitan_Sirena = ifelse(pos(M$kg_cap), M$kg_cap, NA)), startCol = 13)
hdr <- c("Flota", "Estado", "Categoria", "Embarcacion", "Zarpe", "Dias", "Lances", "Combustible_L", "Kg_HOJA_BASE", "KG_MANUAL",
         "Kg_usado", "Fuente_kg", "Nota_kg", "Kg_estimado_capitan_Sirena")
IND <- list(KG = list(nom = "Volumen de captura (kg)", sentido = "mayor", cols = 15),
            KG_LANCE = list(nom = "Kg por lance", sentido = "mayor", cols = 19),
            KG_DIA = list(nom = "Kg por dia de faena", sentido = "mayor", cols = 23),
            COMB_L_KG = list(nom = "Combustible (L/kg)", sentido = "menor", cols = 27))
real_f <- list(KG = 'IF(N(K{r})>0,K{r},"")', KG_LANCE = 'IF(AND(N(K{r})>0,N(G{r})>0),K{r}/G{r},"")',
               KG_DIA = 'IF(AND(N(K{r})>0,N(F{r})>0),K{r}/F{r},"")', COMB_L_KG = 'IF(AND(N(K{r})>0,N(H{r})>0),H{r}/K{r},"")')
falta_f <- list(KG = '"Falta kg"', KG_LANCE = 'IF(N(K{r})<=0,"Falta kg","Falta lances")',
                KG_DIA = 'IF(N(K{r})<=0,"Falta kg","Falta dias")', COMB_L_KG = 'IF(N(K{r})<=0,"Falta kg","Falta combustible")')
cmp <- c(mayor = ">=", menor = "<=")
for (k in names(IND)) { c0 <- IND[[k]]$cols; L <- function(j) int2col(c0 + j)
  writeFormula(wb, "Maestra", fr(real_f[[k]]), startCol = c0, startRow = 2)
  writeFormula(wb, "Maestra", fr(sprintf('SUMIFS(Metas!$D:$D,Metas!$A:$A,$A{r},Metas!$B:$B,$C{r},Metas!$C:$C,"%s")', k)), startCol = c0 + 1, startRow = 2)
  writeFormula(wb, "Maestra", fr(sprintf('IF(%s{r}="","",(%s{r}-%s{r})/%s{r})', L(0), L(0), L(1), L(1))), startCol = c0 + 2, startRow = 2)
  writeFormula(wb, "Maestra", fr(sprintf('IF(%s{r}="",%s,IF(%s{r}%s%s{r},"CUMPLE","NO CUMPLE"))', L(0), falta_f[[k]], L(0), cmp[IND[[k]]$sentido], L(1))), startCol = c0 + 3, startRow = 2)
  hdr <- c(hdr, paste0(c("Real_", "Meta_", "%Dif_", "Eval_"), k))
  addStyle(wb, "Maestra", pct, rr, c0 + 2, gridExpand = TRUE); addStyle(wb, "Maestra", if (k == "COMB_L_KG") dec2 else dec1, rr, c0:(c0 + 1), gridExpand = TRUE)
  sema(wb, "Maestra", c0 + 3, rr) }
hdr <- c(hdr, "N_indicadores", "ID", "Dias_Sirena", "Lances_Sirena", "Comb_Sirena")
writeFormula(wb, "Maestra", fr('COUNT(O{r},S{r},W{r},AA{r})'), startCol = 31, startRow = 2)
writeData(wb, "Maestra", t(hdr), startRow = 1, colNames = FALSE)
addStyle(wb, "Maestra", cab, 1, 1:35, gridExpand = TRUE)
addStyle(wb, "Maestra", fch, rr, 5, gridExpand = TRUE); addStyle(wb, "Maestra", miles, rr, c(8, 9, 10, 11, 14), gridExpand = TRUE)
addStyle(wb, "Maestra", entrada, rr, 10, gridExpand = TRUE)
conditionalFormatting(wb, "Maestra", cols = 12, rows = rr, rule = '=="PENDIENTE DE KG"', style = amar)
setColWidths(wb, "Maestra", 1:35, widths = c(7, 14, 10, 24, 11, 7, 8, 13, 13, 13, 11, 17, 30, 14, rep(c(11, 9, 9, 13), 4), 9, 7, 9, 9, 11))
setRowHeights(wb, "Maestra", 1, 32); freezePane(wb, "Maestra", firstActiveRow = 2, firstActiveCol = 5)
addFilter(wb, "Maestra", 1, 1:35)

# --- Tablas agregadas (todas con formulas sobre Maestra)
RG <- function(c) sprintf("Maestra!$%s$2:$%s$%d", c, c, last)
kf <- function(cell) sprintf('IF(%s="Todas","*",%s)', cell, cell)
ncols_ind <- 7
tabla <- function(hoja, titulo, nota, keys) {
  nr <- nrow(keys); r0 <- 6; rows <- r0:(r0 + nr - 1)
  writeData(wb, hoja, titulo, startRow = 1, startCol = 1); addStyle(wb, hoja, createStyle(textDecoration = "bold", fontSize = 14), 1, 1)
  writeData(wb, hoja, nota, startRow = 2, startCol = 1)
  writeData(wb, hoja, t(c("Flota", "Estado", "Categoria")), startRow = 5, startCol = 1, colNames = FALSE)
  writeData(wb, hoja, keys, startRow = r0, startCol = 1, colNames = FALSE)
  cr <- function(r) sprintf("%s,%s,%s,%s,%s,%s", RG("A"), kf(paste0("$A", r)), RG("B"), kf(paste0("$B", r)), RG("C"), kf(paste0("$C", r)))
  for (j in seq_along(IND)) { k <- names(IND)[j]; c0 <- 4 + (j - 1) * ncols_ind; cE <- RG(int2col(IND[[k]]$cols + 3)); cR <- RG(int2col(IND[[k]]$cols))
    mergeCells(wb, hoja, cols = c0:(c0 + ncols_ind - 1), rows = 4); writeData(wb, hoja, IND[[k]]$nom, startRow = 4, startCol = c0)
    writeData(wb, hoja, t(c("Faenas evaluadas", "Cumplen", "% que cumple", "Promedio real", "Establecido (meta)", "% Dif", "Evaluacion del grupo")), startRow = 5, startCol = c0, colNames = FALSE)
    for (i in seq_len(nr)) { r <- rows[i]; crit <- cr(r)
      fx <- sprintf('COUNTIFS(%s,%s,"CUMPLE")+COUNTIFS(%s,%s,"NO CUMPLE")', crit, cE, crit, cE)
      writeFormula(wb, hoja, fx, startCol = c0, startRow = r)
      writeFormula(wb, hoja, sprintf('COUNTIFS(%s,%s,"CUMPLE")', crit, cE), startCol = c0 + 1, startRow = r)
      writeFormula(wb, hoja, sprintf('IF(%s%d=0,"",%s%d/%s%d)', int2col(c0), r, int2col(c0 + 1), r, int2col(c0), r), startCol = c0 + 2, startRow = r)
      writeFormula(wb, hoja, sprintf('IFERROR(AVERAGEIFS(%s,%s),"")', cR, crit), startCol = c0 + 3, startRow = r)
      if (keys$Flota[i] != "Todas" && keys$Categoria[i] != "Todas") {
        writeFormula(wb, hoja, sprintf('SUMIFS(Metas!$D:$D,Metas!$A:$A,$A%d,Metas!$B:$B,$C%d,Metas!$C:$C,"%s")', r, r, k), startCol = c0 + 4, startRow = r)
        p <- paste0(int2col(c0 + 3), r); m <- paste0(int2col(c0 + 4), r)
        writeFormula(wb, hoja, sprintf('IF(OR(%s="",%s=0),"",(%s-%s)/%s)', p, m, p, m, m), startCol = c0 + 5, startRow = r)
        writeFormula(wb, hoja, sprintf('IF(%s="","",IF(%s%s%s,"CUMPLE","NO CUMPLE"))', p, p, cmp[IND[[k]]$sentido], m), startCol = c0 + 6, startRow = r) } }
    addStyle(wb, hoja, pct, rows, c0 + 2, gridExpand = TRUE); addStyle(wb, hoja, pct, rows, c0 + 5, gridExpand = TRUE)
    addStyle(wb, hoja, if (k == "COMB_L_KG") dec2 else dec1, rows, c(c0 + 3, c0 + 4), gridExpand = TRUE)
    sema(wb, hoja, c0 + 6, rows) }
  tot <- 3 + ncols_ind * 4
  addStyle(wb, hoja, cab, 4:5, 1:tot, gridExpand = TRUE); setRowHeights(wb, hoja, 5, 32)
  setColWidths(wb, hoja, 1:tot, widths = c(8, 15, 11, rep(c(10, 8, 9, 11, 11, 8, 14), 4)))
  freezePane(wb, hoja, firstActiveRow = 6, firstActiveCol = 4) }
mk <- function(...) data.frame(Flota = ..1, Estado = ..2, Categoria = ..3)
estados <- sort(unique(M$ESTADO)); cats <- sort(unique(M$categoria))
nota_c <- "Todo se recalcula solo al escribir kg en la columna KG_MANUAL de la hoja Maestra. La meta solo se muestra cuando flota y categoria estan definidas; en los demas niveles se muestra el % de faenas que cumple cada indicador."
tabla("Por flota", "Resultado por flota", nota_c, mk(c(FLOTAS, "Todas"), "Todas", "Todas"))
tabla("Por estado", "Resultado por estado", nota_c, mk("Todas", c(estados, "Todas"), "Todas"))
fc <- expand.grid(Categoria = cats, Flota = FLOTAS, stringsAsFactors = FALSE)[, c("Flota", "Categoria")]
tabla("Flota-Categoria", "Resultado por flota y categoria", nota_c, mk(fc$Flota, "Todas", fc$Categoria))
efc <- unique(M[, c("FLOTA", "ESTADO", "categoria")]); efc <- efc[order(efc$FLOTA, efc$categoria, efc$ESTADO), ]
tabla("Estado-Flota-Cat", "Resultado por estado, flota y categoria", nota_c, mk(efc$FLOTA, efc$ESTADO, efc$categoria))
tabla("Todos juntos", "Todas las flotas y estados juntos", paste(nota_c, "Las metas de las flotas pueden diferir, por eso aqui solo se compara el % que cumple."), mk("Todas", "Todas", c("Todas", cats)))

# --- Comparar estados (por flota y categoria)
hoja <- "Comparar estados"
writeData(wb, hoja, "Comparacion entre estados por categoria y flota", startRow = 1, startCol = 1)
addStyle(wb, hoja, createStyle(textDecoration = "bold", fontSize = 14), 1, 1)
writeData(wb, hoja, "Promedio real de cada estado contra la meta (verde cumple, rojo no cumple). A la derecha, % de faenas que cumple en cada estado. Celda vacia = ese estado no tiene faenas evaluables en esa categoria.", startRow = 2, startCol = 1)
ne <- length(estados); h2 <- c("Flota", "Categoria", "Indicador", "Meta", estados, paste0("% cumple ", estados), "Mejor estado (promedio)")
writeData(wb, hoja, t(h2), startRow = 4, colNames = FALSE); addStyle(wb, hoja, cab, 4, 1:length(h2), gridExpand = TRUE); setRowHeights(wb, hoja, 4, 32)
r <- 5
for (fl in FLOTAS) for (cg in cats) if (any(M$FLOTA == fl & M$categoria == cg)) for (k in names(IND)) {
  cR <- RG(int2col(IND[[k]]$cols)); cE <- RG(int2col(IND[[k]]$cols + 3))
  writeData(wb, hoja, data.frame(fl, cg, IND[[k]]$nom), startRow = r, startCol = 1, colNames = FALSE)
  writeFormula(wb, hoja, sprintf('SUMIFS(Metas!$D:$D,Metas!$A:$A,$A%d,Metas!$B:$B,$B%d,Metas!$C:$C,"%s")', r, r, k), startCol = 4, startRow = r)
  for (e in seq_len(ne)) { ec <- 4 + e; ref <- sprintf('%s,$A%d,%s,%s$4,%s,$B%d', RG("A"), r, RG("B"), int2col(ec), RG("C"), r)
    writeFormula(wb, hoja, sprintf('IFERROR(AVERAGEIFS(%s,%s),"")', cR, ref), startCol = ec, startRow = r)
    cc <- 4 + ne + e
    writeFormula(wb, hoja, sprintf('IF(COUNTIFS(%s,"CUMPLE")+COUNTIFS(%s,"NO CUMPLE")=0,"",COUNTIFS(%s,"CUMPLE")/(COUNTIFS(%s,"CUMPLE")+COUNTIFS(%s,"NO CUMPLE")))', paste(ref, cE, sep = ","), paste(ref, cE, sep = ","), paste(ref, cE, sep = ","), paste(ref, cE, sep = ","), paste(ref, cE, sep = ",")), startCol = cc, startRow = r) }
  rng <- sprintf("%s%d:%s%d", int2col(5), r, int2col(4 + ne), r); ag <- if (IND[[k]]$sentido == "mayor") "MAX" else "MIN"
  writeFormula(wb, hoja, sprintf('IF(COUNT(%s)=0,"",INDEX($%s$4:$%s$4,MATCH(%s(%s),%s,0)))', rng, int2col(5), int2col(4 + ne), ag, rng, rng), startCol = 5 + 2 * ne, startRow = r)
  op <- cmp[IND[[k]]$sentido]; bad <- if (op == ">=") "<" else ">"
  conditionalFormatting(wb, hoja, cols = 5:(4 + ne), rows = r, rule = sprintf('AND(ISNUMBER(E%d),E%d%s$D%d)', r, r, op, r), style = verde)
  conditionalFormatting(wb, hoja, cols = 5:(4 + ne), rows = r, rule = sprintf('AND(ISNUMBER(E%d),E%d%s$D%d)', r, r, bad, r), style = rojo)
  addStyle(wb, hoja, if (k == "COMB_L_KG") dec2 else dec1, r, 4:(4 + ne), gridExpand = TRUE); addStyle(wb, hoja, pct, r, (5 + ne):(4 + 2 * ne), gridExpand = TRUE)
  r <- r + 1 }
setColWidths(wb, hoja, 1:(5 + 2 * ne), widths = c(7, 10, 24, 10, rep(13, 2 * ne), 20)); freezePane(wb, hoja, firstActiveRow = 5, firstActiveCol = 4)

# --- Lo que falta
hoja <- "Lo que falta"
kg_ok <- pos(M$kg_hb) | pos(M$kg_manual); kgu <- ifelse(pos(M$kg_hb), M$kg_hb, M$kg_manual)
sospe <- kg_ok & pos(M$comb) & M$comb / kgu < MIN_L_KG
idx <- which(!kg_ok | !pos(M$dias_s) | !pos(M$lances_s) | !pos(M$comb_s) | sospe)
LF <- M[idx, ]; LF$sospe <- sospe[idx]; LF <- LF[order(LF$FLOTA, LF$ESTADO, LF$buque, LF$zarpe), ]; nl <- nrow(LF); r0 <- 5; rl <- r0:(r0 + max(nl, 1) - 1)
writeData(wb, hoja, "LO QUE FALTA: faenas con datos por completar", startRow = 1)
addStyle(wb, hoja, createStyle(textDecoration = "bold", fontSize = 14), 1, 1)
writeData(wb, hoja, c("Kg descargados: colocalos en la HOJA BASE de Google Sheets y vuelve a correr el script (correr.bat).",
  "Dias, lances o combustible: escribelos aqui en las columnas amarillas COMPLETAR. Todo el libro se recalcula al instante y se conserva en la proxima corrida. La columna Que_falta se pone en verde (COMPLETO) cuando ya no falta nada."), startRow = 2, colNames = FALSE)
h_lf <- c("ID", "Flota", "Estado", "Cat", "Embarcacion", "Zarpe", "Kg_descargados", "Dias_Sirena", "Lances_Sirena", "Comb_Sirena",
          "COMPLETAR_Dias", "COMPLETAR_Lances", "COMPLETAR_Comb_L", "Que_falta", "Observacion")
writeData(wb, hoja, t(h_lf), startRow = 4, colNames = FALSE)
if (nl) {
  sv <- function(x) ifelse(pos(x), x, NA)
  writeData(wb, hoja, data.frame(LF$ID, LF$FLOTA, LF$ESTADO, LF$categoria, LF$buque, LF$zarpe), startRow = r0, colNames = FALSE)
  writeData(wb, hoja, data.frame(sv(LF$dias_s), sv(LF$lances_s), sv(LF$comb_s), LF$dias_m, LF$lances_m, LF$comb_m), startRow = r0, startCol = 8, colNames = FALSE)
  writeData(wb, hoja, data.frame(LF$obs), startRow = r0, startCol = 15, colNames = FALSE)
  writeFormula(wb, hoja, sprintf('IFERROR(INDEX(Maestra!$K:$K,MATCH($A%d,Maestra!$AF:$AF,0)),"")', rl), startCol = 7, startRow = r0)
  cu <- function(r) sprintf('IF(N(M%d)>0,M%d,N(J%d))', r, r, r)
  qf <- sprintf(paste0('TRIM(IF(N(G%1$d)=0,"kg (HOJA BASE) ","")&IF(AND(N(H%1$d)=0,N(K%1$d)=0),"dias ","")&IF(AND(N(I%1$d)=0,N(L%1$d)=0),"lances ","")',
          '&IF(AND(N(J%1$d)=0,N(M%1$d)=0),"combustible ","")&IF(AND(N(G%1$d)>0,%2$s>0),IF(%2$s/N(G%1$d)<', MIN_L_KG, ',"revisar combustible (<', MIN_L_KG, ' L/kg)",""),""))'), rl, cu(rl))
  writeFormula(wb, hoja, sprintf('IF(%s="","COMPLETO",%s)', qf, qf), startCol = 14, startRow = r0)
  for (j in 1:3) { falta_j <- which(!pos(list(LF$dias_s, LF$lances_s, LF$comb_s)[[j]]) | (j == 3 & LF$sospe))
    if (length(falta_j)) addStyle(wb, hoja, entrada, rl[falta_j], 10 + j, gridExpand = TRUE) }
  addStyle(wb, hoja, entrada, rl, 15, gridExpand = TRUE)
  addStyle(wb, hoja, fch, rl, 6, gridExpand = TRUE); addStyle(wb, hoja, miles, rl, c(7, 10, 13), gridExpand = TRUE, stack = TRUE)
  conditionalFormatting(wb, hoja, cols = 14, rows = rl, rule = '=="COMPLETO"', style = verde)
  conditionalFormatting(wb, hoja, cols = 14, rows = rl, rule = sprintf('AND(N%d<>"",N%d<>"COMPLETO")', r0, r0), style = amar)
}
addStyle(wb, hoja, cab, 4, 1:15, gridExpand = TRUE); setRowHeights(wb, hoja, 4, 32)
setColWidths(wb, hoja, 1:15, widths = c(6, 6, 12, 5, 24, 11, 12, 9, 9, 11, 12, 12, 13, 36, 30)); freezePane(wb, hoja, firstActiveRow = 5, firstActiveCol = 6)
addFilter(wb, hoja, 4, 1:15)
rs <- r0 + max(nl, 1) + 2
writeData(wb, hoja, "DESCARGAS DE LA HOJA BASE QUE NO APARECEN EN SIRENA (pedir que carguen la faena en Sirena)", startRow = rs)
addStyle(wb, hoja, createStyle(textDecoration = "bold", fontSize = 12), rs, 1)
if (nrow(hb_sin_faena)) {
  hs <- hb_sin_faena[order(hb_sin_faena$b, hb_sin_faena$zarpe_hb), ]
  hs$Flota <- cata$FLOTA[match(hs$b, cata$b)]
  writeData(wb, hoja, data.frame(Flota = hs$Flota, Embarcacion = hs$b, Zarpe_HOJA_BASE = hs$zarpe_hb, Kg = hs$kg), startRow = rs + 1, startCol = 2)
  addStyle(wb, hoja, cab, rs + 1, 2:5, gridExpand = TRUE); addStyle(wb, hoja, fch, (rs + 2):(rs + 1 + nrow(hs)), 4, gridExpand = TRUE)
  addStyle(wb, hoja, miles, (rs + 2):(rs + 1 + nrow(hs)), 5, gridExpand = TRUE) } else writeData(wb, hoja, "Ninguna.", startRow = rs + 1)

# --- Revision
rev_x <- if (length(revision)) do.call(rbind, revision) else data.frame(Embarcacion = character(), Zarpe = as.Date(character()), Motivo = character())
if (nrow(hb_sin_faena)) rev_x <- rbind(rev_x, data.frame(Embarcacion = hb_sin_faena$b, Zarpe = hb_sin_faena$zarpe_hb,
  Motivo = "Descarga en HOJA BASE sin faena equivalente en Sirena (pedir que la carguen)"))
rev_x <- rev_x[order(rev_x$Motivo, rev_x$Embarcacion), ]
writeData(wb, "Revision", rev_x); addStyle(wb, "Revision", cab, 1, 1:3, gridExpand = TRUE)
if (nrow(rev_x)) addStyle(wb, "Revision", fch, 2:(nrow(rev_x) + 1), 2, gridExpand = TRUE); setColWidths(wb, "Revision", 1:3, widths = c(28, 12, 78))

# --- Resumen
writeData(wb, "Resumen", "Auditoria de flotas LL (PA) y PO (polivalentes)", startRow = 1); addStyle(wb, "Resumen", createStyle(textDecoration = "bold", fontSize = 14), 1, 1)
writeData(wb, "Resumen", data.frame(Concepto = c("Anio auditado", "Filas del Excel de Sirena", "Faenas en la hoja Maestra", "  con kg (HOJA BASE o manual)", "  PENDIENTES de kg (ver hoja Lo que falta)",
  "  Faenas LL", "  Faenas PO", "Descargas de HOJA BASE sin faena en Sirena (ver Revision)", "Fecha de corrida"),
  Valor = NA), startRow = 3)
writeData(wb, "Resumen", c(ANIO, n_sirena_filas), startRow = 4, startCol = 2, colNames = FALSE)
fz <- c(sprintf('COUNTA(Maestra!$D$2:$D$%d)', last), sprintf('COUNT(Maestra!$K$2:$K$%d)', last), sprintf('COUNTA(Maestra!$D$2:$D$%d)-COUNT(Maestra!$K$2:$K$%d)', last, last),
        sprintf('COUNTIF(Maestra!$A$2:$A$%d,"LL")', last), sprintf('COUNTIF(Maestra!$A$2:$A$%d,"PO")', last))
for (i in seq_along(fz)) writeFormula(wb, "Resumen", fz[i], startCol = 2, startRow = 5 + i)
writeData(wb, "Resumen", nrow(hb_sin_faena), startRow = 11, startCol = 2, colNames = FALSE); writeData(wb, "Resumen", format(Sys.time(), "%d/%m/%Y %H:%M"), startRow = 12, startCol = 2, colNames = FALSE)
writeData(wb, "Resumen", data.frame(c("Faenas con datos por completar (hoja Lo que falta)", "Archivo de Sirena usado (fecha)", "HOJA BASE (kg)"), NA), startRow = 13, colNames = FALSE)
if (nl) writeFormula(wb, "Resumen", sprintf("COUNTIF('Lo que falta'!$N$%d:$N$%d,\"<>COMPLETO\")", r0, r0 + nl - 1), startCol = 2, startRow = 13) else writeData(wb, "Resumen", 0, startCol = 2, startRow = 13)
writeData(wb, "Resumen", c(fuente_sirena, fuente_hb), startCol = 2, startRow = 14, colNames = FALSE)
if (!g_hb) addStyle(wb, "Resumen", createStyle(fontColour = "#C00000", textDecoration = "bold", wrapText = TRUE), 15, 2)
writeData(wb, "Resumen", c("COMO USARLO:", "1) Hoja Lo que falta: ahi esta todo lo que falta. Kg -> HOJA BASE de Google Sheets y volver a correr. Dias/lances/combustible -> columnas amarillas COMPLETAR.",
  "2) Todas las demas hojas (por flota, estado, categoria, comparaciones) se recalculan solas.", "3) La proxima corrida conserva lo que escribiste en COMPLETAR (y en KG_MANUAL de la Maestra, que queda como respaldo).",
  "4) No hay veredicto general: cada indicador dice CUMPLE / NO CUMPLE y decide quien corresponde."), startRow = 18, colNames = FALSE)
addStyle(wb, "Resumen", cab, 3, 1:2, gridExpand = TRUE); setColWidths(wb, "Resumen", 1:2, widths = c(62, 22))

out <- file.path(S, paste0("Auditoria_LL_PO_", ANIO, "_", format(Sys.Date(), "%Y%m%d"), ".xlsx"))
saveWorkbook(wb, out, overwrite = TRUE)
cat("Listo:", out, "\n"); print(table(M$FLOTA, M$categoria)); cat("Estados:", paste(estados, collapse = ", "), "\n")

# ---------------- EXCEL APARTE: datos faltantes de Sirena (sin contar kg) ----------------
fz <- M |> mutate(f_dias = !pos(dias), f_lances = !pos(lances), f_comb = !pos(comb)) |> filter(f_dias | f_lances | f_comb)
if (nrow(fz)) {
  fz <- fz[order(fz$FLOTA, fz$buque, fz$zarpe), ]
  que <- apply(fz[, c("f_dias", "f_lances", "f_comb")], 1, function(v) paste(c("Dias de faena", "N de lances", "Combustible consumido")[v], collapse = ", "))
  bloq <- apply(fz[, c("f_dias", "f_lances", "f_comb")], 1, function(v) paste(c("Kg por dia", "Kg por lance", "Combustible L/kg")[v], collapse = ", "))
  sino <- function(v) ifelse(v, "FALTA", "ok")
  det <- data.frame(Flota = fz$FLOTA, Estado = fz$ESTADO, Categoria = fz$categoria, Embarcacion = fz$buque, Zarpe = fz$zarpe,
    Dias_de_faena = sino(fz$f_dias), N_lances = sino(fz$f_lances), Combustible_L = sino(fz$f_comb),
    Que_falta = que, Indicadores_que_no_se_pueden_calcular = bloq,
    Valor_en_Sirena_dias = ifelse(pos(fz$dias), fz$dias, NA), Valor_en_Sirena_lances = ifelse(pos(fz$lances), fz$lances, NA),
    Valor_en_Sirena_combustible = ifelse(pos(fz$comb), fz$comb, NA), check.names = FALSE)
  porb <- det |> group_by(Flota, Estado, Embarcacion) |>
    summarise(Faenas_con_faltantes = n(), Falta_dias = sum(Dias_de_faena == "FALTA"), Falta_lances = sum(N_lances == "FALTA"),
              Falta_combustible = sum(Combustible_L == "FALTA"),
              Zarpes = paste(format(Zarpe, "%d/%m/%Y"), collapse = "; "), .groups = "drop") |> arrange(Flota, desc(Faenas_con_faltantes), Embarcacion)
  w2 <- createWorkbook(); addWorksheet(w2, "Por buque"); addWorksheet(w2, "Detalle por faena")
  writeData(w2, "Por buque", paste0("Buques con datos faltantes en Sirena (no incluye kg) - ", ANIO, " - corrida ", format(Sys.time(), "%d/%m/%Y")), startRow = 1)
  addStyle(w2, "Por buque", createStyle(textDecoration = "bold", fontSize = 13), 1, 1)
  writeData(w2, "Por buque", paste0(nrow(porb), " buques y ", nrow(det), " faenas. Sin estos datos no se pueden calcular los indicadores indicados en la hoja Detalle."), startRow = 2)
  writeData(w2, "Por buque", as.data.frame(porb), startRow = 4); addStyle(w2, "Por buque", cab, 4, 1:ncol(porb), gridExpand = TRUE)
  for (cc in 5:7) conditionalFormatting(w2, "Por buque", cols = cc, rows = 5:(4 + nrow(porb)), rule = ">0", style = rojo)
  setColWidths(w2, "Por buque", 1:ncol(porb), widths = c(7, 13, 24, 11, 10, 11, 13, 45)); freezePane(w2, "Por buque", firstActiveRow = 5)
  writeData(w2, "Detalle por faena", det); addStyle(w2, "Detalle por faena", cab, 1, 1:ncol(det), gridExpand = TRUE)
  addStyle(w2, "Detalle por faena", fch, 2:(nrow(det) + 1), 5, gridExpand = TRUE)
  for (cc in 6:8) { conditionalFormatting(w2, "Detalle por faena", cols = cc, rows = 2:(nrow(det) + 1), rule = '=="FALTA"', style = rojo)
    conditionalFormatting(w2, "Detalle por faena", cols = cc, rows = 2:(nrow(det) + 1), rule = '=="ok"', style = verde) }
  setColWidths(w2, "Detalle por faena", 1:ncol(det), widths = c(7, 13, 9, 24, 11, 11, 10, 13, 40, 40, 12, 12, 14))
  setRowHeights(w2, "Detalle por faena", 1, 32); freezePane(w2, "Detalle por faena", firstActiveRow = 2, firstActiveCol = 5); addFilter(w2, "Detalle por faena", 1, 1:ncol(det))
  # faenas que estan en la HOJA BASE pero no en Sirena (les falta TODO en Sirena)
  addWorksheet(w2, "No cargadas en Sirena")
  writeData(w2, "No cargadas en Sirena", "Descargas registradas en la HOJA BASE sin faena en Sirena: les faltan dias, lances y combustible (hay que pedir que las carguen)", startRow = 1)
  addStyle(w2, "No cargadas en Sirena", createStyle(textDecoration = "bold"), 1, 1)
  if (nrow(hb_sin_faena)) { hs <- hb_sin_faena[order(hb_sin_faena$b, hb_sin_faena$zarpe_hb), ]
    hs <- data.frame(Flota = cata$FLOTA[match(hs$b, cata$b)], Estado = cata$ESTADO[match(hs$b, cata$b)], Embarcacion = hs$b, Zarpe_HOJA_BASE = hs$zarpe_hb, Kg_descargados = hs$kg)
    hs <- hs[order(hs$Flota, hs$Embarcacion, hs$Zarpe_HOJA_BASE), ]
    writeData(w2, "No cargadas en Sirena", hs, startRow = 3); addStyle(w2, "No cargadas en Sirena", cab, 3, 1:5, gridExpand = TRUE)
    addStyle(w2, "No cargadas en Sirena", fch, 4:(3 + nrow(hs)), 4, gridExpand = TRUE); addStyle(w2, "No cargadas en Sirena", miles, 4:(3 + nrow(hs)), 5, gridExpand = TRUE) }
  setColWidths(w2, "No cargadas en Sirena", 1:5, widths = c(7, 13, 24, 15, 14))
  # otros casos
  otros <- rbind(
    if (!is.null(sir_sin_fecha)) data.frame(Embarcacion = sir_sin_fecha$Embarcacion, Zarpe = as.Date(NA), Caso = "Fila de Sirena con datos pero SIN fecha de salida (no se puede asignar a una faena)", Detalle = sir_sin_fecha$Detalle),
    if (length(varias)) do.call(rbind, varias),
    if (length(sir_sin_llegada)) data.frame(Embarcacion = sir$buque[sir_sin_llegada], Zarpe = sir$zarpe[sir_sin_llegada], Caso = "Sin fecha de llegada (posiblemente aun en faena)", Detalle = ""),
    if (length(revision)) { rv <- do.call(rbind, revision); rv <- rv[grepl("^Buque no esta en el catalogo|^Sin categoria|^Categoria sin meta", rv$Motivo), ]
      if (nrow(rv)) data.frame(Embarcacion = rv$Embarcacion, Zarpe = rv$Zarpe, Caso = rv$Motivo, Detalle = "No entra a la auditoria") })
  addWorksheet(w2, "Otros casos")
  if (!is.null(otros) && nrow(otros)) { otros <- otros[!(is.na(otros$Zarpe) == FALSE & format(otros$Zarpe, "%Y") != as.character(ANIO)), ]
    writeData(w2, "Otros casos", otros); addStyle(w2, "Otros casos", cab, 1, 1:4, gridExpand = TRUE); addStyle(w2, "Otros casos", fch, 2:(nrow(otros) + 1), 2, gridExpand = TRUE)
  } else writeData(w2, "Otros casos", "Ninguno.")
  setColWidths(w2, "Otros casos", 1:4, widths = c(22, 11, 70, 60))
  saveWorkbook(w2, file.path(S, paste0("Faltantes_Sirena_", ANIO, "_", format(Sys.Date(), "%Y%m%d"), ".xlsx")), overwrite = TRUE)
  cat("Faltantes de Sirena:", nrow(porb), "buques,", nrow(det), "faenas\n") }

# ---------------- Word / HTML / graficos para el decisor ----------------
tryCatch(source(file.path(DIR, "reportes.R"), local = FALSE), error = function(e) cat("AVISO: el Excel se genero, pero fallaron los reportes:", conditionMessage(e), "\n"))
if (!g_hb) cat("\nRECUERDA: esta corrida NO tiene los kg actualizados de Google Sheets (ver aviso arriba).\n")
