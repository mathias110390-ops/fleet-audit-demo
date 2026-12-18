# =====================================================================
# CONSUMO DE COMBUSTIBLE POR MILLA NAUTICA NAVEGADA  (flotas LL y PO)
# Fuente: SIRENA.xlsx (misma carpeta que auditoria_PA.R)
#   litros por milla = Total combustible (L) de la campana / Distancia total recorrida (millas)
# Resultados por flota, por flota y estado, y por flota, estado y categoria.
# Ejecutar en RStudio con Source, o:  Rscript combustible_por_milla.R
# Usa las copias locales de entrada/ (catalogo, categorias, alias) que deja auditoria_PA.R
# =====================================================================
PAQ <- c("readxl", "dplyr", "openxlsx")
falta <- PAQ[!vapply(PAQ, requireNamespace, logical(1), quietly = TRUE)]
if (length(falta)) install.packages(falta, repos = "https://cloud.r-project.org")
suppressPackageStartupMessages({library(readxl); library(dplyr); library(openxlsx)})
invisible(suppressWarnings(try(Sys.setlocale("LC_CTYPE", "C.UTF-8"), silent = TRUE)))

# ---------------- CONFIGURACION -------------------------------------
ANIO           <- 2026
FLOTAS         <- c("LL", "PO")
ARCHIVO_SIRENA <- "SIRENA.xlsx"
SEPARAR_GUIRIA <- TRUE   # TRUE: polivalentes de Guiria aparte de Sucre; FALSE: Guiria se suma a Sucre
MIN_L_MILLA    <- 1      # menos de 1 litro por milla = error de carga, no se usa
MAX_L_MILLA    <- 80     # mas de 80 litros por milla = se usa, pero se marca para revisar

args <- commandArgs(trailingOnly = FALSE); f <- sub("--file=", "", args[grep("--file=", args)])
DIR <- if (length(f)) dirname(normalizePath(f)) else if (requireNamespace("rstudioapi", quietly = TRUE) && rstudioapi::isAvailable())
  dirname(rstudioapi::getSourceEditorContext()$path) else getwd()
E <- file.path(DIR, "entrada"); S <- file.path(DIR, "salida"); dir.create(S, showWarnings = FALSE)

norm <- function(x) {
  x <- toupper(chartr("áéíóúüñÁÉÍÓÚÜÑ", "aeiouunAEIOUUN", enc2utf8(as.character(x))))
  x <- gsub("\\(.*?\\)", "", x); x <- gsub("[^A-Z0-9 ]", " ", x); trimws(gsub("\\s+", " ", x)) }
fecha <- function(x) {
  if (inherits(x, "POSIXt") || inherits(x, "Date")) return(as.Date(x))
  x <- as.character(x); d <- as.Date(x, format = "%d/%m/%Y")
  d2 <- suppressWarnings(as.Date(as.numeric(x), origin = "1899-12-30")); as.Date(ifelse(is.na(d), d2, d), origin = "1970-01-01") }
buscar_col <- function(nombres, patron) { i <- grep(patron, norm(nombres))
  if (length(i) != 1) stop("Sirena: no encuentro (o hay varias) columna(s) para '", patron, "'"); nombres[i] }
leer <- function(nm) read.csv(file.path(E, nm), fileEncoding = "UTF-8-BOM", colClasses = "character")
num <- function(x) suppressWarnings(as.numeric(x))

# ---------------- LECTURA ---------------------------------------------
ARCH <- file.path(DIR, ARCHIVO_SIRENA)
if (!file.exists(ARCH)) stop("No encuentro ", ARCHIVO_SIRENA, " en ", DIR)
fuente <- format(file.mtime(ARCH), "%d/%m/%Y %H:%M"); cat("Sirena:", ARCHIVO_SIRENA, "del", fuente, "\n")
raw <- read_excel(ARCH); cn <- names(raw)
col <- list(buque = buscar_col(cn, "^EMBARCACION$"), zarpe = buscar_col(cn, "FECHA DE SALIDA"), llegada = buscar_col(cn, "FECHA DE LLEGADA"),
            millas = buscar_col(cn, "^DISTANCIA TOTAL RECORRIDA"), comb = buscar_col(cn, "TOTAL COMBUSTIBLE .*CAMPANA"),
            dias = buscar_col(cn, "^DIAS DE FAENA$"), cat = buscar_col(cn, "CATEGORIA"))
alias <- leer("alias_buques.csv"); alias$a <- norm(alias$NOMBRE_SIRENA); alias$o <- norm(alias$NOMBRE_OFICIAL)
d <- tibble(Embarcacion = raw[[col$buque]], Zarpe = fecha(raw[[col$zarpe]]), Llegada = fecha(raw[[col$llegada]]),
            Dias = num(raw[[col$dias]]), Millas = num(raw[[col$millas]]), Litros = num(raw[[col$comb]]),
            cat_sirena = as.character(raw[[col$cat]])) |>
  mutate(b = norm(Embarcacion), b = ifelse(b %in% alias$a, alias$o[match(b, alias$a)], b)) |>
  filter(!is.na(Zarpe), format(Zarpe, "%Y") == as.character(ANIO))

cata <- leer("catalogo_buques.csv") |> mutate(b = norm(EMBARCACION))
if (file.exists(file.path(E, "catalogo_google.csv"))) {
  cg <- leer("catalogo_google.csv"); names(cg) <- norm(names(cg))
  cg <- data.frame(EMBARCACION = cg$EMBARCACION, FLOTA = cg$`TIPO DE FLOTA`, ESTADO = cg$ESTADO) |> filter(!is.na(EMBARCACION), EMBARCACION != "") |> mutate(b = norm(EMBARCACION))
  cata <- rbind(cg, cata[!cata$b %in% cg$b, names(cg)]) }
cata <- cata[!duplicated(cata$b), c("b", "FLOTA", "ESTADO")]
cat_resp <- leer("categorias_buques.csv") |> mutate(b = norm(EMBARCACION)); cat_resp <- cat_resp[!duplicated(cat_resp$b), c("b", "CATEGORIA")]
cat_forz <- leer("categoria_forzada.csv") |> transmute(b = norm(EMBARCACION), b = ifelse(b %in% alias$a, alias$o[match(b, alias$a)], b), cat_f = CATEGORIA)
cat_forz$b <- as.character(cat_forz$b); cat_forz$cat_f <- as.character(cat_forz$cat_f)   # por si la lista esta vacia

d <- d |> left_join(cata, by = "b") |> filter(FLOTA %in% FLOTAS) |>
  left_join(cat_forz, by = "b") |> left_join(cat_resp, by = "b") |>
  mutate(cat_s = ifelse(grepl("^Categor", cat_sirena), sub("^Categor[^ ]* ", "", cat_sirena), NA),
         Categoria = coalesce(cat_f, cat_s, CATEGORIA),
         ESTADO = ifelse(is.na(ESTADO) | ESTADO == "", "SIN ESTADO", ESTADO),
         Estado = case_when(ESTADO == "SUCRE-GUIRIA" & SEPARAR_GUIRIA & FLOTA == "PO" ~ "GUIRIA",
                            ESTADO == "SUCRE-GUIRIA" ~ "SUCRE", TRUE ~ ESTADO),
         Flota = FLOTA,
         L_milla = ifelse(Millas > 0 & Litros > 0, Litros / Millas, NA),
         Uso = case_when(is.na(Millas) | Millas <= 0 ~ "No: sin millas",
                         is.na(Litros) | Litros <= 0 ~ "No: sin combustible",
                         L_milla < MIN_L_MILLA ~ paste0("No: menos de ", MIN_L_MILLA, " L/milla (error de carga)"),
                         L_milla > MAX_L_MILLA ~ paste0("Si, revisar: mas de ", MAX_L_MILLA, " L/milla"),
                         TRUE ~ "Si"),
         usa = startsWith(Uso, "Si")) |>
  arrange(Flota, Estado, Categoria, Embarcacion, Zarpe)

# ---------------- RESUMENES -------------------------------------------
resumen <- function(x, ...) x |> filter(usa) |> group_by(...) |>
  summarise(Buques = n_distinct(b), Faenas = n(), Millas_total = sum(Millas), Litros_total = sum(Litros),
            `L/milla ponderado` = sum(Litros) / sum(Millas), `L/milla promedio` = mean(L_milla),
            `L/milla mediana` = median(L_milla), `L/milla minimo` = min(L_milla), `L/milla maximo` = max(L_milla),
            `Millas por faena (mediana)` = median(Millas), .groups = "drop")
r1 <- resumen(d, Flota)
r2 <- resumen(d, Flota, Estado)
r3 <- resumen(d, Flota, Estado, Categoria)
r4 <- resumen(d, Flota, Categoria)

cat("\nLitros por milla nautica (ponderado = total litros / total millas)\n")
print(as.data.frame(r1[, c("Flota", "Faenas", "L/milla ponderado", "L/milla mediana")]), digits = 3)
print(as.data.frame(r2[, c("Flota", "Estado", "Faenas", "L/milla ponderado", "L/milla mediana")]), digits = 3)

# ---------------- EXCEL -----------------------------------------------
wb <- createWorkbook()
hst <- createStyle(textDecoration = "bold", fgFill = "#1F3864", fontColour = "#FFFFFF", halign = "center", valign = "center", wrapText = TRUE, border = "TopBottomLeftRight")
f0 <- createStyle(numFmt = "#,##0"); f1 <- createStyle(numFmt = "0.0")
hoja <- function(nm, titulo, x) {
  addWorksheet(wb, nm)
  writeData(wb, nm, titulo, startRow = 1); addStyle(wb, nm, createStyle(textDecoration = "bold", fontSize = 13), 1, 1)
  writeData(wb, nm, paste("Sirena del", fuente, "| Ponderado = total litros / total millas. Promedio = media de las faenas."), startRow = 2)
  writeData(wb, nm, x, startRow = 4, headerStyle = hst, borders = "all")
  for (j in seq_along(x)) {
    if (names(x)[j] %in% c("Millas_total", "Litros_total", "Millas por faena (mediana)", "Millas", "Litros")) addStyle(wb, nm, f0, 5:(nrow(x) + 4), j, stack = TRUE)
    if (grepl("L/milla|L_milla", names(x)[j])) addStyle(wb, nm, f1, 5:(nrow(x) + 4), j, stack = TRUE) }
  setColWidths(wb, nm, seq_along(x), "auto"); setRowHeights(wb, nm, 4, 32); freezePane(wb, nm, firstActiveRow = 5) }
hoja("Por flota", "Consumo de combustible por milla nautica, por flota", r1)
hoja("Por flota y estado", "Consumo de combustible por milla nautica, por flota y estado", r2)
hoja("Flota-estado-categoria", "Consumo de combustible por milla nautica, por flota, estado y categoria", r3)
hoja("Flota-categoria", "Consumo de combustible por milla nautica, por flota y categoria", r4)
det <- d |> transmute(Flota, Estado, Categoria, Embarcacion, Zarpe, Llegada, Dias, Millas, Litros, `L/milla` = L_milla, `Se usa` = Uso)
hoja("Detalle faenas", "Faenas 2026 de Sirena con su consumo por milla", det)
addStyle(wb, "Detalle faenas", createStyle(numFmt = "dd/mm/yyyy"), 5:(nrow(det) + 4), 5:6, gridExpand = TRUE, stack = TRUE)
out <- file.path(S, paste0("Combustible_por_milla_", ANIO, "_", format(Sys.Date(), "%Y%m%d"), ".xlsx"))
saveWorkbook(wb, out, overwrite = TRUE)
cat("\nFaenas usadas:", sum(d$usa), "de", nrow(d), "| Revisar:", sum(grepl("revisar", d$Uso)), "| No usadas:", sum(!d$usa), "\n")
cat("Listo:", out, "\n")

