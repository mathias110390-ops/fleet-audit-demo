# =====================================================================
# HP TOTALES Y CATEGORIA DE CADA BUQUE
# Entrada: "HP TOTALES.xlsx" (formulario llenado por los armadores), junto a SIRENA.xlsx y correr.bat.
# Para actualizarlo basta con dejar en la carpeta el Excel descargado del formulario, con el nombre que traiga.
# Lo ejecuta correr.bat ANTES de la auditoria.
#
# HP total = HP de los motores propulsores + kW de los generadores x 1,341
#   - generadores en kVA: x 0,8 para pasar a kW; generadores en HP: / 1,341 para pasar a kW
#   - si dice 2 motores y da los HP de uno solo, se asume que el segundo es igual
#   - si un buque respondio varias veces, se usa la respuesta mas reciente
#   - lo que no se puede leer (modelo del motor, vatios, generadores imposibles) no se suma y se anota
# Categoria segun entrada/categorias_hp.csv (I >= 1001, II 841-1000, III 541-840, IV 350-540).
# Salidas:
#   entrada/categoria_hp_buques.csv     la usa auditoria_PA.R (manda sobre la categoria de Sirena)
#   salida/hp/HP_totales_<fecha>.xlsx   revision: buques, lo que hay que corregir, categoria vs Sirena
# =====================================================================
PAQ <- c("readxl", "openxlsx")
falta_paq <- PAQ[!vapply(PAQ, requireNamespace, logical(1), quietly = TRUE)]
if (length(falta_paq)) install.packages(falta_paq, repos = "https://cloud.r-project.org")
suppressPackageStartupMessages({library(readxl); library(openxlsx)})

ARCHIVO_HP <- "HP TOTALES.xlsx"
KW_A_HP    <- 1.341
KVA_A_KW   <- 0.8
args <- commandArgs(trailingOnly = FALSE)
f <- sub("--file=", "", args[grep("--file=", args)])
DIR <- if (length(f)) dirname(normalizePath(f)) else if (requireNamespace("rstudioapi", quietly = TRUE) && rstudioapi::isAvailable())
  dirname(rstudioapi::getSourceEditorContext()$path) else getwd()
E <- file.path(DIR, "entrada"); SH <- file.path(DIR, "salida", "hp"); dir.create(SH, showWarnings = FALSE, recursive = TRUE)
ARCH <- file.path(DIR, ARCHIVO_HP)

# ---- Formulario nuevo: basta con dejar el Excel descargado en la carpeta, con cualquier nombre ----
# Se reconoce por sus columnas (HP de Motor 1, eslora). El mas reciente pasa a ser "HP TOTALES.xlsx";
# el anterior y el descargado quedan guardados en entrada/historial.
cand <- list.files(DIR, pattern = "\\.xlsx$", full.names = TRUE, ignore.case = TRUE)
cand <- cand[!basename(cand) %in% c(ARCHIVO_HP, "SIRENA.xlsx", "LANCES.xlsx") & !grepl("^~\\$", basename(cand))]
es_form <- function(a) { h <- tryCatch(toupper(names(read_excel(a, n_max = 0))), error = function(e) "")
  any(grepl("HP DE MOTOR 1", h, fixed = TRUE)) && any(grepl("ESLORA", h, fixed = TRUE)) }
cand <- cand[vapply(cand, es_form, logical(1))]
if (length(cand)) {
  nv <- cand[which.max(file.mtime(cand))]; HIS <- file.path(E, "historial"); dir.create(HIS, showWarnings = FALSE, recursive = TRUE)
  marca <- format(Sys.time(), "%Y%m%d_%H%M")
  if (file.exists(ARCH)) file.copy(ARCH, file.path(HIS, paste0("HP TOTALES_hasta_", marca, ".xlsx")), overwrite = TRUE)
  if (!file.copy(nv, ARCH, overwrite = TRUE)) stop("No pude reemplazar ", ARCHIVO_HP, ": cierralo si esta abierto en Excel y vuelve a correr.")
  for (x in cand) file.rename(x, file.path(HIS, paste0(marca, "_", basename(x))))
  cat("Formulario de HP nuevo:", basename(nv), "-> ahora es", ARCHIVO_HP, "(el anterior quedo en entrada/historial)\n")
}

if (!file.exists(ARCH)) {
  cat("\nAVISO: no encuentro", ARCHIVO_HP, "en la carpeta. La auditoria usa",
      if (file.exists(file.path(E, "categoria_hp_buques.csv"))) "la ultima categoria por HP calculada." else "la categoria de Sirena.", "\n")
} else {

norm <- function(x) {
  x <- toupper(chartr("áéíóúüñÁÉÍÓÚÜÑ", "aeiouunAEIOUUN", enc2utf8(as.character(x))))
  x <- gsub("\\(.*?\\)", "", x); x <- gsub("[^A-Z0-9 ]", " ", x); trimws(gsub("\\s+", " ", x))
}
leer <- function(nm) read.csv(file.path(E, nm), fileEncoding = "UTF-8-BOM", colClasses = "character")
es_na <- function(s) is.na(s) || grepl("^\\s*(N\\s*/\\s*A|NO|NAN|NONE|-)?\\s*$", s, ignore.case = TRUE, perl = TRUE)
nums <- function(s) suppressWarnings(as.numeric(regmatches(s, gregexpr("[0-9]+(?:\\.[0-9]+)?", s, perl = TRUE))[[1]]))
num1 <- function(s) { if (is.na(s)) return(NA_real_); n <- nums(gsub(",", ".", s)); if (length(n)) n[1] else NA_real_ }
MODELOS <- c(3412, 3406, 3408, 3306, 3304)
leer_hp <- function(x) {
  if (es_na(x)) return(list(v = NA_real_, o = NA_character_))
  s <- gsub(",", ".", x)
  m <- regmatches(s, regexpr("[0-9]+(?:\\.[0-9]+)?\\s*HP", s, ignore.case = TRUE, perl = TRUE))
  if (length(m)) { v <- nums(m)[1]; return(list(v = v, o = if (v > 1600) "dudoso: valor muy alto" else NA_character_)) }
  n <- nums(s)
  if (length(n) == 1 && !grepl("[A-Za-z]{3,}", s)) {
    if (n %in% MODELOS) return(list(v = NA_real_, o = "es el modelo del motor, no los HP"))
    return(list(v = n, o = if (n > 1600) "dudoso: valor muy alto" else NA_character_))
  }
  list(v = NA_real_, o = "no se puede leer (solo modelo o texto)")
}
leer_kw <- function(x) {
  if (es_na(x)) return(list(v = NA_real_, o = NA_character_))
  s <- gsub(",", ".", x); u <- toupper(s)
  m <- regmatches(u, regexec("([0-9]+(?:\\.[0-9]+)?)\\s*(KVA|KWA|KA|KW|HP)\\b", u, perl = TRUE))[[1]]
  if (length(m)) {
    v <- as.numeric(m[2])
    if (m[3] %in% c("KVA", "KWA", "KA")) return(list(v = v * KVA_A_KW, o = "kVA convertidos a kW"))
    if (m[3] == "HP") return(list(v = v / KW_A_HP, o = "HP convertidos a kW"))
    return(list(v = v, o = NA_character_))
  }
  n <- nums(s)
  if (length(n) == 1 && !grepl("[A-Za-z]{3,}", s)) {
    if (n >= 1000) return(list(v = NA_real_, o = "dudoso: parece estar en vatios o es otro dato"))
    return(list(v = n, o = if (n > 300) "GRANDE" else NA_character_))
  }
  list(v = NA_real_, o = "no se puede leer (solo modelo o texto)")
}
matri <- function(x) {
  if (is.na(x)) return(NA_character_)
  s <- gsub("[^A-Z0-9]", "", norm(x))
  m <- regmatches(s, regexec("^([A-Z]{4})I?(?:PE)?([0-9O]{2,4})$", s, perl = TRUE))[[1]]
  if (!length(m)) return(s)
  sprintf("%s-PE-%04d", m[2], as.integer(gsub("O", "0", m[3])))
}

# ---------------- LECTURA ---------------------------------------------
d <- as.data.frame(read_excel(ARCH, col_types = "text"), stringsAsFactors = FALSE)
cn <- norm(names(d))
bc <- function(p) { i <- grep(p, cn); if (!length(i)) stop(ARCHIVO_HP, ": no encuentro la columna '", p, "'"); names(d)[i[1]] }
C <- list(ts = bc("^MARCA TEMPORAL"), puerto = bc("^PUERTO"), emb = bc("EMBARCACION"), mat = bc("^MATRICULA"), flota = bc("TIPO DE FLOTA"),
  nmot = bc("NUMERO DE MOTORES PROPULSORES"), hp1 = bc("HP DE MOTOR 1"), hp2 = bc("HP DE MOTOR 2"), ngen = bc("NUMERO MOTORES GENERADORES"),
  kw1 = bc("KW GENERADOR 1"), kw2 = bc("KW GENERADOR 2"), kw3 = bc("KW GENERADOR 3"), uab = bc("ARQUEO"), eslora = bc("ESLORA"))
d <- d[!is.na(d[[C$emb]]) & trimws(d[[C$emb]]) != "", ]
cat("HP TOTALES:", nrow(d), "respuestas\n")

cg <- if (file.exists(file.path(E, "catalogo_google.csv"))) leer("catalogo_google.csv") else NULL
if (!is.null(cg)) { names(cg) <- norm(names(cg)); cg$m <- vapply(cg$MATRICULA, matri, ""); cg$b <- norm(cg$EMBARCACION) }
al <- if (file.exists(file.path(E, "alias_buques.csv"))) { a <- leer("alias_buques.csv"); data.frame(a = norm(a$NOMBRE_SIRENA), o = norm(a$NOMBRE_OFICIAL)) } else data.frame(a = character(0), o = character(0))
ct <- leer("categorias_hp.csv"); ct$HP_MIN <- as.numeric(ct$HP_MIN); ct <- ct[order(-ct$HP_MIN), ]
categoria <- function(h) { if (is.na(h)) return(NA_character_); k <- which(h >= ct$HP_MIN); if (length(k)) ct$CATEGORIA[k[1]] else NA_character_ }
FL <- c("PALANGRE ATUNERO" = "LL", "POLIVALENTE" = "PO", "CANERO" = "CA", "CERQUERO" = "CERCO")

R <- vector("list", nrow(d))
for (i in seq_len(nrow(d))) {
  r <- d[i, ]; obs <- character(0)
  es <- num1(r[[C$eslora]]); ua <- num1(r[[C$uab]]); nm <- num1(r[[C$nmot]])
  h1 <- leer_hp(r[[C$hp1]]); h2 <- leer_hp(r[[C$hp2]])
  if (!is.na(h1$o)) obs <- c(obs, paste0("HP motor 1: ", h1$o, " (", r[[C$hp1]], ")"))
  if (!is.na(h2$o)) obs <- c(obs, paste0("HP motor 2: ", h2$o, " (", r[[C$hp2]], ")"))
  if (is.na(h1$v) && !is.na(h2$v) && (is.na(nm) || nm == 1)) { h1 <- h2; h2 <- list(v = NA_real_, o = NA_character_) }
  if (!is.na(nm) && nm == 2 && !is.na(h1$v) && is.na(h2$v)) { h2$v <- h1$v; obs <- c(obs, "dice 2 motores y da los HP de uno: se asume igual") }
  kw <- c(NA_real_, NA_real_, NA_real_)
  for (j in 1:3) {
    k <- leer_kw(r[[C[[paste0("kw", j)]]]])
    if (identical(k$o, "GRANDE")) {
      if (!is.na(es) && es >= 30) kw[j] <- k$v
      else obs <- c(obs, paste0("generador ", j, ": dudoso, muy grande para un barco de ", es, " m (", r[[C[[paste0("kw", j)]]]], "); no se sumo"))
    } else {
      kw[j] <- k$v
      if (!is.na(k$o) && !grepl("convertidos", k$o)) obs <- c(obs, paste0("generador ", j, ": ", k$o, " (", substr(r[[C[[paste0("kw", j)]]]], 1, 30), ")"))
    }
  }
  if (!is.na(es) && es < 12) obs <- c(obs, paste0("eslora dudosa (", r[[C$eslora]], ")"))
  hpm <- if (all(is.na(c(h1$v, h2$v)))) NA_real_ else sum(c(h1$v, h2$v), na.rm = TRUE)
  kwg <- if (all(is.na(kw))) NA_real_ else sum(kw, na.rm = TRUE)
  hpt <- if (is.na(hpm)) NA_real_ else round(hpm + ifelse(is.na(kwg), 0, kwg * KW_A_HP), 1)
  if (is.na(hpm)) obs <- c(obs, "sin HP de motor: no se puede calcular el total")
  mt <- matri(r[[C$mat]]); b <- norm(r[[C$emb]]); b <- ifelse(b %in% al$a, al$o[match(b, al$a)], b)
  if (!is.null(cg)) {
    if (!is.na(mt) && mt %in% cg$m) b <- cg$b[match(mt, cg$m)]                      # el nombre del catalogo manda
    else if (b %in% cg$b && !is.na(mt)) obs <- c(obs, paste0("matricula distinta en el catalogo (", cg$MATRICULA[match(b, cg$b)], ")"))
  }
  R[[i]] <- data.frame(ts = suppressWarnings(as.numeric(r[[C$ts]])), fila = as.integer(rownames(d)[i]) + 1, EMBARCACION = b, NOMBRE_FORMULARIO = trimws(r[[C$emb]]),
    MATRICULA = mt, FLOTA = unname(ifelse(norm(r[[C$flota]]) %in% names(FL), FL[norm(r[[C$flota]])], r[[C$flota]])), PUERTO = trimws(r[[C$puerto]]),
    HP_MOTOR_1 = h1$v, HP_MOTOR_2 = h2$v, HP_MOTORES = hpm, KW_GEN_1 = kw[1], KW_GEN_2 = kw[2], KW_GEN_3 = kw[3], KW_GENERADORES = kwg,
    HP_GENERADORES = if (is.na(kwg)) NA_real_ else round(kwg * KW_A_HP, 1), HP_TOTAL = hpt, CATEGORIA_HP = categoria(hpt),
    UAB = ua, ESLORA = es, OBSERVACIONES = paste(obs, collapse = "; "), stringsAsFactors = FALSE)
}
X <- do.call(rbind, R)
X$clave <- ifelse(is.na(X$MATRICULA) | X$MATRICULA == "", X$EMBARCACION, X$MATRICULA)
X <- X[order(X$clave, X$ts), ]
rep_c <- X$clave[duplicated(X$clave)]
Bq <- X[!duplicated(X$clave, fromLast = TRUE), ]
for (k in unique(rep_c)) {
  g <- X[X$clave == k, ]
  if (any(vapply(c("HP_MOTORES", "KW_GENERADORES", "UAB", "ESLORA"), function(v) length(unique(g[[v]])) > 1, logical(1)))) {
    i <- which(Bq$clave == k); Bq$OBSERVACIONES[i] <- paste(c(if (Bq$OBSERVACIONES[i] != "") Bq$OBSERVACIONES[i], "respondio varias veces con datos distintos (se uso la ultima)"), collapse = "; ") }
}

# categoria actual en Sirena (la de la faena mas reciente)
Bq$CATEGORIA_SIRENA <- NA_character_
if (file.exists(file.path(DIR, "SIRENA.xlsx"))) {
  s <- as.data.frame(read_excel(file.path(DIR, "SIRENA.xlsx")))
  sc <- norm(names(s)); ce <- names(s)[grep("^EMBARCACION$", sc)[1]]; cz <- names(s)[grep("^FECHA DE SALIDA$", sc)[1]]; cc <- names(s)[grep("CATEGOR", sc)[1]]
  s <- s[!is.na(s[[cz]]), ]; s <- s[order(s[[cz]]), ]
  s$b <- norm(s[[ce]]); s$b <- ifelse(s$b %in% al$a, al$o[match(s$b, al$a)], s$b)
  ult <- s[!duplicated(s$b, fromLast = TRUE), ]
  cs <- as.character(ult[[cc]][match(Bq$EMBARCACION, ult$b)])
  Bq$CATEGORIA_SIRENA <- ifelse(is.na(cs), "No esta en Sirena", ifelse(grepl("^Categor", cs), sub("^Categor[^ ]* ", "", cs), "Sin categoria"))
}
rk <- c(I = 1, II = 2, III = 3, IV = 4, V = 5)
Bq$RESULTADO <- ifelse(Bq$CATEGORIA_SIRENA %in% c("No esta en Sirena", "Sin categoria"), Bq$CATEGORIA_SIRENA,
  ifelse(is.na(Bq$CATEGORIA_HP), "Sin HP para comparar", ifelse(Bq$CATEGORIA_SIRENA == Bq$CATEGORIA_HP, "Coincide",
  ifelse(rk[Bq$CATEGORIA_SIRENA] > rk[Bq$CATEGORIA_HP], "Sirena la tiene en una categoria mas baja", "Sirena la tiene en una categoria mas alta"))))

out_cols <- c("EMBARCACION", "MATRICULA", "FLOTA", "HP_MOTORES", "KW_GENERADORES", "HP_GENERADORES", "HP_TOTAL", "CATEGORIA_HP", "OBSERVACIONES")
write.csv(Bq[order(Bq$FLOTA, Bq$EMBARCACION), out_cols], file.path(E, "categoria_hp_buques.csv"), row.names = FALSE, fileEncoding = "UTF-8", na = "")

# ---------------- EXCEL DE REVISION ------------------------------------
B <- Bq[order(Bq$FLOTA, -Bq$HP_TOTAL), c("EMBARCACION", "NOMBRE_FORMULARIO", "MATRICULA", "FLOTA", "PUERTO", "HP_MOTOR_1", "HP_MOTOR_2", "HP_MOTORES",
  "KW_GEN_1", "KW_GEN_2", "KW_GEN_3", "KW_GENERADORES", "HP_GENERADORES", "HP_TOTAL", "CATEGORIA_HP", "CATEGORIA_SIRENA", "RESULTADO", "UAB", "ESLORA", "OBSERVACIONES")]
names(B) <- c("Embarcacion", "Nombre en el formulario", "Matricula", "Flota", "Puerto", "HP motor 1", "HP motor 2", "HP motores", "kW generador 1", "kW generador 2",
  "kW generador 3", "kW generadores", "HP generadores", "HP total", "Categoria segun HP total", "Categoria en Sirena", "Resultado", "UAB", "Eslora (m)", "Observaciones")
Rv <- B[B$Observaciones != "", ]
D <- X[X$clave %in% rep_c, c("NOMBRE_FORMULARIO", "MATRICULA", "ts", "HP_MOTORES", "KW_GENERADORES", "UAB", "ESLORA", "fila")]
D$ts <- format(as.POSIXct(round(D$ts * 86400), origin = "1899-12-30", tz = "UTC"), "%d/%m/%Y %H:%M")
names(D) <- c("Embarcacion", "Matricula", "Fecha de respuesta", "HP motores", "kW generadores", "UAB", "Eslora (m)", "Fila en el archivo")
ord <- c("Sirena la tiene en una categoria mas baja", "Sirena la tiene en una categoria mas alta", "Sin categoria", "Sin HP para comparar", "Coincide", "No esta en Sirena")
res <- data.frame(Concepto = c("Respuestas en el formulario", "Buques distintos (por matricula)", "Con HP total y categoria", "Con algo que revisar", paste("Categoria:", ord)),
  Valor = c(nrow(X), nrow(Bq), sum(!is.na(Bq$CATEGORIA_HP)), nrow(Rv), vapply(ord, function(k) sum(Bq$RESULTADO == k), 0)))

wb <- createWorkbook(); cab <- createStyle(textDecoration = "bold", fgFill = "#D9D9D9", wrapText = TRUE, valign = "center")
addWorksheet(wb, "Resumen")
writeData(wb, "Resumen", paste("HP totales y categoria por buque -", format(file.mtime(ARCH), "%d/%m/%Y")), startRow = 1)
addStyle(wb, "Resumen", createStyle(textDecoration = "bold", fontSize = 12), 1, 1)
writeData(wb, "Resumen", res, startRow = 3, headerStyle = cab)
writeData(wb, "Resumen", c("HP total = HP de los motores propulsores + kW de los generadores x 1,341.",
  "kVA x 0,8 = kW. Generadores dudosos (muy grandes para el barco, en vatios o solo el modelo) no se suman.",
  "Categorias (entrada/categorias_hp.csv): I desde 1.001 HP, II 841-1.000, III 541-840, IV 350-540.",
  "La auditoria usa esta categoria; si el buque no tiene categoria por HP, usa la de Sirena."), startRow = 5 + nrow(res))
setColWidths(wb, "Resumen", 1:2, widths = c(60, 12))
for (h in c("Buques", "Para revisar", "Respuestas repetidas")) addWorksheet(wb, h)
writeData(wb, "Buques", B, headerStyle = cab, withFilter = TRUE); freezePane(wb, "Buques", firstRow = TRUE, firstCol = TRUE)
writeData(wb, "Para revisar", Rv, headerStyle = cab, withFilter = TRUE); freezePane(wb, "Para revisar", firstRow = TRUE, firstCol = TRUE)
writeData(wb, "Respuestas repetidas", D, headerStyle = cab)
rojo <- createStyle(fgFill = "#FFC7CE")
k <- which(grepl("^Sirena la tiene", B$Resultado)); if (length(k)) addStyle(wb, "Buques", rojo, rows = k + 1, cols = 15:17, gridExpand = TRUE, stack = TRUE)
for (h in c("Buques", "Para revisar")) setColWidths(wb, h, 1:ncol(B), widths = c(22, 22, 15, 7, 18, rep(11, 9), 12, 12, 30, 9, 10, 70))
setColWidths(wb, "Respuestas repetidas", 1:8, widths = c(22, 15, 18, 12, 14, 9, 10, 10))
xo <- file.path(SH, paste0("HP_totales_", format(Sys.Date(), "%Y%m%d"), ".xlsx")); saveWorkbook(wb, xo, overwrite = TRUE)
cat("HP TOTALES:", nrow(Bq), "buques |", sum(!is.na(Bq$CATEGORIA_HP)), "con categoria por HP |", sum(grepl("^Sirena la tiene", Bq$RESULTADO)),
    "con categoria distinta a Sirena |", nrow(Rv), "a revisar\n")
cat("Listo:", xo, "\n")
}
