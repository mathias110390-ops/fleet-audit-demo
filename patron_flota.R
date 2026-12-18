# =====================================================================
# PATRON DE COMPORTAMIENTO DE LA FLOTA (Word + Excel de respaldo)
# Tercer paso: se ejecuta con patron.bat DESPUES de correr.bat (y de fichas.bat si se quiere).
# Usa lo que dejo correr.bat en la carpeta entrada:
#   hoja_base_kg.csv, lances_limpios.csv, categoria_hp_buques.csv, metas.csv
# Salida: salida/patron/Patron_flota_<fecha>.docx, salida/patron/Resumen_ejecutivo_patron_<fecha>.docx
#         y salida/patron/Patron_flota_respaldo_<fecha>.xlsx
# Si la Hoja Base trae vacias las columnas que son formulas (dias, consumo, estado), se calculan aqui:
#   dias = llegada - zarpe; consumo = salida - llegada; estado = catalogo de buques.
# Reglas (las mismas del informe aprobado el 24/11/2026):
#   - Patron por flota (LL, PO) y zona (Caribe / Atlantico) con las faenas que pasan las 5 pruebas.
#   - Rango normal = percentil 25 a 75. Limite = percentil 90 (vinculante en litros por dia y litros por kg).
#   - Pruebas de verificacion: tanque (> 2.000 L sin explicar, descontando 100 L por dia en tierra),
#     llegada repetida, velocidad imposible (puerto > 12 nudos; entre lances > 15 nudos y >= 20 millas),
#     misma posicion en 3 o mas dias, lances fuera de las fechas de la faena.
# =====================================================================
PAQ <- c("openxlsx", "officer", "flextable", "readxl")
falta_paq <- PAQ[!vapply(PAQ, requireNamespace, logical(1), quietly = TRUE)]
if (length(falta_paq)) { cat("Instalando paquetes (solo la primera vez):", paste(falta_paq, collapse = ", "), "\n")
  try(install.packages(falta_paq, repos = "https://cloud.r-project.org"), silent = TRUE) }
suppressPackageStartupMessages({library(openxlsx); library(officer); library(flextable)})

# ---------------- CONFIGURACION -------------------------------------
ANIO <- 2026
CONSUMO_PUERTO <- 100     # litros por dia en tierra que se descuentan de un faltante
TOL_TANQUE <- 500         # diferencia del tanque que se considera cuadrada
GRAVE_TANQUE <- 2000      # diferencia del tanque que cuenta como prueba fallida
VMAX_PUERTO <- 12; VMAX_LANCES <- 15; MILLAS_MIN_SALTO <- 20
DIAS_POS_REPETIDA <- 3
PUERTO <- list(SUCRE = list(n = "Cumaná", lat = 10.465, lon = -64.180), ANZOATEGUI = list(n = "Puerto La Cruz", lat = 10.230, lon = -64.620),
               FALCON = list(n = "Punto Fijo", lat = 11.700, lon = -70.220), `SUCRE-GUIRIA` = list(n = "Güiria", lat = 10.575, lon = -62.300))
# Referencias fijas de la comparacion del palangre (no cambian; ver Fuentes del informe)
#   FAO 1971: Mihara y Griffiths, La flota atunera venezolana, Informe Tecnico N 26. Tabla 4 (p. 14), Tabla 5 (p. 16), p. 17.
#   ISSF 2012: Tyedmers y Parker, ISSF Technical Report 2012-03. Tablas 1 y 2 (p. 9), Tabla 4 (p. 11), Tabla 5 (p. 12).
REF70 <- list(pct_pesca = 58, t_dia = 1.30, l_dia = 2290, l_t = 2000, dias_ano = 250)
REFIS <- list(t_dia = 1.03, l_dia = 1100, l_t = 1069)

args <- commandArgs(trailingOnly = FALSE); f <- sub("--file=", "", args[grep("--file=", args)])
DIR <- if (length(f)) dirname(normalizePath(f)) else getwd()
E <- file.path(DIR, "entrada"); HOY <- format(Sys.Date(), "%Y%m%d")
OUT <- file.path(DIR, "salida", "patron"); dir.create(OUT, showWarnings = FALSE, recursive = TRUE)

# ---------------- FUNCIONES ------------------------------------------
norm <- function(x) { x <- enc2utf8(as.character(x)); x[is.na(x)] <- ""
  x <- chartr("áéíóúüñÁÉÍÓÚÜÑàèìòù", "aeiouunAEIOUUNaeiou", x); x <- toupper(x); trimws(gsub("[^A-Z0-9]+", " ", x)) }
leer <- function(nm) { a <- file.path(E, nm); if (!file.exists(a)) stop("Falta ", nm, " en la carpeta entrada. Corre primero correr.bat.")
  read.csv(a, fileEncoding = "UTF-8-BOM", colClasses = "character", check.names = FALSE) }
num <- function(x) { x <- trimws(as.character(x)); x[x %in% c("", "NA", "nan")] <- NA
  ambos <- !is.na(x) & grepl(",", x) & grepl(".", x, fixed = TRUE); x[ambos] <- gsub(".", "", x[ambos], fixed = TRUE)
  suppressWarnings(as.numeric(gsub(",", ".", x))) }
fmt <- function(v, d = 0) ifelse(is.na(v) | !is.finite(v), "—", formatC(v, format = "f", digits = d, big.mark = ".", decimal.mark = ","))
hav <- function(la1, lo1, la2, lo2) { r <- pi / 180; dp <- (la2 - la1) * r; dl <- (lo2 - lo1) * r
  h <- sin(dp / 2)^2 + cos(la1 * r) * cos(la2 * r) * sin(dl / 2)^2; 2 * 3440.065 * asin(sqrt(pmin(1, h))) }
moda <- function(x) { x <- x[!is.na(x) & x != ""]; if (!length(x)) return(NA_character_); t <- table(x); sort(names(t)[t == max(t)])[1] }
q <- function(x, p) if (length(x)) unname(quantile(x, p, type = 7)) else NA_real_
estado_txt <- function(e) { x <- tools::toTitleCase(tolower(e))
  for (k in list(c("Falcon", "Falcón"), c("Anzoategui", "Anzoátegui"), c("Guiria", "Güiria"))) x <- gsub(k[1], k[2], x, fixed = TRUE); x }
lista <- function(x) { x <- x[!is.na(x) & x != ""]; if (length(x) <= 1) return(paste(x, collapse = "")); paste(paste(x[-length(x)], collapse = ", "), "y", x[length(x)]) }
aviso_viejo <- function(arch, ref) if (file.exists(arch) && file.exists(ref) && file.mtime(arch) < file.mtime(ref))
  cat("AVISO:", basename(arch), "es anterior a", basename(ref), "- conviene correr primero correr.bat\n")

# ---------------- LECTURA ---------------------------------------------
aviso_viejo(file.path(E, "lances_limpios.csv"), file.path(DIR, "SIRENA.xlsx"))
aviso_viejo(file.path(E, "hoja_base_kg.csv"), file.path(DIR, "SIRENA.xlsx"))
alias <- leer("alias_buques.csv"); alias$a <- norm(alias$NOMBRE_SIRENA); alias$o <- norm(alias$NOMBRE_OFICIAL)
ali <- function(b) ifelse(b %in% alias$a, alias$o[match(b, alias$a)], b)
H <- leer("hoja_base_kg.csv")
H$b <- ali(norm(H$EMBARCACION)); H$z <- as.Date(H[["FECHA-ZARPE"]], "%d/%m/%Y"); H$ll <- as.Date(H[["FECHA-LLEGADA"]], "%d/%m/%Y")
H$fs <- as.Date(H[["FECHA DEL SUMINISTRO"]], "%d/%m/%Y"); H$su <- num(H[["COMBUSTIBLE SUMINISTRADO LTS"]])
SUM <- H[!is.na(H$fs) & !is.na(H$su), c("b", "fs", "su")]
F <- H[!is.na(H$z), ]
F$sal <- num(F[["COMBUSTIBLE DE SALIDA LTS"]]); F$lleg <- num(F[["COMBUSTIBLE DE LLEGADA"]]); F$cons <- num(F[["COMBUSTIBLE CONSUMIDO LTS"]])
F$kg <- num(F[["DESCARGA TOTAL KG"]]); F$dias <- num(F[["DIAS DE FAENA"]]); F$flota <- trimws(F[["TIPO DE FLOTA"]]); F$estado <- toupper(trimws(F$ESTADO))
F$estado[F$estado %in% c("", "NA", "#REF!", "#N/A", "#VALUE!")] <- NA
# columnas que en la Hoja Base son formulas: si vienen vacias, se calculan aqui
vacias <- c(`DIAS DE FAENA` = mean(is.na(F$dias)), `COMBUSTIBLE CONSUMIDO LTS` = mean(is.na(F$cons)), ESTADO = mean(is.na(F$estado)))
F$dias <- ifelse(is.na(F$dias) & !is.na(F$ll), as.numeric(F$ll - F$z), F$dias)
F$cons <- ifelse(is.na(F$cons), F$sal - F$lleg, F$cons)
# sin combustible de llegada, la formula de la Hoja Base da consumo = salida: ese consumo no vale
sin_lleg <- is.na(F$lleg) & !is.na(F$sal) & !is.na(F$cons) & abs(F$cons - F$sal) < 1
if (any(sin_lleg)) cat("AVISO: falta el combustible de llegada en la Hoja Base; no se usa el consumo de:", paste(F$b[sin_lleg], format(F$z[sin_lleg], "%d/%m"), collapse = "; "), "\n")
F$cons[sin_lleg] <- NA
CE <- NULL
for (a in c("catalogo_google.csv", "catalogo_buques.csv")) if (file.exists(file.path(E, a))) { x <- leer(a)
  if (all(c("EMBARCACION", "ESTADO") %in% names(x))) CE <- rbind(CE, data.frame(b = norm(x$EMBARCACION), e = toupper(trimws(x$ESTADO)), stringsAsFactors = FALSE)) }
if (!is.null(CE)) { CE <- CE[CE$b != "" & !is.na(CE$e) & CE$e != "", ]; CE <- CE[!duplicated(CE$b), ]
  F$estado <- ifelse(is.na(F$estado), CE$e[match(F$b, CE$b)], F$estado) }
F$ESTADO <- F$estado
HB_CALC <- names(vacias)[vacias > 0.5]
if (length(HB_CALC)) cat("AVISO: la Hoja Base trae vacias columnas que son formulas (", paste(HB_CALC, collapse = ", "),
  "). Se calcularon aqui: dias = llegada - zarpe; consumo = salida - llegada; estado = catalogo de buques. Revisa la Hoja Base en Google.\n")

hp <- leer("categoria_hp_buques.csv"); hp$b <- ali(norm(hp$EMBARCACION))
c1 <- hp$CATEGORIA_HP[match(F$MATRICULA, hp$MATRICULA)]; c2 <- hp$CATEGORIA_HP[match(F$b, hp$b)]
# categoria de cada faena, en el mismo orden del LEEME: forzada > HP totales > Sirena > respaldo > columna CATEGORIA de la Hoja Base
forz <- leer("categoria_forzada.csv"); forz$b <- ali(norm(forz$EMBARCACION))
resp <- leer("categorias_buques.csv"); resp$b <- norm(resp$EMBARCACION)
cat_sir <- tryCatch({ s_ <- as.data.frame(readxl::read_excel(file.path(DIR, "SIRENA.xlsx"))); cn_ <- names(s_)
  d_ <- data.frame(b = ali(norm(s_[[grep("^EMBARCACION$", norm(cn_))[1]]])), z = as.Date(s_[[grep("FECHA DE SALIDA", norm(cn_))[1]]]),
    c = as.character(s_[[grep("CATEGOR", norm(cn_))[1]]]), stringsAsFactors = FALSE)
  d_ <- d_[!is.na(d_$z) & grepl("^Categor", d_$c), ]; d_ <- d_[order(d_$z), ]; d_$c <- sub("^Categor[^ ]* ", "", d_$c)
  r_ <- tapply(d_$c, d_$b, function(v) v[length(v)]); setNames(as.character(r_), names(r_)) },
  error = function(e) { cat("AVISO: no pude leer la categoria en SIRENA.xlsx:", conditionMessage(e), "\n"); character(0) })
F$cat <- vapply(seq_len(nrow(F)), function(i) { b <- F$b[i]
  v <- c(forz$CATEGORIA[match(b, forz$b)], hp$CATEGORIA_HP[match(F$MATRICULA[i], hp$MATRICULA)], hp$CATEGORIA_HP[match(b, hp$b)],
         unname(cat_sir[b]), resp$CATEGORIA[match(b, resp$b)], F$CATEGORIA[i])
  v <- as.character(v[!is.na(v) & v != ""]); if (length(v)) v[1] else "s/d" }, "")
mb <- tapply(F$CATEGORIA, F$b, moda)                # ultimo recurso: la categoria mas repetida del buque en la Hoja Base (otras de sus faenas)
sd <- F$cat == "s/d" & !is.na(mb[F$b]); F$cat[sd] <- unname(mb[F$b[sd]])

metas <- leer("metas.csv"); metas$META <- as.numeric(metas$META)
meta <- function(fl, ca, ind) { i <- which(metas$FLOTA == fl & metas$CATEGORIA == ca & metas$INDICADOR == ind); if (length(i)) metas$META[i[1]] else NA_real_ }

L <- leer("lances_limpios.csv")
L$b <- ali(norm(L$Embarcacion)); L$zs <- as.Date(L[["Fecha de salida"]])
L$t <- as.POSIXct(L[["Fecha del lance"]], format = "%d/%m/%Y %H:%M", tz = "UTC")
L$lat <- suppressWarnings(as.numeric(L$Latitud)); L$lon <- suppressWarnings(as.numeric(L$Longitud))
L$est_ok <- grepl("^(OK|Corregido)", L$Estado)
L$kgl <- suppressWarnings(as.numeric(L[["Kg del lance"]]))
L$fuera <- !is.na(L[["Fecha fuera de la faena"]]) & nzchar(L[["Fecha fuera de la faena"]])
L$nl <- L[["N de lance"]]; L$d <- as.Date(L$t)
L <- L[!is.na(L$zs) & L$b != "", ]
L <- L[order(L$b, L$zs), ]

# ---------------- RESUMEN DE LANCES POR FAENA ---------------------------
cat("Resumiendo lances por faena...\n")
grupos <- split(seq_len(nrow(L)), paste(L$b, L$zs), drop = TRUE)
LF <- do.call(rbind, lapply(grupos, function(i) {
  g <- L[i, ]; vt <- g[g$est_ok & !is.na(g$lat) & !is.na(g$lon) & !is.na(g$t), ]; vt <- vt[order(vt$t), ]
  mill <- if (nrow(vt) > 1) sum(hav(vt$lat[-nrow(vt)], vt$lon[-nrow(vt)], vt$lat[-1], vt$lon[-1])) else 0
  ok_t <- g$t[g$est_ok & !is.na(g$t)]
  pr <- g[nzchar(g$Latitud) & !is.na(g$Latitud), ]
  posrep <- if (nrow(pr)) max(tapply(pr$d, paste(pr$Latitud, pr$Longitud), function(x) length(unique(x[!is.na(x)])))) else 0
  data.frame(b = g$b[1], zs = g$zs[1], n_lances = nrow(g), n_kg = sum(!is.na(g$kgl)), kg_lances = sum(g$kgl, na.rm = TRUE),
    dias_con_lance = length(unique(g$d[!is.na(g$d)])), millas_pesca = mill, zona = moda(g$Zona), fuera = sum(g$fuera),
    t1 = if (length(ok_t)) min(ok_t) else as.POSIXct(NA, tz = "UTC"), t2 = if (length(ok_t)) max(ok_t) else as.POSIXct(NA, tz = "UTC"),
    pos_rep_dias = posrep, stringsAsFactors = FALSE)
}))
LF <- LF[order(LF$b, LF$zs), ]; rownames(LF) <- NULL
zf <- leer("zonas_faena.csv"); zf$k <- paste(ali(norm(zf$Embarcacion)), zf$Fecha_salida)
LF$zona <- zf$Zona[match(paste(LF$b, LF$zs), zf$k)]   # zona de la faena segun zonas_faena.csv (puede ser "Mixta")

# ---------------- FAENAS (LL y PO) ---------------------------------------
M <- F[F$flota %in% c("LL", "PO"), ]
M$li <- vapply(seq_len(nrow(M)), function(i) { c <- which(LF$b == M$b[i] & abs(as.numeric(LF$zs - M$z[i])) <= 3); if (length(c)) c[1] else NA_integer_ }, 1L)
for (cc in c("zs", "n_lances", "n_kg", "kg_lances", "dias_con_lance", "millas_pesca", "zona", "fuera", "pos_rep_dias")) M[[cc]] <- LF[[cc]][M$li]
M$t1 <- LF$t1[M$li]; M$t2 <- LF$t2[M$li]
M$zona_p <- ifelse(M$zona %in% "Atlantico", "Atlántico", M$zona)
M <- M[order(M$b, M$z), ]; rownames(M) <- NULL
M$L_dia <- M$cons / M$dias; M$L_kg <- M$cons / M$kg; M$kg_dia <- M$kg / M$dias
nl <- ifelse(!is.na(M$n_lances) & M$n_lances > 0, M$n_lances, NA); M$kg_lance <- M$kg / nl
z0 <- as.POSIXct(paste(M$z, "00:00"), tz = "UTC"); l1 <- as.POSIXct(paste(M$ll + 1, "00:00"), tz = "UTC")
M$ida <- as.numeric(difftime(M$t1, z0, units = "days")); M$regreso <- as.numeric(difftime(l1, M$t2, units = "days"))

# tanque, llegada repetida y dias en tierra
M$dif_tanque <- NA_real_; M$lleg_rep <- FALSE; M$dias_tierra <- NA_real_
for (b in unique(M$b)) { idx <- which(M$b == b); if (length(idx) < 2) next
  for (k in 2:length(idx)) { i <- idx[k]; j <- idx[k - 1]
    sup <- sum(SUM$su[SUM$b == b & SUM$fs > M$z[j] & SUM$fs <= M$z[i]])
    if (!is.na(M$sal[i]) && !is.na(M$lleg[j])) M$dif_tanque[i] <- M$sal[i] - (M$lleg[j] + sup)
    if (!is.na(M$lleg[i]) && !is.na(M$lleg[j]) && M$lleg[i] == M$lleg[j] && !is.na(M$cons[i]) && M$cons[i] > 1000) M$lleg_rep[i] <- TRUE
    if (!is.na(M$ll[j])) M$dias_tierra[i] <- as.numeric(M$z[i] - M$ll[j]) } }
# faenas cuyas fechas se solapan con la anterior en la Hoja Base (zarpe antes de la llegada anterior): no se puede encadenar el tanque
M$solapa <- !is.na(M$dias_tierra) & M$dias_tierra < 0
rel <- M$solapa                                   # tambien se apartan la faena anterior y la siguiente: su cadena del tanque depende de fechas dudosas
for (b in unique(M$b)) { idx <- which(M$b == b); for (i in idx[M$solapa[idx]]) { k <- match(i, idx); rel[idx[max(1, k - 1):min(length(idx), k + 1)]] <- TRUE } }
M$dif_tanque[rel] <- NA_real_
if (any(M$solapa)) cat("AVISO: fechas que se solapan en la Hoja Base (corregir la fecha de zarpe o llegada):", paste(M$b[M$solapa], format(M$z[M$solapa], "%d/%m"), collapse = "; "), "\n")
M$tolerado_puerto <- pmax(0, M$dias_tierra) * CONSUMO_PUERTO
M$tanque_neto <- ifelse(is.na(M$dif_tanque) | M$dif_tanque > 0, M$dif_tanque, pmin(0, M$dif_tanque + ifelse(is.na(M$tolerado_puerto), 0, M$tolerado_puerto)))
M$nivel_tanque <- ifelse(is.na(M$tanque_neto) | abs(M$tanque_neto) <= TOL_TANQUE, "", ifelse(abs(M$tanque_neto) > GRAVE_TANQUE, "Grave", "Leve"))

# indicadores (metas)
M$ind_eval <- 0; M$ind_cumple <- 0
for (i in seq_len(nrow(M))) for (x in list(list("KG", M$kg[i], TRUE), list("KG_LANCE", M$kg_lance[i], TRUE), list("KG_DIA", M$kg_dia[i], TRUE), list("COMB_L_KG", M$L_kg[i], FALSE))) {
  m <- meta(M$flota[i], M$cat[i], x[[1]]); v <- x[[2]]
  if (is.na(m) || is.na(v)) next
  M$ind_eval[i] <- M$ind_eval[i] + 1; M$ind_cumple[i] <- M$ind_cumple[i] + as.integer(if (x[[3]]) v >= m else v <= m) }

# velocidad imposible
cat("Calculando velocidades...\n")
M$v_ida <- NA_real_; M$S_vel <- FALSE; EV <- list()
for (i in seq_len(nrow(M))) {
  if (is.na(M$li[i]) || !(M$estado[i] %in% names(PUERTO))) next
  g <- L[L$b == LF$b[M$li[i]] & L$zs == LF$zs[M$li[i]] & L$est_ok & !is.na(L$lat) & !is.na(L$t), ]; if (!nrow(g)) next
  g <- g[order(g$t), ]; P <- PUERTO[[M$estado[i]]]; fi <- 1; la <- nrow(g)
  d1 <- hav(P$lat, P$lon, g$lat[fi], g$lon[fi]); h1 <- as.numeric(difftime(g$t[fi], z0[i], units = "hours"))
  d2 <- hav(g$lat[la], g$lon[la], P$lat, P$lon); h2 <- if (!is.na(M$ll[i])) as.numeric(difftime(as.POSIXct(paste(M$ll[i], "23:59"), tz = "UTC"), g$t[la], units = "hours")) else NA
  if (h1 > 0) M$v_ida[i] <- d1 / h1
  ev <- function(tramo, desde, hasta, d, h) EV[[length(EV) + 1]] <<- data.frame(Embarcación = M$EMBARCACION[i], Flota = M$flota[i], Categoría = M$cat[i], Zarpe = M$z[i], Llegada = M$ll[i],
    Tramo = tramo, Desde = desde, Hasta = hasta, Millas = round(d), Horas = round(h, 1), Nudos = round(d / h, 1), stringsAsFactors = FALSE)
  if (h1 > 0 && d1 / h1 > VMAX_PUERTO) { M$S_vel[i] <- TRUE; ev(paste("Puerto", P$n, "→ primer lance"), format(M$z[i], "%d/%m 00:00"), format(g$t[fi], "%d/%m %H:%M"), d1, h1) }
  if (!is.na(h2) && h2 > 0 && d2 / h2 > VMAX_PUERTO) { M$S_vel[i] <- TRUE; ev(paste("Último lance → puerto", P$n), format(g$t[la], "%d/%m %H:%M"), format(M$ll[i], "%d/%m 23:59"), d2, h2) }
  if (la > 1) for (k in 2:la) { d <- hav(g$lat[k - 1], g$lon[k - 1], g$lat[k], g$lon[k]); h <- as.numeric(difftime(g$t[k], g$t[k - 1], units = "hours"))
    if (h > 0 && d / h > VMAX_LANCES && d >= MILLAS_MIN_SALTO) { M$S_vel[i] <- TRUE
      ev(paste("Lance", g$nl[k - 1], "→ lance", g$nl[k]), format(g$t[k - 1], "%d/%m %H:%M"), format(g$t[k], "%d/%m %H:%M"), d, h) } } }
EV <- if (length(EV)) do.call(rbind, EV) else data.frame()

# pruebas de verificacion
M$S_tanque <- !is.na(M$tanque_neto) & abs(M$tanque_neto) > GRAVE_TANQUE
M$S_lleg <- M$lleg_rep
M$S_pos <- !is.na(M$pos_rep_dias) & M$pos_rep_dias >= DIAS_POS_REPETIDA
M$S_fechas <- (!is.na(M$fuera) & M$fuera > 0) | (!is.na(M$ida) & M$ida < 0) | (!is.na(M$regreso) & M$regreso < 0)
M$n_ver <- M$S_tanque + M$S_lleg + M$S_vel + M$S_pos + M$S_fechas

# ---------------- PATRON ----------------------------------------------
base <- M[M$n_ver == 0 & !is.na(M$zona_p) & M$zona_p != "Mixta", ]   # las faenas Mixtas no entran al patron
MET <- list(c("dias", "Días de faena", 0), c("L_dia", "Litros por día", 0), c("cons", "Litros por faena", 0), c("L_kg", "Litros por kg", 1),
            c("kg_dia", "Kg por día", 0), c("ida", "Días hasta el primer lance", 1))
PT <- list(); LIM <- list()
for (fl in c("LL", "PO")) for (zo in c("Caribe", "Atlántico")) { g <- base[base$flota == fl & base$zona_p == zo, ]; if (!nrow(g)) next
  for (m in MET) { x <- g[[m[1]]]; x <- x[!is.na(x) & is.finite(x)]; if (m[1] == "ida") x <- x[x >= 0]
    PT[[length(PT) + 1]] <- data.frame(Flota = fl, Zona = zo, Faenas = nrow(g), Buques = length(unique(g$b)), Medida = m[2], dec = as.numeric(m[3]),
      P25 = q(x, .25), Mediana = q(x, .5), P75 = q(x, .75), Limite = q(x, .9), stringsAsFactors = FALSE)
    LIM[[paste(fl, zo, m[1])]] <- q(x, .9) } }
PT <- do.call(rbind, PT)
lim_de <- function(fl, zo, m) { v <- LIM[[paste(fl, zo, m)]]; if (is.null(v)) NA_real_ else v }
M$lim_dia <- mapply(lim_de, M$flota, ifelse(is.na(M$zona_p), "", M$zona_p), "L_dia"); M$lim_kg <- mapply(lim_de, M$flota, ifelse(is.na(M$zona_p), "", M$zona_p), "L_kg")
M$sobre_dia <- !is.na(M$L_dia) & !is.na(M$lim_dia) & M$L_dia > M$lim_dia
M$sobre_kg <- !is.na(M$L_kg) & !is.na(M$lim_kg) & M$L_kg > M$lim_kg
M$sobre <- M$sobre_dia | M$sobre_kg

# categorias
cat_tab <- function(D, keys) { s <- split(D, D[keys], drop = TRUE)
  do.call(rbind, lapply(s, function(g) { r <- g[1, keys, drop = FALSE]
    cbind(r, data.frame(Faenas = nrow(g), Buques = length(unique(g$b)), sobre = sum(g$sobre), ver = sum(g$n_ver > 0), ic = sum(g$ind_cumple), ie = sum(g$ind_eval),
      falt = -sum(g$tanque_neto[!is.na(g$tanque_neto) & g$tanque_neto < -GRAVE_TANQUE]), sobr = sum(g$tanque_neto[!is.na(g$tanque_neto) & g$tanque_neto > GRAVE_TANQUE]),
      L_dia = median(g$L_dia[is.finite(g$L_dia)], na.rm = TRUE), L_kg = median(g$L_kg[is.finite(g$L_kg)], na.rm = TRUE), kg_dia = median(g$kg_dia[is.finite(g$kg_dia)], na.rm = TRUE))) })) }
CF <- cat_tab(M[M$cat != "s/d", ], c("flota", "cat")); CF <- CF[order(CF$flota, CF$cat), ]
CF$p_ver <- CF$ver / CF$Faenas * 100; CF$p_ind <- CF$ic / CF$ie * 100; CF$p_sobre <- CF$sobre / CF$Faenas * 100
CZ <- cat_tab(M[!is.na(M$zona_p) & M$zona_p != "Mixta", ],c("flota", "zona_p", "cat")); CZ <- CZ[order(CZ$flota, CZ$zona_p, CZ$cat), ]
CZ$p_ver <- CZ$ver / CZ$Faenas * 100; CZ$p_ind <- CZ$ic / CZ$ie * 100; CZ$p_sobre <- CZ$sobre / CZ$Faenas * 100

# buques
B <- do.call(rbind, lapply(split(M, M$b), function(g) data.frame(Embarcación = tail(g$EMBARCACION, 1), Flota = g$flota[1], Cat = g$cat[1], Faenas = nrow(g),
  f_comb = sum(g$S_tanque | g$S_lleg), falt = -sum(g$tanque_neto[!is.na(g$tanque_neto) & g$tanque_neto < -GRAVE_TANQUE]),
  sobr = sum(g$tanque_neto[!is.na(g$tanque_neto) & g$tanque_neto > GRAVE_TANQUE]), f_reg = sum(g$S_vel | g$S_pos | g$S_fechas),
  f_vel = sum(g$S_vel), f_pos = sum(g$S_pos), f_fec = sum(g$S_fechas), f_pat = sum(g$sobre), stringsAsFactors = FALSE)))
P1 <- B[B$f_comb > 0, ]; P1 <- P1[order(-(P1$falt + P1$sobr)), ]
P2 <- B[B$f_comb == 0 & B$f_reg >= 2, ]; P2 <- P2[order(-P2$f_reg), ]
P3 <- B[B$f_comb == 0 & B$f_reg < 2 & B$f_pat >= 2, ]
OBS <- B[B$f_comb == 0 & B$f_reg == 1 & B$f_pat < 2, ]
SL <- M[M$sobre, ]; SL <- SL[order(-SL$L_dia), ]

N <- list(faenas = nrow(M), base = nrow(base), tq_eval = sum(!is.na(M$tanque_neto)), tq = sum(M$S_tanque), lr = sum(M$S_lleg),
  vel_eval = sum(!is.na(M$v_ida)), vel = sum(M$S_vel), pos = sum(M$S_pos), fec = sum(M$S_fechas), sobre = sum(M$sobre),
  vida50 = median(M$v_ida, na.rm = TRUE), vida99 = q(M$v_ida[!is.na(M$v_ida)], .99))
cat("\nFaenas LL y PO:", N$faenas, "| base del patron:", N$base, "| sobre algun limite:", N$sobre, "\n")
cat("Pruebas fallidas -> tanque:", N$tq, "| llegada repetida:", N$lr, "| velocidad:", N$vel, "| misma posicion:", N$pos, "| fechas:", N$fec, "\n")
cat("Buques -> combustible sin explicar:", nrow(P1), "| registros imposibles:", nrow(P2), "| sobre el limite 2+ faenas:", nrow(P3), "| observacion:", nrow(OBS), "\n")

# ---------------- PALANGRE: COMPARACION CON 1970 (FAO) E INTERNACIONAL (ISSF) ----------
X <- M[M$flota == "LL", ]; W <- X[!is.na(X$li) & !is.na(X$dias_con_lance) & X$dias_con_lance > 0, ]
Wk <- W[!is.na(W$kg), ]; W2 <- W[!is.na(W$cons) & !is.na(W$kg) & W$kg > 0, ]; Xa <- X[!is.na(X$cons) & !is.na(X$kg) & X$kg > 0, ]
BB <- do.call(rbind, lapply(split(X, X$b), function(g) data.frame(dp = sum(g$dias_con_lance, na.rm = TRUE), f = nrow(g), kg = sum(g$kg, na.rm = TRUE))))
hl <- hp[(hp$MATRICULA %in% X$MATRICULA) | (hp$b %in% X$b), ]; hl <- hl[!duplicated(hl$b), ]; hpm <- num(hl$HP_MOTORES); hpm <- hpm[!is.na(hpm) & hpm > 0]
ESP <- tryCatch({
  LX <- as.data.frame(suppressWarnings(readxl::read_excel(file.path(DIR, "LANCES.xlsx"), col_types = "text")), stringsAsFactors = FALSE); cl <- names(LX)
  ce <- grep("Especie$", cl)[1]; ck <- grep("Kilos aproximados$", cl)[1]; cb <- which(cl == "Embarcacion")[1]; cz <- which(cl == "Fecha de Salida")[1]
  b <- LX[[cb]]; ix <- cummax(ifelse(!is.na(b) & nzchar(b), seq_along(b), 0L)); ok <- ix > 0
  zz <- LX[[cz]][ix[ok]]; zd <- suppressWarnings(as.Date(as.numeric(zz), origin = "1899-12-30")); z2 <- as.Date(zz, optional = TRUE); zd[is.na(zd)] <- z2[is.na(zd)]
  D <- data.frame(b = norm(b[ix[ok]]), z = zd, e = LX[[ce]][ok], kg = num(LX[[ck]][ok]), stringsAsFactors = FALSE)
  D <- D[D$b %in% X$b & !is.na(D$z) & format(D$z, "%Y") == as.character(ANIO) & !is.na(D$kg) & D$kg > 0 & !is.na(D$e) & !D$e %in% c("False", "FALSE"), ]
  if (!nrow(D)) "—" else { s <- sort(tapply(D$kg, D$e, sum), decreasing = TRUE); nm <- tolower(trimws(sub(",.*| - .*", "", names(s)[1]))); nm <- sub("^atun", "atún", nm)
  paste0(toupper(substr(nm, 1, 1)), substr(nm, 2, nchar(nm)), ", ", fmt(as.numeric(s[1]) / sum(s) * 100), " %") }
}, error = function(e) "—")
mes_max <- max(as.numeric(format(X$ll[!is.na(X$ll)], "%m")), na.rm = TRUE)
MESES <- c("enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre")
I26 <- list(fa = nrow(X), bu = length(unique(X$b)), fl = nrow(W), hp = median(hpm), hp1 = q(hpm, .25), hp3 = q(hpm, .75), esp = ESP,
  dur = mean(W$dias, na.rm = TRUE), dp = mean(W$dias_con_lance), pdp = sum(W$dias_con_lance) / sum(W$dias, na.rm = TRUE) * 100,
  tv = mean(Wk$kg) / 1000, tdp = sum(Wk$kg) / sum(Wk$dias_con_lance) / 1000, ldp = sum(W2$cons) / sum(W2$dias_con_lance),
  lt = sum(W2$cons) / sum(W2$kg) * 1000, lt_all = sum(Xa$cons) / sum(Xa$kg) * 1000, n2 = nrow(W2),
  b_dp = median(BB$dp), b_f = median(BB$f), b_t = median(BB$kg) / 1000, meses = mes_max)
cat("Palangre", ANIO, "-> t por dia de pesca:", fmt(I26$tdp, 2), "| L por dia de pesca:", fmt(I26$ldp), "| L por t:", fmt(I26$lt), "\n")

# ---------------- WORD -------------------------------------------------
GRIS <- "#D9D9D9"; ROJO <- "#FFC7CE"; VERDE <- "#C6EFCE"; GR <- "#595959"
bd <- fp_border(color = "#A6A6A6", width = 0.5)
tp <- function(size = 10, bold = FALSE, color = "black", italic = FALSE) fp_text(font.size = size, bold = bold, color = color, italic = italic, font.family = "Arial")
par_ <- function(..., after = 5, before = 0) fpar(..., fp_p = fp_par(padding.top = before, padding.bottom = after, line_spacing = 1.1))
tx <- function(x, ...) ftext(x, prop = tp(...))
doc <- read_docx()
PS <- page_size(orient = "portrait", width = 8.5, height = 11); PM <- page_mar(top = 0.6, bottom = 0.55, left = 0.75, right = 0.75, header = 0.3, footer = 0.3, gutter = 0)
doc <- body_set_default_section(doc, prop_section(page_size = PS, page_margins = PM))
add <- function(x) doc <<- body_add_fpar(doc, x)
titulo <- function(x) add(fpar(tx(x, 11, TRUE), fp_p = fp_par(padding.top = 11, padding.bottom = 5, border.bottom = fp_border(color = "#7F7F7F", width = 0.75))))
subt <- function(x) add(par_(tx(x, 10, TRUE), before = 7, after = 4))
parrafo <- function(...) add(par_(...))
bala <- function(neg, resto) add(fpar(tx("•  "), tx(neg, 10, TRUE), tx(resto), fp_p = fp_par(padding.left = 14, padding.bottom = 3.5, line_spacing = 1.1)))
nota <- function(x) add(par_(tx(x, 8.5, italic = TRUE), before = 3, after = 6))
tabla <- function(df, anchos, rojo = NULL, verde = NULL, izq = 1, negrita_ult = FALSE) {
  etiq <- names(df); df[] <- lapply(df, as.character); names(df) <- paste0("c", seq_along(df))
  ft <- flextable(df); ft <- do.call(set_header_labels, c(list(ft), setNames(as.list(etiq), names(df)))); ft <- font(ft, fontname = "Arial", part = "all"); ft <- fontsize(ft, size = 8.5, part = "all")
  ft <- bold(ft, part = "header"); ft <- bg(ft, bg = GRIS, part = "header"); ft <- align(ft, align = "center", part = "all")
  for (j in izq) ft <- align(ft, j = j, align = "left", part = "body")
  ft <- valign(ft, valign = "center", part = "all"); ft <- border_outer(ft, border = bd, part = "all"); ft <- border_inner(ft, border = bd, part = "all")
  ft <- padding(ft, padding.top = 2, padding.bottom = 2, padding.left = 4, padding.right = 4, part = "all"); ft <- line_spacing(ft, space = 1, part = "all")
  if (!is.null(rojo)) for (k in seq_len(nrow(rojo))) ft <- bg(ft, i = rojo[k, 1], j = rojo[k, 2], bg = ROJO)
  if (!is.null(verde)) for (k in seq_len(nrow(verde))) ft <- bg(ft, i = verde[k, 1], j = verde[k, 2], bg = VERDE)
  if (negrita_ult) ft <- bold(ft, i = nrow(df), part = "body")
  ft <- width(ft, width = anchos); doc <<- body_add_flextable(doc, ft, align = "left") }
celdas <- function(m) if (is.null(m) || !length(m)) NULL else matrix(m, ncol = 2, byrow = TRUE)

f_datos <- format(file.mtime(file.path(E, "hoja_base_kg.csv")), "%d/%m/%Y")
add(par_(tx("Auditoría de flota (demo, datos ficticios)", 9, color = GR), after = 2))
add(par_(tx(paste("PATRÓN DE COMPORTAMIENTO DE LA FLOTA INDUSTRIAL", ANIO), 14, TRUE), after = 3))
add(par_(tx(paste0("Palangre (LL) y polivalente (PO), por categoría y zona de pesca · Datos al ", f_datos, " · Informe del ", format(Sys.Date(), "%d/%m/%Y")), 9, color = GR), after = 8))

pv <- function(fl, zo, me, col = "Mediana") { x <- PT[PT$Flota == fl & PT$Zona == zo & PT$Medida == me, col]; if (length(x)) x else NA }
cf <- function(fl, ca, col) { x <- CF[CF$flota == fl & CF$cat == ca, col]; if (length(x)) x else NA }
peor <- function(fl, col, mayor = TRUE) { d <- CF[CF$flota == fl & is.finite(CF[[col]]), ]; if (!nrow(d)) return(NA); d$cat[if (mayor) which.max(d[[col]]) else which.min(d[[col]])] }
tot_f <- -sum(M$tanque_neto[!is.na(M$tanque_neto) & M$tanque_neto < -GRAVE_TANQUE]); tot_s <- sum(M$tanque_neto[!is.na(M$tanque_neto) & M$tanque_neto > GRAVE_TANQUE]); CF$tot <- CF$falt + CF$sobr; top2 <- head(CF[order(-CF$tot), ], 2)

# frases que se usan en el informe y en el resumen ejecutivo
ez <- function(fl, zo) sort(unique(M$estado[M$flota == fl & M$zona_p %in% zo & !is.na(M$estado)]))
e_car <- ez("PO", "Caribe"); e_atl <- setdiff(ez("PO", "Atlántico"), e_car)
TXT_FALCON <- if (length(e_car) == 1) paste0(" En PO, el Caribe es solo ", estado_txt(e_car), ": todas las faenas PO del Caribe salen de ", estado_txt(e_car),
    if (e_car %in% names(PUERTO)) paste0(" (", PUERTO[[e_car]]$n, ")") else "", if (length(e_atl)) paste0(", y las de ", lista(estado_txt(e_atl)), " van al Atlántico") else "",
    ". Por eso, en PO, comparar Caribe con Atlántico es también comparar ", estado_txt(e_car), " con el resto de los estados.") else
  if (length(e_car)) paste0(" Los PO que pescan en el Caribe salen de ", lista(estado_txt(e_car)), ".") else ""
frase_cat <- function(fl, nom) { a <- peor(fl, "p_ver"); b <- peor(fl, "p_ind", FALSE)
  if (is.na(a) || is.na(b)) return("")
  if (identical(a, b)) paste0("En ", nom, " la peor es la categoría ", a, " en las dos medidas: ", fmt(cf(fl, a, "p_ver")), " de cada 100 faenas tienen un registro imposible y solo cumple ",
    fmt(cf(fl, a, "p_ind")), " de cada 100 metas.") else
  paste0("En ", nom, " no hay una sola categoría peor: la ", a, " es la que más registros imposibles tiene (", fmt(cf(fl, a, "p_ver")), " de cada 100 faenas) y la ", b,
    " la que menos metas cumple (", fmt(cf(fl, b, "p_ind")), " de cada 100).") }
TXT_CAT <- paste0("Para cada categoría se miden dos cosas: cuántas de sus faenas tienen un registro imposible (fallan al menos una de las cinco pruebas del apartado 4) y cuántas de sus metas cumple (kg por faena, kg por lance, kg por día y litros por kg, según las metas de su categoría). ",
  frase_cat("LL", "palangre (LL)"), " ", frase_cat("PO", "polivalente (PO)"), " El detalle está en el apartado 3.")
TXT_INT <- paste0("La flota LL saca ", fmt(I26$tdp, 2), " t por día de pesca: el ", fmt(I26$tdp / REF70$t_dia * 100), " % de lo que sacaba la flota venezolana en 1970 y el ",
  fmt(I26$tdp / REFIS$t_dia * 100), " % de la referencia internacional. Gasta ", fmt(I26$ldp), " litros por día de pesca",
  if (I26$ldp >= REFIS$l_dia && I26$ldp <= REF70$l_dia) paste0(", dentro de lo normal (entre ", fmt(REFIS$l_dia), " y ", fmt(REF70$l_dia), "); por eso su litro por tonelada (", fmt(I26$lt),
    ") es alto por la baja captura, no por quemar más combustible") else paste0(" (referencias: ", fmt(REFIS$l_dia), " y ", fmt(REF70$l_dia), "), y ", fmt(I26$lt), " litros por tonelada"),
  " (apartado 5).")

titulo("1. Resultado en siete puntos")
bala("Caribe y Atlántico son dos patrones distintos. ", paste0("Un PO que pesca en el Caribe hace faenas de unos ", fmt(pv("PO", "Caribe", "Días de faena")), " días, llega a su primer lance en ",
  fmt(pv("PO", "Caribe", "Días hasta el primer lance"), 1), " días y gasta unos ", fmt(pv("PO", "Caribe", "Litros por día")), " litros por día (", fmt(pv("PO", "Caribe", "Litros por faena")),
  " L por faena). Uno que va al Atlántico hace faenas de ", fmt(pv("PO", "Atlántico", "Días de faena")), " días, tarda ", fmt(pv("PO", "Atlántico", "Días hasta el primer lance"), 1),
  " días en llegar a pescar y gasta ", fmt(pv("PO", "Atlántico", "Litros por día")), " litros por día (", fmt(pv("PO", "Atlántico", "Litros por faena")), " L por faena): ",
  fmt(pv("PO", "Atlántico", "Litros por día") / pv("PO", "Caribe", "Litros por día"), 1), " veces más por día y ", fmt(pv("PO", "Atlántico", "Litros por faena") / pv("PO", "Caribe", "Litros por faena"), 1),
  " veces más por faena.", TXT_FALCON, " En LL la diferencia también es clara: ", fmt(pv("LL", "Caribe", "Litros por día")), " contra ", fmt(pv("LL", "Atlántico", "Litros por día")),
  " litros por día. Por eso cada faena se compara solo con las de su misma flota y zona."))
bala("Se fija un límite por flota y zona. ", paste0("Una faena que supere el límite de litros por día o el de litros por kg de su flota y zona debe justificarse (apartado 2). Hoy hay ", N$sobre, " faenas en ese caso."))
bala("Categorías con peor comportamiento. ", TXT_CAT)
bala("Pruebas de verificación: ", "son cinco controles que no dependen de promedios ni de comparar con otros buques, sino de cuentas y de física: (1) cuadre del tanque, (2) llegada repetida, (3) velocidad imposible, (4) misma posición en varios días y (5) lances fuera de las fechas de la faena. Si una faena falla una de ellas, el registro es imposible tal como está declarado (apartado 4).")
bala("Litros sin explicar: ", paste0(fmt(tot_f), " L faltan y ", fmt(tot_s), " L sobran en los tanques, después de descontar el consumo en puerto. ",
  paste(top2$flota, top2$cat, collapse = " y "), " concentran ", fmt(sum(top2$tot) / max(tot_f + tot_s, 1) * 100), " %."))
bala("Comparación con 1970 y con la referencia internacional (palangre): ", TXT_INT)
bala("Buques a revisar: ", paste0(nrow(P1), " con combustible sin explicar, ", nrow(P2), " con registros de lances imposibles en dos o más faenas y ", nrow(P3), " que superan un límite en dos o más faenas (apartado 7)."))

titulo("2. Patrón por flota y zona de pesca")
parrafo(tx(paste0("El patrón se calculó con ", N$base, " faenas que pasan las cinco pruebas de verificación y tienen zona conocida por la posición de sus lances y no son Mixtas (las faenas que pescaron en el Caribe y en el Atlántico se revisan en las fichas). Así, los registros imposibles no contaminan la referencia.")))
parrafo(tx("Cómo se lee la tabla. ", bold = TRUE), tx(paste0("El rango normal es lo que hace la mitad central de las faenas del grupo: si se ordenan de menor a mayor, de cada 4 faenas una queda por debajo del rango, dos dentro y una por encima. Los límites de litros por día y de litros por kg son el valor que solo superó 1 de cada 10 faenas del grupo; por encima de cualquiera de los dos, la faena debe justificarse. Ejemplo: un PO del Caribe gasta normalmente entre ",
  fmt(pv("PO", "Caribe", "Litros por día", "P25")), " y ", fmt(pv("PO", "Caribe", "Litros por día", "P75")), " litros por día, y su límite es ", fmt(pv("PO", "Caribe", "Litros por día", "Limite")),
  "; en litros por kg, su límite es ", fmt(pv("PO", "Caribe", "Litros por kg", "Limite"), 1), ".")))
GZ <- unique(PT[, c("Flota", "Zona", "Faenas", "Buques")]); GZ <- GZ[order(GZ$Flota, -xtfrm(GZ$Zona == "Caribe")), ]
TP <- data.frame(Medida = c(vapply(MET, `[`, "", 2), "Límite de litros por día", "Límite de litros por kg"), stringsAsFactors = FALSE)
for (k in seq_len(nrow(GZ))) { fl <- GZ$Flota[k]; zo <- GZ$Zona[k]
  TP[[paste0(fl, " · ", zo, " (", GZ$Faenas[k], " faenas, ", GZ$Buques[k], " buques)")]] <- c(vapply(MET, function(m) {
    r <- PT[PT$Flota == fl & PT$Zona == zo & PT$Medida == m[2], ]; paste(fmt(r$P25, r$dec), "–", fmt(r$P75, r$dec)) }, ""),
    fmt(pv(fl, zo, "Litros por día", "Limite")), fmt(pv(fl, zo, "Litros por kg", "Limite"), 1)) }
names(TP)[1] <- "Rango normal"
nr <- nrow(TP); tabla(TP, c(1.9, rep(5.1 / (ncol(TP) - 1), ncol(TP) - 1)), rojo = celdas(as.vector(t(expand.grid(c(nr - 1, nr), 2:ncol(TP))))))
peq <- GZ[GZ$Faenas < 10 | GZ$Buques < 6, ]
nota(paste0(if (nrow(peq)) paste0("Patrones con pocas faenas o buques (", paste0(peq$Flota, " ", peq$Zona, ": ", peq$Faenas, " faenas, ", peq$Buques, " buques", collapse = "; "), "): son provisionales hasta tener más datos. ") else "",
  "Días hasta el primer lance: desde la fecha de zarpe (sin hora) hasta el primer lance registrado."))
parrafo(tx("Regla propuesta: ", bold = TRUE), tx(paste0("toda faena que supere el límite de litros por día o el de litros por kg de su flota y zona debe ser justificada por el armador. Con los datos actuales, ",
  N$sobre, " faenas de ", N$faenas, " superan alguno de los dos (en rojo, el que supera):")))
if (nrow(SL)) {
  TS <- data.frame(Embarcación = SL$EMBARCACION, Flota = SL$flota, Cat. = SL$cat, Zona = SL$zona_p, Zarpe = format(SL$z, "%d/%m"), `Litros por día` = fmt(SL$L_dia), `Límite L/día` = fmt(SL$lim_dia),
    `Litros por kg` = fmt(SL$L_kg, 1), `Límite L/kg` = fmt(SL$lim_kg, 1), check.names = FALSE)
  tabla(TS, c(1.6, 0.45, 0.45, 0.8, 0.6, 0.8, 0.75, 0.8, 0.75), rojo = celdas(c(rbind(which(SL$sobre_dia), rep(6, sum(SL$sobre_dia))), rbind(which(SL$sobre_kg), rep(8, sum(SL$sobre_kg))))))
  nota(paste0(sum(SL$flota == "LL" & SL$cat == "I"), " de estas ", N$sobre, " faenas son de LL categoría I, que tiene los motores más grandes. Cuando haya más faenas por categoría, conviene fijar el límite también por categoría.")) }

titulo("3. Comparación entre categorías")
TC <- data.frame(`Flota y categoría` = paste(CF$flota, CF$cat), Faenas = CF$Faenas, Buques = CF$Buques, `Indicadores cumplidos` = paste(fmt(CF$p_ind), "%"),
  `Faenas que fallan una prueba de verificación` = paste(fmt(CF$p_ver), "%"), `Faenas sobre algún límite` = paste(fmt(CF$p_sobre), "%"),
  `Litros que faltan` = ifelse(CF$falt > 0, fmt(CF$falt), "—"), `Litros que sobran` = ifelse(CF$sobr > 0, fmt(CF$sobr), "—"), check.names = FALSE)
r_ <- c(); v_ <- c()
for (i in seq_len(nrow(CF))) { if (isTRUE(CF$p_ind[i] < 35)) r_ <- c(r_, i, 4); if (isTRUE(CF$p_ind[i] >= 50)) v_ <- c(v_, i, 4)
  if (isTRUE(CF$p_ver[i] >= 40)) r_ <- c(r_, i, 5); if (isTRUE(CF$p_ver[i] < 10)) v_ <- c(v_, i, 5); if (isTRUE(CF$p_sobre[i] >= 15)) r_ <- c(r_, i, 6) }
tabla(TC, c(0.8, 0.55, 0.55, 0.9, 1.05, 0.95, 0.95, 0.95), rojo = celdas(r_), verde = celdas(v_))
nota(paste0("Indicadores: metas de su categoría (kg por faena, kg por lance, kg por día y litros por kg). Faenas sobre algún límite: superan el de litros por día o el de litros por kg de su flota y zona. Litros que faltan o sobran: más de ",
  fmt(GRAVE_TANQUE), " L sin explicar en el tanque, después de descontar ", CONSUMO_PUERTO, " L por día en tierra. Verde: mejor comportamiento; rojo: peor."))
for (fl in c("LL", "PO")) { nom <- if (fl == "LL") "Palangre: " else "Polivalente: "
  bala(nom, paste0("la categoría con más faenas que fallan una prueba de verificación es la ", peor(fl, "p_ver"), " (", fmt(cf(fl, peor(fl, "p_ver"), "p_ver")), " %), y la que menos, la ",
    peor(fl, "p_ver", FALSE), " (", fmt(cf(fl, peor(fl, "p_ver", FALSE), "p_ver")), " %). La que menos indicadores cumple es la ", peor(fl, "p_ind", FALSE), " (",
    fmt(cf(fl, peor(fl, "p_ind", FALSE), "p_ind")), " %)", if (isTRUE(cf(fl, peor(fl, "p_sobre"), "p_sobre") > 0)) paste0(", y la que más faenas tiene sobre algún límite, la ", peor(fl, "p_sobre"), " (",
    fmt(cf(fl, peor(fl, "p_sobre"), "p_sobre")), " %).") else ". Ninguna categoría tiene faenas sobre el límite.")) }

titulo("4. Pruebas de verificación del registro")
parrafo(tx("Son cinco controles de cuentas y de física: no dependen de promedios ni de comparar con otros buques. Si una faena falla uno, el registro es imposible tal como está declarado y el buque debe explicarlo."))
TV <- data.frame(Prueba = c("1. Cuadre del tanque", "2. Llegada repetida", "3. Velocidad imposible", "4. Misma posición en varios días", "5. Lances fuera de fechas"),
  `Qué demuestra` = c(paste0("Zarpó con más combustible del que tenía más lo suministrado, o le faltan más de ", fmt(GRAVE_TANQUE), " L después de descontar ", CONSUMO_PUERTO, " L por cada día en tierra."),
    "Declara llegar con exactamente lo mismo que en la faena anterior, tras consumir combustible.",
    paste0("Para llegar del puerto al primer lance, volver del último lance o pasar de un lance a otro en el tiempo registrado, habría tenido que navegar a más de ", VMAX_PUERTO, " nudos (puerto) o ", VMAX_LANCES, " nudos (entre lances)."),
    paste0("La misma coordenada exacta en lances de ", DIAS_POS_REPETIDA, " o más días distintos."), "Lances registrados antes del zarpe o después de la llegada."),
  `Faenas evaluadas` = c(N$tq_eval, N$tq_eval, N$vel_eval, N$vel_eval, N$vel_eval), `Faenas que fallan` = c(N$tq, N$lr, N$vel, N$pos, N$fec), check.names = FALSE)
tabla(TV, c(1.75, 3.25, 1, 1), rojo = celdas(c(1, 4, 2, 4, 3, 4, 4, 4, 5, 4)), izq = 1:2)
ej <- if (nrow(EV)) EV[grepl("^Lance", EV$Tramo) & EV$Horas >= 1 & EV$Millas <= 500, ] else EV   # evita errores de carga de coordenadas
ej <- if (nrow(ej)) ej[which.max(ej$Millas), ] else NULL
nota(paste0(if (!is.null(ej)) paste0("Ejemplo de velocidad imposible: un buque registra dos lances separados por ", fmt(ej$Millas), " millas con ", fmt(ej$Horas, 1),
  " horas de diferencia; tendría que haber navegado a ", fmt(ej$Nudos, 1), " nudos. ") else "",
  "Como referencia, la mitad de los buques tarda en llegar a su primer lance a una velocidad media de ", fmt(N$vida50, 1), " nudos, y 99 de cada 100 por debajo de ", fmt(N$vida99, 1),
  ". Las distancias se miden en línea recta, que es más corta que la ruta real: la prueba favorece al buque."))

titulo("5. Palangre: comparación con 1970 y con la referencia internacional")
parrafo(tx(paste0("Para saber si el comportamiento de la flota LL es normal, se compara con el estudio de la flota atunera venezolana de 1970 (FAO) y con el estudio internacional de combustible del palangre (ISSF). Se comparan medidas por día de pesca y por tonelada, que no dependen del tamaño de la flota. Las fuentes y las páginas exactas están al final del informe.")))
rj <- function(cond, i) if (isTRUE(cond)) c(i, 4) else NULL
TI <- data.frame(Medida = c("Muestra", "Tamaño y potencia", "Especie principal", "Duración media del viaje", "Días de pesca por viaje", "Captura media por viaje",
    "Captura por día de pesca", "Combustible por día de pesca", "Litros por tonelada", "Actividad por barco y año"),
  `Venezuela 1970 (FAO, 1971)` = c("Flota de unos 40 barcos; el dato de combustible es de 1 barco", "30 a 300 TRB; el barco del ejemplo: 180 TRB y 500 HP", "Atún, 91 %", "29,7 días",
    "17,3 días (58 % del viaje)", "22,6 t (flota); 40 t (barco del ejemplo)", "1,30 t (flota); 1,14 t (ejemplo)", "≈ 2.290 L (ejemplo)", "≈ 2.000 (ejemplo)",
    "Se recomendaban 250 días de pesca o más y de 4 a 8 viajes"),
  `Internacional 2009 (ISSF, 2012)` = c("8 barcos", "89 a 154 TRB (HP no informado)", "Albacora, 100 %", "—", "—", "—", "1,03 t (0,98 a 1,20)", "≈ 1.100 L", "1.069 (884 a 1.135)", "50 a 56 días de pesca de atún"),
  x = c(paste0(I26$bu, " barcos, ", I26$fa, " faenas (", I26$fl, " con lances)"), paste0("Motores propulsores: mediana ", fmt(I26$hp), " HP (", fmt(I26$hp1), " a ", fmt(I26$hp3), ")"), I26$esp,
    paste(fmt(I26$dur, 1), "días"), paste0(fmt(I26$dp, 1), " días (", fmt(I26$pdp), " % del viaje)"), paste(fmt(I26$tv, 1), "t"), paste(fmt(I26$tdp, 2), "t"),
    paste("≈", fmt(I26$ldp), "L"), fmt(I26$lt), paste0(fmt(I26$b_dp), " días de pesca, ", fmt(I26$b_f), " faenas, ", fmt(I26$b_t, 1), " t (enero a ", MESES[I26$meses], ", mediana)")),
  check.names = FALSE, stringsAsFactors = FALSE)
names(TI)[4] <- paste("Flota LL", ANIO, "(Hoja Base y Sirena)")
tabla(TI, c(1.45, 1.95, 1.55, 2.05), izq = 1:4, rojo = celdas(c(rj(I26$tv < 22.6, 6), rj(I26$tdp < REFIS$t_dia, 7), rj(I26$ldp > REF70$l_dia, 8), rj(I26$lt > 1.5 * REFIS$l_t, 9), rj(I26$b_dp < 50, 10))))
nota(paste0("Cálculos propios a partir de cada fuente. 1970: captura por viaje = 0,76 t por día × 29,7 días; captura por día de pesca = 22,6 t ÷ 17,3 días; combustible del ejemplo = 80.000 L ÷ 35 días de pesca. ",
  "ISSF: toneladas de palangre (453 t) ÷ días de pesca de los 8 barcos (441); combustible = 453 t × 1.069 L/t ÷ 441 días. ", ANIO, ": días de pesca = días con al menos un lance; solo faenas con lances (",
  I26$fl, "), que son las que tienen días de pesca; combustible y litros por tonelada con las ", I26$n2, " que además tienen consumo y descarga; con todas las faenas, el litro por tonelada es ", fmt(I26$lt_all), ". En rojo: peor que las referencias."))
subt("Conclusiones")
bala(if (abs(I26$pdp - REF70$pct_pesca) <= 5) "La forma de trabajar no cambió. " else "La forma de trabajar cambió. ",
  paste0("En 1970 el barco pescaba el ", REF70$pct_pesca, " % de los días del viaje y en ", ANIO, " el ", fmt(I26$pdp), " %; el resto es navegación y búsqueda de carnada."))
bala(if (I26$tdp < REFIS$t_dia) "El problema central es la captura por día de pesca. " else "La captura por día de pesca está al nivel de la referencia. ",
  paste0("La flota de ", ANIO, " saca ", fmt(I26$tdp, 2), " t por día de pesca: el ", fmt(I26$tdp / REF70$t_dia * 100), " % de lo que sacaba en 1970 y el ", fmt(I26$tdp / REFIS$t_dia * 100), " % de la referencia internacional."))
dentro <- I26$ldp >= REFIS$l_dia && I26$ldp <= REF70$l_dia
bala(if (dentro) "El combustible por día de pesca no es anormal para la flota en su conjunto. " else if (I26$ldp > REF70$l_dia) "El combustible por día de pesca está por encima de las referencias. " else "El combustible por día de pesca está por debajo de las referencias. ",
  paste0("Los ", fmt(I26$ldp), " L de ", ANIO, if (dentro) " están entre" else " se comparan con", " los ", fmt(REF70$l_dia), " del barco de 1970 y los ", fmt(REFIS$l_dia), " de ISSF, con motores de ", fmt(I26$hp),
    " HP de mediana. Esto no quita los problemas de tanque detectados en buques concretos (apartado 4)."))
bala(if (dentro) "El alto litro por tonelada se explica por la baja captura. " else "Litro por tonelada. ",
  paste0(fmt(I26$lt), " L/t es ", fmt(I26$lt / REF70$l_t, 1), " veces lo de 1970 y ", fmt(I26$lt / REFIS$l_t, 1), " veces la referencia internacional",
    if (dentro) ", porque se desembarca menos pescado por cada día de pesca, no porque se queme más combustible por día." else "."))
bala(if (I26$b_dp < REF70$dias_ano / 2) "La flota trabaja pocos días. " else "Actividad por barco. ",
  paste0("La mitad de los barcos LL registró ", fmt(I26$b_dp), " días de pesca o menos en ", I26$meses, " meses. En 1970 se consideraban necesarios ", REF70$dias_ano, " días o más al año para que la pesca fuera rentable."))
nota("Límites de la comparación: el dato de combustible de 1970 es de un solo barco, de la clase más grande (180 TRB y 500 HP). El de ISSF son 8 barcos de albacora en otros océanos, y los propios autores lo consideran poco confiable. En ISSF los días de pesca son de todo el año 2009 por barco; en 1970 y en el año actual se miden por viaje. Por eso se comparan las medidas por día de pesca y no los totales.")

titulo("6. Recomendaciones y límites")
bala("Adoptar los límites del apartado 2 ", "como referencia de la Dirección y exigir justificación a toda faena que los supere.")
bala("Combustible: ", "a los buques con combustible sin explicar, solicitar los soportes de suministro y el registro de combustible a bordo.")
bala("Registros de lances: ", "a los buques con registros imposibles, solicitar la bitácora y el registro del GPS de esas faenas.")
bala("Límites: ", "una prueba fallida demuestra que el registro es imposible, no quién lo causó ni por qué (puede ser error de carga). Las faenas sin lances no tienen zona ni pruebas de velocidad. CA no se incluye por tener muy pocas faenas.")

titulo("7. Buques a revisar")
subt(paste0("Combustible sin explicar (", nrow(P1), " buques)"))
if (nrow(P1)) { otras <- vapply(seq_len(nrow(P1)), function(i) { x <- c(if (P1$f_reg[i] > 0) paste0(P1$f_reg[i], " faena(s) con registro imposible"), if (P1$f_pat[i] > 0) paste0(P1$f_pat[i], " sobre algún límite"),
    if (P1$falt[i] == 0 && P1$sobr[i] == 0) "llegada repetida"); if (length(x)) paste(x, collapse = "; ") else "—" }, "")
  tabla(data.frame(Embarcación = P1$Embarcación, Flota = P1$Flota, Cat. = P1$Cat, `Litros que faltan` = ifelse(P1$falt > 0, fmt(P1$falt), "—"), `Litros que sobran` = ifelse(P1$sobr > 0, fmt(P1$sobr), "—"),
    `Otras señales` = otras, check.names = FALSE), c(1.6, 0.55, 0.55, 1.1, 1.1, 2.1), izq = c(1, 6))
  nota("Ordenados por litros sin explicar. Un sobrante no se explica con días en tierra: solo con un suministro no registrado.") }
subt(paste0("Registros de lances imposibles en dos o más faenas (", nrow(P2), " buques)"))
if (nrow(P2)) tabla(data.frame(Embarcación = P2$Embarcación, Flota = P2$Flota, Cat. = P2$Cat, `Faenas con registro imposible` = paste(P2$f_reg, "de", P2$Faenas),
  `Velocidad imposible` = ifelse(P2$f_vel > 0, P2$f_vel, "—"), `Misma posición` = ifelse(P2$f_pos > 0, P2$f_pos, "—"), Fechas = ifelse(P2$f_fec > 0, P2$f_fec, "—"), check.names = FALSE),
  c(1.6, 0.55, 0.55, 1.15, 1.05, 1.05, 1.05))
subt(paste0("Sobre el límite en dos o más faenas (", nrow(P3), " buques)"))
if (nrow(P3)) parrafo(tx(paste0(paste0(P3$Embarcación, " (", P3$Flota, " ", P3$Cat, ", ", P3$f_pat, " de ", P3$Faenas, " faenas)", collapse = "; "), ".")))
parrafo(tx(paste0("Otros ", nrow(OBS), " buques tienen una sola faena con un registro imposible. Se dejan en observación; el detalle está en el archivo de respaldo.")))

titulo("Fuentes")
f_lan <- format(file.mtime(file.path(E, "lances_limpios.csv")), "%d/%m/%Y")
parrafo(tx(paste0("Hoja Base de Google Sheets (", f_datos, "), lances de Sirena (", f_lan, "), formulario de HP totales y metas por categoría. Respaldo con el detalle por faena: Patron_flota_respaldo_", HOY, ".xlsx."), 9))
if (length(HB_CALC)) parrafo(tx(paste0("La Hoja Base se descargó sin datos en las columnas calculadas (", paste(HB_CALC, collapse = ", "), "). Para este informe se calcularon así: días = fecha de llegada − fecha de zarpe; consumo = combustible de salida − combustible de llegada; estado = catálogo de buques."), 9))
parrafo(tx("Mihara, T. y R. C. Griffiths. 1971. La flota atunera venezolana. Proyecto MAC-PNUD-FAO, Informe Técnico Nº 26, Caracas. Tabla 4 (p. 14), Tabla 5 (p. 16), costo de operación y viaje típico (p. 17).", 9))
parrafo(tx("Tyedmers, P. y R. Parker. 2012. Fuel consumption and greenhouse gas emissions from global tuna fisheries: a preliminary assessment. ISSF Technical Report 2012-03. Tablas 1 y 2 (p. 9), Tabla 4 (p. 11) y Tabla 5 (p. 12).", 9))
guardar <- function(d, arch) {
  if (file.exists(arch) && !file.remove(arch)) stop("El Word ", basename(arch), " está abierto. Ciérralo y vuelve a correr.")
  invisible(print(d, target = arch))
  tmp <- tempfile("docx_"); invisible(unpack_folder(arch, tmp)); fx <- file.path(tmp, "word", "document.xml")
  x <- readLines(fx, encoding = "UTF-8", warn = FALSE); x <- gsub('w:line="([0-9]+)"(?! w:lineRule)', 'w:line="\\1" w:lineRule="auto"', x, perl = TRUE)
  writeLines(x, fx, useBytes = TRUE); invisible(file.remove(arch)); invisible(pack_folder(tmp, arch)); unlink(tmp, recursive = TRUE) }
doc <- set_doc_properties(doc, title = paste("Patrón de comportamiento de la flota", ANIO), creator = "Auditoría de flota (demo, datos ficticios)")
arch_w <- file.path(OUT, paste0("Patron_flota_", HOY, ".docx")); guardar(doc, arch_w)

# ---------------- RESUMEN EJECUTIVO (Word aparte) ---------------------------
sin_ap <- function(x) gsub(" \\(apartados? [0-9]+\\)", "", x)
doc <- read_docx(); doc <- body_set_default_section(doc, prop_section(page_size = PS, page_margins = PM))
add(par_(tx("Auditoría de flota (demo, datos ficticios)", 9, color = GR), after = 2))
add(par_(tx("RESUMEN EJECUTIVO", 14, TRUE), after = 1))
add(par_(tx(paste("Patrón de comportamiento de la flota industrial", ANIO), 11, TRUE), after = 3))
add(par_(tx(paste0("Palangre (LL) y polivalente (PO) · Datos al ", f_datos, " · Informe del ", format(Sys.Date(), "%d/%m/%Y")), 9, color = GR), after = 8))
titulo("Qué se midió")
parrafo(tx(paste0("Se revisaron ", N$faenas, " faenas de palangre (LL) y polivalente (PO) de enero a ", MESES[I26$meses], " de ", ANIO,
  ", con la Hoja Base y los lances de Sirena. Cada faena se compara solo con las de su misma flota y zona de pesca (Caribe o Atlántico) y pasa por cinco pruebas de verificación que demuestran si el registro es posible. La flota LL se compara además con la flota venezolana de 1970 (FAO) y con la referencia internacional del palangre (ISSF).")))
titulo("Resultados")
bala("Dos patrones distintos. ", paste0("Un PO del Caribe gasta unos ", fmt(pv("PO", "Caribe", "Litros por día")), " litros por día y uno del Atlántico ", fmt(pv("PO", "Atlántico", "Litros por día")),
  " (", fmt(pv("PO", "Atlántico", "Litros por día") / pv("PO", "Caribe", "Litros por día"), 1), " veces más).", TXT_FALCON, " En LL: ", fmt(pv("LL", "Caribe", "Litros por día")), " contra ",
  fmt(pv("LL", "Atlántico", "Litros por día")), " litros por día."))
bala("Límites por flota y zona. ", paste0("Toda faena que supere el límite de litros por día o el de litros por kg de su grupo debe justificarse. Hoy hay ", N$sobre, " de ", N$faenas, " faenas en ese caso."))
TL <- data.frame(`Flota y zona` = paste(GZ$Flota, "·", GZ$Zona), Faenas = GZ$Faenas,
  `Litros por día (normal)` = vapply(seq_len(nrow(GZ)), function(k) paste(fmt(pv(GZ$Flota[k], GZ$Zona[k], "Litros por día", "P25")), "–", fmt(pv(GZ$Flota[k], GZ$Zona[k], "Litros por día", "P75"))), ""),
  `Límite litros por día` = vapply(seq_len(nrow(GZ)), function(k) fmt(pv(GZ$Flota[k], GZ$Zona[k], "Litros por día", "Limite")), ""),
  `Límite litros por kg` = vapply(seq_len(nrow(GZ)), function(k) fmt(pv(GZ$Flota[k], GZ$Zona[k], "Litros por kg", "Limite"), 1), ""), check.names = FALSE)
tabla(TL, c(1.7, 0.8, 1.6, 1.45, 1.45))
nota(paste0(if (nrow(peq)) paste0("Patrones provisionales por tener pocas faenas o buques (", paste0(peq$Flota, " ", peq$Zona, ": ", peq$Faenas, " faenas, ", peq$Buques, " buques", collapse = "; "), "): su límite es orientativo hasta tener más datos. ") else "",
  "No entran al patrón las ", sum(M$zona_p %in% "Mixta"), " faenas con lances en el Caribe y en el Atlántico (zona Mixta); se revisan en las fichas de cada buque."))
nf <- sum(M$n_ver > 0)
bala("Registros imposibles. ", paste0(nf, " de ", N$faenas, " faenas (", fmt(nf / N$faenas * 100), " %) fallan al menos una de las cinco pruebas: tanque que no cuadra (", N$tq, "), llegada repetida (", N$lr,
  "), velocidad imposible (", N$vel, "), misma posición en varios días (", N$pos, ") y lances fuera de fechas (", N$fec, ")."))
bala("Litros sin explicar. ", paste0(fmt(tot_f), " L faltan y ", fmt(tot_s), " L sobran en los tanques, después de descontar el consumo en puerto."))
bala("Categorías. ", paste(frase_cat("LL", "palangre (LL)"), frase_cat("PO", "polivalente (PO)")))
bala("Comparación con 1970 y con la referencia internacional. ", sin_ap(TXT_INT))
nom5 <- function(x, n = 8) if (length(x) > n) paste0(lista(head(x, n)), " y otros ", length(x) - n) else lista(x)
bala("Buques a revisar. ", paste0(nrow(P1), " con combustible sin explicar", if (nrow(P1)) paste0(" (", nom5(P1$Embarcación), ")") else "", "; ", nrow(P2), " con registros de lances imposibles en dos o más faenas",
  if (nrow(P2)) paste0(" (", lista(P2$Embarcación), ")") else "", "; ", nrow(P3), " sobre el límite en dos o más faenas", if (nrow(P3)) paste0(" (", lista(P3$Embarcación), ")") else "", "."))
titulo("Decisiones que se proponen")
bala("Adoptar los límites por flota y zona ", "como referencia de la Dirección y exigir justificación a toda faena que los supere.")
if (nrow(P1)) bala("Combustible: ", paste0("solicitar a los ", nrow(P1), " buques con combustible sin explicar los soportes de suministro y el registro de combustible a bordo."))
if (nrow(P2)) bala("Registros de lances: ", paste0("solicitar a los ", nrow(P2), " buques con registros imposibles la bitácora y el registro del GPS de esas faenas."))
if (I26$tdp < REFIS$t_dia) bala("Captura de la flota LL: ", "su baja captura por día de pesca, frente a 1970 y a la referencia internacional, es el punto a explicar; el combustible por día de pesca debe evaluarse junto con la captura.")
if (length(HB_CALC)) bala("Hoja Base: ", paste0("restituir las fórmulas de las columnas ", lista(HB_CALC), ", que hoy vienen vacías."))
nota(paste0("Alcance: una prueba fallida demuestra que el registro es imposible tal como está declarado, no quién lo causó ni por qué (puede ser un error de carga). El detalle está en Patron_flota_", HOY,
  ".docx y en el respaldo Patron_flota_respaldo_", HOY, ".xlsx. Fuentes de la comparación: FAO (Mihara y Griffiths, 1971, Informe Técnico Nº 26) e ISSF (Tyedmers y Parker, 2012, Technical Report 2012-03)."))
doc <- set_doc_properties(doc, title = paste("Resumen ejecutivo del patrón de comportamiento", ANIO), creator = "Auditoría de flota (demo, datos ficticios)")
arch_r <- file.path(OUT, paste0("Resumen_ejecutivo_patron_", HOY, ".docx")); guardar(doc, arch_r)

# ---------------- EXCEL DE RESPALDO -------------------------------------
wb <- createWorkbook(creator = "Auditoría de flota (demo, datos ficticios)")
cab <- createStyle(fontName = "Arial", fontSize = 10, textDecoration = "bold", fgFill = GRIS, wrapText = TRUE, valign = "center", halign = "center", border = "TopBottomLeftRight", borderColour = "#A6A6A6")
cuerpo <- createStyle(fontName = "Arial", fontSize = 10, border = "TopBottomLeftRight", borderColour = "#A6A6A6")
rojo_st <- createStyle(fgFill = ROJO); n0 <- createStyle(numFmt = "#,##0"); n1 <- createStyle(numFmt = "#,##0.0"); fe <- createStyle(numFmt = "dd/mm/yyyy")
hoja <- function(nom, titulo, df, f0 = NULL, f1 = NULL, fechas = NULL, rojo = NULL, anchos = NULL) {
  if (!ncol(df)) df <- data.frame(`Sin casos` = character(0), check.names = FALSE)
  if (!is.null(anchos) && length(anchos) != ncol(df)) anchos <- NULL
  addWorksheet(wb, nom); writeData(wb, nom, titulo, startRow = 1); addStyle(wb, nom, createStyle(fontName = "Arial", textDecoration = "bold"), 1, 1)
  writeData(wb, nom, df, startRow = 3, headerStyle = cab)
  if (nrow(df)) { filas <- 4:(nrow(df) + 3)
    addStyle(wb, nom, cuerpo, rows = filas, cols = seq_along(df), gridExpand = TRUE)
    for (c in f0) addStyle(wb, nom, n0, rows = filas, cols = match(c, names(df)), stack = TRUE)
    for (c in f1) addStyle(wb, nom, n1, rows = filas, cols = match(c, names(df)), stack = TRUE)
    for (c in fechas) addStyle(wb, nom, fe, rows = filas, cols = match(c, names(df)), stack = TRUE)
    for (c in rojo) { r <- which(df[[c]] == "Sí"); if (length(r)) addStyle(wb, nom, rojo_st, rows = r + 3, cols = match(c, names(df)), stack = TRUE) } }
  setRowHeights(wb, nom, 3, 45); freezePane(wb, nom, firstActiveRow = 4, firstActiveCol = 2)
  setColWidths(wb, nom, seq_along(df), if (is.null(anchos)) pmax(10, pmin(40, nchar(names(df)) + 2)) else anchos) }
si <- function(x) ifelse(x, "Sí", "")
PTx <- PT[, c("Flota", "Zona", "Faenas", "Buques", "Medida", "P25", "Mediana", "P75", "Limite")]
names(PTx) <- c("Flota", "Zona", "Faenas", "Buques", "Medida", "Rango normal desde", "Mediana", "Rango normal hasta", "Límite (vinculante en litros por día y litros por kg)")
hoja("Patrón", "Patrón por flota y zona. Rango normal: la mitad central de las faenas. Límite: solo 1 de cada 10 faenas gastó más.", PTx, f1 = names(PTx)[6:9], anchos = c(8, 11, 8, 8, 28, 12, 12, 12, 18))
hoja("Sobre el límite", "Faenas por encima del límite de litros por día o de litros por kg de su flota y zona",
  data.frame(Embarcación = SL$EMBARCACION, Flota = SL$flota, Categoría = SL$cat, Zona = SL$zona_p, Zarpe = SL$z, Llegada = SL$ll, Días = SL$dias, `Litros consumidos` = SL$cons,
    `Litros por día` = SL$L_dia, `Límite L/día` = SL$lim_dia, `Supera L/día` = si(SL$sobre_dia), `Kg descargados` = SL$kg, `Litros por kg` = SL$L_kg, `Límite L/kg` = SL$lim_kg, `Supera L/kg` = si(SL$sobre_kg), check.names = FALSE),
  f0 = c("Litros consumidos", "Litros por día", "Límite L/día", "Kg descargados"), f1 = c("Litros por kg", "Límite L/kg"), fechas = c("Zarpe", "Llegada"), rojo = c("Supera L/día", "Supera L/kg"))
cfx <- function(D, z = FALSE) { x <- data.frame(Flota = D$flota, stringsAsFactors = FALSE); if (z) x$Zona <- D$zona_p
  cbind(x, data.frame(Categoría = D$cat, Faenas = D$Faenas, Buques = D$Buques, `Faenas sobre algún límite` = D$sobre, `Faenas que fallan una prueba de verificación` = D$ver,
    `Indicadores cumplidos` = D$ic, `Indicadores evaluados` = D$ie, `Litros que faltan (>2.000)` = D$falt, `Litros que sobran (>2.000)` = D$sobr,
    `Litros por día (mediana)` = D$L_dia, `Litros por kg (mediana)` = D$L_kg, `% sobre algún límite` = round(D$p_sobre), `% falla prueba de verificación` = round(D$p_ver), `% indicadores` = round(D$p_ind), check.names = FALSE)) }
hoja("Categorías", "Comparación entre categorías (toda la flota)", cfx(CF), f0 = c("Litros que faltan (>2.000)", "Litros que sobran (>2.000)", "Litros por día (mediana)"), f1 = "Litros por kg (mediana)")
hoja("Categorías por zona", "Categorías dentro de cada flota y zona (varios grupos tienen pocas faenas)", cfx(CZ, TRUE), f0 = c("Litros que faltan (>2.000)", "Litros que sobran (>2.000)", "Litros por día (mediana)"), f1 = "Litros por kg (mediana)")
bx <- function(D, g) if (nrow(D)) data.frame(Grupo = g, Embarcación = D$Embarcación, Flota = D$Flota, Categoría = D$Cat, Faenas = D$Faenas, `Faenas con combustible sin explicar` = D$f_comb,
  `Litros que faltan` = D$falt, `Litros que sobran` = D$sobr, `Faenas con registro de lances imposible` = D$f_reg, `Velocidad imposible` = D$f_vel, `Misma posición` = D$f_pos, Fechas = D$f_fec,
  `Faenas sobre el límite` = D$f_pat, check.names = FALSE) else NULL
BR <- rbind(bx(P1, "1. Combustible sin explicar"), bx(P2, "2. Registro de lances imposible en 2 o más faenas"), bx(P3, "3. Sobre el límite en 2 o más faenas"), bx(OBS, "Observación: 1 faena con registro imposible"))
hoja("Buques a revisar", "Buques a revisar", BR, f0 = c("Litros que faltan", "Litros que sobran"), anchos = c(42, 20, 7, 10, 8, 14, 12, 12, 14, 11, 10, 8, 12))
hoja("Velocidad imposible", paste0("Tramos con velocidad imposible (puerto: más de ", VMAX_PUERTO, " nudos; entre lances: más de ", VMAX_LANCES, " nudos y ", MILLAS_MIN_SALTO, " millas o más). Distancia en línea recta."),
  EV, f0 = "Millas", f1 = c("Horas", "Nudos"), fechas = c("Zarpe", "Llegada"), anchos = c(18, 6, 9, 11, 11, 32, 13, 13, 9, 8, 8))
FA <- data.frame(Embarcación = M$EMBARCACION, Flota = M$flota, Categoría = M$cat, Estado = M$ESTADO, Zona = ifelse(is.na(M$zona_p), "Sin zona", M$zona_p), Zarpe = M$z, Llegada = M$ll, Días = M$dias,
  `Litros consumidos` = M$cons, `Kg descargados` = M$kg, `Litros por día` = ifelse(is.finite(M$L_dia), M$L_dia, NA), `Litros por kg` = ifelse(is.finite(M$L_kg), M$L_kg, NA),
  `Kg por día` = ifelse(is.finite(M$kg_dia), M$kg_dia, NA), `Días hasta el primer lance` = ifelse(!is.na(M$ida) & M$ida >= 0, M$ida, NA), `Días en tierra antes del zarpe` = M$dias_tierra,
  `Diferencia del tanque declarada` = M$dif_tanque, `Diferencia sin explicar` = M$tanque_neto, `Indicadores cumplidos` = paste(M$ind_cumple, "de", M$ind_eval),
  `Tanque (>2.000 L)` = si(M$S_tanque), `Llegada repetida` = si(M$S_lleg), `Velocidad imposible` = si(M$S_vel), `Misma posición 3+ días` = si(M$S_pos), `Lances fuera de fechas` = si(M$S_fechas),
  `Sobre el límite de L/día` = si(M$sobre_dia), `Sobre el límite de L/kg` = si(M$sobre_kg), check.names = FALSE)
FA <- FA[order(FA$Flota, FA$Categoría, FA$Embarcación, FA$Zarpe), ]
hoja("Faenas", "Todas las faenas con sus pruebas de verificación", FA, f0 = c("Litros consumidos", "Kg descargados", "Litros por día", "Kg por día", "Días en tierra antes del zarpe", "Diferencia del tanque declarada", "Diferencia sin explicar"),
  f1 = c("Litros por kg", "Días hasta el primer lance"), fechas = c("Zarpe", "Llegada"), rojo = names(FA)[19:25])
hoja("Comparación palangre", paste0("Palangre: Venezuela 1970 (FAO, 1971), internacional 2009 (ISSF, 2012) y flota LL ", ANIO, ". Fuentes y páginas en el Word."), TI, anchos = c(28, 45, 35, 50))
arch_x <- file.path(OUT, paste0("Patron_flota_respaldo_", HOY, ".xlsx"))
ok <- tryCatch({ saveWorkbook(wb, arch_x, overwrite = TRUE); TRUE }, error = function(e) FALSE)
if (!ok) stop("El Excel ", basename(arch_x), " está abierto. Ciérralo y vuelve a correr.")
cat("\nListo:\n ", arch_w, "\n ", arch_r, "\n ", arch_x, "\n")
