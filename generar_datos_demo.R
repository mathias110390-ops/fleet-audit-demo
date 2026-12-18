# =====================================================================
# DATOS FICTICIOS PARA LA DEMO
# Crea una flota inventada de 20 buques con las mismas columnas y formatos
# que las descargas reales de Sirena, el formulario de HP y la HOJA BASE.
# Ningun buque, matricula, armador ni cifra es real.
#
# Uso:  Rscript generar_datos_demo.R      (correr.bat lo llama solo si falta SIRENA.xlsx)
# Crea: SIRENA.xlsx, LANCES.xlsx, HP TOTALES.xlsx y entrada/*.csv
#
# Trae 8 casos sembrados a proposito (ver README). Con esta semilla caen en:
#  1-2 categoria de Sirena distinta a la que da la potencia total (DEMO MARLIN, DEMO CORVINA)
#  3   faltante de combustible sin explicar (DEMO DORADO, faena del 14/06/2026)
#  4   faltante que se explica por 31 dias en puerto (DEMO PETO, faena del 14/09/2026)
#  5   faena Mixta, con lances en el Atlantico y en el Caribe (DEMO ESPADA, faena del 04/10/2026)
#  6   kg de los lances 14 % por debajo de la descarga: normal, no es alerta (DEMO RABIL, faena del 10/09/2026)
#  7   buque PO que recibio combustible y no zarpo en todo el año (DEMO SARDINA)
#  8   un lance con la posicion en tierra (DEMO PARGO, faena del 07/05/2026)
# Y, como pasa con Sirena: 1 faena de la HOJA BASE que no se cargo en Sirena y 3 faenas a las que les falta
# el combustible o los lances.
# =====================================================================
PAQ <- c("openxlsx")
falta <- PAQ[!vapply(PAQ, requireNamespace, logical(1), quietly = TRUE)]
if (length(falta)) install.packages(falta, repos = "https://cloud.r-project.org")
suppressPackageStartupMessages(library(openxlsx))

args <- commandArgs(trailingOnly = FALSE)
f <- sub("--file=", "", args[grep("--file=", args)])
DIR <- if (length(f)) dirname(normalizePath(f)) else getwd()
E <- file.path(DIR, "entrada"); dir.create(E, showWarnings = FALSE, recursive = TRUE)
set.seed(20261217)

# ---------------- FLOTA FICTICIA ---------------------------------------
B <- data.frame(
  nombre = c("DEMO ALBACORA", "DEMO MARLIN", "DEMO RABIL", "DEMO PEZ VELA", "DEMO DORADO", "DEMO PETO", "DEMO LISTADO",
             "DEMO AGUJA AZUL", "DEMO ESPADA", "DEMO CARITE",
             "DEMO CORVINA", "DEMO PARGO", "DEMO MERO", "DEMO CAZON", "DEMO BAGRE", "DEMO ROBALO", "DEMO CHUCHO",
             "DEMO JUREL", "DEMO SARDINA", "DEMO BONITO"),
  flota = c(rep("LL", 10), rep("PO", 9), "CA"),
  estado = c("SUCRE", "SUCRE", "SUCRE", "ANZOATEGUI", "SUCRE", "ANZOATEGUI", "SUCRE-GUIRIA", "FALCON", "SUCRE-GUIRIA", "SUCRE",
             "SUCRE-GUIRIA", "SUCRE", "SUCRE", "SUCRE-GUIRIA", "SUCRE-GUIRIA", "FALCON", "ANZOATEGUI", "SUCRE", "SUCRE", "SUCRE"),
  cat = c("I", "II", "II", "III", "III", "III", "IV", "II", "III", "IV",
          "III", "IV", "III", "IV", "II", "IV", "III", "IV", "IV", "IV"),
  stringsAsFactors = FALSE)
B$matricula <- sprintf("DEMO-PE-%04d", seq_len(nrow(B)))
B$cat_sirena <- B$cat
B$cat_sirena[B$nombre == "DEMO MARLIN"] <- "III"     # caso 1
B$cat_sirena[B$nombre == "DEMO CORVINA"] <- "IV"     # caso 2
PUERTO <- list(SUCRE = c(10.465, -64.180, "Cumana"), ANZOATEGUI = c(10.230, -64.620, "Puerto La Cruz"),
               FALCON = c(11.700, -70.220, "Punto Fijo"), `SUCRE-GUIRIA` = c(10.575, -62.300, "Guiria"))
# zonas de pesca (lat min, lat max, lon min, lon max), mar adentro
ZONA_LL <- list(SUCRE = c(12.2, 13.2, -65.0, -63.0), ANZOATEGUI = c(12.2, 13.2, -66.4, -65.2),
                FALCON = c(12.8, 13.5, -70.4, -69.3), `SUCRE-GUIRIA` = c(11.4, 12.0, -62.6, -61.9))
ZONA_PO <- list(SUCRE = c(10.95, 11.25, -63.55, -62.75), ANZOATEGUI = c(10.55, 10.80, -65.15, -64.95),
                FALCON = c(12.75, 13.10, -69.90, -69.40), `SUCRE-GUIRIA` = c(11.0, 11.25, -62.45, -62.05))
# Todos los buques pescan en el Caribe; el Atlantico (frente al delta) solo aparece en la faena Mixta del caso 5.
ATL_GUIRIA <- c(9.7, 10.4, -59.8, -58.9)

ESP_LL <- c("ATUN ALETA AMARILLA, Rabil - Thunnus albacares", "ATUN ALBACORA, Atún blanco - Thunnus alalunga",
            "PALAGAR, Pez vela, Pez vela del Atlántico - Istiophorus albicans", "DORADO, Lampuga - Coriphaena hippurus",
            "PETO, SIERRA CANALERA, Paraguaraco - Acanthocybium solandri")
ESP_PO <- c("BAGRE BLANCO, Bagre piedrero - Sciades proops", "CURBINATA AMARILLA, Corvinata cambucú, MERLUZA - Cynoscion virescens",
            "CAZON POROSO - Carcharinus porosus", "CAZON CHINO - Rhizoprionodon lanlabdii", "RAYA BLANCA, Raya látigo americana - Dasyatis americana",
            "BAGRE CACUMO, BAGRE PILOTO - Bagre marinus", "RONCADOR, Corvinón rayado - Micropogonias furnieri", "TIBURON MACUIRA - Carcharinus limbatus")

hav <- function(la1, lo1, la2, lo2) { r <- pi / 180; a <- sin((la2 - la1) * r / 2)^2 + cos(la1 * r) * cos(la2 * r) * sin((lo2 - lo1) * r / 2)^2
  2 * 3440.065 * asin(sqrt(a)) }   # millas nauticas
dms <- function(v, hem) { v <- abs(v); g <- floor(v); m <- floor((v - g) * 60); s <- round(((v - g) * 60 - m) * 60)
  if (s == 60) { s <- 0; m <- m + 1 }; if (m == 60) { m <- 0; g <- g + 1 }
  sprintf("%d\u00b0 %d\u2032 %d\u2033 %s", g, m, s, hem) }

# ---------------- FAENAS ------------------------------------------------
# Cada buque tiene un comportamiento propio y estable (litros por dia, rendimiento, velocidad, duracion de las faenas),
# como una flota real que trabaja bien: de una faena a otra solo cambian unos pocos por ciento.
# Asi las alertas que salen son las de los casos sembrados, y no ruido de los datos.
# Los dos buques con los motores mas grandes de su flota (DEMO ALBACORA en LL, DEMO BAGRE en PO) gastan algo mas:
# como el limite del patron es el percentil 90, ~10 % de las faenas lo superan siempre, y quedan en esos dos buques.
BASE_LPD <- c(LL = 1150, PO = 760, CA = 520)            # litros por dia de la flota
BASE_LKG <- c(LL = 2.6, PO = 1.8, CA = 1.5)             # litros por kg descargado
VEL_DIA  <- c(LL = 34, PO = 22, CA = 22)                # millas por dia de faena
DBASE    <- list(LL = 12:14, PO = 6:7, CA = 5:6)        # dias de faena habituales del buque
B$m <- 1
for (fl in c("LL", "PO")) { k <- which(B$flota == fl & !B$nombre %in% c("DEMO ALBACORA", "DEMO BAGRE"))
  B$m[k] <- sample(seq(0.95, 1.02, length.out = length(k))) }
B$m[B$nombre %in% c("DEMO ALBACORA", "DEMO BAGRE")] <- 1.12
B$fpesca <- runif(nrow(B), 0.42, 0.48)                   # fraccion de las millas que son de pesca
B$fcomb  <- runif(nrow(B), 0.58, 0.64)                   # fraccion del combustible que se gasta pescando
INI <- as.Date("2025-01-06"); FIN <- as.Date("2026-12-08")
FA <- list(); LA <- list(); nfa <- 0; hechos <- character(0); sig_puerto <- FALSE
for (i in seq_len(nrow(B))) {
  b <- B[i, ]; if (b$nombre == "DEMO SARDINA") next   # caso 7: no zarpa
  es_ll <- b$flota == "LL"; fl <- b$flota; P <- as.numeric(PUERTO[[b$estado]][1:2])
  z <- INI + sample(0:20, 1); tanque <- if (es_ll) 22000 else 9000
  lpd_b <- BASE_LPD[[fl]] * b$m; lkg_b <- BASE_LKG[[fl]] * b$m
  dbase <- sample(DBASE[[fl]], 1); grande <- b$nombre %in% c("DEMO ALBACORA", "DEMO BAGRE")
  while (z < FIN) {
    D <- dbase + if (runif(1) < 0.3) 3 else 0       # o la duracion de siempre, o 3 dias mas (no se compara con la anterior)
    ll <- z + D - 1
    if (ll > as.Date("2026-12-12")) break
    caso <- if (sig_puerto) "puerto" else ""; sig_puerto <- FALSE
    marca <- function(nm, mes, cs) if (caso == "" && b$nombre == nm && format(z, "%Y-%m") >= mes && !cs %in% hechos) cs else caso
    caso <- marca("DEMO DORADO", "2026-06", "faltante"); caso <- marca("DEMO ESPADA", "2026-10", "mixta")
    caso <- marca("DEMO RABIL", "2026-09", "kg"); caso <- marca("DEMO PARGO", "2026-05", "tierra")
    if (caso != "") hechos <- c(hechos, caso)
    Zb <- if (es_ll) ZONA_LL[[b$estado]] else ZONA_PO[[b$estado]]
    # lances: uno o dos por dia de pesca, sin el primero ni el ultimo dia (navegacion)
    dias_p <- seq(z + 1, ll - 1, by = 1); por_dia <- if (es_ll) 1 else 2
    tiempos <- unlist(lapply(dias_p, function(d) as.numeric(as.POSIXct(paste(d, "00:00"), tz = "UTC")) + sort(sample(if (por_dia == 1) 12:16 else c(12:14, 17:19), por_dia)) * 3600))
    tiempos <- as.POSIXct(tiempos, origin = "1970-01-01", tz = "UTC")
    n <- length(tiempos); lat <- lon <- numeric(n)
    la0 <- runif(1, Zb[1], Zb[2]); lo0 <- runif(1, Zb[3], Zb[4])
    for (k in seq_len(n)) {
      if (k > 1) { la0 <- la0 + rnorm(1, 0, 0.08); lo0 <- lo0 + rnorm(1, 0, 0.08) }
      refl <- function(v, a, b) { if (v < a) v <- a + (a - v); if (v > b) v <- b - (v - b); min(max(v, a + 1e-4), b - 1e-4) }   # rebota en el borde (no repite posiciones)
      la0 <- refl(la0, Zb[1], Zb[2]); lo0 <- refl(lo0, Zb[3], Zb[4]); lat[k] <- la0; lon[k] <- lo0 }
    if (caso == "mixta") { k1 <- seq_len(n) <= n / 2   # primera mitad de la faena en el Atlantico, frente al delta; la segunda, en el Caribe
      lat[k1] <- runif(sum(k1), ATL_GUIRIA[1], ATL_GUIRIA[2]); lon[k1] <- runif(sum(k1), ATL_GUIRIA[3], ATL_GUIRIA[4]) }
    if (caso == "tierra") { kt <- ceiling(n / 2); lat[kt] <- 10.08; lon[kt] <- -63.95 }   # caso 8: tierra firme, al sur de Cumana
    cons <- round(lpd_b * D * runif(1, 0.985, 1.015), -1)
    cons_p <- round(cons * b$fcomb * runif(1, 0.99, 1.01), -1)
    dist_tot <- round(VEL_DIA[[fl]] * D * runif(1, 0.98, 1.02))
    dist_pesca <- round(dist_tot * b$fpesca * runif(1, 0.99, 1.01))
    kg <- round(cons / lkg_b * runif(1, 0.985, 1.015), -1)
    # tanque: llega con lo que quedaba, recibe combustible y zarpa; el remanente cuadra con pocos litros de diferencia
    dias_tierra <- if (nfa > 0 && !is.null(FA[[nfa]]) && FA[[nfa]]$nombre == b$nombre) as.numeric(z - FA[[nfa]]$llegada) else NA
    lleg_prev <- if (!is.na(dias_tierra)) FA[[nfa]]$comb_llegada else tanque * 0.2
    sal <- round(cons * runif(1, 1.2, 1.3), -1)
    sum_c <- max(0, round(sal - lleg_prev + sample(0:20, 1) * 10, -1))
    if (sum_c == 0) sal <- round(lleg_prev - sample(0:20, 1) * 10, -1)
    if (caso == "faltante") sum_c <- sum_c + 7000                   # caso 3: recibe 7.000 L que no aparecen en el tanque al zarpar
    if (caso == "puerto") { sum_c <- round(sal - lleg_prev + 2600, -1) }   # caso 4: le faltan 2.600 L, pero estuvo 30 dias en puerto
    lleg_c <- sal - cons
    if (!is.na(dias_tierra) && lleg_c == FA[[nfa]]$comb_llegada) { cons <- cons + 10; lleg_c <- lleg_c - 10 }   # que no se repita la llegada
    fs <- z - sample(1:3, 1); if (!is.na(dias_tierra) && fs <= FA[[nfa]]$llegada) fs <- FA[[nfa]]$llegada + 1
    nfa <- nfa + 1
    FA[[nfa]] <- data.frame(id = nfa, nombre = b$nombre, flota = b$flota, estado = b$estado, matricula = b$matricula, cat_sirena = b$cat_sirena,
      zarpe = z, llegada = ll, dias = D, dist = dist_tot, dist_pesca = dist_pesca, cons = cons, cons_p = cons_p, kg = kg, lances = n,
      dias_pesca = length(unique(as.Date(tiempos))), sal = sal, sum_c = sum_c, fs = fs, comb_llegada = lleg_c, caso = caso, stringsAsFactors = FALSE)
    # kg de cada lance: suman casi lo descargado (los capitanes los estiman a ojo)
    w <- runif(n, 0.5, 1.5); f_kg <- if (caso == "kg") 0.86 else runif(1, 0.97, 1.03)
    kgl <- round(kg * f_kg * w / sum(w))
    LA[[nfa]] <- data.frame(id = nfa, n = seq_len(n), t = tiempos, lat = lat, lon = lon, kg = kgl, stringsAsFactors = FALSE)
    # siguiente faena (los buques grandes salen un poco mas seguido)
    pausa <- if (grande) sample(5:8, 1) else if (es_ll) sample(7:12, 1) else sample(7:13, 1)
    if (b$nombre == "DEMO PETO" && !"puerto" %in% hechos && format(ll + 1 + pausa, "%Y-%m") >= "2026-08") { pausa <- 30; sig_puerto <- TRUE; hechos <- c(hechos, "puerto") }
    z <- ll + 1 + pausa
  }
}
FA <- do.call(rbind, FA); LA <- do.call(rbind, LA)
# caso 4: la faena de agosto de DEMO PETO llega despues de 30 dias en tierra
k <- which(FA$caso == "puerto")
if (!length(k)) stop("No se genero la faena del caso 4")

# ---------------- SIRENA.xlsx --------------------------------------------
SIR <- FA[FA$zarpe >= as.Date("2025-01-01"), ]
# como en la realidad, Sirena no esta completa: 1 faena de 2026 no se cargo y a 3 les falta el combustible o los lances
k26 <- which(format(SIR$zarpe, "%Y") == "2026" & SIR$caso == "" & SIR$nombre != "DEMO PETO")
sin_cargar <- SIR$id[k26[40]]; SIR <- SIR[SIR$id != sin_cargar, ]
k26 <- which(format(SIR$zarpe, "%Y") == "2026" & SIR$caso == "" & SIR$nombre != "DEMO PETO")
inc <- k26[c(15, 75, 130)]
nombre_sirena <- ifelse(SIR$nombre == "DEMO PEZ VELA" & seq_len(nrow(SIR)) %% 3 == 0, "DEMO PEZVELA", SIR$nombre)   # alias
S <- data.frame(
  `Embarcacion` = nombre_sirena,
  `Fecha de Salida` = as.POSIXct(paste(SIR$zarpe, "00:00:00"), tz = "UTC"),
  `Fecha de Llegada` = as.POSIXct(paste(SIR$llegada, "00:00:00"), tz = "UTC"),
  `Días de Faena` = SIR$dias,
  `Distancia total recorrida (Millas)` = SIR$dist,
  `Total combustible (Litros) consumido durante la campaña` = ifelse(seq_len(nrow(SIR)) %in% inc[1:2], 0, SIR$cons),
  `Total Kg Capturados` = round(SIR$kg * runif(nrow(SIR), 0.97, 1.03)),
  `N° Lances` = ifelse(seq_len(nrow(SIR)) == inc[3], 0, SIR$lances),
  `Anzuelos` = ifelse(SIR$flota == "LL", sample(900:1400, nrow(SIR), TRUE), 0),
  `Nasas` = 0,
  `Días efectivos de pesca` = SIR$dias_pesca,
  `Días de Navegación` = SIR$dias - SIR$dias_pesca,
  `Total distancia (Millas) navegadas durante Pesca Efectiva` = SIR$dist_pesca,
  `Combustible consumido en faena de pesca (Efectiva)` = SIR$cons_p,
  `Embarcacion/Categoría` = paste("Categoría", SIR$cat_sirena),
  check.names = FALSE, stringsAsFactors = FALSE)
S <- S[order(S$`Fecha de Salida`, S$Embarcacion), ]
wb <- createWorkbook(); addWorksheet(wb, "Sheet1"); writeData(wb, "Sheet1", S)
addStyle(wb, "Sheet1", createStyle(numFmt = "yyyy-mm-dd hh:mm:ss"), rows = 2:(nrow(S) + 1), cols = 2:3, gridExpand = TRUE)
saveWorkbook(wb, file.path(DIR, "SIRENA.xlsx"), overwrite = TRUE)

# ---------------- LANCES.xlsx --------------------------------------------
cols_f <- names(S)
cols_l <- c("Lances/Fecha Fin de Pesca", "Lances/Fecha Inicio Recogida", "Lances/Fecha Fin del Lance (Cierre)", "Lances/Latitud de Inicio",
  "Lances/Longitud de Inicio", "Lances/Latitud Inicio Recogida", "Lances/Longitud Final Recogida", "Lances/N° de Lance",
  "Lances/Ejemplares/Especie", "Lances/Ejemplares/Kilos aproximados", "Lances/Ejemplares/Cantidad de ejemplares")
filas <- list(); nf <- 0
ord <- order(SIR$zarpe, SIR$nombre)
for (ii in ord) {
  fa <- SIR[ii, ]; L <- LA[LA$id == fa$id, ]; es_ll <- fa$flota == "LL"; esp <- if (es_ll) ESP_LL else ESP_PO
  cab <- S[S$Embarcacion %in% c(fa$nombre, if (fa$nombre == "DEMO PEZ VELA") "DEMO PEZVELA") & S$`Fecha de Salida` == as.POSIXct(paste(fa$zarpe, "00:00:00"), tz = "UTC"), ][1, ]
  for (k in seq_len(nrow(L))) {
    t_fin <- L$t[k]; t_rec <- t_fin + 3600 * sample(2:4, 1); t_cie <- t_rec + 3600 * sample(2:4, 1)
    la2 <- L$lat[k] + runif(1, -0.03, 0.03); lo2 <- L$lon[k] + runif(1, -0.03, 0.03)
    ns <- sample(1:3, 1, prob = c(0.4, 0.4, 0.2)); sp <- sample(esp, ns); kk <- round(L$kg[k] * (w <- runif(ns, 0.3, 1)) / sum(w))
    for (s in seq_len(ns)) {
      r <- as.list(rep(NA, length(cols_f) + length(cols_l))); names(r) <- c(cols_f, cols_l)
      if (k == 1 && s == 1) for (cc in cols_f) r[[cc]] <- cab[[cc]]
      if (s == 1) { r[["Lances/Fecha Fin de Pesca"]] <- t_fin; r[["Lances/Fecha Inicio Recogida"]] <- t_rec; r[["Lances/Fecha Fin del Lance (Cierre)"]] <- t_cie
        r[["Lances/Latitud de Inicio"]] <- dms(L$lat[k], "N"); r[["Lances/Longitud de Inicio"]] <- dms(L$lon[k], "W")
        r[["Lances/Latitud Inicio Recogida"]] <- dms(la2, "N"); r[["Lances/Longitud Final Recogida"]] <- dms(lo2, "W"); r[["Lances/N° de Lance"]] <- k }
      r[["Lances/Ejemplares/Especie"]] <- sp[s]; r[["Lances/Ejemplares/Kilos aproximados"]] <- kk[s]
      r[["Lances/Ejemplares/Cantidad de ejemplares"]] <- max(1, round(kk[s] / if (es_ll) runif(1, 18, 40) else runif(1, 2, 6)))
      nf <- nf + 1; filas[[nf]] <- r }
  }
}
LX <- as.data.frame(do.call(rbind, lapply(filas, function(r) as.data.frame(lapply(r, function(v) if (inherits(v, "POSIXct")) format(v, "%Y-%m-%d %H:%M:%S") else v),
  check.names = FALSE, stringsAsFactors = FALSE))), check.names = FALSE, stringsAsFactors = FALSE)
for (cc in c("Fecha de Salida", "Fecha de Llegada", "Lances/Fecha Fin de Pesca", "Lances/Fecha Inicio Recogida", "Lances/Fecha Fin del Lance (Cierre)"))
  LX[[cc]] <- as.POSIXct(LX[[cc]], format = "%Y-%m-%d %H:%M:%S", tz = "UTC")
wb <- createWorkbook(); addWorksheet(wb, "Sheet1"); writeData(wb, "Sheet1", LX, keepNA = FALSE)
dc <- match(c("Fecha de Salida", "Fecha de Llegada", "Lances/Fecha Fin de Pesca", "Lances/Fecha Inicio Recogida", "Lances/Fecha Fin del Lance (Cierre)"), names(LX))
addStyle(wb, "Sheet1", createStyle(numFmt = "yyyy-mm-dd hh:mm:ss"), rows = 2:(nrow(LX) + 1), cols = dc, gridExpand = TRUE)
saveWorkbook(wb, file.path(DIR, "LANCES.xlsx"), overwrite = TRUE)

# ---------------- HP TOTALES.xlsx (formulario de los armadores) ---------------
hp_obj <- c(I = 1080, II = 900, III = 680, IV = 440)
H <- do.call(rbind, lapply(seq_len(nrow(B)), function(i) {
  b <- B[i, ]; tot <- hp_obj[b$cat] * runif(1, 0.95, 1.05); ngen <- if (b$cat %in% c("I", "II")) 2 else 1
  kw <- round(runif(ngen, 25, 60)); hpm <- round(tot - sum(kw) * 1.341); nmot <- if (b$cat == "I") 2 else 1
  h1 <- if (nmot == 2) round(hpm / 2) else hpm; h2 <- if (nmot == 2) hpm - h1 else NA
  data.frame(`Marca temporal` = as.POSIXct("2026-11-10 09:00:00", tz = "UTC") + i * 5400,
    Puerto = PUERTO[[b$estado]][3], `Armador (Nombre)` = sprintf("Armador demo %02d", i), `Nombre de Embarcacion` = b$nombre,
    `Matricula ` = b$matricula, `Tipo de Flota` = c(LL = "Palangre Atunero", PO = "Polivalente", CA = "Cañero")[b$flota],
    `Numero de Motores Propulsores` = nmot, `HP de Motor 1` = if (i %% 5 == 0) paste0(h1, "hp") else as.character(h1), `HP de Motor 2` = h2,
    `Numero Motores Generadores` = ngen, `Kw Generador 1` = if (i %% 6 == 0) paste0(kw[1], "kw") else as.character(kw[1]),
    `Kw Generador 2` = if (ngen > 1) kw[2] else NA, `Kw Generador 3` = NA,
    `Unidad Arqueo Bruto (UAB)` = round(c(I = 420, II = 330, III = 240, IV = 150)[b$cat] * runif(1, 0.9, 1.1), 1),
    `eslora (mts)` = round(c(I = 33, II = 29, III = 25, IV = 21)[b$cat] * runif(1, 0.95, 1.05), 1),
    check.names = FALSE, stringsAsFactors = FALSE) }))
wb <- createWorkbook(); addWorksheet(wb, "Respuestas de formulario 1"); writeData(wb, 1, H)
addStyle(wb, 1, createStyle(numFmt = "yyyy-mm-dd hh:mm:ss"), rows = 2:(nrow(H) + 1), cols = 1)
saveWorkbook(wb, file.path(DIR, "HP TOTALES.xlsx"), overwrite = TRUE)

# ---------------- entrada/ -----------------------------------------------
esc <- function(d, nm) write.csv(d, file.path(E, nm), row.names = FALSE, fileEncoding = "UTF-8", na = "")
esc(data.frame(EMBARCACION = B$nombre, FLOTA = B$flota, ESTADO = B$estado), "catalogo_buques.csv")
esc(data.frame(NOMBRE_SIRENA = "DEMO PEZVELA", NOMBRE_OFICIAL = "DEMO PEZ VELA"), "alias_buques.csv")
esc(data.frame(EMBARCACION = character(0), CATEGORIA = character(0)), "categoria_forzada.csv")
esc(data.frame(EMBARCACION = B$nombre[c(2, 11, 19)], CATEGORIA = B$cat_sirena[c(2, 11, 19)], ORIGEN = "auditoria previa"), "categorias_buques.csv")
esc(data.frame(CATEGORIA = c("I", "II", "III", "IV"), HP_MIN = c(1001, 841, 541, 350), HP_MAX = c(NA, 1000, 840, 540),
  BASE = "HP total (motores propulsores + generadores)", FUENTE = "Regla de categorías por potencia total (motores + generadores)"), "categorias_hp.csv")
esc(data.frame(EMBARCACION = character(0), `FECHA-ZARPE` = character(0), KG = character(0), FUENTE = character(0), check.names = FALSE), "kg_manual.csv")
ME <- expand.grid(CATEGORIA = c("I", "II", "III", "IV"), INDICADOR = c("KG", "KG_LANCE", "KG_DIA", "COMB_L_KG"), FLOTA = c("LL", "PO"), stringsAsFactors = FALSE)
tabla_m <- list(LL = list(KG = c(9000, 7000, 5000, 3500), KG_LANCE = c(700, 550, 450, 350), KG_DIA = c(600, 450, 350, 250), COMB_L_KG = c(3.5, 3, 2.8, 2.5)),
                PO = list(KG = c(6000, 4500, 3500, 2500), KG_LANCE = c(300, 250, 200, 150), KG_DIA = c(500, 400, 300, 220), COMB_L_KG = c(2.5, 2.2, 2, 1.8)))
ME$META <- mapply(function(fl, ind, ca) tabla_m[[fl]][[ind]][match(ca, c("I", "II", "III", "IV"))], ME$FLOTA, ME$INDICADOR, ME$CATEGORIA)
ME$MEJOR_ES <- ifelse(ME$INDICADOR == "COMB_L_KG", "menor", "mayor")
esc(ME[, c("FLOTA", "CATEGORIA", "INDICADOR", "META", "MEJOR_ES")], "metas.csv")

# HOJA BASE (solo el año en curso, como la real)
HBf <- FA[format(FA$zarpe, "%Y") == "2026", ]
fz <- function(d) format(d, "%d/%m/%Y")
desf <- ifelse(runif(nrow(HBf)) < 0.06 & HBf$caso == "", -1, 0)   # a veces la fecha de zarpe difiere 1 dia de Sirena
HB <- data.frame(`AÑO` = "", EMBARCACION = HBf$nombre, `TIPO DE FLOTA` = HBf$flota, MATRICULA = HBf$matricula,
  CATEGORIA = ifelse(runif(nrow(HBf)) < 0.25, "", HBf$cat_sirena), `NUMERO DE SUMINISTRO` = 1,
  `COMBUSTIBLE SUMINISTRADO LTS` = HBf$sum_c, `FECHA DEL SUMINISTRO` = fz(HBf$fs), `COMBUSTIBLE DE SALIDA LTS` = HBf$sal,
  `FECHA-ZARPE` = fz(HBf$zarpe + desf), `FECHA-LLEGADA` = fz(HBf$llegada), `DIAS DE FAENA` = HBf$dias, `COMBUSTIBLE DE LLEGADA` = HBf$comb_llegada,
  `COMBUSTIBLE CONSUMIDO LTS` = HBf$sal - HBf$comb_llegada, `DESCARGA TOTAL KG` = HBf$kg,
  `7% CORRESPONDIENTE KG` = sub(".", ",", sprintf("%.2f", HBf$kg * 0.07), fixed = TRUE), `7% ENTREGADO KG` = round(HBf$kg * 0.07),
  ESTADO = HBf$estado, `FAENA EFECTIVA SI/NO` = "", `PRECIO DEL COMBUSTIBLE $` = "0,50", OBSERVACIONES = "", check.names = FALSE, stringsAsFactors = FALSE)
# caso 7: DEMO SARDINA recibe combustible y no zarpa en todo el año
s7 <- B[B$nombre == "DEMO SARDINA", ]
HB <- rbind(HB, data.frame(`AÑO` = "", EMBARCACION = s7$nombre, `TIPO DE FLOTA` = "PO", MATRICULA = s7$matricula, CATEGORIA = "IV",
  `NUMERO DE SUMINISTRO` = 1, `COMBUSTIBLE SUMINISTRADO LTS` = 6000, `FECHA DEL SUMINISTRO` = "28/11/2026", `COMBUSTIBLE DE SALIDA LTS` = "",
  `FECHA-ZARPE` = "", `FECHA-LLEGADA` = "", `DIAS DE FAENA` = "", `COMBUSTIBLE DE LLEGADA` = "", `COMBUSTIBLE CONSUMIDO LTS` = "",
  `DESCARGA TOTAL KG` = "", `7% CORRESPONDIENTE KG` = "", `7% ENTREGADO KG` = "", ESTADO = s7$estado, `FAENA EFECTIVA SI/NO` = "",
  `PRECIO DEL COMBUSTIBLE $` = "0,50", OBSERVACIONES = "", check.names = FALSE, stringsAsFactors = FALSE))
HB <- HB[order(as.Date(HB$`FECHA DEL SUMINISTRO`, "%d/%m/%Y")), ]
esc(HB, "hoja_base_kg.csv")

cat("Datos demo creados en", DIR, "\n  ", nrow(B), "buques |", nrow(S), "faenas en Sirena |", nrow(LX), "filas en LANCES |",
    nrow(HB), "filas en la HOJA BASE\n")
cat("  Casos sembrados:", paste(unique(FA$caso[FA$caso != ""]), collapse = ", "), "+ categorias (2) + DEMO SARDINA\n")
