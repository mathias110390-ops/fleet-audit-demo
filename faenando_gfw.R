# =====================================================================
# QUIEN ESTA PESCANDO AHORA (Global Fishing Watch, AIS)
# Consulta en GFW los buques del catalogo (LL, PO y CA) y dice cuales
# tienen eventos de pesca en los ultimos dias con datos.
# GFW publica con unos 3 dias de retraso: si corres hoy, lo mas reciente
# es de hace ~3 dias. La ventana se cuenta desde ese ultimo dia con datos.
# Uso:  Rscript faenando_gfw.R 5      (5 = dias a mirar; por defecto 5)
# Salidas en salida\gfw\: Faenando_<fecha>.xlsx y Mapa_faenando_<fecha>.html
# La primera vez empareja cada buque con GFW y lo guarda en
# entrada\gfw_buques.csv. Los dudosos se eligen en entrada\gfw_candidatos.xlsx.
# =====================================================================
PAQ <- c("httr", "jsonlite", "openxlsx")
falta <- PAQ[!vapply(PAQ, requireNamespace, logical(1), quietly = TRUE)]
if (length(falta)) { cat("Instalando paquetes (solo la primera vez):", paste(falta, collapse = ", "), "\n")
  try(install.packages(falta, repos = "https://cloud.r-project.org"), silent = TRUE) }
suppressMessages({ library(httr); library(jsonlite); library(openxlsx) })

# ---------------- CONFIGURACION -------------------------------------
DIAS <- 5                       # dias a mirar (con datos)
RETRASO <- 3                    # dias de retraso de GFW
DIAS_COMB <- 25                 # combustible recibido antes de la ventana y hace menos de estos dias = probablemente en el mar
FLOTAS <- c("LL", "PO", "CA")   # flotas del catalogo que se consultan
DS_ID <- "public-global-vessel-identity:latest"
DS_PESCA <- "public-global-fishing-events:latest"
DS_PUERTO <- "public-global-port-visits-events:latest"

args <- commandArgs(trailingOnly = FALSE); f <- sub("--file=", "", args[grep("--file=", args)])
DIR <- if (length(f)) dirname(normalizePath(f)) else getwd(); setwd(DIR)
a2 <- commandArgs(trailingOnly = TRUE)
if (length(a2) && !is.na(suppressWarnings(as.integer(a2[1]))) && as.integer(a2[1]) > 0) DIAS <- as.integer(a2[1])
E <- file.path(DIR, "entrada"); OUT <- file.path(DIR, "salida", "gfw"); dir.create(OUT, recursive = TRUE, showWarnings = FALSE)
HOY <- Sys.Date(); FIN <- HOY - RETRASO; INI <- FIN - DIAS

# ---------------- FUNCIONES -----------------------------------------
`%||%` <- function(a, b) if (is.null(a) || length(a) == 0) b else a
norm <- function(x) { x <- enc2utf8(as.character(x)); x[is.na(x)] <- ""
  x <- chartr("áéíóúüñÁÉÍÓÚÜÑ", "aeiouunAEIOUUN", x); x <- toupper(x); trimws(gsub("[^A-Z0-9]+", " ", x)) }
leer <- function(nm) read.csv(file.path(E, nm), fileEncoding = "UTF-8-BOM", colClasses = "character", check.names = FALSE)
fh <- function(t) ifelse(is.na(t), "", format(t, "%d/%m %H:%M", tz = "America/Caracas"))
hora <- function(s) as.POSIXct(substr(s %||% NA, 1, 19), format = "%Y-%m-%dT%H:%M:%S", tz = "UTC")

# Sin .gfw_token se usa el MODO DEMO (respuestas simuladas, ver gfw_demo.R). Con token, el API real de GFW.
MODO_DEMO <- !file.exists(file.path(DIR, ".gfw_token"))
tk <- if (MODO_DEMO) "" else trimws(readLines(file.path(DIR, ".gfw_token"), warn = FALSE)[1])
H <- add_headers(Authorization = paste("Bearer", tk))
B <- "https://gateway.api.globalfishingwatch.org/v3"
get <- function(ruta, q) {
  for (i in 1:4) {
    r <- GET(paste0(B, ruta), H, query = q, timeout(60))
    s <- status_code(r)
    if (s == 429 || s >= 500) { Sys.sleep(5 * i); next }
    if (s %in% c(401, 403)) stop("GFW rechazo el token (", s, "). Puede estar vencido: genera uno nuevo en GFW y corre guardar_token_gfw.bat.")
    if (s != 200) stop("GFW respondio ", s, ": ", substr(content(r, "text", encoding = "UTF-8"), 1, 200))
    return(fromJSON(content(r, "text", encoding = "UTF-8"), simplifyVector = FALSE))
  }
  stop("GFW no responde (demasiadas consultas o servicio caido). Intenta mas tarde.")
}
if (MODO_DEMO) { source(file.path(DIR, "gfw_demo.R"), local = TRUE); get <- function(ruta, q) gfw_demo_get(ruta, q, DIR)
  cat("MODO DEMO: no hay .gfw_token, se usan respuestas simuladas de GFW (demo_data/gfw). Para el API real, corre guardar_token_gfw.bat.\n") }

# ---------------- CATALOGO ------------------------------------------
cat_arch <- if (file.exists(file.path(E, "catalogo_google.csv"))) "catalogo_google.csv" else "catalogo_buques.csv"
cg <- leer(cat_arch); names(cg) <- toupper(trimws(names(cg)))
col_fl <- if ("TIPO DE FLOTA" %in% names(cg)) "TIPO DE FLOTA" else "FLOTA"
CAT <- data.frame(EMBARCACION = trimws(cg$EMBARCACION), FLOTA = toupper(trimws(cg[[col_fl]])),
  MATRICULA = if ("MATRICULA" %in% names(cg)) trimws(cg$MATRICULA) else "", stringsAsFactors = FALSE)
CAT$MATRICULA[is.na(CAT$MATRICULA)] <- ""
CAT <- CAT[!is.na(CAT$EMBARCACION) & CAT$EMBARCACION != "" & CAT$FLOTA %in% FLOTAS, ]
CAT$b <- norm(CAT$EMBARCACION); CAT <- CAT[!duplicated(CAT$b), ]
cat("Catalogo:", nrow(CAT), "buques", paste(FLOTAS, collapse = "/"), "(", cat_arch, ")\n")

# ---------------- EMPAREJAMIENTO CON GFW (se guarda) ----------------
COLS <- c("EMBARCACION", "FLOTA", "MATRICULA", "MMSI", "NOMBRE_GFW", "BANDERA", "VESSEL_IDS", "EMPAREJAMIENTO")
CACHE <- file.path(E, "gfw_buques.csv")
M <- if (file.exists(CACHE)) leer("gfw_buques.csv") else as.data.frame(setNames(replicate(length(COLS), character(0), simplify = FALSE), COLS))
M$b <- norm(M$EMBARCACION)

vacio <- function(motivo) data.frame(MMSI = "", NOMBRE_GFW = "", BANDERA = "", VESSEL_IDS = "", EMPAREJAMIENTO = motivo, stringsAsFactors = FALSE)
# candidatos de GFW para un nombre (agrupados por MMSI y bandera)
candidatos <- function(nombre, matri) {
  q <- function(x) tryCatch(get("/vessels/search", list(query = x, `datasets[0]` = DS_ID, limit = 20))$entries, error = function(e) {
    if (grepl("token", conditionMessage(e))) stop(e); list() })
  ent <- q(nombre); if (!length(ent) && nzchar(matri)) ent <- q(matri)
  if (!length(ent)) return(NULL)
  d <- do.call(rbind, lapply(ent, function(e) { sr <- e$selfReportedInfo %||% list(); cs <- e$combinedSourcesInfo %||% list()
    pri <- function(campo) { for (x in sr) { v <- x[[campo]]; if (!is.null(v) && length(v) && nzchar(v[1])) return(as.character(v[1])) }; "" }
    artes <- unique(unlist(lapply(cs, function(c) lapply(c$geartypes %||% list(), function(g) g$name))))
    de <- unlist(lapply(sr, function(x) x$transmissionDateFrom)); ha <- unlist(lapply(sr, function(x) x$transmissionDateTo))
    data.frame(mmsi = pri("ssvid"), nombre = pri("shipname"), bandera = toupper(pri("flag")), callsign = pri("callsign"), imo = pri("imo"),
      desde = if (length(de)) substr(min(de), 1, 10) else "", hasta = if (length(ha)) substr(max(ha), 1, 10) else "",
      arte = paste(artes, collapse = "; "), ids = paste(unique(unlist(lapply(sr, function(x) x$id %||% x$vesselId))), collapse = " | "),
      stringsAsFactors = FALSE) }))
  d <- d[d$ids != "", , drop = FALSE]; if (!nrow(d)) return(NULL)
  pr <- function(v) { v <- v[!is.na(v) & v != ""]; if (length(v)) v[1] else "" }
  g <- do.call(rbind, lapply(split(d, paste(d$mmsi, d$bandera)), function(g) data.frame(mmsi = g$mmsi[1], nombre = g$nombre[1], bandera = g$bandera[1],
    callsign = pr(g$callsign), imo = pr(g$imo), desde = { v <- g$desde[g$desde != ""]; if (length(v)) min(v) else "" },
    hasta = { v <- g$hasta[g$hasta != ""]; if (length(v)) max(v) else "" },
    arte = paste(unique(trimws(unlist(strsplit(g$arte, ";", fixed = TRUE)))), collapse = "; "),
    ids = paste(unique(trimws(unlist(strsplit(g$ids, "|", fixed = TRUE)))), collapse = " | "), stringsAsFactors = FALSE)))
  g[order(g$bandera != "VEN", norm(g$nombre) != norm(nombre), g$hasta, decreasing = c(FALSE, FALSE, TRUE), method = "radix"), , drop = FALSE]
}
buscar <- function(nombre, matri) {
  cnd <- candidatos(nombre, matri)
  if (is.null(cnd)) return(vacio("No encontrado en GFW"))
  ven <- cnd$bandera == "VEN"; exacto <- norm(cnd$nombre) == norm(nombre)
  ok <- which(ven & exacto)          # ya vienen ordenados: primero el que transmitio mas recientemente
  if (length(ok) == 1) { s <- cnd[ok, ]; est <- "Automatico" }
  else if (length(ok) > 1) { s <- cnd[ok[1], ]; est <- "Revisar: hay varios buques con ese nombre en GFW" }
  else if (any(ven)) { s <- cnd[which(ven)[1], ]; est <- "Revisar: en GFW tiene otro nombre" }
  else return(vacio("No encontrado con bandera venezolana"))
  data.frame(MMSI = s$mmsi, NOMBRE_GFW = s$nombre, BANDERA = s$bandera, VESSEL_IDS = s$ids, EMPAREJAMIENTO = est, stringsAsFactors = FALSE)
}

# elecciones hechas a mano en entrada\gfw_candidatos.xlsx (columna ELEGIR: X = este es; si hay varias X del mismo buque
# se suman, porque es el mismo barco con otro MMSI; NINGUNO = no esta en GFW)
CANDF <- file.path(E, "gfw_candidatos.xlsx")
CD <- if (file.exists(CANDF)) { x <- read.xlsx(CANDF); x[] <- lapply(x, function(v) { v <- as.character(v); v[is.na(v)] <- ""; v }); x } else NULL
if (!is.null(CD) && nrow(CD)) {
  el <- toupper(trimws(CD$ELEGIR)); hechos <- character(0)
  for (bb in unique(norm(CD$EMBARCACION))) {
    k <- which(norm(CD$EMBARCACION) == bb); j <- which(M$b == bb); if (!length(j)) next
    kx <- k[el[k] == "X"]
    if (length(kx)) {
      M$MMSI[j] <- paste(unique(CD$MMSI[kx]), collapse = " / "); M$NOMBRE_GFW[j] <- CD$NOMBRE_GFW[kx[1]]; M$BANDERA[j] <- CD$BANDERA[kx[1]]
      M$VESSEL_IDS[j] <- paste(unique(trimws(unlist(strsplit(CD$VESSEL_IDS[kx], "|", fixed = TRUE)))), collapse = " | ")
      M$EMPAREJAMIENTO[j] <- "Confirmado a mano"; hechos <- c(hechos, bb)
    } else if (any(el[k] == "NINGUNO")) {
      M$MMSI[j] <- ""; M$NOMBRE_GFW[j] <- ""; M$BANDERA[j] <- ""; M$VESSEL_IDS[j] <- ""
      M$EMPAREJAMIENTO[j] <- "Confirmado a mano: no esta en GFW"; hechos <- c(hechos, bb) }
  }
  if (length(hechos)) {
    write.csv(M[, COLS], CACHE, row.names = FALSE, fileEncoding = "UTF-8")
    CD <- CD[!norm(CD$EMBARCACION) %in% hechos, , drop = FALSE]
    if (nrow(CD)) write.xlsx(CD, CANDF, overwrite = TRUE) else file.remove(CANDF)
    cat("Elecciones aplicadas desde gfw_candidatos.xlsx:", length(hechos), "buques\n") }
}

nuevos <- CAT[!CAT$b %in% M$b, ]
if (nrow(nuevos)) {
  cat("Emparejando", nrow(nuevos), "buques nuevos con GFW (solo esta vez)...\n")
  for (i in seq_len(nrow(nuevos))) {
    r <- buscar(nuevos$EMBARCACION[i], nuevos$MATRICULA[i])
    M <- rbind(M, data.frame(EMBARCACION = nuevos$EMBARCACION[i], FLOTA = nuevos$FLOTA[i], MATRICULA = nuevos$MATRICULA[i], r, b = nuevos$b[i], stringsAsFactors = FALSE))
    cat("  ", nuevos$EMBARCACION[i], "->", r$EMPAREJAMIENTO, if (nzchar(r$MMSI)) paste("| MMSI", r$MMSI) else "", "\n")
    Sys.sleep(0.2)
  }
  write.csv(M[, COLS], CACHE, row.names = FALSE, fileEncoding = "UTF-8")
  cat("Guardado:", CACHE, "\n")
}

# candidatos para los dudosos (se buscan una sola vez y se guardan para elegir a mano)
dud <- M[M$b %in% CAT$b & grepl("^Revisar|^No encontrado con bandera", M$EMPAREJAMIENTO), ]
if (!is.null(CD) && nrow(CD)) dud <- dud[!dud$b %in% norm(CD$EMBARCACION), ]
if (nrow(dud)) {
  cat("Buscando candidatos para", nrow(dud), "buques dudosos...\n")
  nv <- list()
  for (i in seq_len(nrow(dud))) { cnd <- candidatos(dud$EMBARCACION[i], dud$MATRICULA[i]); Sys.sleep(0.2); if (is.null(cnd)) next
    cnd <- cnd[cnd$bandera == "VEN", , drop = FALSE]
    if (!nrow(cnd)) { nv[[length(nv) + 1]] <- data.frame(EMBARCACION = dud$EMBARCACION[i], FLOTA = dud$FLOTA[i], MATRICULA = dud$MATRICULA[i],
      ELEGIR = "NINGUNO", PROPUESTA = "GFW no tiene ningun buque venezolano con ese nombre", MMSI = "", NOMBRE_GFW = "", BANDERA = "", INDICATIVO = "", IMO = "",
      TRANSMITE_DESDE = "", TRANSMITE_HASTA = "", ARTE_GFW = "", VESSEL_IDS = "", stringsAsFactors = FALSE); next }
    nv[[length(nv) + 1]] <- data.frame(EMBARCACION = dud$EMBARCACION[i], FLOTA = dud$FLOTA[i], MATRICULA = dud$MATRICULA[i],
      ELEGIR = "", PROPUESTA = ifelse(cnd$ids == dud$VESSEL_IDS[i], "Es el que se usa hoy", ""), MMSI = cnd$mmsi, NOMBRE_GFW = cnd$nombre, BANDERA = cnd$bandera,
      INDICATIVO = cnd$callsign, IMO = cnd$imo, TRANSMITE_DESDE = cnd$desde, TRANSMITE_HASTA = cnd$hasta, ARTE_GFW = cnd$arte,
      VESSEL_IDS = cnd$ids, stringsAsFactors = FALSE) }
  if (length(nv)) { CD <- rbind(if (!is.null(CD)) CD[, names(nv[[1]])], do.call(rbind, nv))
    write.xlsx(CD, CANDF, overwrite = TRUE) }
}
nrev <- sum(grepl("^Revisar", M$EMPAREJAMIENTO[M$b %in% CAT$b]))
if (nrev) cat("AVISO:", nrev, "buques con emparejamiento dudoso. Abre entrada\\gfw_candidatos.xlsx y en la columna ELEGIR",
  "escribe X en el candidato correcto (o NINGUNO si no es ninguno). Se aplica en la proxima corrida.\n")

# ---------------- HOJA BASE: quien deberia estar en el mar ------------
HBM <- NULL
if (file.exists(file.path(E, "hoja_base_kg.csv"))) {
  al <- if (file.exists(file.path(E, "alias_buques.csv"))) leer("alias_buques.csv") else data.frame(NOMBRE_SIRENA = character(0), NOMBRE_OFICIAL = character(0))
  ali <- function(b) ifelse(b %in% norm(al$NOMBRE_SIRENA), norm(al$NOMBRE_OFICIAL)[match(b, norm(al$NOMBRE_SIRENA))], b)
  hb <- leer("hoja_base_kg.csv"); fz <- function(x) as.Date(x, "%d/%m/%Y")
  hb <- data.frame(b = ali(norm(hb$EMBARCACION)), z = fz(hb[["FECHA-ZARPE"]]), ll = fz(hb[["FECHA-LLEGADA"]]), fs = fz(hb[["FECHA DEL SUMINISTRO"]]), stringsAsFactors = FALSE)
  hb <- hb[hb$b != "", ]
  HBM <- do.call(rbind, lapply(split(hb, hb$b), function(g) {
    zz <- g[!is.na(g$z), ]; uz <- if (nrow(zz)) zz[which.max(zz$z), ] else NULL
    fsv <- g$fs[!is.na(g$fs)]; fs <- if (length(fsv)) max(fsv) else as.Date(NA)
    mar <- !is.null(uz) && uz$z <= INI && (is.na(uz$ll) || uz$ll > FIN)   # en el mar toda la ventana
    txt <- if (is.null(uz)) "Sin zarpe en la Hoja Base" else if (is.na(uz$ll)) paste("Zarpo", format(uz$z, "%d/%m"), "sin llegada registrada") else paste("Zarpo", format(uz$z, "%d/%m"), "y llego", format(uz$ll, "%d/%m"))
    comb <- !is.na(fs) && (is.null(uz) || (!is.na(uz$ll) && fs > uz$ll))
    if (comb) txt <- paste0(txt, "; recibio combustible el ", format(fs, "%d/%m"), " sin zarpe posterior")
    # combustible reciente sin zarpe registrado: lo normal es que haya salido (la Hoja Base se llena al volver)
    if (comb && fs <= INI && fs >= INI - DIAS_COMB) mar <- TRUE
    data.frame(b = g$b[1], en_mar = mar, hb_txt = txt, stringsAsFactors = FALSE) }))
  cat("Hoja Base: copia local del", format(file.mtime(file.path(E, "hoja_base_kg.csv")), "%d/%m/%Y"), "(se actualiza con correr.bat)\n")
}
hbi <- function(b) { i <- if (is.null(HBM)) NA else match(b, HBM$b); if (is.na(i)) list(mar = FALSE, txt = "") else list(mar = HBM$en_mar[i], txt = HBM$hb_txt[i]) }

# ---------------- EVENTOS EN LA VENTANA -----------------------------
eventos <- function(ds, ids) {
  out <- list()
  for (id in ids) {
    r <- tryCatch(get("/events", list(`datasets[0]` = ds, `vessels[0]` = id, `start-date` = format(INI),
      `end-date` = format(HOY + 1), limit = 200, offset = 0)), error = function(e) { if (grepl("token", conditionMessage(e))) stop(e); NULL })
    if (is.null(r)) next
    for (e in r$entries) {
      pv <- e$port_visit %||% list()
      pto <- pv$intermediateAnchorage$name %||% pv$startAnchorage$name %||% pv$endAnchorage$name %||% NA
      out[[length(out) + 1]] <- data.frame(inicio = hora(e$start), fin = hora(e$end), lat = as.numeric(e$position$lat %||% NA),
        lon = as.numeric(e$position$lon %||% NA), puerto = as.character(pto), stringsAsFactors = FALSE)
    }
  }
  if (length(out)) do.call(rbind, out) else NULL
}
V <- M[M$b %in% CAT$b & M$VESSEL_IDS != "", ]
cat("Consultando eventos del", format(INI, "%d/%m"), "al", format(FIN, "%d/%m"), "(", nrow(V), "buques con AIS en GFW )...\n")
RES <- list(); PTS <- list()
for (i in seq_len(nrow(V))) {
  ids <- trimws(unlist(strsplit(V$VESSEL_IDS[i], "|", fixed = TRUE))); ids <- ids[ids != ""]
  fe <- eventos(DS_PESCA, ids); pv <- eventos(DS_PUERTO, ids)
  if (!is.null(fe)) fe <- fe[!is.na(fe$inicio) & fe$inicio >= as.POSIXct(INI, tz = "UTC"), , drop = FALSE]
  if (!is.null(fe) && !nrow(fe)) fe <- NULL
  ult_p <- if (!is.null(fe)) max(fe$fin, na.rm = TRUE) else NA
  ult_pto <- if (!is.null(pv) && nrow(pv)) pv[which.max(pv$inicio), ] else NULL
  estado <- if (!is.null(fe)) { if (!is.null(ult_pto) && ult_pto$inicio > ult_p) "Pesco y volvio a puerto" else "Pescando" } else if (!is.null(ult_pto)) "En puerto" else "Sin eventos AIS en la ventana"
  uf <- if (!is.null(fe)) fe[which.max(fe$fin), ] else NULL
  RES[[i]] <- data.frame(Embarcacion = V$EMBARCACION[i], Flota = V$FLOTA[i], Matricula = V$MATRICULA[i], MMSI = V$MMSI[i], Estado = estado,
    Eventos_pesca = if (!is.null(fe)) nrow(fe) else 0,
    Horas_pesca = if (!is.null(fe)) round(sum(as.numeric(difftime(fe$fin, fe$inicio, units = "hours")), na.rm = TRUE), 1) else 0,
    Primer_evento = if (!is.null(fe)) fh(min(fe$inicio)) else "", Ultimo_evento = if (!is.null(uf)) fh(uf$fin) else "",
    Ultima_lat = if (!is.null(uf)) round(uf$lat, 3) else NA, Ultima_lon = if (!is.null(uf)) round(uf$lon, 3) else NA,
    Ultimo_puerto = if (!is.null(ult_pto)) ult_pto$puerto else "", Fecha_ultimo_puerto = if (!is.null(ult_pto)) fh(ult_pto$inicio) else "",
    Hoja_Base = hbi(V$b[i])$txt,
    Alerta = if (!hbi(V$b[i])$mar) "" else if (estado == "Sin eventos AIS en la ventana") "Segun la Hoja Base deberia estar en el mar, y no aparece pescando en AIS" else if (estado == "En puerto") "Recibio combustible o zarpo, pero GFW lo muestra en puerto" else "",
    Emparejamiento = V$EMPAREJAMIENTO[i], stringsAsFactors = FALSE)
  if (!is.null(fe)) PTS[[length(PTS) + 1]] <- data.frame(b = V$EMBARCACION[i], fl = V$FLOTA[i], lat = fe$lat, lon = fe$lon, t = fh(fe$inicio), stringsAsFactors = FALSE)
  if (i %% 10 == 0) cat("  ", i, "de", nrow(V), "\n")
}
R <- if (length(RES)) do.call(rbind, RES) else data.frame()
SIN <- M[M$b %in% CAT$b & M$VESSEL_IDS == "", c("EMBARCACION", "FLOTA", "MATRICULA", "EMPAREJAMIENTO")]
names(SIN) <- c("Embarcacion", "Flota", "Matricula", "Motivo")
if (nrow(SIN)) { bs <- norm(SIN$Embarcacion)
  SIN$Hoja_Base <- vapply(bs, function(b) hbi(b)$txt, "")
  SIN$Alerta <- ifelse(vapply(bs, function(b) hbi(b)$mar, TRUE), "Segun la Hoja Base deberia estar en el mar, y no tiene AIS en GFW", "") }
ORD <- c("Pescando", "Pesco y volvio a puerto", "En puerto", "Sin eventos AIS en la ventana")
if (nrow(R)) R <- R[order(match(R$Estado, ORD), R$Flota, -R$Horas_pesca), ]
P <- if (nrow(R)) R[R$Estado == "Pescando", ] else R
AL <- rbind(if (nrow(R)) data.frame(Embarcacion = R$Embarcacion, Flota = R$Flota, Matricula = R$Matricula, Estado_GFW = R$Estado, Hoja_Base = R$Hoja_Base, Alerta = R$Alerta, stringsAsFactors = FALSE)[R$Alerta != "", ],
            if (nrow(SIN)) data.frame(Embarcacion = SIN$Embarcacion, Flota = SIN$Flota, Matricula = SIN$Matricula, Estado_GFW = SIN$Motivo, Hoja_Base = SIN$Hoja_Base, Alerta = SIN$Alerta, stringsAsFactors = FALSE)[SIN$Alerta != "", ])
if (is.null(AL)) AL <- data.frame()

# ---------------- CONSOLA -------------------------------------------
cat("\nVentana con datos:", format(INI, "%d/%m/%Y"), "al", format(FIN, "%d/%m/%Y"), "(GFW va ~", RETRASO, "dias atrasado)\n")
if (nrow(R)) print(table(factor(R$Estado, levels = ORD)))
cat("Sin AIS en GFW (no se pueden ver):", nrow(SIN), "buques\n")
cat("Deberian estar en el mar segun la Hoja Base, sin pesca en AIS (revisar):", nrow(AL), "buques\n")
if (nrow(AL)) for (i in seq_len(nrow(AL))) cat(sprintf("  %-2s %-24s %s\n", AL$Flota[i], AL$Embarcacion[i], AL$Hoja_Base[i]))
cat("\nPESCANDO:", nrow(P), "buques\n")
if (nrow(P)) for (i in seq_len(nrow(P))) cat(sprintf("  %-2s %-24s %3d eventos  %6.1f h  ultimo %s\n", P$Flota[i], P$Embarcacion[i], P$Eventos_pesca[i], P$Horas_pesca[i], P$Ultimo_evento[i]))

# ---------------- EXCEL ---------------------------------------------
wb <- createWorkbook(creator = "Auditoria de flota (demo, datos ficticios)")
cab <- createStyle(textDecoration = "bold", fgFill = "#1F3864", fontColour = "white", wrapText = TRUE)
hoja <- function(nm, d, titulo) { addWorksheet(wb, nm)
  writeData(wb, nm, titulo, startRow = 1); addStyle(wb, nm, createStyle(textDecoration = "bold", fontSize = 12), rows = 1, cols = 1)
  if (nrow(d)) { writeData(wb, nm, d, startRow = 3, headerStyle = cab); setColWidths(wb, nm, seq_len(ncol(d)), "auto"); freezePane(wb, nm, firstActiveRow = 4) }
  else writeData(wb, nm, "Ninguno", startRow = 3) }
tit <- paste0("Eventos de pesca AIS (Global Fishing Watch) del ", format(INI, "%d/%m/%Y"), " al ", format(FIN, "%d/%m/%Y"), ". Consulta del ", format(HOY, "%d/%m/%Y"), ".")
hoja("Pescando ahora", P, paste("Buques pescando.", tit))
hoja("Todos", R, paste("Todos los buques con AIS en GFW.", tit))
hoja("Revisar AIS", AL, paste("Buques que segun la Hoja Base deberian estar en el mar (zarpe o combustible reciente), pero GFW no les registra pesca.", tit))
hoja("Sin AIS en GFW", SIN, "Buques del catalogo que GFW no tiene o no se pudieron emparejar (ver entrada\\gfw_buques.csv)")
xl <- file.path(OUT, paste0("Faenando_", format(HOY, "%Y%m%d"), ".xlsx"))
saveWorkbook(wb, xl, overwrite = TRUE)

# ---------------- MAPA (HTML, se abre en el navegador) ---------------
pts <- if (length(PTS)) do.call(rbind, PTS) else data.frame(b = character(0), fl = character(0), lat = numeric(0), lon = numeric(0), t = character(0))
pts <- pts[!is.na(pts$lat) & !is.na(pts$lon) & pts$b %in% P$Embarcacion, ]
col <- c(LL = "#1f77b4", PO = "#d62728", CA = "#2ca02c")
html <- paste0('<!DOCTYPE html><html><head><meta charset="utf-8"><title>Pescando ahora</title>
<link rel="stylesheet" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css"/>
<script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js"></script>
<style>html,body,#m{height:100%;margin:0;font-family:Arial} #t{position:absolute;z-index:999;top:10px;left:50px;background:#fff;padding:8px 12px;border-radius:4px;box-shadow:0 1px 4px #888;font-size:13px}</style></head><body>
<div id="t"><b>Pescando ahora: ', nrow(P), ' buques</b><br>', tit, '<br><span style="color:#1f77b4">&#9679; LL</span> <span style="color:#d62728">&#9679; PO</span> <span style="color:#2ca02c">&#9679; CA</span> &middot; punto grande = ultimo evento</div>
<div id="m"></div><script>
var m=L.map("m").setView([11.5,-64],6);
L.tileLayer("https://server.arcgisonline.com/ArcGIS/rest/services/Ocean/World_Ocean_Base/MapServer/tile/{z}/{y}/{x}",{attribution:"Esri, GEBCO, NOAA",maxZoom:13}).addTo(m);
L.tileLayer("https://server.arcgisonline.com/ArcGIS/rest/services/Ocean/World_Ocean_Reference/MapServer/tile/{z}/{y}/{x}",{maxZoom:13}).addTo(m);
var col=', toJSON(as.list(col), auto_unbox = TRUE), ';
var p=', toJSON(pts, dataframe = "rows"), ';
var u=', toJSON(P[!is.na(P$Ultima_lat), c("Embarcacion", "Flota", "Eventos_pesca", "Horas_pesca", "Ultimo_evento", "Ultima_lat", "Ultima_lon")], dataframe = "rows"), ';
p.forEach(function(x){L.circleMarker([x.lat,x.lon],{radius:3,color:col[x.fl]||"#555",weight:1,fillOpacity:0.6}).bindTooltip(x.b+" "+x.t).addTo(m);});
u.forEach(function(x){L.circleMarker([x.Ultima_lat,x.Ultima_lon],{radius:8,color:"#000",weight:1,fillColor:col[x.Flota]||"#555",fillOpacity:0.9})
 .bindPopup("<b>"+x.Embarcacion+"</b> ("+x.Flota+")<br>"+x.Eventos_pesca+" eventos, "+x.Horas_pesca+" h de pesca<br>Ultimo: "+x.Ultimo_evento).addTo(m);});
if(u.length){m.fitBounds(u.map(function(x){return [x.Ultima_lat,x.Ultima_lon]}),{padding:[40,40],maxZoom:8});}
</script></body></html>')
mp <- file.path(OUT, paste0("Mapa_faenando_", format(HOY, "%Y%m%d"), ".html"))
writeLines(html, mp, useBytes = TRUE)
cat("\nListo:\n ", xl, "\n ", mp, "\n")
