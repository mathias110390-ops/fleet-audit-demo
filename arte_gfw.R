# Consulta en Global Fishing Watch el arte de pesca que el sistema le clasifica a un buque
# y sus eventos de pesca (AIS) en las faenas indicadas.
# Uso:  Rscript arte_gfw.R "DEMO ALBACORA" "DEMO-PE-0001"
suppressMessages({ library(httr); library(jsonlite) })
args <- commandArgs(trailingOnly = TRUE)
BUQUE <- if (length(args) >= 1) args[1] else "DEMO ALBACORA"
MATRI <- if (length(args) >= 2) args[2] else "DEMO-PE-0001"
# Faenas a revisar (zarpe, llegada). Cambialas por las que quieras.
FAENAS <- data.frame(
  zarpe   = c("2026-07-01", "2026-08-01", "2026-10-01"),
  llegada = c("2026-07-15", "2026-08-15", "2026-10-15"))

MODO_DEMO <- !file.exists(".gfw_token")   # sin token: respuestas simuladas (gfw_demo.R)
tk <- if (MODO_DEMO) "" else trimws(readLines(".gfw_token", warn = FALSE)[1])
H  <- add_headers(Authorization = paste("Bearer", tk))
B  <- "https://gateway.api.globalfishingwatch.org/v3"
get <- function(ruta, q) {
  r <- GET(paste0(B, ruta), H, query = q, timeout(60))
  if (status_code(r) != 200) stop("GFW respondio ", status_code(r), ": ", substr(content(r, "text", encoding = "UTF-8"), 1, 300))
  fromJSON(content(r, "text", encoding = "UTF-8"), simplifyVector = FALSE)
}
if (MODO_DEMO) { source("gfw_demo.R", local = TRUE); get <- function(ruta, q) gfw_demo_get(ruta, q, getwd())
  cat("MODO DEMO: no hay .gfw_token, se usan respuestas simuladas de GFW (demo_data/gfw).\n") }
`%||%` <- function(a, b) if (is.null(a) || length(a) == 0) b else a
dir.create("salida/gfw", recursive = TRUE, showWarnings = FALSE)

cat("\n== Buscando", BUQUE, "en Global Fishing Watch ==\n")
ds <- "public-global-vessel-identity:latest"
res <- get("/vessels/search", list(query = BUQUE, `datasets[0]` = ds, limit = 20))
ent <- res$entries
if (length(ent) == 0) { cat("Sin resultados por nombre. Probando por matricula...\n"); ent <- get("/vessels/search", list(query = MATRI, `datasets[0]` = ds, limit = 20))$entries }
if (length(ent) == 0) stop("GFW no tiene a este buque (puede que no transmita AIS).")

filas <- list()
for (i in seq_along(ent)) {
  e <- ent[[i]]
  sr <- e$selfReportedInfo %||% list(); ri <- e$registryInfo %||% list(); cs <- e$combinedSourcesInfo %||% list()
  pri <- function(lst, campo) { for (x in lst) { v <- x[[campo]]; if (!is.null(v) && length(v) && nzchar(v[1])) return(as.character(v[1])) }; "" }
  nombre <- pri(c(sr, ri), "shipname")
  bandera <- pri(c(sr, ri), "flag")
  mmsi <- pri(sr, "ssvid")
  ids <- unique(unlist(lapply(sr, function(x) x$vesselId %||% x$id)))
  if (i == 1) cat("Campos de selfReportedInfo:", paste(names(sr[[1]]), collapse = ", "), "\n")
  artes <- unlist(lapply(cs, function(c) lapply(c$geartypes %||% list(), function(g)
    paste0(g$name, " [", g$source %||% "?", " ", g$yearFrom %||% "", "-", g$yearTo %||% "", "]"))))
  tipos <- unlist(lapply(cs, function(c) lapply(c$shiptypes %||% list(), function(g)
    paste0(g$name, " [", g$source %||% "?", "]"))))
  filas[[i]] <- data.frame(n = i, nombre = nombre, bandera = bandera, mmsi = mmsi,
    tx_desde = substr(min(c("9999", unlist(lapply(sr, function(x) x$transmissionDateFrom)))), 1, 10),
    tx_hasta = substr(max(c("0000", unlist(lapply(sr, function(x) x$transmissionDateTo)))), 1, 10),
    vesselIds = paste(ids, collapse = " | "), arte_gfw = paste(unique(artes), collapse = "; "),
    tipo_buque = paste(unique(tipos), collapse = "; "), stringsAsFactors = FALSE)
}
cand <- do.call(rbind, filas)
cat("\nCandidatos encontrados:\n"); print(cand[, c("n", "nombre", "bandera", "mmsi", "tx_desde", "tx_hasta")], row.names = FALSE)
elegido <- which(toupper(cand$bandera) == "VEN" & grepl(gsub(" ", "", toupper(BUQUE)), gsub(" ", "", toupper(cand$nombre))))
if (length(elegido) == 0) elegido <- 1
v <- cand[elegido[1], ]
cat("\nSe usa el candidato", v$n, ":", v$nombre, "| bandera", v$bandera, "| MMSI", v$mmsi, "\n")
cat(">> ARTE DE PESCA QUE GFW LE CLASIFICA:", v$arte_gfw, "\n")

IDS <- unique(unlist(strsplit(cand$vesselIds[cand$mmsi == v$mmsi & toupper(cand$bandera) == toupper(v$bandera)], " \\| ")))
cat("vesselIds usados:", length(IDS), "\n")
ev_todos <- list()
for (k in seq_len(nrow(FAENAS))) {
  cat("\n-- Eventos de pesca", FAENAS$zarpe[k], "a", FAENAS$llegada[k], "--\n")
  for (id in IDS) {
    r <- try(get("/events", list(`datasets[0]` = "public-global-fishing-events:latest", `vessels[0]` = id,
      `start-date` = FAENAS$zarpe[k], `end-date` = FAENAS$llegada[k], limit = 200, offset = 0)), silent = TRUE)
    if (inherits(r, "try-error")) { cat("  ", id, ": ", conditionMessage(attr(r, "condition")), "\n"); next }
    for (e in r$entries) ev_todos[[length(ev_todos) + 1]] <- data.frame(faena = paste(FAENAS$zarpe[k], FAENAS$llegada[k]),
      inicio = e$start, fin = e$end, lat = e$position$lat, lon = e$position$lon,
      horas = round(as.numeric(difftime(as.POSIXct(e$end, format = "%Y-%m-%dT%H:%M:%S", tz = "UTC"),
        as.POSIXct(e$start, format = "%Y-%m-%dT%H:%M:%S", tz = "UTC"), units = "hours")), 1),
      dist_costa_km = e$distances$startDistanceFromShoreKm %||% NA,
      vel_media_nudos = e$fishing$averageSpeedKnots %||% NA, stringsAsFactors = FALSE)
  }
}
ev <- if (length(ev_todos)) do.call(rbind, ev_todos) else data.frame()
cat("\nEventos de pesca encontrados:", nrow(ev), "\n")
if (nrow(ev)) print(aggregate(cbind(eventos = 1, horas = horas) ~ faena, ev, sum))

cat("\n== Diagnostico 2026 completo (todos los ids) ==\n")
tipos <- c(pesca = "public-global-fishing-events:latest", apagones_AIS = "public-global-gaps-events:latest", puerto = "public-global-port-visits-events:latest")
diag <- data.frame()
for (nm in names(tipos)) for (id in IDS) {
  r <- try(get("/events", list(`datasets[0]` = tipos[[nm]], `vessels[0]` = id, `start-date` = "2026-01-01", `end-date` = as.character(Sys.Date()), limit = 500, offset = 0)), silent = TRUE)
  if (inherits(r, "try-error")) { cat("  ", nm, id, ": error\n"); next }
  for (e in r$entries) diag <- rbind(diag, data.frame(tipo = nm, inicio = e$start, fin = e$end, lat = e$position$lat %||% NA, lon = e$position$lon %||% NA, stringsAsFactors = FALSE))
}
if (nrow(diag)) { diag$mes <- substr(diag$inicio, 1, 7); print(table(diag$tipo, diag$mes)); write.csv(diag, file.path("salida/gfw", paste0("GFW_diagnostico_2026_", gsub(" ", "_", BUQUE), ".csv")), row.names = FALSE) } else cat("Sin eventos de ningun tipo en 2026.\n")

arch <- file.path("salida/gfw", paste0("GFW_", gsub(" ", "_", BUQUE), "_", format(Sys.Date(), "%Y%m%d"), ".csv"))
write.csv(cand, sub(".csv", "_candidatos.csv", arch), row.names = FALSE, fileEncoding = "UTF-8")
if (nrow(ev)) write.csv(ev, sub(".csv", "_eventos.csv", arch), row.names = FALSE, fileEncoding = "UTF-8")
cat("\nGuardado en salida/gfw/\n")
