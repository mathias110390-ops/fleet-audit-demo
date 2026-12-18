# =====================================================================
# MODO DEMO DE GLOBAL FISHING WATCH
# Imita las respuestas del API v3 de GFW (/vessels/search y /events) para
# los buques ficticios de demo_data/gfw/buques_gfw_demo.csv.
# faenando_gfw.R y arte_gfw.R lo usan solo cuando NO hay archivo .gfw_token.
# Con un token propio (guardar_token_gfw.bat) consultan el API real.
# Las fechas de los eventos se calculan desde hoy, para que la ventana de
# "quien esta pescando ahora" siempre tenga datos.
# =====================================================================
gfw_demo_get <- function(ruta, q, dir = getwd()) {
  D <- read.csv(file.path(dir, "demo_data", "gfw", "buques_gfw_demo.csv"), colClasses = "character", fileEncoding = "UTF-8")
  hoy <- Sys.Date(); fin <- hoy - 3
  D$hasta[D$hasta == "hoy"] <- format(hoy)          # buques que siguen transmitiendo
  iso <- function(t) format(t, "%Y-%m-%dT%H:%M:%S.000Z", tz = "UTC")
  if (ruta == "/vessels/search") {
    qq <- gsub("[^A-Z0-9]", "", toupper(q$query))
    k <- which(gsub("[^A-Z0-9]", "", toupper(D$shipname)) == qq | gsub("[^A-Z0-9]", "", toupper(D$matricula)) == qq)
    ent <- lapply(k, function(i) list(
      selfReportedInfo = list(list(id = D$vessel_id[i], ssvid = D$ssvid[i], shipname = D$shipname[i], flag = D$flag[i],
        callsign = D$callsign[i], imo = "", transmissionDateFrom = paste0(D$desde[i], "T00:00:00Z"), transmissionDateTo = paste0(D$hasta[i], "T00:00:00Z"))),
      registryInfo = list(),
      combinedSourcesInfo = list(list(vesselId = D$vessel_id[i],
        geartypes = list(list(name = D$arte[i], source = "DEMO", yearFrom = substr(D$desde[i], 1, 4), yearTo = substr(D$hasta[i], 1, 4))),
        shiptypes = list(list(name = "FISHING", source = "DEMO"))))))
    return(list(entries = ent, total = length(ent)))
  }
  if (ruta == "/events") {
    i <- match(q[["vessels[0]"]], D$vessel_id); if (is.na(i)) return(list(entries = list(), total = 0))
    d1 <- as.Date(q[["start-date"]]); d2 <- as.Date(q[["end-date"]]); if (is.na(d2)) d2 <- hoy
    hasta <- as.Date(D$hasta[i]); dias <- seq(d1, min(d2 - 1, hasta), by = 1); if (d1 > min(d2 - 1, hasta)) dias <- as.Date(character(0))
    plan <- D$plan[i]; la <- as.numeric(D$lat[i]); lo <- as.numeric(D$lon[i])
    sem <- sum(utf8ToInt(D$vessel_id[i]))
    pesca_dia <- function(d) {
      if (d > fin) return(FALSE)
      if (d >= fin - 6) return(plan == "pescando" || (plan == "volvio" && d <= fin - 3))
      if (plan == "nada") return(FALSE)
      ((as.numeric(d) + sem) %% 20) < 12           # historia: faenas de ~12 dias cada ~20 dias
    }
    puerto_dia <- function(d) {
      if (d > fin) return(FALSE)
      if (d >= fin - 6) return((plan == "volvio" && d == fin - 1) || (plan == "puerto" && d == fin - 4))
      if (plan == "nada") return(FALSE)
      ((as.numeric(d) + sem) %% 20) == 13
    }
    ds <- q[["datasets[0]"]]; out <- list()
    for (d in as.list(dias)) {
      set.seed(as.numeric(d) + sem)
      t0 <- as.POSIXct(paste(d, "00:00:00"), tz = "UTC") + 3600 * sample(5:12, 1)
      if (grepl("fishing", ds) && pesca_dia(d)) out[[length(out) + 1]] <- list(id = paste0("demo-", sem, "-", as.numeric(d)), type = "fishing",
        start = iso(t0), end = iso(t0 + 3600 * sample(4:9, 1)), position = list(lat = la + rnorm(1, 0, 0.15), lon = lo + rnorm(1, 0, 0.15)),
        distances = list(startDistanceFromShoreKm = round(runif(1, 60, 220))), fishing = list(averageSpeedKnots = round(runif(1, 2, 5), 1)))
      if (grepl("port", ds) && puerto_dia(d)) out[[length(out) + 1]] <- list(id = paste0("demo-p-", sem, "-", as.numeric(d)), type = "port_visit",
        start = iso(t0), end = iso(t0 + 3600 * 30), position = list(lat = as.numeric(D$puerto_lat[i]), lon = as.numeric(D$puerto_lon[i])),
        port_visit = list(startAnchorage = list(name = D$puerto[i])))
      if (grepl("gaps", ds) && plan != "nada" && ((as.numeric(d) + sem) %% 45) == 0) out[[length(out) + 1]] <- list(id = paste0("demo-g-", sem, "-", as.numeric(d)),
        type = "gap", start = iso(t0), end = iso(t0 + 3600 * 14), position = list(lat = la, lon = lo))
    }
    lim <- suppressWarnings(as.integer(q$limit)); if (!is.na(lim) && length(out) > lim) out <- out[seq_len(lim)]
    return(list(entries = out, total = length(out)))
  }
  stop("Modo demo: ruta de GFW no simulada: ", ruta)
}
