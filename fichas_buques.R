# =====================================================================
# FICHAS POR BUQUE (Word, una hoja por buque)
# Se ejecuta con fichas.bat (aparte de correr.bat). Usa lo ultimo que dejo correr.bat:
#   SIRENA.xlsx, entrada/hoja_base_kg.csv, entrada/categoria_hp_buques.csv, entrada/lances_limpios.csv,
#   entrada/zonas_faena.csv, entrada/metas.csv, entrada/categorias_hp.csv, catalogos y alias.
# Argumento: nombres de buques separados por coma, o LL / PO / CA, o vacio = todos.
# Salida: fichas/<fecha>/<FLOTA>/Ficha <BUQUE> <anio>.docx  y  fichas/<fecha>/Resumen_fichas_<fecha>.xlsx
# Reglas:
#   - Categoria: forzada > HP totales > Sirena > respaldo (igual que la auditoria).
#   - Consumo que sube >10 % frente a la faena anterior, solo si la duracion es similar (+-20 % o 2 dias).
#   - Litros por dia que suben >25 % frente a la faena anterior.
#   - Litros por milla >30 % sobre la mediana de su flota, categoria y zona (Caribe/Atlantico; la faena Mixta se compara con ambas),
#     o >25 % sobre la faena anterior.
#   - Diferencias Sirena - Hoja Base de mas de 10 % en combustible o mas de 3 dias.
# =====================================================================
PAQ <- c("readxl", "openxlsx", "officer", "flextable", "ggplot2", "maps", "mapdata")
falta_paq <- PAQ[!vapply(PAQ, requireNamespace, logical(1), quietly = TRUE)]
if (length(falta_paq)) { cat("Instalando paquetes (solo la primera vez):", paste(falta_paq, collapse = ", "), "\n")
  try(install.packages(falta_paq, repos = "https://cloud.r-project.org"), silent = TRUE) }
suppressPackageStartupMessages({library(readxl); library(openxlsx); library(officer); library(flextable); library(ggplot2)})
COSTA <- requireNamespace("maps", quietly = TRUE) && requireNamespace("mapdata", quietly = TRUE)
if (COSTA) suppressPackageStartupMessages(library(mapdata))

# ---------------- CONFIGURACION -------------------------------------
ANIO   <- 2026
FLOTAS <- c("LL", "PO", "CA")
UMBRAL_COMB <- 0.10; UMBRAL_LDIA <- 0.25; UMBRAL_LMILLA_REF <- 0.30; UMBRAL_LMILLA_ANT <- 0.25; UMBRAL_REMANENTE <- 500
DIAS_SIMILAR <- 0.20; MIN_REF <- 5
PUERTOS <- data.frame(n = c("Güiria", "Cumaná", "Puerto La Cruz", "Pampatar", "Punto Fijo", "La Vela"),
                      lat = c(10.57, 10.46, 10.22, 11.00, 11.70, 11.46), lon = c(-62.30, -64.18, -64.63, -63.79, -70.21, -69.57))
args <- commandArgs(trailingOnly = FALSE)
f <- sub("--file=", "", args[grep("--file=", args)])
DIR <- if (length(f)) dirname(normalizePath(f)) else if (requireNamespace("rstudioapi", quietly = TRUE) && rstudioapi::isAvailable())
  dirname(rstudioapi::getSourceEditorContext()$path) else getwd()
PEDIDO <- paste(commandArgs(trailingOnly = TRUE), collapse = " ")
E <- file.path(DIR, "entrada")
HOY <- format(Sys.Date(), "%Y%m%d"); OUT <- file.path(DIR, "fichas", HOY); dir.create(OUT, showWarnings = FALSE, recursive = TRUE)
TMP <- file.path(tempdir(), "mapas_fichas"); dir.create(TMP, showWarnings = FALSE)

# ---------------- FUNCIONES ------------------------------------------
norm <- function(x) {
  x <- toupper(chartr("áéíóúüñÁÉÍÓÚÜÑ", "aeiouunAEIOUUN", enc2utf8(as.character(x))))
  x <- gsub("\\(.*?\\)", "", x); x <- gsub("[^A-Z0-9 ]", " ", x); trimws(gsub("\\s+", " ", x))
}
leer <- function(nm) read.csv(file.path(E, nm), fileEncoding = "UTF-8-BOM", colClasses = "character")
num_es <- function(x) { x <- trimws(as.character(x)); x[x == ""] <- NA; suppressWarnings(as.numeric(gsub(",", ".", gsub("\\.", "", x)))) }
fch <- function(x) as.Date(x, format = "%d/%m/%Y")
buscar_col <- function(nombres, patron) { i <- grep(patron, norm(nombres)); if (!length(i)) stop("No encuentro la columna '", patron, "'"); nombres[i[1]] }
fmt <- function(v, d = 0) ifelse(is.na(v), "s/d", formatC(v, format = "f", digits = d, big.mark = ".", decimal.mark = ","))
pct <- function(v) paste0(ifelse(v >= 0, "+", ""), fmt(v * 100, 1), " %")
pos <- function(x) !is.na(x) & x > 0
nn <- function(x) if (length(x) && !is.na(x) && x > 0) x else NA_real_
aviso_viejo <- function(arch, ref) if (file.exists(arch) && file.exists(ref) && file.mtime(arch) < file.mtime(ref))
  cat("AVISO:", basename(arch), "es anterior a", basename(ref), "- conviene correr primero correr.bat\n")

# ---------------- LECTURA ---------------------------------------------
for (a in c("lances_limpios.csv", "categoria_hp_buques.csv")) aviso_viejo(file.path(E, a), file.path(DIR, "SIRENA.xlsx"))
alias <- leer("alias_buques.csv"); alias$a <- norm(alias$NOMBRE_SIRENA); alias$o <- norm(alias$NOMBRE_OFICIAL)
ali <- function(b) ifelse(b %in% alias$a, alias$o[match(b, alias$a)], b)

s <- as.data.frame(read_excel(file.path(DIR, "SIRENA.xlsx"))); cn <- names(s)
S <- data.frame(b = ali(norm(s[[buscar_col(cn, "^EMBARCACION$")]])), z = as.Date(s[[buscar_col(cn, "FECHA DE SALIDA")]]),
  ll = as.Date(s[[buscar_col(cn, "FECHA DE LLEGADA")]]), dias = as.numeric(s[[buscar_col(cn, "^DIAS DE FAENA$")]]),
  mt = as.numeric(s[[buscar_col(cn, "DISTANCIA TOTAL RECORRIDA")]]), ct = as.numeric(s[[buscar_col(cn, "TOTAL COMBUSTIBLE .*CAMPANA")]]),
  lan = as.numeric(s[[buscar_col(cn, "^N LANCES$")]]), mp = as.numeric(s[[buscar_col(cn, "TOTAL DISTANCIA .*PESCA EFECTIVA")]]),
  cp = as.numeric(s[[buscar_col(cn, "COMBUSTIBLE CONSUMIDO EN FAENA DE PESCA")]]), cat = as.character(s[[buscar_col(cn, "CATEGOR")]]), stringsAsFactors = FALSE)
S <- S[!is.na(S$b) & S$b != "" & !is.na(S$z) & format(S$z, "%Y") == as.character(ANIO), ]
k <- pos(S$ct) & S$ct < 1000; S$ct[k] <- S$ct[k] * 1000                     # 58,686 -> 58.686
k <- pos(S$cp) & S$cp < 1000; S$cp[k] <- S$cp[k] * 1000                     # idem para el combustible en pesca (36,55 -> 36.550)
# Sirena a veces repite una faena (mismo buque, salida y llegada): se unen las filas si no se contradicen
campos <- c("dias", "mt", "ct", "lan", "mp", "cp"); quitar <- integer(0)
for (i in split(seq_len(nrow(S)), paste(S$b, S$z, S$ll))) {
  if (length(i) < 2) next
  if (any(vapply(campos, function(k) { v <- S[[k]][i]; length(unique(v[pos(v)])) > 1 }, logical(1)))) next
  for (k in campos) { v <- S[[k]][i]; if (any(pos(v))) S[[k]][i[1]] <- v[pos(v)][1] }
  quitar <- c(quitar, i[-1]) }
if (length(quitar)) S <- S[-quitar, ]
S$cp[!pos(S$cp)] <- NA; S$mp[is.na(S$cp)] <- NA
S$mn <- S$mt - S$mp; S$cn <- S$ct - S$cp
lm <- function(c, m) { v <- ifelse(pos(c) & pos(m), c / m, NA); v[!is.na(v) & (v < 1 | v > 150)] <- NA; v }
S$lm_t <- lm(S$ct, S$mt); S$lm_p <- lm(S$cp, S$mp); S$lm_n <- lm(S$cn, S$mn)
S$k <- paste(S$b, format(S$z, "%Y-%m-%d"))

hb <- leer("hoja_base_kg.csv"); names(hb) <- norm(names(hb))
HB <- data.frame(b = ali(norm(hb$EMBARCACION)), z = fch(hb$`FECHA ZARPE`), ll = fch(hb$`FECHA LLEGADA`), dias = num_es(hb$`DIAS DE FAENA`),
  comb = num_es(hb$`COMBUSTIBLE CONSUMIDO LTS`), kg = num_es(hb$`DESCARGA TOTAL KG`), sal = num_es(hb$`COMBUSTIBLE DE SALIDA LTS`), lleg = num_es(hb$`COMBUSTIBLE DE LLEGADA`),
  sum = num_es(hb$`COMBUSTIBLE SUMINISTRADO LTS`), fs = fch(hb$`FECHA DEL SUMINISTRO`), stringsAsFactors = FALSE)
# si la Hoja Base trae vacias las columnas calculadas (formulas), se calculan aqui
HB$dias <- ifelse(is.na(HB$dias) & !is.na(HB$ll) & !is.na(HB$z), as.numeric(HB$ll - HB$z), HB$dias)
HB$comb <- ifelse(is.na(HB$comb), HB$sal - HB$lleg, HB$comb)
# sin combustible de llegada, la formula de la Hoja Base da consumo = salida: ese consumo no vale
sin_lleg <- !is.na(HB$z) & is.na(HB$lleg) & !is.na(HB$sal) & !is.na(HB$comb) & abs(HB$comb - HB$sal) < 1
if (any(sin_lleg)) cat("AVISO: falta el combustible de llegada en la Hoja Base; no se usa el consumo de:", paste(HB$b[sin_lleg], format(HB$z[sin_lleg], "%d/%m"), collapse = "; "), "\n")
HB$comb[sin_lleg] <- NA

cata <- leer("catalogo_buques.csv"); cata <- data.frame(b = norm(cata$EMBARCACION), FLOTA = cata$FLOTA, ESTADO = cata$ESTADO, MAT = NA)
if (file.exists(file.path(E, "catalogo_google.csv"))) { cg <- leer("catalogo_google.csv"); names(cg) <- norm(names(cg))
  cg <- data.frame(b = norm(cg$EMBARCACION), FLOTA = cg$`TIPO DE FLOTA`, ESTADO = cg$ESTADO, MAT = cg$MATRICULA); cg <- cg[cg$b != "", ]
  cata <- rbind(cg, cata[!cata$b %in% cg$b, ]) }
cata <- cata[!duplicated(cata$b), ]
hpc <- if (file.exists(file.path(E, "categoria_hp_buques.csv"))) { x <- leer("categoria_hp_buques.csv"); data.frame(b = ali(norm(x$EMBARCACION)), cat_hp = x$CATEGORIA_HP,
  hp = suppressWarnings(as.numeric(x$HP_TOTAL)), mat = x$MATRICULA) } else data.frame(b = character(0), cat_hp = character(0), hp = numeric(0), mat = character(0))
hpc$cat_hp[hpc$cat_hp == ""] <- NA; hpc <- hpc[!duplicated(hpc$b), ]
forz <- leer("categoria_forzada.csv"); forz <- data.frame(b = as.character(ali(norm(forz$EMBARCACION))), cf = as.character(forz$CATEGORIA))
resp <- leer("categorias_buques.csv"); resp <- data.frame(b = norm(resp$EMBARCACION), cr = resp$CATEGORIA)
ct_hp <- leer("categorias_hp.csv"); ct_hp$HP_MIN <- as.numeric(ct_hp$HP_MIN); ct_hp$HP_MAX <- suppressWarnings(as.numeric(ct_hp$HP_MAX))
rango <- function(cat) { i <- match(cat, ct_hp$CATEGORIA); if (is.na(i)) return(NA_character_)
  if (is.na(ct_hp$HP_MAX[i])) paste("desde", fmt(ct_hp$HP_MIN[i]), "HP") else paste(fmt(ct_hp$HP_MIN[i]), "a", fmt(ct_hp$HP_MAX[i]), "HP") }
metas <- leer("metas.csv"); metas$META <- as.numeric(metas$META)

cat_sir <- tapply(seq_len(nrow(S)), S$b, function(i) { i <- i[order(S$z[i])]; v <- S$cat[i][grepl("^Categor", S$cat[i])]
  if (length(v)) sub("^Categor[^ ]* ", "", v[length(v)]) else NA_character_ })
categoria_de <- function(b) {
  v <- c(forz$cf[match(b, forz$b)], hpc$cat_hp[match(b, hpc$b)], cat_sir[b], resp$cr[match(b, resp$b)])
  v <- v[!is.na(v) & v != ""]; if (length(v)) unname(v[1]) else NA_character_ }

zf <- if (file.exists(file.path(E, "zonas_faena.csv"))) leer("zonas_faena.csv") else data.frame(Embarcacion = character(0), Fecha_salida = character(0), Zona = character(0))
zf$k <- paste(ali(norm(zf$Embarcacion)), zf$Fecha_salida); zf$Zona <- sub("Atlantico", "Atlántico", zf$Zona)
S$zona <- zf$Zona[match(S$k, zf$k)]
L <- if (file.exists(file.path(E, "lances_limpios.csv"))) leer("lances_limpios.csv") else NULL
if (!is.null(L)) { names(L) <- norm(names(L))
  L <- data.frame(b = ali(norm(L$EMBARCACION)), k = paste(ali(norm(L$EMBARCACION)), L$`FECHA DE SALIDA`), n = suppressWarnings(as.numeric(L$`N DE LANCE`)),
    lat = as.numeric(L$LATITUD), lon = as.numeric(L$LONGITUD), ok = grepl("^(OK|Corregido)", L$ESTADO), stringsAsFactors = FALSE)
  L <- L[L$ok & !is.na(L$lat) & !is.na(L$lon), ] }

S$FLOTA <- cata$FLOTA[match(S$b, cata$b)]
S$CAT <- vapply(S$b, categoria_de, "")
R <- S[!is.na(S$FLOTA) & !is.na(S$zona), ]
zt <- function(z) if (z %in% "Mixta") "Caribe y el Atlántico" else z   # texto de zona para las alertas
referencia <- function(fl, cat, zona) {
  zs <- if (zona == "Mixta") c("Caribe", "Atlántico", "Mixta") else zona   # faena mixta: se compara con las dos zonas juntas
  zl <- if (zona == "Mixta") "Caribe y Atlántico" else zona
  g <- R[R$FLOTA == fl & R$CAT %in% cat & R$zona %in% zs, ]; lab <- paste0(fl, " cat. ", cat, " - ", zl)
  if (sum(!is.na(g$lm_t)) < MIN_REF) { g <- R[R$FLOTA == fl & R$zona %in% zs, ]; lab <- paste0(fl, " todas las categorías - ", zl) }
  list(lab = lab, n = sum(!is.na(g$lm_t)), t = median(g$lm_t, na.rm = TRUE), nv = median(g$lm_n, na.rm = TRUE), p = median(g$lm_p, na.rm = TRUE))
}

# ---------------- SELECCION DE BUQUES ---------------------------------
todos <- sort(unique(c(S$b, HB$b[!is.na(HB$z) & format(HB$z, "%Y") == as.character(ANIO)])))
todos <- todos[cata$FLOTA[match(todos, cata$b)] %in% FLOTAS]
pedido <- trimws(strsplit(PEDIDO, ",")[[1]]); pedido <- pedido[pedido != ""]
if (!length(pedido)) sel <- todos else {
  sel <- character(0)
  for (p in pedido) {
    q <- norm(p)
    if (q %in% FLOTAS) { sel <- c(sel, todos[cata$FLOTA[match(todos, cata$b)] == q]); next }
    q <- ali(q)
    if (q %in% todos) { sel <- c(sel, q); next }
    cand <- todos[grepl(q, todos, fixed = TRUE)]
    if (length(cand) == 1) { cat("Uso", cand, "para", p, "\n"); sel <- c(sel, cand); next }
    d <- adist(q, todos)[1, ]; j <- which.min(d)
    if (d[j] <= 2) { cat("Uso", todos[j], "para", p, "\n"); sel <- c(sel, todos[j]) }
    else cat("NO ENCONTRE '", p, "'. Quisiste decir: ", paste(todos[order(d)][1:3], collapse = ", "), "?\n", sep = "")
  }
  sel <- unique(sel) }
if (!length(sel)) stop("No hay buques para generar fichas.")
cat("Generando", length(sel), "fichas...\n")

# ---------------- DATOS DE UN BUQUE ------------------------------------
datos_buque <- function(b) {
  fl <- cata$FLOTA[match(b, cata$b)]; cat_b <- categoria_de(b)
  me <- metas[metas$FLOTA == fl & metas$CATEGORIA %in% cat_b, ]; meta <- function(k) { v <- me$META[me$INDICADOR == k]; if (length(v)) v else NA }
  sv <- S[S$b == b, ]; sv <- sv[order(sv$z), ]; H <- HB[which(HB$b == b & !is.na(HB$z)), ]
  rows <- list(); usadas <- integer(0)
  # fila de la Hoja Base de la misma faena: zarpe a +-3 dias o, si no hay, periodos (zarpe-llegada) que se solapan (solo si es una unica)
  par_hb <- function(x) {
    libre <- !(seq_len(nrow(H)) %in% usadas); dz <- abs(as.numeric(H$z - x$z))
    j <- which(dz <= 3 & libre)
    if (length(j)) return(j[which.min(dz[j])])
    fin <- if (!is.na(x$ll)) as.numeric(x$ll) else as.numeric(x$z) + ifelse(pos(x$dias), x$dias, 0)
    j <- which(as.numeric(H$z) <= fin & ifelse(is.na(H$ll), as.numeric(H$z), as.numeric(H$ll)) >= as.numeric(x$z) & libre)
    if (length(j) == 1) j else NA_integer_
  }
  for (i in seq_len(nrow(sv))) {
    x <- sv[i, ]; jh <- par_hb(x); h <- H[jh, ]; tiene_h <- !is.na(jh); if (tiene_h) usadas <- c(usadas, jh)
    comb <- if (pos(x$ct)) x$ct else if (tiene_h) h$comb else NA
    rows[[length(rows) + 1]] <- list(z = x$z, ll = x$ll, dias = nn(x$dias), lances = nn(x$lan), kg = if (tiene_h) nn(h$kg) else NA, comb = nn(comb),
      origen = "Sirena", k = x$k, zona = x$zona, comb_src = if (pos(x$ct)) "Sirena" else "Hoja Base", mt = nn(x$mt), mp = nn(x$mp), mn = nn(x$mn),
      lm_t = x$lm_t, lm_n = x$lm_n, lm_p = x$lm_p, hb_comb = if (tiene_h) h$comb else NA, hb_dias = if (tiene_h) h$dias else NA, hb_sal = if (tiene_h) h$sal else NA, hb_lleg = if (tiene_h) h$lleg else NA)
  }
  for (i in seq_len(nrow(H))) { h <- H[i, ]
    if (i %in% usadas) next
    if (length(rows) && any(vapply(rows, function(r) abs(as.numeric(h$z - r$z)) <= 3, logical(1)))) next
    rows[[length(rows) + 1]] <- list(z = h$z, ll = h$ll, dias = nn(h$dias), lances = NA, kg = nn(h$kg), comb = nn(h$comb), origen = "Hoja Base", k = NA, zona = NA,
      comb_src = "Hoja Base", mt = NA, mp = NA, mn = NA, lm_t = NA, lm_n = NA, lm_p = NA, hb_comb = h$comb, hb_dias = h$dias, hb_sal = h$sal, hb_lleg = h$lleg) }
  rows <- rows[order(vapply(rows, function(r) as.numeric(r$z), 0))]
  HS <- HB[which(HB$b == b), ]; sup <- HS[!is.na(HS$fs) & pos(HS$sum), ]; prevz <- as.Date(paste0(ANIO, "-01-01")); prevzona <- NA
  for (i in seq_along(rows)) { r <- rows[[i]]
    r$sumin <- { v <- sum(sup$sum[sup$fs > prevz & sup$fs <= r$z]); if (v > 0) v else NA }; prevz <- r$z
    r$zona_est <- FALSE
    if (is.na(r$zona) && !is.na(prevzona)) { r$zona <- prevzona; r$zona_est <- TRUE } else if (!is.na(r$zona)) prevzona <- r$zona
    if (is.na(r$zona)) r$zona <- "Sin posición"
    r$kgl <- r$kg / r$lances; r$kgd <- r$kg / r$dias; r$lkg <- r$comb / r$kg; r$ldia <- r$comb / r$dias
    ok <- function(v, m, mayor = TRUE) if (is.na(v) || is.na(m)) NA else if (mayor) v >= m else v <= m
    r$ok <- c(ok(r$kg, meta("KG")), ok(r$kgl, meta("KG_LANCE")), ok(r$kgd, meta("KG_DIA")), ok(r$lkg, meta("COMB_L_KG"), FALSE))
    r$ref <- if (r$zona %in% c("Caribe", "Atlántico", "Mixta")) referencia(fl, cat_b, r$zona) else NULL
    r$per <- paste0(format(r$z, "%d/%m"), " – ", ifelse(is.na(r$ll), "s/d", format(r$ll, "%d/%m")))
    r$hl <- character(0); rows[[i]] <- r }
  list(b = b, fl = fl, cat = cat_b, post = sup[sup$fs > prevz, ], est = cata$ESTADO[match(b, cata$b)], mat = { m <- hpc$mat[match(b, hpc$b)]; if (is.na(m)) cata$MAT[match(b, cata$b)] else m },
       hp = hpc$hp[match(b, hpc$b)], metas = c(KG = meta("KG"), KGL = meta("KG_LANCE"), KGD = meta("KG_DIA"), LKG = meta("COMB_L_KG")), F = rows)
}

# ---------------- ALERTAS ----------------------------------------------
alertas <- function(D) {
  F <- D$F; obs <- list(); add <- function(t, x) obs[[length(obs) + 1]] <<- c(t, x)
  ult <- function(i, campo) { j <- rev(seq_len(i - 1)); j <- j[vapply(j, function(q) !is.na(F[[q]][[campo]]), logical(1))]; if (length(j)) j[1] else NA }
  for (i in seq_along(F)) { f <- F[[i]]; m <- format(f$z, "%d/%m"); subio <- NULL
    p <- ult(i, "comb")
    if (!is.na(f$comb) && !is.na(p)) { r <- f$comb / F[[p]]$comb - 1
      parec <- !is.na(f$dias) && !is.na(F[[p]]$dias) && abs(f$dias - F[[p]]$dias) <= max(2, DIAS_SIMILAR * F[[p]]$dias)
      if (r > UMBRAL_COMB && parec) { f$hl <- c(f$hl, "dif"); subio <- list(r = r, p = F[[p]]) } }
    if (i > 1 && !F[[i - 1]]$zona %in% "Sin posición" && !f$zona %in% "Sin posición" && f$zona != F[[i - 1]]$zona)
      add(paste0("Cambio de zona (", m, "):"), paste0("pasó de pescar en el ", zt(F[[i - 1]]$zona), " al ", zt(f$zona), "."))
    q <- ult(i, "ldia")
    if (!is.na(f$ldia) && !is.na(q) && f$ldia / F[[q]]$ldia - 1 > UMBRAL_LDIA) { f$hl <- c(f$hl, "ldia"); subio <- NULL
      add(paste0("Más combustible por día (", m, "):"), paste0("consumió ", fmt(f$comb), " L en ", fmt(f$dias), " días (", fmt(f$ldia), " L por día); en la faena anterior fueron ",
        fmt(F[[q]]$comb), " L en ", fmt(F[[q]]$dias), " días (", fmt(F[[q]]$ldia), " L por día). Sube ", pct(f$ldia / F[[q]]$ldia - 1), ".")) }
    if (!is.null(subio)) add(paste0("Consumo sube (", m, "):"), paste0(fmt(f$comb), " L en ", fmt(f$dias), " días, ", fmt(f$comb - subio$p$comb), " L más que la faena anterior (",
      pct(subio$r), "), que duró casi lo mismo (", fmt(subio$p$dias), " días)."))
    if (!is.null(f$ref)) { ex <- character(0)
      for (kk in list(c("lm_t", "t", "total"), c("lm_n", "nv", "en navegación"), c("lm_p", "p", "en pesca"))) {
        v <- f[[kk[1]]]; rr <- f$ref[[kk[2]]]
        if (!is.na(v) && !is.na(rr) && v / rr - 1 > UMBRAL_LMILLA_REF) { f$hl <- c(f$hl, kk[1]); ex <- c(ex, paste0(fmt(v, 1), " L por milla ", kk[3], " (mediana ", fmt(rr, 1), ")")) } }
      if (length(ex)) add(paste0("Consumo por milla alto para su grupo (", m, "):"), paste0(paste(ex, collapse = "; "), ". Grupo de comparación: ", f$ref$lab, ", ", f$ref$n, " faenas.")) }
    q <- ult(i, "lm_t")
    if (!is.na(f$lm_t) && !is.na(q) && f$lm_t / F[[q]]$lm_t - 1 > UMBRAL_LMILLA_ANT) { f$hl <- c(f$hl, "lm_t")
      add(paste0("Consumo por milla sube (", m, "):"), paste0("pasa de ", fmt(F[[q]]$lm_t, 1), " a ", fmt(f$lm_t, 1), " L por milla (", pct(f$lm_t / F[[q]]$lm_t - 1), ") frente a la faena anterior.")) }
    if (!is.na(f$comb) && !is.na(f$hb_sal) && f$comb > f$hb_sal) { f$hl <- c(f$hl, "comb")
      add(paste0("Consumo mayor que el combustible a bordo (", m, "):"), paste0("declara ", fmt(f$comb), " L consumidos y zarpó con ", fmt(f$hb_sal), " L.")) }
    if (f$origen == "Sirena" && f$comb_src == "Sirena" && !is.na(f$hb_comb) && f$hb_comb > 0 && abs(f$comb / f$hb_comb - 1) > 0.10) { f$hl <- c(f$hl, "comb")
      add(paste0("Sirena y Hoja Base no coinciden (", m, "):"), paste0("combustible ", fmt(f$comb), " L en Sirena y ", fmt(f$hb_comb), " L en la Hoja Base.")) }
    if (f$origen == "Sirena" && !is.na(f$dias) && !is.na(f$hb_dias) && abs(f$dias - f$hb_dias) > 3) { f$hl <- c(f$hl, "dias")
      add(paste0("Días de faena no coinciden (", m, "):"), paste0("Sirena registra ", fmt(f$dias), " días y la Hoja Base ", fmt(f$hb_dias), ".")) }
    F[[i]] <- f }
  prevf <- NULL                                                      # balance del tanque (Hoja Base)
  for (i in seq_along(F)) { f <- F[[i]]; m <- format(f$z, "%d/%m")
    qu <- if (!is.null(prevf) && !is.na(prevf$hb_lleg)) prevf$hb_lleg else NA; su <- if (is.na(f$sumin)) 0 else f$sumin
    b <- list(inicio = is.na(qu), quedaba = qu, sumin = su, deb_z = if (is.na(qu)) NA else qu + su, decl_z = f$hb_sal, cons = f$hb_comb, decl_l = f$hb_lleg)
    b$dif_z <- b$decl_z - b$deb_z; b$deb_l <- b$decl_z - b$cons; b$dif_l <- b$decl_l - b$deb_l
    if (!is.na(b$dif_z) && abs(b$dif_z) > UMBRAL_REMANENTE) { f$hl <- c(f$hl, "dif_z")
      add(paste0("Remanente no cuadra al zarpar (", m, "):"), paste0(if (b$dif_z < 0) paste("faltan", fmt(-b$dif_z)) else paste("sobran", fmt(b$dif_z)), " L: al llegar de la faena anterior quedaban ",
        fmt(b$quedaba), " L, recibi\u00f3 ", fmt(b$sumin), " L y declar\u00f3 zarpar con ", fmt(b$decl_z), " L.")) }
    if (!is.na(b$dif_l) && abs(b$dif_l) > UMBRAL_REMANENTE) { f$hl <- c(f$hl, "dif_l")
      add(paste0("Remanente no cuadra al llegar (", m, "):"), paste0(if (b$dif_l < 0) paste("faltan", fmt(-b$dif_l)) else paste("sobran", fmt(b$dif_l)), " L: zarp\u00f3 con ",
        fmt(b$decl_z), " L, consumi\u00f3 ", fmt(b$cons), " L y declar\u00f3 llegar con ", fmt(b$decl_l), " L.")) }
    f$bal <- b; F[[i]] <- f; prevf <- f }
  lista <- function(v, uno, varios) if (length(v) == 1) paste(uno, v) else paste(varios, paste(v[-length(v)], collapse = ", "), "y", v[length(v)])
  hbv <- vapply(F[vapply(F, function(f) f$origen == "Hoja Base", logical(1))], function(f) format(f$z, "%d/%m"), "")
  if (length(hbv)) add("No cargadas en Sirena:", paste0(lista(hbv, "la faena del", "las faenas del"), if (length(hbv) == 1) " solo está" else " solo están",
    " en la Hoja Base; no tienen lances ni millas."))
  vac <- vapply(F[vapply(F, function(f) f$origen == "Sirena" && (is.na(f$lances) || f$comb_src == "Hoja Base" || is.na(f$mt)), logical(1))], function(f) format(f$z, "%d/%m"), "")
  if (length(vac)) add("Sirena incompleta:", paste0(lista(vac, "la faena del", "las faenas del"), " tiene datos vacíos en Sirena (lances, millas o combustible); se usaron los de la Hoja Base cuando existen."))
  ze <- vapply(F[vapply(F, function(f) f$zona_est, logical(1))], function(f) format(f$z, "%d/%m"), "")
  if (length(ze)) add("Zona estimada:", paste0(lista(ze, "la faena del", "las faenas del"), " sin posiciones de lances; se asume la zona de la faena anterior."))
  okv <- unlist(lapply(F, function(f) f$ok)); add("Resultado:", paste0("cumple ", sum(okv, na.rm = TRUE), " de ", sum(!is.na(okv)), " indicadores evaluados en el año."))
  D$F <- F; D$obs <- obs; D$n_alertas <- sum(vapply(F, function(f) length(unique(f$hl)), 0)); D$cumple <- sum(okv, na.rm = TRUE); D$evaluados <- sum(!is.na(okv)); D
}

# ---------------- MAPA -------------------------------------------------
COLORES <- c("#1F3864", "#C55A11", "#548235", "#7030A0", "#BF9000", "#2E75B6", "#A50021", "#00818A")
MESES <- c("Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre")
COSTA_DF <- NULL
if (COSTA) COSTA_DF <- tryCatch(map_data("worldHires", xlim = c(-80, -40), ylim = c(-2, 22)), error = function(e) tryCatch(map_data("world", xlim = c(-80, -40), ylim = c(-2, 22)), error = function(e) NULL))
mapa <- function(D) {
  if (is.null(L)) return(NULL)
  ks <- vapply(D$F, function(f) if (is.na(f$k)) NA_character_ else f$k, ""); g <- L[L$k %in% ks, ]
  if (!nrow(g)) return(NULL)
  lab <- vapply(D$F, function(f) paste0(MESES[as.integer(format(f$z, "%m"))], " (zarpe ", format(f$z, "%d/%m"), ")"), "")
  g$faena <- factor(lab[match(g$k, ks)], levels = unique(lab[ks %in% g$k]))
  g <- g[order(g$faena, g$n), ]
  cnt <- table(g$faena); levels(g$faena) <- paste0(levels(g$faena), ": ", cnt[levels(g$faena)], " lances")
  x0 <- min(g$lon) - 1; x1 <- max(g$lon) + 1; y0 <- min(g$lat) - 0.8; y1 <- max(g$lat) + 0.8
  dp <- (PUERTOS$lat - mean(g$lat))^2 + (PUERTOS$lon - mean(g$lon))^2; pc <- PUERTOS[which.min(dp), ]
  x0 <- min(x0, pc$lon - 0.5); x1 <- max(x1, pc$lon + 0.5); y0 <- min(y0, pc$lat - 0.5); y1 <- max(y1, pc$lat + 0.5)
  w <- max(x1 - x0, (y1 - y0) * 1.45); h <- w / 1.45; cx <- (x0 + x1) / 2; cy <- (y0 + y1) / 2
  pp <- PUERTOS[PUERTOS$lon > cx - w / 2 & PUERTOS$lon < cx + w / 2 & PUERTOS$lat > cy - h / 2 & PUERTOS$lat < cy + h / 2, ]
  p <- ggplot()
  if (!is.null(COSTA_DF)) p <- p + geom_polygon(data = COSTA_DF, aes(long, lat, group = group), fill = "#D0CECE", colour = "#B0B0B0", linewidth = 0.2)
  p <- p + geom_path(data = g, aes(lon, lat, colour = faena, group = faena), linewidth = 0.3, alpha = 0.6) +
    geom_point(data = g, aes(lon, lat, colour = faena), size = 1.3) +
    geom_point(data = pp, aes(lon, lat), shape = 17, size = 2) + geom_text(data = pp, aes(lon, lat, label = n), hjust = -0.15, vjust = -0.3, size = 2.6) +
    scale_colour_manual(values = rep_len(COLORES, nlevels(g$faena)), name = NULL) +
    coord_quickmap(xlim = c(cx - w / 2, cx + w / 2), ylim = c(cy - h / 2, cy + h / 2), expand = FALSE) +
    labs(x = "Longitud", y = "Latitud", title = paste0(D$b, " - Posición de los lances por faena, ", ANIO)) +
    theme_bw(base_size = 8) + theme(panel.background = element_rect(fill = "#EAF2FA"), panel.grid = element_line(colour = "white", linewidth = 0.3),
      legend.justification = c(1, 1), legend.background = element_rect(fill = alpha("white", 0.85)),
      legend.key.size = unit(0.3, "cm"), plot.title = element_text(size = 8))
  p <- p + if (utils::packageVersion("ggplot2") >= "3.5.0") theme(legend.position = "inside", legend.position.inside = c(0.99, 0.99)) else theme(legend.position = c(0.99, 0.99))
  arch <- file.path(TMP, paste0(gsub("[^A-Za-z0-9]", "_", D$b), ".png"))
  ok <- tryCatch({ ggsave(arch, p, width = 4.6, height = 3.2, dpi = 190, bg = "white"); TRUE }, error = function(e) { cat("  (no se pudo dibujar el mapa:", conditionMessage(e), ")\n"); FALSE })
  if (ok) arch else NULL
}

# ---------------- WORD -------------------------------------------------
GRIS <- "#D9D9D9"; VERDE <- "#C6EFCE"; ROJO <- "#FFC7CE"; GRIS2 <- "#F2F2F2"
bd <- fp_border(color = "#808080", width = 0.5)
tp <- function(size = 8, bold = FALSE, color = "black", italic = FALSE) fp_text(font.size = size, bold = bold, color = color, italic = italic, font.family = "Arial")
estilo <- function(ft, denso) {
  ft <- font(ft, fontname = "Arial", part = "all"); ft <- fontsize(ft, size = if (denso) 7 else 7.5, part = "body"); ft <- fontsize(ft, size = 7, part = "header")
  ft <- bold(ft, part = "header"); ft <- bg(ft, bg = GRIS, part = "header"); ft <- align(ft, align = "center", part = "all"); ft <- align(ft, j = 1, align = "left", part = "body")
  ft <- valign(ft, valign = "center", part = "all"); ft <- border_outer(ft, border = bd, part = "all"); ft <- border_inner(ft, border = bd, part = "all")
  ft <- padding(ft, padding.top = 0, padding.bottom = 0, padding.left = 2, padding.right = 2, part = "all")
  ft <- line_spacing(ft, space = 1, part = "all")
  ft <- height_all(ft, height = 0.15, part = "all"); hrule(ft, rule = "atleast", part = "all")
}
dos_lineas <- function(ft, j, a, b) { for (i in seq_along(a)) if (!is.na(b[i]) && b[i] != "")
  ft <- compose(ft, i = i, j = j, value = as_paragraph(as_chunk(a[i]), "\n", as_chunk(b[i], props = tp(6, color = "#595959")))); ft }
parr <- function(texto, size = 8, bold = FALSE, color = "black", italic = FALSE, before = 0, after = 2, borde = FALSE)
  fpar(ftext(texto, prop = tp(size, bold, color, italic)), fp_p = fp_par(padding.top = before, padding.bottom = after,
    border.bottom = if (borde) fp_border(color = "black", width = 1) else fp_border(style = "none")))

estado_txt <- function(e) { if (is.na(e)) return("s/d"); x <- tools::toTitleCase(tolower(e))
  for (k in list(c("Falcon", "Falc\u00f3n"), c("Anzoategui", "Anzo\u00e1tegui"), c("Guiria", "G\u00fciria"))) x <- gsub(k[1], k[2], x, fixed = TRUE); x }
ficha <- function(D, arch_mapa, salida) {
  F <- D$F; n <- length(F); denso <- TRUE
  hl <- function(f, k) if (k %in% f$hl) ROJO else NA
  fae <- vapply(F, function(f) paste0(f$per, if (f$origen == "Hoja Base") " †" else ""), "")
  v <- function(campo) vapply(F, function(f) { x <- f[[campo]]; if (is.null(x) || length(x) == 0) NA_real_ else as.numeric(x) }, 0)
  vb <- function(campo) vapply(F, function(f) { x <- f$bal[[campo]]; if (is.null(x) || length(x) == 0) NA_real_ else as.numeric(x) }, 0)
  # 1) indicadores
  t1 <- data.frame(Faena = fae, Kg = fmt(v("kg")), KgL = fmt(v("kgl")), KgD = fmt(v("kgd")), LKg = fmt(v("lkg"), 1),
    Cumple = vapply(F, function(f) paste(sum(f$ok, na.rm = TRUE), "de 4"), ""), stringsAsFactors = FALSE)
  ft1 <- flextable(t1); ft1 <- set_header_labels(ft1, Faena = "Faena", Kg = "Kg descargados", KgL = "Kg por lance", KgD = "Kg por día", LKg = "Litros por kg", Cumple = "Cumple")
  ft1 <- estilo(ft1, denso); ft1 <- width(ft1, width = c(1.45, 1.25, 1.25, 1.25, 1.25, 0.85)); ft1 <- bold(ft1, j = 6, part = "body")
  for (i in seq_len(n)) for (j in 1:4) { o <- F[[i]]$ok[j]; ft1 <- bg(ft1, i = i, j = j + 1, bg = if (is.na(o)) GRIS2 else if (o) VERDE else ROJO) }
  # 2) consumo
  prev <- function(i, campo) { j <- rev(seq_len(i - 1)); j <- j[vapply(j, function(q) !is.na(F[[q]][[campo]]), logical(1))]; if (length(j)) F[[j[1]]][[campo]] else NA }
  dif <- vapply(seq_len(n), function(i) { a <- F[[i]]$comb; b <- prev(i, "comb"); if (is.na(a) || is.na(b)) "—" else paste0(ifelse(a >= b, "+", ""), fmt(a - b), " L") }, "")
  difp <- vapply(seq_len(n), function(i) { a <- F[[i]]$comb; b <- prev(i, "comb"); if (is.na(a) || is.na(b)) "" else pct(a / b - 1) }, "")
  difd <- vapply(seq_len(n), function(i) { a <- F[[i]]$ldia; b <- prev(i, "ldia"); if (is.na(a) || is.na(b)) "—" else pct(a / b - 1) }, "")
  t2 <- data.frame(Faena = fae, Zona = vapply(F, function(f) paste0(f$zona, if (f$zona_est) " *" else ""), ""), Dias = fmt(v("dias")), Lances = fmt(v("lances")),
    Sum = fmt(v("sumin")), Comb = fmt(v("comb")), Dif = dif, Ldia = fmt(v("ldia")), Difd = difd, stringsAsFactors = FALSE)
  ft2 <- flextable(t2); ft2 <- set_header_labels(ft2, Faena = "Faena", Zona = "Zona", Dias = "Días", Lances = "Lances", Sum = "Suministrado (L)",
    Comb = "Consumido (L)", Dif = "Dif. con faena anterior", Ldia = "Litros por día", Difd = "Litros/día vs. anterior")
  ft2 <- estilo(ft2, denso); ft2 <- width(ft2, width = c(1.25, 0.9, 0.5, 0.5, 0.85, 0.85, 1.05, 0.7, 0.8)); ft2 <- dos_lineas(ft2, 7, dif, difp)
  for (i in seq_len(n)) { f <- F[[i]]
    for (kk in list(c("dias", 3), c("comb", 6), c("dif", 7), c("ldia", 9))) if (!is.na(hl(f, kk[1]))) ft2 <- bg(ft2, i = i, j = as.integer(kk[2]), bg = ROJO) }
  # 2b) remanente
  ini <- vapply(F, function(f) isTRUE(f$bal$inicio), TRUE)
  dd <- function(x) ifelse(is.na(x), "—", paste0(ifelse(x > 0, "+", ""), fmt(x)))
  t2b <- data.frame(Faena = fae, Qu = ifelse(ini, "inicio", fmt(vb("quedaba"))), Su = fmt(vb("sumin")), Dz = ifelse(is.na(vb("deb_z")), "—", fmt(vb("deb_z"))),
    Cz = fmt(vb("decl_z")), Fz = ifelse(ini, "—", dd(vb("dif_z"))), Co = fmt(vb("cons")), Dl = ifelse(is.na(vb("deb_l")), "—", fmt(vb("deb_l"))),
    Cl = fmt(vb("decl_l")), Fl = dd(vb("dif_l")), stringsAsFactors = FALSE)
  if (!is.null(D$post) && nrow(D$post) > 0) { dl <- vb("decl_l"); ult_l <- if (any(!is.na(dl))) tail(dl[!is.na(dl)], 1) else NA; sp <- sum(D$post$sum)
    t2b <- rbind(t2b, data.frame(Faena = "Próxima faena (sin registrar)", Qu = fmt(ult_l), Su = fmt(sp), Dz = if (is.na(ult_l)) "—" else fmt(ult_l + sp), Cz = "—", Fz = "—", Co = "—", Dl = "—", Cl = "—", Fl = "—", stringsAsFactors = FALSE)) }
  ft2b <- flextable(t2b); ft2b <- set_header_labels(ft2b, Faena = "Faena", Qu = "Quedaba (L)", Su = "+ Suministro (L)", Dz = "= Debería zarpar con (L)", Cz = "Declaró al zarpar (L)",
    Fz = "Diferencia zarpe (L)", Co = "− Consumido (L)", Dl = "= Debería llegar con (L)", Cl = "Declaró al llegar (L)", Fl = "Diferencia llegada (L)")
  ft2b <- estilo(ft2b, denso); ft2b <- width(ft2b, width = c(1.15, 0.68, 0.68, 0.78, 0.72, 0.72, 0.68, 0.78, 0.72, 0.72))
  if (any(ini)) ft2b <- italic(ft2b, i = which(ini), j = 2)
  for (i in seq_len(n)) { f <- F[[i]]; for (kk in list(c("dif_z", 6), c("dif_l", 10))) if (!is.na(hl(f, kk[1]))) ft2b <- bg(ft2b, i = i, j = as.integer(kk[2]), bg = ROJO) }
  # 3) millas
  t3 <- data.frame(Faena = fae, MT = fmt(v("mt")), MN = fmt(v("mn")), MP = fmt(v("mp")), LT = fmt(v("lm_t"), 1), LN = fmt(v("lm_n"), 1), LP = fmt(v("lm_p"), 1), stringsAsFactors = FALSE)
  refs <- Filter(Negate(is.null), lapply(F, function(f) f$ref)); refs <- refs[!duplicated(vapply(refs, function(r) r$lab, ""))]
  for (r in refs) t3 <- rbind(t3, data.frame(Faena = paste0("Mediana de referencia: ", r$lab, " (", r$n, " faenas)"), MT = "", MN = "", MP = "", LT = fmt(r$t, 1), LN = fmt(r$nv, 1), LP = fmt(r$p, 1)))
  ft3 <- flextable(t3); ft3 <- set_header_labels(ft3, Faena = "Faena", MT = "Millas totales", MN = "Millas navegación", MP = "Millas pesca",
    LT = "L/milla total", LN = "L/milla navegación", LP = "L/milla pesca")
  ft3 <- estilo(ft3, denso); ft3 <- width(ft3, width = c(1.45, 1.0, 1.0, 1.0, 1.0, 1.0, 0.95))
  for (i in seq_len(n)) { f <- F[[i]]; for (kk in list(c("lm_t", 5), c("lm_n", 6), c("lm_p", 7))) if (!is.na(hl(f, kk[1]))) ft3 <- bg(ft3, i = i, j = as.integer(kk[2]), bg = ROJO) }
  if (length(refs)) { rr <- (n + 1):(n + length(refs)); ft3 <- merge_h_range(ft3, i = rr, j1 = 1, j2 = 4); ft3 <- bg(ft3, i = rr, bg = GRIS2); ft3 <- italic(ft3, i = rr) }
  # observaciones + mapa
  ob <- D$obs; if (length(ob) > 10) ob <- c(ob[1:9], list(c("Y más:", paste(length(ob) - 9, "observaciones adicionales en el resumen de fichas."))))
  piezas <- list(as_chunk("Observaciones\n", props = tp(8.5, TRUE)))
  for (o in ob) piezas <- c(piezas, list(as_chunk("• ", props = tp(6.5)), as_chunk(paste0(o[1], " "), props = tp(6.5, TRUE)), as_chunk(paste0(o[2], "\n"), props = tp(6.5))))
  obs_par <- lapply(ob, function(o) fpar(ftext("\u2022 ", prop = tp(6.5)), ftext(paste0(o[1], " "), prop = tp(6.5, TRUE)), ftext(o[2], prop = tp(6.5)),
    fp_p = fp_par(padding.bottom = 1.5, line_spacing = 1)))
  m <- D$metas; nota <- function(t) parr(t, 6, color = "#595959")
  doc <- read_docx()
  PS <- page_size(orient = "portrait", width = 8.5, height = 11); PM <- page_mar(top = 0.4, bottom = 0.35, left = 0.4, right = 0.4, header = 0.2, footer = 0.2, gutter = 0)
  doc <- body_set_default_section(doc, prop_section(page_size = PS, page_margins = PM))
  doc <- body_add_fpar(doc, parr(paste("Auditoría de flota (demo, datos ficticios) · Seguimiento de faenas", ANIO), 7, color = "#595959"))
  doc <- body_add_fpar(doc, parr(D$b, 15, TRUE, after = 0))
  rg <- rango(D$cat)
  doc <- body_add_fpar(doc, parr(paste0("Flota ", if (D$fl == "PO") "PO (polivalente)" else if (D$fl == "LL") "LL (palangre)" else D$fl, "  ·  Estado ", estado_txt(D$est),
    "  ·  Categoría ", ifelse(is.na(D$cat), "s/d", D$cat), if (!is.na(rg)) paste0(" (", rg, ")") else "", if (!is.na(D$hp)) paste0(" · ", fmt(D$hp), " HP totales") else "",
    "  ·  Matrícula ", ifelse(is.na(D$mat), "s/d", D$mat)), 8, after = 0))
  doc <- body_add_fpar(doc, fpar(ftext(paste0(n, " faenas en ", ANIO, "  ·  "), prop = tp(8)), ftext(paste(fmt(sum(v("kg"), na.rm = TRUE)), "kg descargados en el año"), prop = tp(8, TRUE)),
    fp_p = fp_par(padding.bottom = 4, border.bottom = fp_border(color = "black", width = 1))))
  doc <- body_add_fpar(doc, parr("Indicadores por faena", 9, TRUE, before = 3)); doc <- body_add_flextable(doc, ft1, align = "left")
  doc <- body_add_fpar(doc, nota(paste0("Metas ", D$fl, " categoría ", D$cat, ": kg por faena ≥ ", fmt(m["KG"]), " · kg por lance ≥ ", fmt(m["KGL"]), " · kg por día ≥ ",
    fmt(m["KGD"]), " · litros por kg ≤ ", fmt(m["LKG"]), ". Verde: cumple · Rojo: no cumple.")))
  doc <- body_add_fpar(doc, parr("Consumo de combustible y zona de pesca", 9, TRUE, before = 3)); doc <- body_add_flextable(doc, ft2, align = "left")
  doc <- body_add_fpar(doc, nota(paste0("En rojo: consumo +10 % frente a una faena anterior de duración similar (±20 % de días); litros por día +25 %; o datos que no coinciden entre Sirena y la Hoja Base.",
    if (any(vapply(F, function(f) f$zona_est, TRUE))) " * Zona estimada (sin posiciones de lances)." else "",
    if (any(vapply(F, function(f) f$origen == "Hoja Base", TRUE))) " † Faena no cargada en Sirena (solo en la Hoja Base)." else "")))
  doc <- body_add_fpar(doc, parr("Remanente de combustible (Hoja Base)", 9, TRUE, before = 3)); doc <- body_add_flextable(doc, ft2b, align = "left")
  doc <- body_add_fpar(doc, nota(paste0("Lo que declara al llegar debe ser el punto de partida de la faena siguiente, más lo suministrado. En rojo: diferencias de más de ",
    fmt(UMBRAL_REMANENTE), " L (negativo = faltan; positivo = sobran). \"inicio\": primera faena con datos.",
    if (!is.null(D$post) && nrow(D$post) > 0) paste0(" Suministros posteriores a la última faena: ", paste0(format(D$post$fs, "%d/%m"), " (+", vapply(D$post$sum, fmt, ""), " L)", collapse = "; "),
      "; corresponden a la próxima faena, todavía no registrada.") else "")))
  doc <- body_add_fpar(doc, parr("Distancia navegada y consumo por milla", 9, TRUE, before = 3)); doc <- body_add_flextable(doc, ft3, align = "left")
  doc <- body_add_fpar(doc, parr("En rojo: más de 30 % sobre la mediana de su flota, categoría y zona, o más de 25 % sobre la faena anterior.", 6, color = "#595959", after = 3))
  doc <- body_end_block_section(doc, block_section(prop_section(page_size = PS, page_margins = PM, type = "continuous")))
  if (!is.null(arch_mapa)) doc <- body_add_fpar(doc, fpar(external_img(src = arch_mapa, width = 2.6, height = 1.81)))
  else doc <- body_add_fpar(doc, parr("Sin posiciones de lances para dibujar el mapa.", 7, color = "#595959", italic = TRUE))
  doc <- body_add_fpar(doc, fpar(run_columnbreak()))
  doc <- body_add_fpar(doc, parr("Observaciones", 8.5, TRUE, after = 2))
  for (op in obs_par) doc <- body_add_fpar(doc, op)
  doc <- body_end_block_section(doc, block_section(prop_section(page_size = PS, page_margins = PM, type = "continuous",
    section_columns = section_columns(widths = c(2.65, 4.75), space = 0.25, sep = FALSE))))
  doc <- body_add_fpar(doc, parr(paste0("Fuentes: Sirena (", format(file.mtime(file.path(DIR, "SIRENA.xlsx")), "%d/%m/%Y"), "), Hoja Base de Google Sheets (", format(file.mtime(file.path(E, "hoja_base_kg.csv")), "%d/%m/%Y"),
    "), posiciones de lances", if (!is.null(L)) paste0(" (", format(file.mtime(file.path(E, "lances_limpios.csv")), "%d/%m/%Y"), ")") else "", " y formulario de HP totales."), 5.5, color = "#7F7F7F", italic = TRUE, before = 3))
  doc <- set_doc_properties(doc, title = paste("Ficha", D$b), creator = "Auditoría de flota (demo, datos ficticios)")
  print(doc, target = salida)
  # interlineado "auto" explicito: sin esto, LibreOffice y algunos visores recortan el mapa y agrandan las filas
  tmp <- tempfile("docx_"); unpack_folder(salida, tmp); fx <- file.path(tmp, "word", "document.xml")
  x <- readLines(fx, encoding = "UTF-8", warn = FALSE)
  x <- gsub('w:line="([0-9]+)"(?! w:lineRule)', 'w:line="\\1" w:lineRule="auto"', x, perl = TRUE)
  writeLines(x, fx, useBytes = TRUE); file.remove(salida); pack_folder(tmp, salida); unlink(tmp, recursive = TRUE)
}

# ---------------- GENERAR ----------------------------------------------
res <- list()
for (b in sel) {
  r <- tryCatch({
    D <- alertas(datos_buque(b)); if (!length(D$F)) stop("sin faenas en ", ANIO)
    dd <- file.path(OUT, D$fl); dir.create(dd, showWarnings = FALSE)
    arch <- file.path(dd, paste0("Ficha ", D$b, " ", ANIO, ".docx")); ficha(D, mapa(D), arch)
    cat("  ", D$fl, D$b, "-", length(D$F), "faenas,", D$n_alertas, "alertas\n")
    data.frame(Embarcacion = D$b, Flota = D$fl, Estado = D$est, Categoria = D$cat, HP_totales = D$hp, Faenas = length(D$F),
      Indicadores = paste(D$cumple, "de", D$evaluados), Alertas = D$n_alertas,
      Observaciones = paste(vapply(D$obs[-length(D$obs)], function(o) paste(o[1], o[2]), ""), collapse = " | "), Archivo = arch, stringsAsFactors = FALSE)
  }, error = function(e) { cat("  ERROR en", b, ":", conditionMessage(e), "\n"); NULL })
  if (!is.null(r)) res[[length(res) + 1]] <- r
}
if (length(res)) {
  RS <- do.call(rbind, res); RS <- RS[order(-RS$Alertas, RS$Flota, RS$Embarcacion), ]
  wb <- createWorkbook(); addWorksheet(wb, "Resumen")
  writeData(wb, "Resumen", paste("Fichas por buque -", format(Sys.time(), "%d/%m/%Y %H:%M"), "-", nrow(RS), "buques (ordenados por alertas)"), startRow = 1)
  writeData(wb, "Resumen", RS[, names(RS) != "Archivo"], startRow = 3, headerStyle = createStyle(textDecoration = "bold", fgFill = GRIS, wrapText = TRUE), withFilter = TRUE)
  setColWidths(wb, "Resumen", 1:9, widths = c(24, 7, 14, 10, 11, 8, 12, 8, 120)); freezePane(wb, "Resumen", firstActiveRow = 4)
  # suministros sin faena: despues del ultimo zarpe del año, o buques que recibieron combustible y no zarparon
  SP <- do.call(rbind, lapply(split(HB, HB$b), function(g) { fl <- cata$FLOTA[match(g$b[1], cata$b)]; if (!isTRUE(fl %in% FLOTAS)) return(NULL)
    zz <- c(g$z, S$z[S$b == g$b[1]]); zz <- zz[!is.na(zz) & format(zz, "%Y") == as.character(ANIO)]; uz <-if (length(zz)) max(zz) else as.Date(paste0(ANIO, "-01-01")) - 1
    s <- g[!is.na(g$fs) & pos(g$sum) & g$fs > uz & format(g$fs, "%Y") == as.character(ANIO), ]; if (!nrow(s)) return(NULL)
    data.frame(Embarcacion = g$b[1], Flota = fl, Ultimo_zarpe = if (length(zz)) format(max(zz), "%d/%m/%Y") else "Sin zarpe en el año",
      Suministros = paste0(format(s$fs, "%d/%m/%Y"), " (", vapply(s$sum, fmt, ""), " L)", collapse = "; "), Litros = sum(s$sum), stringsAsFactors = FALSE) }))
  if (!is.null(SP) && nrow(SP)) { SP <- SP[order(SP$Ultimo_zarpe != "Sin zarpe en el año", -SP$Litros), ]
    addWorksheet(wb, "Suministro sin faena")
    writeData(wb, "Suministro sin faena", "Combustible suministrado despues del ultimo zarpe del año (o sin ningun zarpe): corresponde a una faena todavia no registrada", startRow = 1)
    writeData(wb, "Suministro sin faena", SP, startRow = 3, headerStyle = createStyle(textDecoration = "bold", fgFill = GRIS, wrapText = TRUE))
    setColWidths(wb, "Suministro sin faena", 1:5, widths = c(24, 7, 20, 70, 12))
    cat("Suministros sin faena registrada:", nrow(SP), "buques (", sum(SP$Ultimo_zarpe == "Sin zarpe en el año"), "sin ningun zarpe en el año)\n") }
  saveWorkbook(wb, file.path(OUT, paste0("Resumen_fichas_", HOY, ".xlsx")), overwrite = TRUE)
}
cat("\nListo:", length(res), "fichas en", OUT, "\n")

# ---------------- ANALISIS DE ALERTAS DE TODA LA FLOTA ------------------
cat("\nAnalizando alertas de toda la flota (", length(todos), "buques )...\n")
GRUPO <- c("Remanente no cuadra al zarpar" = "Remanente", "Remanente no cuadra al llegar" = "Remanente", "Consumo mayor que el combustible a bordo" = "Remanente",
  "M\u00e1s combustible por d\u00eda" = "Consumo", "Consumo sube" = "Consumo", "Consumo por milla alto para su grupo" = "Consumo por milla",
  "Consumo por milla sube" = "Consumo por milla", "Sirena y Hoja Base no coinciden" = "Datos", "D\u00edas de faena no coinciden" = "Datos",
  "No cargadas en Sirena" = "Datos", "Sirena incompleta" = "Datos", "Cambio de zona" = "Informativo")
det <- list(); bar <- list()
for (b in todos) {
  D <- tryCatch(alertas(datos_buque(b)), error = function(e) NULL)
  if (is.null(D) || !length(D$F)) next
  ob <- D$obs[!vapply(D$obs, function(o) grepl("^(Resultado|Zona estimada)", o[1]), TRUE)]
  tipo <- if (length(ob)) sub(" \\(.*$", "", sub(":$", "", vapply(ob, `[`, "", 1))) else character(0)
  fae <- if (length(ob)) { x <- regmatches(vapply(ob, `[`, "", 1), regexpr("[0-9]{2}/[0-9]{2}", vapply(ob, `[`, "", 1))); y <- rep("", length(ob)); y[grepl("[0-9]{2}/[0-9]{2}", vapply(ob, `[`, "", 1))] <- x; y } else character(0)
  grp <- unname(ifelse(tipo %in% names(GRUPO), GRUPO[tipo], "Otro"))
  if (length(ob)) det[[length(det) + 1]] <- data.frame(Embarcacion = D$b, Flota = D$fl, Estado = estado_txt(D$est), Categoria = D$cat, Faena_zarpe = fae,
    Grupo = grp, Tipo = tipo, Explicacion = vapply(ob, `[`, "", 2), stringsAsFactors = FALSE)
  falt <- sum(unlist(lapply(D$F, function(f) { v <- c(f$bal$dif_z, f$bal$dif_l); v[!is.na(v) & v < -UMBRAL_REMANENTE] })))
  sobr <- sum(unlist(lapply(D$F, function(f) { v <- c(f$bal$dif_z, f$bal$dif_l); v[!is.na(v) & v > UMBRAL_REMANENTE] })))
  n <- function(g) sum(grp == g)
  porque <- if (length(tipo)) { t <- table(tipo); paste(paste0(names(t), ifelse(t > 1, paste0(" (", t, " faenas)"), "")), collapse = "; ") } else ""
  if (falt < 0) porque <- paste0("Faltan ", fmt(-falt), " L de combustible en el tanque. ", porque)
  bar[[length(bar) + 1]] <- data.frame(Embarcacion = D$b, Flota = D$fl, Estado = estado_txt(D$est), Categoria = D$cat, HP_totales = D$hp, Faenas = length(D$F),
    Kg_anio = sum(vapply(D$F, function(f) if (is.na(f$kg)) 0 else f$kg, 0)), Litros_anio = sum(vapply(D$F, function(f) if (is.na(f$comb)) 0 else f$comb, 0)),
    Indicadores_cumplidos = paste(D$cumple, "de", D$evaluados), Litros_faltantes_remanente = -falt, Litros_sobrantes_remanente = sobr,
    Alertas_remanente = n("Remanente"), Alertas_consumo = n("Consumo"), Alertas_consumo_milla = n("Consumo por milla"), Problemas_de_datos = n("Datos"),
    Total_alertas = n("Remanente") + n("Consumo") + n("Consumo por milla"), Por_que = porque, stringsAsFactors = FALSE)
}
if (length(bar)) {
  BA <- do.call(rbind, bar); DE <- if (length(det)) do.call(rbind, det) else NULL
  BA <- BA[order(-BA$Litros_faltantes_remanente, -BA$Total_alertas, -BA$Problemas_de_datos, BA$Flota, BA$Embarcacion), ]
  RES <- do.call(rbind, lapply(split(BA, BA$Flota), function(g) data.frame(Flota = g$Flota[1], Buques = nrow(g), Con_alertas = sum(g$Total_alertas > 0),
    Con_faltante_en_remanente = sum(g$Litros_faltantes_remanente > 0), Litros_faltantes = sum(g$Litros_faltantes_remanente),
    Con_alertas_de_consumo = sum(g$Alertas_consumo > 0), Con_alertas_por_milla = sum(g$Alertas_consumo_milla > 0), Con_problemas_de_datos = sum(g$Problemas_de_datos > 0))))
  REF <- unique(do.call(rbind, lapply(split(R, list(R$FLOTA, R$CAT, R$zona), drop = TRUE), function(g) {
    r <- referencia(g$FLOTA[1], g$CAT[1], g$zona[1]); data.frame(Flota = g$FLOTA[1], Categoria = g$CAT[1], Zona = g$zona[1], Grupo_usado = r$lab, Faenas = r$n,
      L_milla_total = round(r$t, 1), L_milla_navegacion = round(r$nv, 1), L_milla_pesca = round(r$p, 1)) })))
  names(BA) <- c("Embarcaci\u00f3n", "Flota", "Estado", "Categor\u00eda", "HP totales", "Faenas", "Kg descargados en el a\u00f1o", "Litros consumidos en el a\u00f1o",
    "Indicadores cumplidos", "Litros faltantes remanente", "Litros sobrantes remanente", "Alertas de remanente", "Alertas de consumo", "Alertas de consumo por milla",
    "Problemas de datos", "Total alertas", "Por qu\u00e9")
  names(RES) <- c("Flota", "Buques", "Con alertas", "Con faltante en el remanente", "Litros faltantes", "Con alertas de consumo", "Con alertas por milla", "Con problemas de datos")
  names(REF) <- c("Flota", "Categor\u00eda", "Zona", "Grupo usado", "Faenas", "L/milla total", "L/milla navegaci\u00f3n", "L/milla pesca")
  wb <- createWorkbook(); cab <- createStyle(textDecoration = "bold", fgFill = GRIS, wrapText = TRUE, valign = "center")
  addWorksheet(wb, "Resumen")
  writeData(wb, "Resumen", paste("An\u00e1lisis de alertas de la flota -", format(Sys.time(), "%d/%m/%Y %H:%M"), "-", nrow(BA), "buques"), startRow = 1)
  addStyle(wb, "Resumen", createStyle(textDecoration = "bold", fontSize = 12), 1, 1)
  writeData(wb, "Resumen", RES, startRow = 3, headerStyle = cab)
  writeData(wb, "Resumen", c("Alertas: remanente (tanque que no cuadra, m\u00e1s de 500 L), consumo (+10 % con duraci\u00f3n similar o +25 % por d\u00eda),",
    "consumo por milla (+30 % sobre la mediana de su flota, categor\u00eda y zona, o +25 % sobre la faena anterior).",
    "Problemas de datos: Sirena y Hoja Base no coinciden, faenas no cargadas en Sirena o cargadas incompletas."), startRow = 5 + nrow(RES))
  setColWidths(wb, "Resumen", 1:8, widths = c(10, 9, 12, 16, 14, 16, 16, 16))
  addWorksheet(wb, "Barcos con alertas"); writeData(wb, "Barcos con alertas", BA, headerStyle = cab, withFilter = TRUE)
  freezePane(wb, "Barcos con alertas", firstRow = TRUE, firstCol = TRUE)
  setColWidths(wb, "Barcos con alertas", 1:ncol(BA), widths = c(22, 7, 13, 10, 10, 8, 11, 11, 12, 13, 13, 11, 11, 11, 11, 10, 110))
  k <- which(BA$`Litros faltantes remanente` > 0); if (length(k)) addStyle(wb, "Barcos con alertas", createStyle(fgFill = ROJO), rows = k + 1, cols = 10, stack = TRUE)
  addWorksheet(wb, "Detalle")
  if (!is.null(DE)) { DE <- DE[order(match(DE$Grupo, c("Remanente", "Consumo", "Consumo por milla", "Datos", "Informativo", "Otro")), DE$Flota, DE$Embarcacion), ]
    names(DE) <- c("Embarcaci\u00f3n", "Flota", "Estado", "Categor\u00eda", "Faena (zarpe)", "Grupo", "Tipo", "Explicaci\u00f3n"); writeData(wb, "Detalle", DE, headerStyle = cab, withFilter = TRUE); freezePane(wb, "Detalle", firstRow = TRUE)
    setColWidths(wb, "Detalle", 1:8, widths = c(22, 7, 13, 10, 11, 16, 34, 120)) }
  addWorksheet(wb, "Referencias"); writeData(wb, "Referencias", REF, headerStyle = cab, withFilter = TRUE); setColWidths(wb, "Referencias", 1:8, widths = c(7, 10, 11, 36, 8, 13, 16, 13))
  xa <- file.path(OUT, paste0("Analisis_alertas_flota_", HOY, ".xlsx")); saveWorkbook(wb, xa, overwrite = TRUE)
  cat("Analisis de flota:", nrow(BA), "buques,", sum(BA$`Total alertas` > 0), "con alertas,", sum(BA$`Litros faltantes remanente` > 0), "con faltante en el remanente\n")
  cat("Listo:", xa, "\n")
}
