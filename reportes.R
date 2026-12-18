# =====================================================================
# REPORTES PARA EL DECISOR: Word (diagnostico en colores), HTML y graficos
# Se ejecuta solo desde auditoria_PA.R (usa sus objetos M, metas, estados, cats, rev_x...).
# No emite veredicto general: cada indicador cumple / no cumple y decide quien corresponde.
# =====================================================================
suppressPackageStartupMessages({library(officer); library(flextable); library(ggplot2); library(base64enc)})

VERDE <- "#C6EFCE"; ROJO <- "#FFC7CE"; AMAR <- "#FFEB9C"; GRIS <- "#EDEDED"
f0 <- function(x) ifelse(is.na(x), "-", format(round(x), big.mark = ".", decimal.mark = ",", trim = TRUE))
f1 <- function(x) ifelse(is.na(x), "-", format(round(x, 1), big.mark = ".", decimal.mark = ",", trim = TRUE, nsmall = 1))
f2 <- function(x) ifelse(is.na(x), "-", format(round(x, 2), decimal.mark = ",", trim = TRUE, nsmall = 2))
fp <- function(x, d = 0) ifelse(is.na(x), "-", paste0(format(round(100 * x, d), decimal.mark = ",", trim = TRUE, nsmall = d), "%"))
fpm <- function(x, d = 1) ifelse(is.na(x), "-", paste0(ifelse(x > 0, "+", ""), format(round(100 * x, d), decimal.mark = ",", trim = TRUE, nsmall = d), "%"))
nom_ind <- c(KG = "Volumen de captura (kg)", KG_LANCE = "Kg por lance", KG_DIA = "Kg por dia de faena", COMB_L_KG = "Combustible (L/kg)")
cort <- c(KG = "Kg/faena", KG_LANCE = "Kg/lance", KG_DIA = "Kg/dia", COMB_L_KG = "Comb. L/kg")
fmt_ind <- function(k, x) if (k == "COMB_L_KG") f2(x) else f0(x)
nom_flota <- c(LL = "Palangre atunero (LL / PA)", PO = "Polivalentes (PO)")
est_nom <- function(x) tools::toTitleCase(tolower(x))

# ---------- datos en formato largo ----------
Rr <- M |> mutate(kg = coalesce(kg_hb, kg_manual), kg = ifelse(pos(kg), kg, NA))
largo <- do.call(rbind, lapply(names(nom_ind), function(k) {
  real <- switch(k, KG = Rr$kg, KG_LANCE = ifelse(pos(Rr$kg) & pos(Rr$lances), Rr$kg / Rr$lances, NA),
                 KG_DIA = ifelse(pos(Rr$kg) & pos(Rr$dias), Rr$kg / Rr$dias, NA),
                 COMB_L_KG = ifelse(pos(Rr$kg) & pos(Rr$comb), Rr$comb / Rr$kg, NA))
  data.frame(FLOTA = Rr$FLOTA, ESTADO = Rr$ESTADO, cat = Rr$categoria, buque = Rr$buque, zarpe = Rr$zarpe, ind = k, real = real)
}))
mm <- metas |> transmute(FLOTA, cat = CATEGORIA, ind = INDICADOR, meta = META, mejor = MEJOR_ES)
largo <- merge(largo, mm, by = c("FLOTA", "cat", "ind"), all.x = TRUE)
largo$cumple <- ifelse(is.na(largo$real), NA, ifelse(largo$mejor == "mayor", largo$real >= largo$meta, largo$real <= largo$meta))
ev <- largo[!is.na(largo$real), ]
n_faenas <- nrow(Rr); n_con_kg <- sum(!is.na(Rr$kg)); pend <- Rr[is.na(Rr$kg), ]

agrega <- function(df, by) {
  g <- split(df, df[by], drop = TRUE)
  do.call(rbind, lapply(g, function(d) data.frame(d[1, by, drop = FALSE], n = nrow(d), cumplen = sum(d$cumple), pct = mean(d$cumple), prom = mean(d$real),
        meta = if (all(c("FLOTA", "cat") %in% by)) d$meta[1] else NA_real_, mejor = d$mejor[1], row.names = NULL)))
}
a_fi   <- agrega(ev, c("FLOTA", "ind"))
a_fci  <- agrega(ev, c("FLOTA", "cat", "ind")); a_fci$pdif <- (a_fci$prom - a_fci$meta) / a_fci$meta
a_fci$ok <- ifelse(a_fci$mejor == "mayor", a_fci$prom >= a_fci$meta, a_fci$prom <= a_fci$meta)
a_fci$mejora <- ifelse(a_fci$mejor == "mayor", a_fci$pdif, -a_fci$pdif)     # positivo = mejor que la meta
a_fei  <- agrega(ev, c("FLOTA", "ESTADO", "ind"))
a_feci <- agrega(ev, c("FLOTA", "ESTADO", "cat", "ind")); a_feci$ok <- ifelse(a_feci$mejor == "mayor", a_feci$prom >= a_feci$meta, a_feci$prom <= a_feci$meta)
a_feci <- merge(a_feci[, setdiff(names(a_feci), "meta")], unique(mm[, c("FLOTA", "cat", "ind", "meta")]), by = c("FLOTA", "cat", "ind"), all.x = TRUE)
a_feci$ok <- ifelse(a_feci$mejor == "mayor", a_feci$prom >= a_feci$meta, a_feci$prom <= a_feci$meta)

# ---------- graficos ----------
col_flota <- c(LL = "#1F5FA8", PO = "#D9822B")
tema <- theme_minimal(base_size = 12) + theme(plot.title = element_text(face = "bold"), legend.position = "bottom", panel.grid.minor = element_blank())
png_dir <- file.path(S, "graficos"); dir.create(png_dir, showWarnings = FALSE)
g1 <- ggplot(a_fi, aes(x = factor(ind, names(nom_ind), cort), y = pct, fill = FLOTA)) + geom_col(position = position_dodge(.8), width = .7) +
  geom_text(aes(label = fp(pct)), position = position_dodge(.8), vjust = -.4, size = 3.8) + scale_y_continuous(labels = scales::percent, limits = c(0, 1.05)) +
  scale_fill_manual(values = col_flota, labels = c(LL = "LL (PA)", PO = "PO")) +
  labs(title = "Porcentaje de faenas que cumple la meta, por indicador", x = NULL, y = "% de faenas que cumple", fill = "Flota") + tema
ggsave(file.path(png_dir, "1_cumplimiento_por_indicador.png"), g1, width = 8, height = 4.6, dpi = 150)
g2 <- ggplot(a_fci, aes(x = cat, y = mejora, fill = ifelse(ok, "Cumple la meta (promedio)", "No cumple la meta (promedio)"))) + geom_col(width = .7) +
  geom_hline(yintercept = 0, linewidth = .4) + facet_grid(FLOTA ~ factor(ind, names(nom_ind), cort), scales = "free_y") +
  geom_text(aes(label = fpm(mejora, 0), vjust = ifelse(mejora >= 0, -.3, 1.2)), size = 3) +
  scale_y_continuous(labels = scales::percent, expand = expansion(mult = .25)) +
  scale_fill_manual(values = c("Cumple la meta (promedio)" = "#2E7D32", "No cumple la meta (promedio)" = "#C62828")) +
  labs(title = "Promedio de cada categoria frente a su meta", subtitle = "Positivo = mejor que la meta (en combustible, menos L/kg es mejor)", x = "Categoria", y = NULL, fill = NULL) + tema
ggsave(file.path(png_dir, "2_promedio_vs_meta_por_categoria.png"), g2, width = 10, height = 5.6, dpi = 150)
g3 <- ggplot(a_fei, aes(x = est_nom(ESTADO), y = pct, fill = factor(ind, names(nom_ind), cort))) + geom_col(position = position_dodge(.8), width = .75) +
  facet_wrap(~FLOTA, labeller = as_labeller(c(LL = "LL (PA)", PO = "PO"))) + scale_y_continuous(labels = scales::percent, limits = c(0, 1)) +
  scale_fill_manual(values = c("#4C78A8", "#72B7B2", "#E5B63A", "#9C755F")) +
  labs(title = "Porcentaje de faenas que cumple, por estado", x = NULL, y = "% de faenas que cumple", fill = NULL) + tema
ggsave(file.path(png_dir, "3_cumplimiento_por_estado.png"), g3, width = 9, height = 4.6, dpi = 150)

# ---------- textos para el decisor ----------
frases <- c()
for (fl in FLOTAS) { x <- a_fi[a_fi$FLOTA == fl, ]; nf <- sum(Rr$FLOTA == fl & !is.na(Rr$kg)); npd <- sum(Rr$FLOTA == fl & is.na(Rr$kg))
  mx <- x[which.max(x$pct), ]; mn <- x[which.min(x$pct), ]
  frases <- c(frases, sprintf("%s: %d faenas evaluadas (%d pendientes de kg). Es mas fuerte en %s (%s cumple) y mas debil en %s (%s cumple).",
    nom_flota[[fl]], nf, npd, nom_ind[[mx$ind]], fp(mx$pct), nom_ind[[mn$ind]], fp(mn$pct)))
  y <- a_fci[a_fci$FLOTA == fl, ]; frases <- c(frases, sprintf("   En %s, %d de %d combinaciones categoria-indicador cumplen la meta en promedio.", fl, sum(y$ok), nrow(y)))
  z <- a_fei[a_fei$FLOTA == fl, ]; zz <- aggregate(pct ~ ESTADO, z, mean); nz <- aggregate(n ~ ESTADO, z, max)
  zz <- merge(zz, nz, by = "ESTADO")
  frases <- c(frases, sprintf("   Entre estados, el mayor cumplimiento promedio es %s (%s) y el menor %s (%s).",
    est_nom(zz$ESTADO[which.max(zz$pct)]), fp(max(zz$pct)), est_nom(zz$ESTADO[which.min(zz$pct)]), fp(min(zz$pct)))) }
poco <- a_fci[a_fci$n < 5, ]
cuidado <- sprintf("Ojo: %d combinaciones flota-categoria-indicador tienen menos de 5 faenas (por ejemplo la categoria I y la IV); sus promedios son poco estables.", nrow(poco))
tot_ind <- aggregate(cumple ~ FLOTA + buque + zarpe, ev, function(v) all(!v))
ninguno <- tot_ind[tot_ind$cumple, ]; ninguno <- merge(ninguno, unique(Rr[, c("FLOTA", "buque", "zarpe", "ESTADO", "categoria")]), by = c("FLOTA", "buque", "zarpe"))
falta_otros <- sum(!pos(M$dias) | !pos(M$lances) | !pos(M$comb))
calidad <- c(sprintf("%d faenas estan pendientes de kg descargados: no se evaluan hasta tener el dato (colocarlo en la HOJA BASE). Detalle en la hoja 'Lo que falta' del Excel.", nrow(pend)),
  sprintf("%d faenas no tienen dias, lances o combustible en Sirena; esos indicadores quedan sin calcular hasta completarlos en la hoja 'Lo que falta'.", falta_otros),
  sprintf("%d descargas de la HOJA BASE no tienen faena equivalente en Sirena: hay que pedir que las carguen.", nrow(hb_sin_faena)),
  sprintf("%d faenas con combustible menor de %d L/kg (posible error de digitacion) se evaluaron igual.", nrow(sosp), MIN_L_KG))

# ---------- tablas con color (Word) ----------
tab_semaforo <- function(fl) {
  y <- a_fci[a_fci$FLOTA == fl, ]; cs <- sort(unique(y$cat))
  d <- data.frame(Categoria = cs, Faenas = sapply(cs, function(c) max(y$n[y$cat == c])), stringsAsFactors = FALSE)
  col <- matrix("", length(cs), 4)
  for (j in seq_along(nom_ind)) { k <- names(nom_ind)[j]
    d[[cort[[k]]]] <- sapply(cs, function(c) { r <- y[y$cat == c & y$ind == k, ]
      if (!nrow(r)) "-" else sprintf("%s / %s\n(%s)", fmt_ind(k, r$prom), fmt_ind(k, r$meta), fpm(r$pdif)) })
    col[, j] <- sapply(cs, function(c) { r <- y[y$cat == c & y$ind == k, ]; if (!nrow(r)) GRIS else if (r$ok) VERDE else ROJO }) }
  ft <- flextable(d) |> fontsize(size = 9, part = "all") |> align(align = "center", part = "all") |> bold(part = "header") |> bg(part = "header", bg = "#1F3864") |> color(part = "header", color = "white")
  for (j in 1:4) ft <- bg(ft, j = 2 + j, bg = col[, j], part = "body")
  autofit(ft) |> width(j = 3:6, width = 1.35)
}
tab_estado_pct <- function(fl) {
  z <- a_fei[a_fei$FLOTA == fl, ]; es <- sort(unique(z$ESTADO))
  d <- data.frame(Estado = est_nom(es), Faenas = sapply(es, function(e) max(z$n[z$ESTADO == e])), stringsAsFactors = FALSE); col <- matrix("", length(es), 4)
  for (j in seq_along(nom_ind)) { k <- names(nom_ind)[j]
    p <- sapply(es, function(e) { r <- z[z$ESTADO == e & z$ind == k, ]; if (nrow(r)) r$pct else NA })
    d[[cort[[k]]]] <- ifelse(is.na(p), "-", sprintf("%s (%d de %d)", fp(p), sapply(es, function(e) { r <- z[z$ESTADO == e & z$ind == k, ]; if (nrow(r)) r$cumplen else 0 }), sapply(es, function(e) { r <- z[z$ESTADO == e & z$ind == k, ]; if (nrow(r)) r$n else 0 })))
    col[, j] <- ifelse(is.na(p), GRIS, ifelse(p >= 2/3, VERDE, ifelse(p >= 1/3, AMAR, ROJO))) }
  ft <- flextable(d) |> fontsize(size = 9, part = "all") |> align(align = "center", part = "all") |> bold(part = "header") |> bg(part = "header", bg = "#1F3864") |> color(part = "header", color = "white")
  for (j in 1:4) ft <- bg(ft, j = 2 + j, bg = col[, j], part = "body")
  autofit(ft) |> width(j = 3:6, width = 1.35)
}
tab_comparar <- function(fl) {
  z <- a_feci[a_feci$FLOTA == fl, ]; es <- sort(unique(M$ESTADO[M$FLOTA == fl])); cs <- sort(unique(z$cat))
  d <- data.frame(); ok <- NULL
  for (c in cs) for (k in names(nom_ind)) { r <- z[z$cat == c & z$ind == k, ]; m <- mm$meta[mm$FLOTA == fl & mm$cat == c & mm$ind == k]
    fila <- data.frame(Cat = c, Indicador = cort[[k]], Meta = fmt_ind(k, m), stringsAsFactors = FALSE)
    for (e in es) { q <- r[r$ESTADO == e, ]; fila[[est_nom(e)]] <- if (nrow(q)) sprintf("%s (n=%d)", fmt_ind(k, q$prom), q$n) else "-" }
    d <- rbind(d, fila)
    ok <- rbind(ok, sapply(es, function(e) { q <- r[r$ESTADO == e, ]; if (nrow(q)) q$ok else NA })) }
  ft <- flextable(d) |> fontsize(size = 8.5, part = "all") |> align(align = "center", part = "all") |> bold(part = "header") |> bg(part = "header", bg = "#1F3864") |> color(part = "header", color = "white")
  for (j in seq_along(es)) ft <- bg(ft, j = 3 + j, bg = ifelse(is.na(ok[, j]), GRIS, ifelse(ok[, j], VERDE, ROJO)), part = "body")
  autofit(ft)
}

# ---------- WORD ----------
doc <- read_docx()
h1 <- function(d, t) body_add_par(d, t, style = "heading 1"); h2 <- function(d, t) body_add_par(d, t, style = "heading 2")
p <- function(d, t) body_add_par(d, t, style = "Normal")
doc <- body_add_par(doc, "Auditoria de faenas - Flotas LL (PA) y PO", style = "heading 1")
doc <- p(doc, sprintf("Anio %d  |  Corrida del %s  |  Fuente: Sirena (lances, dias, combustible, categoria) y HOJA BASE (kg descargados)", ANIO, format(Sys.time(), "%d/%m/%Y")))
doc <- h1(doc, "Resumen para el decisor")
doc <- p(doc, sprintf("Se auditaron %d faenas: %d con kg descargados (evaluadas) y %d pendientes de kg. Cada indicador se marca CUMPLE o NO CUMPLE contra la meta de su categoria; no se emite un veredicto general.", n_faenas, n_con_kg, nrow(pend)))
for (t in frases) doc <- p(doc, ifelse(startsWith(t, "   "), paste0("    - ", trimws(t)), paste0("* ", t)))
doc <- p(doc, cuidado)
doc <- body_add_img(doc, file.path(png_dir, "1_cumplimiento_por_indicador.png"), width = 6.3, height = 3.6)
doc <- h1(doc, "Diagnostico por flota y categoria")
doc <- p(doc, "Cada celda muestra: promedio real / meta (diferencia). Verde = el promedio cumple la meta; rojo = no la cumple; gris = sin datos. En combustible, menos L/kg es mejor.")
for (fl in FLOTAS) { doc <- h2(doc, nom_flota[[fl]]); doc <- body_add_flextable(doc, tab_semaforo(fl)); doc <- p(doc, "") }
doc <- body_add_img(doc, file.path(png_dir, "2_promedio_vs_meta_por_categoria.png"), width = 6.5, height = 3.6)
doc <- h1(doc, "Por estado")
doc <- p(doc, "Porcentaje de faenas que cumple cada indicador (cumplen de evaluadas). Colores orientativos por tercios: verde 67% o mas, amarillo 34% a 66%, rojo menos de 34%. No son un umbral oficial.")
for (fl in FLOTAS) { doc <- h2(doc, nom_flota[[fl]]); doc <- body_add_flextable(doc, tab_estado_pct(fl)); doc <- p(doc, "") }
doc <- body_add_img(doc, file.path(png_dir, "3_cumplimiento_por_estado.png"), width = 6.3, height = 3.2)
doc <- h1(doc, "Comparacion entre estados por categoria")
doc <- p(doc, "Promedio de cada estado frente a la meta de la categoria (verde cumple, rojo no cumple). n = faenas evaluadas.")
for (fl in FLOTAS) { doc <- h2(doc, nom_flota[[fl]]); doc <- body_add_flextable(doc, tab_comparar(fl)); doc <- p(doc, "") }
doc <- h1(doc, "Faenas que no cumplen ninguno de sus indicadores")
if (nrow(ninguno)) { d <- ninguno[order(ninguno$FLOTA, ninguno$buque), c("FLOTA", "buque", "ESTADO", "categoria", "zarpe")]; d$zarpe <- format(d$zarpe, "%d/%m/%Y"); d$ESTADO <- est_nom(d$ESTADO)
  names(d) <- c("Flota", "Embarcacion", "Estado", "Cat.", "Zarpe")
  doc <- body_add_flextable(doc, flextable(d) |> fontsize(size = 9, part = "all") |> bg(part = "header", bg = "#1F3864") |> color(part = "header", color = "white") |> bg(j = 1:5, bg = ROJO, part = "body") |> autofit())
} else doc <- p(doc, "Ninguna.")
doc <- h1(doc, "Datos por completar o revisar")
for (t in calidad) doc <- p(doc, paste0("* ", t))
if (nrow(pend)) { d <- pend[order(pend$FLOTA, pend$buque), c("FLOTA", "buque", "ESTADO", "categoria", "zarpe", "dias", "lances", "comb")]; d$zarpe <- format(d$zarpe, "%d/%m/%Y"); d$ESTADO <- est_nom(d$ESTADO); d$comb <- f0(d$comb)
  names(d) <- c("Flota", "Embarcacion", "Estado", "Cat.", "Zarpe", "Dias", "Lances", "Comb. (L)")
  doc <- p(doc, "Faenas pendientes de kg descargados:")
  doc <- body_add_flextable(doc, flextable(d) |> fontsize(size = 8.5, part = "all") |> bg(part = "header", bg = "#1F3864") |> color(part = "header", color = "white") |> bg(j = 1:8, bg = AMAR, part = "body") |> autofit()) }
doc <- p(doc, "")
doc <- p(doc, "Metodo: kg descargados solo de HOJA BASE (oficial) o, si falta, el valor escrito a mano; lances, dias y combustible de Sirena. Un indicador se calcula solo si la faena tiene las medidas que necesita. Las metas salen de la mesa tecnica (hoja Metas del Excel).")
out_docx <- file.path(S, paste0("Diagnostico_LL_PO_", ANIO, "_", format(Sys.Date(), "%Y%m%d"), ".docx")); print(doc, target = out_docx)

# ---------- HTML ----------
b64 <- function(f) paste0("data:image/png;base64,", base64enc::base64encode(f))
esc <- function(x) { x <- gsub("&", "&amp;", x, fixed = TRUE); x <- gsub("<", "&lt;", x, fixed = TRUE); gsub(">", "&gt;", x, fixed = TRUE) }
cls <- function(c) c(VERDE = "ok", ROJO = "bad", AMAR = "mid", GRIS = "na")[match(c, c(VERDE, ROJO, AMAR, GRIS))]
ft_html <- function(ft_fun, fl) { ft <- ft_fun(fl); b <- ft$body$dataset; bgm <- ft$body$styles$cells$background.color$data
  hd <- paste0("<tr>", paste0("<th>", esc(names(b)), "</th>", collapse = ""), "</tr>")
  rws <- vapply(seq_len(nrow(b)), function(i) paste0("<tr>", paste0("<td class='", ifelse(bgm[i, ] %in% c(VERDE, ROJO, AMAR, GRIS), cls(bgm[i, ]), ""), "'>", gsub("\n", "<br>", esc(as.character(unlist(b[i, ])))), "</td>", collapse = ""), "</tr>"), "")
  paste0("<div class='scroll'><table>", hd, paste(rws, collapse = ""), "</table></div>") }
kpi <- function(fl) { x <- a_fi[a_fi$FLOTA == fl, ]
  paste0("<div class='card'><h3>", nom_flota[[fl]], "</h3><p class='sub'>", sum(Rr$FLOTA == fl & !is.na(Rr$kg)), " faenas evaluadas | ", sum(Rr$FLOTA == fl & is.na(Rr$kg)), " pendientes de kg</p><div class='kpis'>",
    paste0(vapply(names(nom_ind), function(k) { r <- x[x$ind == k, ]; paste0("<div class='kpi'><b>", fp(r$pct), "</b><span>", cort[[k]], "<br>", r$cumplen, " de ", r$n, "</span></div>") }, ""), collapse = ""), "</div></div>") }
Rr$ev <- NA; fil <- do.call(rbind, lapply(names(nom_ind), function(k) { l <- largo[largo$ind == k, ]; data.frame(FLOTA = l$FLOTA, buque = l$buque, zarpe = l$zarpe, ind = k, e = ifelse(is.na(l$real), "Falta dato", ifelse(l$cumple, "CUMPLE", "NO CUMPLE"))) }))
filas <- vapply(seq_len(nrow(Rr)), function(i) { r <- Rr[i, ]; e <- sapply(names(nom_ind), function(k) fil$e[fil$FLOTA == r$FLOTA & fil$buque == r$buque & fil$zarpe == r$zarpe & fil$ind == k][1])
  chip <- function(x) sprintf("<td class='%s'>%s</td>", c("CUMPLE" = "ok", "NO CUMPLE" = "bad", "Falta dato" = "na")[[x]], ifelse(x == "Falta dato", "Falta", x))
  sprintf("<tr data-f='%s' data-e='%s' data-c='%s'><td>%s</td><td>%s</td><td>%s</td><td>%s</td><td>%s</td><td class='n'>%s</td>%s</tr>", r$FLOTA, r$ESTADO, r$categoria, r$FLOTA, esc(r$buque),
    est_nom(r$ESTADO), r$categoria, format(r$zarpe, "%d/%m/%Y"), f0(r$kg), paste(vapply(e, chip, ""), collapse = "")) }, "")
html <- paste0("<!doctype html><html lang='es'><head><meta charset='utf-8'><meta name='viewport' content='width=device-width,initial-scale=1'><title>Auditoria LL y PO ", ANIO, "</title><style>
:root{--bg:#f6f7f9;--fg:#1b1f24;--card:#fff;--line:#d9dde3;--ok:#C6EFCE;--okt:#14532d;--bad:#FFC7CE;--badt:#7f1d1d;--mid:#FFEB9C;--na:#EDEDED;--head:#1F3864}
@media(prefers-color-scheme:dark){:root{--bg:#14171c;--fg:#e8eaed;--card:#1d2127;--line:#323843;--ok:#1f4d2e;--okt:#d6f5de;--bad:#5a2025;--badt:#ffd9dc;--mid:#5a4a14;--na:#2b3038}}
body{margin:0;background:var(--bg);color:var(--fg);font:15px/1.5 system-ui,Segoe UI,Arial,sans-serif}main{max-width:1180px;margin:0 auto;padding:20px 16px 60px}
h1{font-size:24px;margin:.2em 0}h2{margin-top:34px;border-bottom:2px solid var(--line);padding-bottom:4px}.sub{color:#6b7280;margin:.2em 0 .8em}
.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(340px,1fr));gap:14px}.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:14px 16px}
.kpis{display:grid;grid-template-columns:repeat(4,1fr);gap:8px}.kpi{text-align:center;background:var(--bg);border-radius:8px;padding:8px 2px}.kpi b{display:block;font-size:24px}.kpi span{font-size:12px;color:#6b7280}
table{border-collapse:collapse;width:100%;font-size:13px;background:var(--card)}th{background:var(--head);color:#fff;padding:6px 8px;position:sticky;top:0}td{border:1px solid var(--line);padding:5px 8px;text-align:center}
td.ok{background:var(--ok);color:var(--okt)}td.bad{background:var(--bad);color:var(--badt)}td.mid{background:var(--mid)}td.na{background:var(--na)}.scroll{overflow-x:auto}.tall{max-height:520px;overflow:auto}
img{max-width:100%;border-radius:8px;border:1px solid var(--line);background:#fff}.note{background:var(--card);border-left:4px solid #D9822B;padding:10px 14px;border-radius:6px;margin:10px 0}
select,input{padding:6px 8px;margin:0 6px 8px 0;border:1px solid var(--line);border-radius:6px;background:var(--card);color:var(--fg)}</style></head><body><main>
<h1>Auditoria de faenas - flotas LL (PA) y PO</h1><p class='sub'>Anio ", ANIO, " | corrida del ", format(Sys.time(), "%d/%m/%Y %H:%M"), " | Sin veredicto general: cada indicador cumple o no cumple y decide quien corresponde.</p>
<h2>Resumen para el decisor</h2><div class='grid'>", kpi("LL"), kpi("PO"), "</div>
<div class='note'>", paste0(vapply(frases, function(t) ifelse(startsWith(t, "   "), paste0("<div style='margin-left:18px'>- ", esc(trimws(t)), "</div>"), paste0("<div>", esc(t), "</div>")), ""), collapse = ""), "<div><i>", esc(cuidado), "</i></div></div>
<p><img src='", b64(file.path(png_dir, "1_cumplimiento_por_indicador.png")), "' alt='Cumplimiento por indicador'></p>
<h2>Diagnostico por flota y categoria</h2><p class='sub'>Promedio real / meta (diferencia). Verde cumple, rojo no cumple.</p>",
paste0(vapply(FLOTAS, function(fl) paste0("<h3>", nom_flota[[fl]], "</h3>", ft_html(tab_semaforo, fl)), ""), collapse = ""),
"<p><img src='", b64(file.path(png_dir, "2_promedio_vs_meta_por_categoria.png")), "' alt='Promedio vs meta'></p>
<h2>Por estado</h2><p class='sub'>% de faenas que cumple (cumplen de evaluadas). Colores por tercios, solo orientativos.</p>",
paste0(vapply(FLOTAS, function(fl) paste0("<h3>", nom_flota[[fl]], "</h3>", ft_html(tab_estado_pct, fl)), ""), collapse = ""),
"<p><img src='", b64(file.path(png_dir, "3_cumplimiento_por_estado.png")), "' alt='Por estado'></p>
<h2>Comparacion entre estados por categoria</h2><p class='sub'>Promedio de cada estado frente a la meta (verde cumple, rojo no cumple). n = faenas evaluadas.</p>",
paste0(vapply(FLOTAS, function(fl) paste0("<h3>", nom_flota[[fl]], "</h3>", ft_html(tab_comparar, fl)), ""), collapse = ""),
"<h2>Datos por completar o revisar</h2><div class='note'>", paste0("<div>* ", esc(calidad), "</div>", collapse = ""), "</div>
<h2>Todas las faenas</h2><div><select id='fF'><option value=''>Flota: todas</option><option>LL</option><option>PO</option></select>
<select id='fE'><option value=''>Estado: todos</option>", paste0("<option value='", estados, "'>", est_nom(estados), "</option>", collapse = ""), "</select>
<select id='fC'><option value=''>Categoria: todas</option>", paste0("<option>", cats, "</option>", collapse = ""), "</select><input id='fB' placeholder='Buscar embarcacion'></div>
<div class='scroll tall'><table id='T'><thead><tr><th>Flota</th><th>Embarcacion</th><th>Estado</th><th>Cat.</th><th>Zarpe</th><th>Kg descargados</th><th>Kg/faena</th><th>Kg/lance</th><th>Kg/dia</th><th>Comb. L/kg</th></tr></thead><tbody>",
paste(filas, collapse = ""), "</tbody></table></div><script>
const f=document.getElementById('fF'),e=document.getElementById('fE'),c=document.getElementById('fC'),b=document.getElementById('fB');
function filtra(){const q=b.value.toLowerCase();document.querySelectorAll('#T tbody tr').forEach(r=>{r.style.display=((!f.value||r.dataset.f==f.value)&&(!e.value||r.dataset.e==e.value)&&(!c.value||r.dataset.c==c.value)&&(!q||r.children[1].textContent.toLowerCase().includes(q)))?'':'none'})}
[f,e,c].forEach(x=>x.addEventListener('change',filtra));b.addEventListener('input',filtra);</script></main></body></html>")
out_html <- file.path(S, paste0("Tablero_LL_PO_", ANIO, "_", format(Sys.Date(), "%Y%m%d"), ".html")); writeLines(html, out_html, useBytes = TRUE)
cat("Word:", out_docx, "\nHTML:", out_html, "\nGraficos:", png_dir, "\n")
