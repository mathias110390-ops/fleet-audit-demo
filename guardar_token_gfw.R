# Guarda el token de Global Fishing Watch (lo toma del portapapeles) en .gfw_token
tk <- trimws(paste(readClipboard(), collapse = ""))
if (nchar(tk) < 100 || grepl("\\s", tk)) stop("El portapapeles no parece un token. Copia el token con el boton de copiar en la pagina de GFW y vuelve a correr.")
writeLines(tk, ".gfw_token")
cat("Token guardado en .gfw_token (", nchar(tk), " caracteres)\n", sep = "")
