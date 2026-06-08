
#### LOTES LIBRES Y ASIGNADOS

library(readxl)
library(dplyr)
library(stringr)
library(purrr)
library(tidyr)
library(openxlsx)

### Cargo archivo STOCKS ###

### CAMBIO crea directorio
fecha_hoy <- format(Sys.Date(), "%d%m%y")

ruta_base <- paste0(
  "Y:/Logística de Exportaciones/Lotes libres y asignados/",
  fecha_hoy,
  "/"
)

# Crear carpeta si no existe
if (!dir.exists(ruta_base)) {
  dir.create(ruta_base, recursive = TRUE)
}




stock_raw <- archivo_stock

stock <- stock_raw %>%
  rename(
    Centro = `Centro`,
    Almacen = `Almacén`,
    Material = `Material`,
    Lote = `Lote`,
    Fecha = `Fe.fabricación`,
    Libre = `Libre utilización`,
    Calidad = `En control calidad`
  ) %>%
  mutate(
    Centro_Almacen = paste0(Centro, "-", Almacen),
    Stock_total = rowSums(select(., Libre, Calidad), na.rm = TRUE)
  ) %>%
  filter(Centro_Almacen %in% c("4001-0418", "4001-0420", "1008-0212"))

stock_resumen <- stock %>%
  group_by(Material, Lote, Centro) %>%
  summarise(
    Libre = sum(Libre, na.rm = TRUE),
    Calidad = sum(Calidad, na.rm = TRUE),
    Stock_total = sum(Stock_total, na.rm = TRUE),
    Fecha = min(Fecha, na.rm = TRUE),
    .groups = "drop"
  )

stock_centros_madre <- stock %>%
  mutate(
    Lote_madre = stringr::str_extract(Lote, "^[A-Z][0-9]+(?:A[0-9]+)?")
  ) %>%
  group_by(Lote_madre, Centro) %>%
  summarise(
    Stock_total = sum(Stock_total, na.rm = TRUE),
    .groups = "drop"
  ) %>%
  tidyr::pivot_wider(
    names_from = Centro,
    values_from = Stock_total,
    names_prefix = "Stock_",
    values_fill = 0
  ) %>%
  rename(Lote = Lote_madre)

library(writexl)

write_xlsx(stock_centros_madre, "W:/Logística de Exportaciones/Lotes libres y asignados/020626/Stock_Centros.xlsx")

stock_fecha <- stock %>%
  group_by(Material, Lote) %>%
  summarise(
    Fecha = min(Fecha, na.rm = TRUE),
    .groups = "drop"
  )

stock_resumen <- stock_centros_madre %>%
  left_join(stock_fecha, by = c("Material", "Lote"))

library(dplyr)
library(stringr)

stock_madre <- stock_resumen %>%
  mutate(
    Lote_madre = str_extract(Lote, "^[A-Z][0-9]+(?:A[0-9]+)?")
  ) %>%
  group_by(Lote_madre) %>%
  summarise(
    Material = first(Material),
    Fecha = min(Fecha, na.rm = TRUE),
    Stock_total = sum(rowSums(across(starts_with("Stock_")), na.rm = TRUE)),
    .groups = "drop"
  ) %>%
  rename(Lote = Lote_madre)

head(stock_madre)

library(writexl)

write_xlsx(stock_madre, "W:/Logística de Exportaciones/Lotes libres y asignados/020626/Stock_CONA.xlsx")


### Cargo archivo PEDIDOS ###

archivo_pedidos <- "W:/Logística de Exportaciones/Lotes libres y asignados/020626/pedidos pendientes 15.05.2026.xlsx"

file.exists(archivo_pedidos)

hojas <- excel_sheets(archivo_pedidos)
print(hojas)

### Extraer pedidos ###

library(readxl)
library(dplyr)
library(stringr)

extraer_pedido <- function(hoja, archivo) {
  
  df <- read_excel(archivo, sheet = hoja, col_names = FALSE, range = "A1:O200")
  
  if (nrow(df) == 0) return(NULL)
  
  col_lote <- as.character(df[[12]]) # columna L
  col_kg   <- as.character(df[[13]]) # columna M
  
  col_lote <- str_trim(col_lote)
  col_kg   <- str_trim(col_kg)
  
  # 1️⃣ Detectar fila de pedido
  fila_pedido <- which(
    !is.na(col_lote) & 
      str_detect(str_to_upper(col_lote), "PEDIDO")
  )[1]
  
  if (is.na(fila_pedido)) {
    message(paste("⚠️ No se encontró pedido en:", hoja))
    return(NULL)
  }
  
  texto_pedido <- str_squish(col_lote[fila_pedido])
  
  # 2️⃣ Extraer número de pedido
  pedido <- str_extract(
    texto_pedido,
    "(?i)pedido\\s*[0-9]{6,}(?:-[0-9]+)?"
  )
  
  pedido <- str_extract(pedido, "[0-9]{6,}(?:-[0-9]+)?")
  
  if (is.na(pedido)) {
    message(paste("⚠️ No se pudo extraer número de pedido en:", hoja))
    return(NULL)
  }
  
  # 3️⃣ Extraer datos debajo del pedido
  datos <- data.frame(
    Lote = col_lote,
    Kg = col_kg
  ) %>%
    slice((fila_pedido + 1):n()) %>%
    filter(!is.na(Lote), !is.na(Kg))
  
  # 4️⃣ Limpieza + VALIDACIÓN FLEXIBLE DE LOTES
  datos <- datos %>%
    mutate(
      Lote = str_trim(Lote),
      Kg = str_replace_all(Kg, "[^0-9]", ""),
      Kg = as.numeric(Kg)
    ) %>%
    filter(
      !is.na(Kg), 
      Kg > 0,
      Kg < 400000,   # 👈 FILTRO CLAVE (ajustable)
      str_detect(Lote, "^[VMF][0-9]+")
    )
  
  # 5️⃣ Extraer LOTE MADRE (CLAVE 🔥)
  datos <- datos %>%
    mutate(
      Lote_madre = str_extract(Lote, "^[VMF][0-9]+(?:A[0-9]+)?")
    )
  
  # 6️⃣ Agregar pedido y hoja
  datos <- datos %>%
    mutate(
      Pedido = pedido,
      Hoja = hoja
    )
  
  return(datos)
}

# Filtrar hojas válidas
hojas_validas <- hojas[!str_detect(tolower(hojas), "grafico|^hoja")]

# Ejecutar extracción
resultados <- lapply(hojas_validas, extraer_pedido, archivo = archivo_pedidos)

# Unir resultados
pedidos <- bind_rows(resultados)

# Revisiones
pedidos %>% count(Hoja)
head(pedidos)

library(writexl)

write_xlsx(pedidos, "W:/Logística de Exportaciones/Lotes libres y asignados/020626/DesglosePedidos_CONA2105.xlsx")




################################################################################

library(dplyr)
library(tidyr)
library(stringr)
library(openxlsx)

# --- 1. Crear resumen de pedidos agrupando por lote madre ---
pedidos_resumen <- pedidos %>%
  mutate(
    # 🔥 REGEX CORRECTA PARA TODOS LOS LOTES
    Lote_madre = str_extract(Lote, "^[VMF][0-9]+(?:A[0-9]+)?")
  ) %>%
  filter(!is.na(Lote_madre)) %>%
  group_by(Lote_madre, Pedido) %>%
  summarise(Kg = sum(Kg), .groups = "drop") %>%
  rename(Lote = Lote_madre)

# --- 2. Preparar stock disponible por lote madre ---
stock_disp <- stock_madre %>%
  mutate(
    Lote = str_extract(Lote, "^[VMF][0-9]+(?:A[0-9]+)?")
  ) %>%
  filter(!is.na(Lote)) %>%
  arrange(Lote) %>%
  mutate(Disponible = Stock_total)

# --- 3. Asignación secuencial de Kg para cada pedido ---
asignaciones_df <- pedidos_resumen %>%
  rename(Kg = Kg)

# --- 4. Crear matriz con Kg asignados por pedido ---
matriz <- asignaciones_df %>%
  group_by(Lote, Pedido) %>%
  summarise(Kg = sum(Kg), .groups = "drop") %>%
  pivot_wider(
    names_from = Pedido,
    values_from = Kg,
    values_fill = 0
  )

# --- 5. Calcular Kg asignados totales y saldo ---
lotes_final <- stock_disp %>%
  left_join(
    asignaciones_df %>%
      group_by(Lote) %>%
      summarise(Kg_asignados = sum(Kg), .groups = "drop"),
    by = "Lote"
  ) %>%
  mutate(
    Kg_asignados = replace_na(Kg_asignados, 0),
    `Disponible` = Stock_total - Kg_asignados  # 👈 ahora puede ser negativo
  ) %>%
  select(
    Lote,
    Material,
    Fecha,
    Stock_total,
    Kg_asignados,
    `Disponible`
  )

# --- 6. Ordenar pedidos y numerar ---
pedidos_ordenados <- asignaciones_df %>%
  group_by(Lote) %>%
  arrange(Pedido) %>%
  mutate(Pedido_n = paste0("Pedido_", row_number())) %>%
  ungroup()

# --- 7. Matriz de Kg por pedido numerado ---
matriz_final <- pedidos_ordenados %>%
  select(Lote, Pedido_n, Kg) %>%
  pivot_wider(
    names_from = Pedido_n,
    values_from = Kg,
    values_fill = 0
  )

# --- 8. Matriz de IDs de pedidos ---
pedidos_ids <- pedidos_ordenados %>%
  select(Lote, Pedido_n, Pedido) %>%
  pivot_wider(
    names_from = Pedido_n,
    values_from = Pedido
  )

# --- 9. Resultado final ---
resultado_final <- lotes_final %>%
  left_join(matriz_final, by = "Lote") %>%
  left_join(pedidos_ids, by = "Lote") %>%
  arrange(Lote)

# --- 10. Exportar a Excel ---
wb <- createWorkbook()

addWorksheet(wb, "Resumen stock y pedidos")
writeData(wb, "Resumen stock y pedidos", resultado_final)

saveWorkbook(wb, "Resultado_final_lotes_pedidos_CONA_2603.xlsx", overwrite = TRUE)


################################################################################

##### LOTES LIBRES
  
  archivo_lotes_libres <- "W:/Logística de Exportaciones/Lotes libres y asignados/020626/LOTES LIBRES 19.01.2026.xls"
  
  hojas_ll <- excel_sheets(archivo_lotes_libres)
  
  extraer_lotes_libres <- function(hoja) {
    
    df <- read_excel(archivo_lotes_libres, sheet = hoja, col_names = FALSE)
    
    if (nrow(df) == 0) return(NULL)
    
    resultados <- list()
    
    for (col in 1:(ncol(df)-1)) {
      
      lote_vals <- as.character(df[[col]])
      kg_vals   <- as.character(df[[col+1]])
      
      temp <- data.frame(
        Hoja = hoja,
        Lote_raw = lote_vals,
        Kg_raw = kg_vals
      ) %>%
        mutate(
          Lote_raw = str_trim(Lote_raw),
          Lote_raw = toupper(Lote_raw),
          
          Lote = str_extract(Lote_raw, "^[VMF][0-9]+A?[0-9]*"),
          
          Kg = str_replace_all(Kg_raw, "[^0-9]", ""),
          Kg = as.numeric(Kg)
        ) %>%
        filter(
          !is.na(Lote),
          !is.na(Kg),
          Kg > 0,
          Kg < 400000   # 👈 🔥 FILTRO CLAVE (ajustalo si hace falta)
        )
      
      resultados[[col]] <- temp
    }
    
    bind_rows(resultados)
  }
  
  lotes_libres_df <- bind_rows(lapply(hojas_ll, extraer_lotes_libres))
  
  n_distinct(lotes_libres_df$Lote)
  
  # 🔹 2. Agrupar por lote (CLAVE)
  lotes_libres_resumen <- lotes_libres_df %>%
    group_by(Lote) %>%
    summarise(Lotes_libres_planilla = sum(Kg, na.rm = TRUE), .groups = "drop")
  
  # 🔹 3. Limpiar lotes en tu dataframe principal (MISMA LÓGICA)
  resultado_final <- resultado_final %>%
    mutate(
      Lote = as.character(Lote),
      Lote = str_trim(Lote),
      Lote = toupper(Lote),  
      Lote = str_extract(Lote, "^[VMF][0-9]+A?[0-9]*")
    )
  
  # 🔹 4. Join correcto
  resultado_final <- resultado_final %>%
    select(-any_of("Lotes_libres_planilla")) %>%
    left_join(lotes_libres_resumen, by = "Lote") %>%
    mutate(
      Lotes_libres_planilla = replace_na(Lotes_libres_planilla, 0),
      diferencia = Disponible - Lotes_libres_planilla
    )
  

  glimpse(lotes_libres_df)
  
  head(lotes_libres_df, 20)
  
  lotes_libres_df %>%
    count(Lote, sort = TRUE)
  
  names(lotes_libres_resumen)
  
  resultado_final %>%
    left_join(lotes_libres_resumen, by = "Lote") %>%
    names()
  
  library(writexl)
  
  write_xlsx(resultado_final, "W:/Logística de Exportaciones/Lotes libres y asignados/ResultadoFinal_0904.xlsx")
  

####### DESCONTAR DEL STOCK LO CARGADO POR LOTE
  
  extraer_cargados_multi <- function(hoja, archivo) {
    
    library(readxl)
    library(dplyr)
    library(stringr)
    
    df <- read_excel(archivo, sheet = hoja, col_names = FALSE)
    
    if (nrow(df) == 0) return(NULL)
    
    # 👉 limitar a columnas A:L (1 a 12)
    df <- df[, seq_len(min(12, ncol(df)))]
    
    df_chr <- df %>% mutate(across(everything(), as.character))
    
    # 🔍 detectar filas header (LOTE + KILO)
    filas_header <- which(
      apply(df_chr, 1, function(x)
        any(str_detect(toupper(x), "LOTE")) &
          any(str_detect(toupper(x), "KILO"))
      )
    )
    
    # 👉 QUEDARSE SOLO CON LOS HEADERS DESDE FILA 15
    filas_header <- filas_header[filas_header >= 15]
    
    if (length(filas_header) == 0) {
      message(paste("⚠️ No se encontraron tablas en:", hoja))
      return(NULL)
    }
    
    resultados <- list()
    
    # 🔁 recorrer cada tabla encontrada
    for (i in seq_along(filas_header)) {
      
      fila_inicio <- filas_header[i]
      fila_fin <- ifelse(i < length(filas_header),
                         filas_header[i + 1] - 1,
                         nrow(df_chr))
      
      headers <- toupper(as.character(unlist(df_chr[fila_inicio, ])))
      
      col_lote <- which(str_detect(headers, "LOTE"))[1]
      col_kg   <- which(str_detect(headers, "KILO"))[1]
      
      if (is.na(col_lote) | is.na(col_kg)) next
      
      bloque <- df_chr[(fila_inicio + 1):fila_fin, c(col_lote, col_kg)]
      colnames(bloque) <- c("Lote", "Kg")
      
      bloque <- bloque %>%
        mutate(
          Lote = str_trim(toupper(Lote)),
          Lote = str_extract(Lote, "^[VMF][0-9]+A?[0-9]*")
        ) %>%
        
        filter(str_detect(Kg, "\\d")) %>%
        
        mutate(
          Kg = str_replace(Kg, ",", "."),
          Kg = str_extract(Kg, "\\d+\\.?\\d*"),
          Kg = as.numeric(Kg)
        ) %>%
        
        filter(
          !is.na(Lote),
          !is.na(Kg),
          Kg > 0,
          !str_detect(Lote, "TOTAL|SUMA|OBS")
        )
      
      resultados[[i]] <- bloque
    }
    
    bind_rows(resultados)
  }
  
  
cargados_df <- bind_rows(
    lapply(hojas_validas, extraer_cargados_multi, archivo = archivo_pedidos)
  )
  
  
cargados_resumen <- cargados_df %>%
  group_by(Lote) %>%
  summarise(
    kg_asignados_cargados = sum(Kg, na.rm = TRUE),
    .groups = "drop"
  )

resultado_final <- resultado_final %>%
  left_join(cargados_resumen, by = "Lote") %>%
  mutate(
    kg_asignados_cargados = replace_na(kg_asignados_cargados, 0),
    kg_asignados_no_cargados = Kg_asignados - kg_asignados_cargados,
    kg_disp_para_asignar = Stock_total - kg_asignados_no_cargados
  )
  
resultado_final <- resultado_final %>%
  left_join(stock_centros_madre, by = "Lote")
  

library(writexl)  
write_xlsx(resultado_final, "W:/Logística de Exportaciones/Lotes libres y asignados/ResultadoFinal_0206.xlsx")
  


#---------------------------------------------------------------------------------------------------------------------------------
# PARTE 2
#---------------------------------------------------------------------------------------------------------------------------------

library(readxl)
library(openxlsx)
library(dplyr)
library(tidyr)
library(stringr)

# =========================
# 1. RUTA Y ARCHIVO ORIGEN
# =========================

fecha_hoy <- format(Sys.Date() - 1, "%d%m%y")

ruta_base <- paste0(
  "W:/Logística de Exportaciones/Lotes libres y asignados/020626/BU/Testing/"
)

archivo <- list.files(
  ruta_base,
  pattern = "ResultadoFinal_0206",
  full.names = TRUE
)[1]

# =========================
# 2. LECTURA ORIGEN
# =========================

hojas <- excel_sheets(archivo)
hoja_origen <- hojas[nchar(hojas) <= 4][1]

origen <- read_excel(archivo, sheet = hoja_origen)

# =========================
# 3. NORMALIZAR PEDIDOS
# =========================

pedidos <- bind_rows(
  lapply(1:4, function(i) {

    ped <- paste0("Pedido_", i)
    kg  <- paste0("Pedido_", i, "_kg")

    df <- origen

    df <- df[!is.na(df[[ped]]) & df[[ped]] != "", ]

    data.frame(
      Material = df$Material,
      Pedido = df[[ped]],
      Kg = df[[kg]],
      Fecha = df$Fecha
    )
  })
)
# =========================
# 4. RESUMEN
# =========================

resumen <- pedidos %>%
  group_by(Pedido) %>%
  summarise(
    Material = first(Material),
    fecha_lote_mas_antiguo = format(min(as.Date(Fecha), na.rm = TRUE), "%d/%m/%Y"),
    kg_asignados = sum(Kg, na.rm = TRUE),
    .groups = "drop"
  ) %>%
  mutate(
    Hoja = "TBC",
    Solicitante = "",
    Destinatario = "",
    preasignado_asignado = "Asignado",
    inicio_pedido = "",
    Comercial = "",
    kg_asignados_no_cargados = "",
    kg_cargados = "",
    status_pedido = ""
  ) %>%
  select(
    Material,
    pedido_central = Pedido,
    Hoja,
    Solicitante,
    Destinatario,
    preasignado_asignado,
    inicio_pedido,
    Comercial,
    fecha_lote_mas_antiguo,
    kg_asignados,
    kg_asignados_no_cargados,
    kg_cargados,
    status_pedido
  )

# =========================
# 5. ESCRIBIR RESUMEN
# =========================

wb <- loadWorkbook(archivo)

writeData(
  wb,
  sheet = "Listado pedidos resumen",
  x = resumen,
  startRow = 2,
  colNames = FALSE
)

saveWorkbook(wb, archivo, overwrite = TRUE)

# =========================
# 6. ARCHIVO PEDIDOS PENDIENTES
# =========================

archivo_pedidos <- file.path(
  "W:/Logística de Exportaciones/Lotes libres y asignados/020626/BU",
  "pedidos pendientes 15.05.2026.xlsx"
)

hojas_pedidos <- excel_sheets(archivo_pedidos)



# =========================
# 7. ENRIQUECER RESUMEN
# =========================

library(readxl)
library(openxlsx)
library(dplyr)

# =========================
# ARCHIVO PEDIDOS
# =========================

archivo_pedidos <- "W:/Logística de Exportaciones/Lotes libres y asignados/020626/BU/pedidos pendientes 15.05.2026.xlsx"

hojas_pedidos <- excel_sheets(archivo_pedidos)


ruta_base <- paste0(
  "W:/Logística de Exportaciones/Lotes libres y asignados/020626/BU/Testing/"
)

resultado <- list.files(
  ruta_base,
  pattern = "ResultadoFinal_0206",
  full.names = TRUE
)[1]



# =========================
# MATRIZ VACÍA
# =========================

matriz <- data.frame(
  pedido = character(),
  Fecha_Pedido = character(),
  Comercial = character(),
  Destino = character(),
  Nombre_Hoja = character(),
  stringsAsFactors = FALSE
)

# =========================
# RECORRER HOJAS
# =========================

for (hoja in hojas_pedidos) {

  datos <- read_excel(
    archivo_pedidos,
    sheet = hoja,
    col_names = FALSE
  )

  if (nrow(datos) == 0 || ncol(datos) == 0) next

  # SOLO A2:A20
  filas <- 2:min(15, nrow(datos))

  for (fila in filas) {

    pedido <- as.character(datos[fila, 1])

    if (is.na(pedido) || pedido == "") next

    j1 <- datos[fila, 10][[1]]

    j2 <- if (fila + 2 <= nrow(datos)) {
      datos[fila + 2, 10][[1]]
    } else {
      NA
    }

    # si ambos vacíos, ignorar
    if (is.na(j1) && is.na(j2)) next

    matriz <- rbind(
      matriz,
      data.frame(
        pedido = pedido,
        Fecha_Pedido = j1,
        Comercial = j2,
        Destino = as.character(datos[fila, 2][[1]]),
        Nombre_Hoja = hoja
      )
    )
  }
}

# =========================
# GUARDAR EN EXCEL
# =========================

archivo_resultado <- resultado

wb <- loadWorkbook(archivo_resultado)

if (!"matriz" %in% names(wb)) {
  addWorksheet(wb, "matriz")
} else {
  removeWorksheet(wb, "matriz")
  addWorksheet(wb, "matriz")
}



# =========================
# CONVERTIR FECHAS
# =========================

matriz$Fecha_Pedido <- suppressWarnings(
  as.numeric(as.character(matriz$Fecha_Pedido))
)

matriz$Comercial <- suppressWarnings(
  as.numeric(as.character(matriz$Comercial))
)

matriz$Fecha_Pedido <- as.Date(
  matriz$Fecha_Pedido,
  origin = "1899-12-30"
)

matriz$Comercial <- as.Date(
  matriz$Comercial,
  origin = "1899-12-30"
)

head(matriz)
str(matriz)
# =========================
# ESCRIBIR MATRIZ
# =========================

writeData(wb, "matriz", matriz)

dateStyle <- createStyle(numFmt = "dd/mm/yyyy")

addStyle(
  wb,
  "matriz",
  style = dateStyle,
  rows = 2:(nrow(matriz) + 1),
  cols = c(2, 3),
  gridExpand = TRUE,
  stack = TRUE
)



# =========================
# ACTUALIZAR LISTADO PEDIDOS RESUMEN
# =========================

listado <- read.xlsx(
  archivo_resultado,
  sheet = "Listado pedidos resumen"
)

# Asegurar texto para comparar
codigo_listado <- trimws(as.character(listado[[2]]))
codigo_matriz  <- trimws(as.character(matriz$pedido))

# Equivalente a BUSCARX
idx <- match(codigo_listado, codigo_matriz)

# Asegurar al menos 10 columnas (A:J)
while (ncol(listado) < 10) {
  listado[[ncol(listado) + 1]] <- NA
}

# G y H
listado[[7]] <- matriz$Fecha_Pedido[idx]
listado[[8]] <- matriz$Comercial[idx]

# I y J
listado[[5]]  <- matriz$Destino[idx]
listado[[3]] <- matriz$Nombre_Hoja[idx]

# Reescribir hoja
removeWorksheet(wb, "Listado pedidos resumen")
addWorksheet(wb, "Listado pedidos resumen")

writeData(
  wb,
  "Listado pedidos resumen",
  listado
)

# Formato fecha para G y H
addStyle(
  wb,
  "Listado pedidos resumen",
  style = dateStyle,
  rows = 2:(nrow(listado) + 1),
  cols = c(7, 8),
  gridExpand = TRUE,
  stack = TRUE
)

cat("Coincidencias encontradas:", sum(!is.na(idx)), "\n")

# =========================
# GUARDAR
# =========================

saveWorkbook(
  wb,
  archivo_resultado,
  overwrite = TRUE
)


# Para sacar los kilos por pedido, me fijo tener el numero de pedido y si a la izquiera tengo un numero de lote, guardo el valor, sino lo ignoro


# aca mismo me puedo traer solicitante,
# Por ultimo me falta traer la parte de kilos asignados no cargados y kg cargados, pero eso lo puedo hacer con un join normal a la tabla de pedidos, ya que ahí tengo el pedido central y el kg asignado total. Solo me faltaría restar lo que ya se cargó (que también lo tengo en la tabla de pedidos) para obtener los kg asignados no cargados.

# contemplar bug de fechas que nestor me mete dos en una misma hoja, entonces tengo que traer la fecha comercial y la fecha de pedido, y si hay dos fechas en una misma hoja, asignar la fecha de pedido a esa hoja, y la fecha comercial a otra columna. 

library(readxl)
library(openxlsx)
library(dplyr)

# =========================
# ARCHIVO
# =========================

archivo <- file.path(
  "W:/Logística de Exportaciones/Lotes libres y asignados/020626/BU",
  "pedidos pendientes 15.05.2026.xlsx"
)

# =========================
# HOJAS
# =========================

hojas <- excel_sheets(archivo)

hojas <- hojas[
  !grepl(
    "graf|chart",
    hojas,
    ignore.case = TRUE
  )
]

# =========================
# RESULTADO
# =========================

resultado <- data.frame(
  Hoja = character(),
  Pedido = character(),
  Destino = character(),
  Kilos_Asignados = numeric(),
  Kilos_No_Cargados = numeric(),
  Diferencia = numeric(),
  stringsAsFactors = FALSE
)

# =========================
# RECORRER HOJAS
# =========================

for (hoja in hojas) {

  cat("\n==============================\n")
  cat("Procesando:", hoja, "\n")

  datos <- read_excel(
    archivo,
    sheet = hoja,
    col_names = FALSE
  )

  datos <- as.data.frame(datos)

  if(nrow(datos) == 0)
    next

  # Convertir todo a texto para búsquedas
  mat <- apply(
    datos,
    c(1,2),
    function(x) {
      if(is.na(x)) "" else as.character(x)
    }
  )

  # =========================
  # PEDIDO / DESTINO
  # =========================

  pedido <- NA
  destino <- NA

  for(i in 1:nrow(datos)) {

    valor <- as.character(datos[i,1][[1]])

    if(is.na(valor))
      next

    valor <- trimws(valor)

    if(grepl("^[0-9]{8,}", valor)) {

      pedido <- valor

      if(ncol(datos) >= 2) {

        destino <- as.character(
          datos[i,2][[1]]
        )
      }

      break
    }
  }

  if(is.na(pedido)) {

    cat("Sin pedido. Se omite.\n")
    next
  }

  cat("Pedido:", pedido, "\n")
  cat("Destino:", destino, "\n")

  # =========================
  # KILOS ASIGNADOS
  # =========================

  kilos_asignados <- 0

  posiciones_kilos <- which(
    grepl(
      "KILOS",
      mat,
      ignore.case = TRUE
    ),
    arr.ind = TRUE
  )

  print(posiciones_kilos)

  if(
    is.matrix(posiciones_kilos) &&
    nrow(posiciones_kilos) > 0
  ) {

    for(p in 1:nrow(posiciones_kilos)) {

      fila_ini <- posiciones_kilos[p,1] + 1
      col_kilos <- posiciones_kilos[p,2]

      if(col_kilos <= 1)
        next

      for(f in fila_ini:nrow(datos)) {

        valor_kilos <- suppressWarnings(
          as.numeric(
            gsub(
              "\\.",
              "",
              as.character(
                datos[f,col_kilos]
              )
            )
          )
        )

        texto_izq <- as.character(
          datos[f,col_kilos - 1]
        )

        if(
          !is.na(valor_kilos) &&
          !is.na(texto_izq) &&
          trimws(texto_izq) != ""
        ) {

          kilos_asignados <- kilos_asignados +
            valor_kilos
        }
      }
    }
  }

  # =========================
  # KILOS NO CARGADOS
  # =========================

  kilos_no_cargados <- 0

  pos_pedido <- which(
  grepl(
    "^PEDIDO",
    mat,
    ignore.case = TRUE
  ),
  arr.ind = TRUE
)

  print(pos_pedido)

  if(
    is.matrix(pos_pedido) &&
    nrow(pos_pedido) > 0
  ) {

    fila_ini <- pos_pedido[1,1] + 1

    for(f in fila_ini:nrow(datos)) {

      if(ncol(datos) < 15)
        next

      valor_m <- suppressWarnings(
        as.numeric(
          gsub(
            "\\.",
            "",
            as.character(
              datos[f,13]
            )
          )
        )
      )

      texto_o <- as.character(
        datos[f,15]
      )

      if(
        !is.na(valor_m) &&
        !is.na(texto_o) &&
        trimws(texto_o) != ""
      ) {

        kilos_no_cargados <- kilos_no_cargados +
          valor_m
      }
    }
  }

  cat(
    "Asignados:",
    kilos_asignados,
    "\n"
  )

  cat(
    "No cargados:",
    kilos_no_cargados,
    "\n"
  )

  resultado <- rbind(
    resultado,
    data.frame(
      Hoja = hoja,
      Pedido = pedido,
      Destino = destino,
      Kilos_Asignados = kilos_asignados,
      Kilos_No_Cargados = kilos_no_cargados,
      Diferencia = kilos_no_cargados - kilos_asignados,
      stringsAsFactors = FALSE
    )
  )
}

# =========================
# RESULTADO
# =========================

print(resultado)

write.xlsx(
  resultado,
  "W:/Logística de Exportaciones/Lotes libres y asignados/020626/BU/Resumen_Control.xlsx",
  overwrite = TRUE
)

cat("\nArchivo generado correctamente.\n")