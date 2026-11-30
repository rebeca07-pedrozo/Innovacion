from pathlib import Path
from google.colab import files
import pandas as pd


def limpiar_texto_latin1(texto: str):
  # Intenta codificar en latin1; si falla, reemplaza solo los caracteres conflictivos
  try:
    texto.encode("latin1")
    return texto, 0
  except UnicodeEncodeError:
    limpio = texto.encode("latin1", errors="replace").decode("latin1")
    cambios = sum(1 for a, b in zip(texto, limpio) if a != b) + abs(
        len(texto) - len(limpio)
    )
    return limpio, max(cambios, 1)


def sanitizar_excel_colab(ruta_entrada: str) -> Path:
  in_path = Path(ruta_entrada)
  # Lee hojas manteniendo tipos; solo limpia celdas que sean texto (str)
  hojas = pd.read_excel(in_path, sheet_name=None)
  out_path = Path("/content/FRAUDES.xlsx")

  total_celdas_modificadas = 0

  with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
    for nombre_hoja, df in hojas.items():
      # Limpia nombres de columnas
      nuevas_cols = []
      for col in df.columns:
        col_limpia, n_c = limpiar_texto_latin1(str(col))
        total_celdas_modificadas += n_c
        nuevas_cols.append(col_limpia)
      df.columns = nuevas_cols

      # Limpia únicamente valores de texto (respeta números, fechas y vacíos)
      for col in df.columns:
        if df[col].dtype == object or pd.api.types.is_string_dtype(df[col]):
          nuevos_valores = []
          for val in df[col]:
            if isinstance(val, str):
              val_limpio, n_v = limpiar_texto_latin1(val)
              if n_v > 0:
                total_celdas_modificadas += 1
              nuevos_valores.append(val_limpio)
            else:
              nuevos_valores.append(val)
          df[col] = nuevos_valores

      nombre_hoja_seguro = str(nombre_hoja)[:31]
      df.to_excel(writer, sheet_name=nombre_hoja_seguro, index=False)

  print(f"Celdas/encabezados ajustados: {total_celdas_modificadas}")
  return out_path


print("Selecciona tu archivo Excel (.xlsx) para cargarlo a Colab:")
subidos = files.upload()

if subidos:
  archivo_cargado = next(iter(subidos.keys()))
  salida = sanitizar_excel_colab(archivo_cargado)
  print(f"Archivo listo: {salida}")
  files.download(str(salida))
else:
  print("No se cargó ningún archivo.")