import unicodedata
from pathlib import Path
from google.colab import files
import pandas as pd


def limpiar_texto_latin1(texto: str):
  original = texto

  # Normaliza formas raras (ligaduras, caracteres compuestos)
  texto = unicodedata.normalize("NFKC", texto)

  # Reemplaza los caracteres que Word y Excel meten solos
  cambios = {
      "\u2018": "'", "\u2019": "'",      # comillas simples curvas
      "\u201c": '"', "\u201d": '"',      # comillas dobles curvas
      "\u2013": "-", "\u2014": "-",      # guiones largos
      "\u00a0": " ",                      # espacio no separable
      "\u2026": "...",                    # puntos suspensivos
      "\u200b": "", "\ufeff": "",        # caracteres invisibles
  }
  for malo, bueno in cambios.items():
    texto = texto.replace(malo, bueno)

  # Si todavía hay algo fuera de latin1, quita el acento o descártalo
  try:
    texto.encode("latin1")
  except UnicodeEncodeError:
    sin_acento = unicodedata.normalize("NFKD", texto)
    sin_acento = "".join(c for c in sin_acento if unicodedata.category(c) != "Mn")
    texto = sin_acento.encode("latin1", errors="ignore").decode("latin1")

  return texto, (1 if texto != original else 0)


def sanitizar_excel_colab(ruta_entrada: str) -> Path:
  in_path = Path(ruta_entrada)
  hojas = pd.read_excel(in_path, sheet_name=None)
  out_path = Path("/content/FRAUDES.xlsx")

  total = 0

  with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
    for nombre_hoja, df in hojas.items():

      # Limpia nombres de columnas
      cols = []
      for col in df.columns:
        col_limpia, n = limpiar_texto_latin1(str(col))
        total += n
        cols.append(col_limpia)
      df.columns = cols

      # Limpia solo valores de texto (respeta números, fechas y vacíos)
      for col in df.columns:
        if df[col].dtype == object:
          valores = []
          for val in df[col]:
            if isinstance(val, str):
              val_limpio, n = limpiar_texto_latin1(val)
              total += n
              valores.append(val_limpio)
            else:
              valores.append(val)
          df[col] = valores

      # Limpia también el nombre de la hoja
      hoja_limpia, n = limpiar_texto_latin1(str(nombre_hoja))
      total += n
      df.to_excel(writer, sheet_name=hoja_limpia[:31], index=False)

  print(f"Celdas/encabezados ajustados: {total}")
  return out_path


print("Selecciona tu archivo Excel (.xlsx) para cargarlo a Colab:")
subidos = files.upload()

if subidos:
  archivo = next(iter(subidos.keys()))
  salida = sanitizar_excel_colab(archivo)
  print(f"Archivo listo: {salida}")
  files.download(str(salida))
else:
  print("No se cargó ningún archivo.")