# Looker Studio

Esta carpeta contiene el archivo agregado para usar como fuente de datos en Looker Studio.

## Archivo principal

- `avance_area_estudio.csv`: avance por Área de Estudio, metas, porcentaje, faltantes y estado.

No incluye datos personales, nombres de encuestadores, correos ni respuestas individuales.

## Cómo actualizar

Desde PowerShell, en esta carpeta del proyecto:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\export-looker.ps1
```

Eso vuelve a leer `Encuestas Avanza.xlsx` y regenera:

```text
looker\avance_area_estudio.csv
```

## Cómo usarlo en Looker Studio

1. Abre Google Sheets.
2. Crea una hoja nueva, por ejemplo `Avance Encuestas`.
3. Importa o pega el contenido de `avance_area_estudio.csv`.
4. En Looker Studio, crea un reporte nuevo.
5. Agrega Google Sheets como fuente de datos.
6. Selecciona la hoja `Avance Encuestas`.
7. Crea tarjetas para `Encuestas`, `Meta` y `Avance (%)`.
8. Crea una tabla o gráfico de barras usando `Área de Estudio`, `Encuestas`, `Meta`, `Avance (%)` y `Estado`.

## Recomendación de seguridad

Comparte con los encuestadores solo el reporte de Looker Studio. Mantén privado el Excel original y comparte la hoja fuente solo si es necesario.
