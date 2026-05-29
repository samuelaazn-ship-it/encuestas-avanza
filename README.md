# Encuestas Avanza

Dashboard estatico para publicar en GitHub Pages el avance de encuestas por Area de Estudio.

El sitio lee `data/progreso.json`, que se genera desde `Encuestas Avanza.xlsx` con datos agregados. El Excel original no debe subirse al repositorio si contiene datos personales, respuestas o enlaces internos.

## Ver localmente

```powershell
node server.js
```

Luego abre:

```text
http://localhost:8080/
```

## Actualizar datos publicados

Guarda los cambios en `Encuestas Avanza.xlsx` y ejecuta:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\export-github.ps1
```

Eso actualiza:

```text
data\progreso.json
```

Despues sube el cambio a GitHub:

```powershell
git add data/progreso.json
git commit -m "Actualizar avance de encuestas"
git push
```

## Publicar en GitHub Pages

Revisa [README-GITHUB.md](README-GITHUB.md).
