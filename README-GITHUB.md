# Publicar en GitHub Pages

Este dashboard puede publicarse como sitio estatico en GitHub Pages. En GitHub no se sube el Excel completo: solo se sube `data/progreso.json`, que contiene datos agregados por Area de Estudio.

## Archivos que se publican

- `index.html`
- `styles.css`
- `app.js`
- `data/progreso.json`

## Actualizar datos

Cada vez que guardes cambios en `Encuestas Avanza.xlsx`, ejecuta:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\export-github.ps1
```

Luego sube los cambios a GitHub:

```powershell
git add index.html styles.css app.js data/progreso.json
git commit -m "Actualizar avance de encuestas"
git push
```

GitHub Pages publicara el sitio nuevamente. Normalmente tarda menos de un minuto.

## Crear el sitio en GitHub

1. Crea un repositorio nuevo en GitHub.
2. Sube los archivos del dashboard.
3. En el repositorio, entra a `Settings`.
4. Entra a `Pages`.
5. En `Build and deployment`, selecciona `Deploy from a branch`.
6. Elige la rama `main` y la carpeta `/root`.
7. Guarda.

La URL quedara con un formato parecido a:

```text
https://TU_USUARIO.github.io/NOMBRE_REPO/
```

## Seguridad

- No subas el Excel original si contiene respuestas, correos, nombres o enlaces internos.
- Sube solo `data/progreso.json`, porque contiene datos agregados.
- Si el repositorio es publico, cualquiera con el link puede ver el dashboard.
- Si necesitas privacidad, usa un repositorio privado con GitHub Pages disponible para tu plan, o publica en un servicio con contraseña.
