# Horas Extras Planta de Arroz

## Qué quedó listo

- Sitio estático listo para GitHub Pages.
- Despliegue automático con GitHub Actions al hacer push.
- Backend Python listo para Render.
- Guardado local para pruebas y guardado persistente en Render cuando montes un disco.
- Exportación compatible para Excel y PDF.

## Arquitectura recomendada

Frontend en GitHub Pages y backend en Render.

GitHub Pages publica contenido estático y puede desplegarse desde una rama o con GitHub Actions. Render ejecuta el backend como web service y, si necesitas conservar archivos locales, puedes montar un disco persistente en un servicio de pago. Sin disco, el filesystem del servicio es efímero. 

## Despliegue final

### Opción A: solo pruebas

- Sube el frontend a GitHub Pages.
- Crea el backend en Render.
- Usa `localStorage` mientras pruebas.
- Esta opción sirve para validar pantallas, login y exportaciones, pero no garantiza que los datos sobrevivan a reinicios del servicio.

### Opción B: versión sólida

- Usa Render con un disco persistente montado en `/opt/data`.
- Define `HXE_DATA_DIR=/opt/data`.
- Define `HXE_ADMIN_PASSWORD`.
- Define `HXE_ALLOWED_ORIGIN` con la URL de tu GitHub Pages.

## Paso a paso en GitHub

1. Crea un repositorio nuevo.
2. Sube el contenido descomprimido del ZIP, no el ZIP dentro del repo.
3. Verifica que exista `frontend/index.html` y `.github/workflows/pages.yml`.
4. Ve a **Settings → Pages**.
5. En **Build and deployment**, elige **GitHub Actions**.
6. Haz push a la rama principal.
7. Espera a que el workflow publique el sitio.

## Paso a paso en Render

1. En Render, conecta tu cuenta de GitHub.
2. Crea un **Web Service** desde el mismo repositorio.
3. Usa `python silver.py --port $PORT` como Start Command.
4. Usa `pip install -r requirements.txt` como Build Command.
5. Agrega variables de entorno:
   - `HXE_ADMIN_PASSWORD`
   - `HXE_AUTH_SECRET`
   - `HXE_ALLOWED_ORIGIN`
   - `HXE_DATA_DIR`
6. Si quieres datos persistentes, agrega un disco con mount path `/opt/data`.
7. Asegúrate de que `HXE_DATA_DIR` apunte a `/opt/data`.
8. Despliega y guarda la URL pública del backend.

## Conectar frontend con backend

Edita `frontend/js/runtime-config.js` y coloca la URL de Render dentro de `window.__HORAS_EXTRAS_API_BASE__`.

Ejemplo:

```js
window.__HORAS_EXTRAS_API_BASE__ = 'https://tu-servicio.onrender.com';
```

Luego haces commit y push.

## Probar

1. Abre el sitio de GitHub Pages.
2. Inicia sesión.
3. Guarda un registro de prueba.
4. Recarga la página.
5. Exporta Excel y PDF.
6. Confirma que el backend responde en `/api/health`.

## Importante

Si el backend de Render no tiene disco persistente, los cambios guardados en archivos locales pueden perderse al redeploy o al reinicio. Para datos reales y duraderos, usa el disco persistente o una base de datos.
