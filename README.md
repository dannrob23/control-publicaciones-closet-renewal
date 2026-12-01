# 🧥 Clóset Renewal — Inventario & Respaldo

Aplicación en **Streamlit** para la gestión de inventario, catalogación rápida desde **Gemini**, saneamiento anti-borrado de fotografías (eliminación de EXIF + renovación de hash SHA256) y sincronización bidireccional con **Google Sheets** para ventas en **Facebook Marketplace** y **GoTrendier** (Colombia).

## ✨ Características Principales
- **Catálogo & Publicación Rápida:** Filtros por estado/categoría/búsqueda, miniatura de fotos, copia en 1 clic (`st.code`) de Título, Descripción y Etiquetas, y cambio de estado `DISPONIBLE ↔ VENDIDO`.
- **Catalogación sin API Keys (Gemini Gem):** Pega directamente la respuesta generada por tu habilidad/Gem de Gemini (formato libre, etiquetas o JSON) y la app rellena automáticamente todos los campos del formulario.
- **Saneamiento Anti-Bloqueo (Pillow):** Purga metadatos EXIF y altera imperceptiblemente 1 píxel en la esquina superior izquierda para generar un hash SHA256 único por imagen.
- **Modo Emergencia:** Regenera hashes de todo el inventario disponible y permite abrir la carpeta local o descargar un `.zip` listo para republicar.
- **Sincronización con Google Sheets:** Integración gratuita mediante Google Apps Script Web App (`GSHEETS_WEBHOOK_URL` en `st.secrets` en la nube o `gsheets_config.json` en local).

## 🚀 Ejecución Local
```bash
pip install -r requirements.txt
streamlit run catalogo_app.py
```

## ☁️ Despliegue Automático en Streamlit Community Cloud
1. Sube este repositorio a **GitHub** (cada `git push` actualizará automáticamente tu app en Streamlit).
2. Ve a [share.streamlit.io](https://share.streamlit.io/) → **Create app** → selecciona este repositorio y archivo principal `catalogo_app.py`.
3. En **Advanced settings → Secrets**, agrega tu URL de Google Apps Script:
```toml
GSHEETS_WEBHOOK_URL = "https://script.google.com/macros/s/TU_ID_AQUI/exec"
```
