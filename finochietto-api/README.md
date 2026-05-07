# Finochietto – Tablero Ejecutivo Automatizado

## Qué hay en este repo

| Archivo | Para qué sirve |
|---|---|
| `main.py` | FastAPI: recibe KPIs, devuelve .pptx |
| `Tablero_Template.pptx` | Tablero con placeholders `{{KPI}}` |
| `requirements.txt` | Dependencias Python |
| `Procfile` | Comando de inicio para Render |
| `Datos_Fuente.csv` | Importar en Google Sheets como datos dummy |
| `workflow_n8n.json` | Importar en N8N Cloud |

---

## Setup paso a paso

### Paso 1 – Deploy de la API en Render (gratis)

1. Crear cuenta en [render.com](https://render.com)
2. New → **Web Service** → conectar tu GitHub
3. Subir esta carpeta a un repo de GitHub
4. En Render configurar:
   - **Build Command:** `pip install -r requirements.txt`
   - **Start Command:** `uvicorn main:app --host 0.0.0.0 --port $PORT`
   - **Instance Type:** Free
5. Deploy → copiar la URL (ej: `https://finochietto-api.onrender.com`)
6. Verificar: abrir `https://TU-URL.onrender.com/health` → debe devolver `{"status":"ok","template":true}`
7. Ver la documentación interactiva en `https://TU-URL.onrender.com/docs`

> ⚠️ El free tier de Render duerme después de 15min de inactividad.
> Para la demo, hacer un GET a /health 1 minuto antes para despertarlo.

---

### Paso 2 – Crear Google Sheet con datos dummy

1. Ir a [sheets.new](https://sheets.new)
2. Crear dos pestañas:
   - `Datos_Fuente` → importar `Datos_Fuente.csv` (File → Import)
   - `KPIs_Calculados` → N8N va a escribir acá (opcional, para audit trail)
3. Copiar el **ID del Sheet** de la URL:
   `https://docs.google.com/spreadsheets/d/TU_ID_AQUI/edit`

---

### Paso 3 – Importar workflow en N8N Cloud

1. Ir a [app.n8n.io](https://app.n8n.io) → Workflows → **Import from file**
2. Subir `workflow_n8n.json`
3. Configurar las credenciales en cada nodo:
   - **📊 Leer Google Sheets:** agregar credencial Google OAuth → poner tu Sheet ID
   - **💾 Subir a Google Drive:** agregar credencial Google OAuth → poner tu Folder ID
   - **📧 Enviar email:** agregar credencial Gmail
4. En el nodo **📤 Llamar API:**
   - Reemplazar `https://TU-APP.onrender.com/generate` con tu URL real

---

### Paso 4 – Probar la demo

**Flujo de demo:**
1. Cambiar cualquier valor en Google Sheets (ej: `ing_asistencial` de 148MM a 160MM)
2. En N8N: abrir el workflow → clic en **Test workflow**
3. Ver cómo cada nodo se ejecuta en ~10-15 segundos
4. El .pptx aparece en Google Drive con los nuevos valores
5. El email llega con el link directo

**Para demo en vivo sin Schedule:**
- Usar el trigger manual en lugar del Schedule
- O agregar un nodo Webhook para dispararlo desde un botón

---

## Personalización

### Agregar un KPI nuevo
1. Agregar fila en Google Sheets
2. Agregar cálculo en el nodo `🧮 Calcular KPIs`
3. Agregar el placeholder `{{MI_KPI}}` en el template PPTX manualmente
4. Agregar el campo en `KPIData` en `main.py`

### Conectar a base de datos real
Reemplazar el nodo **📊 Leer Google Sheets** por:
- Nodo **PostgreSQL** / **MySQL** con la query SQL correspondiente
- Nodo **HTTP Request** si los datos vienen de una API del HIS
- Varios nodos en paralelo para distintas fuentes

---

## Endpoints de la API

| Método | Endpoint | Descripción |
|---|---|---|
| GET | `/health` | Verifica que la API está activa |
| GET | `/docs` | Documentación interactiva (Swagger) |
| POST | `/generate` | Genera el .pptx con los KPIs enviados |

### Ejemplo de llamada directa
```bash
curl -X POST https://TU-APP.onrender.com/generate \
  -H "Content-Type: application/json" \
  -d '{"PERIODO":"Mayo 2026","E1_INGRESOS":"$195 MM",...}' \
  --output tablero.pptx
```
