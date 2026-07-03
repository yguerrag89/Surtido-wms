# Planeación e Impresión WMS — Streamlit Cloud

Aplicación independiente extraída de `Control Operativo WMS v2.1.4`.

## Qué conserva

- Lectura de `BulkPickingList PDF`.
- Lectura de `DeliveryList PDF`.
- Lectura de `FreightOutboundAttachment ZIP`.
- Cruce y validación de cajas.
- Clasificación por destino, horario, bodega y nave.
- Generación de `plan_dashboard.xlsx`.
- Generación de `surtido_operativo_imprimir.xlsx` con códigos de barras.

## Qué se eliminó

- SQLite.
- Histórico.
- Snapshots.
- Dashboard operativo.
- Persistencia de operaciones y archivos generados.

Los resultados se mantienen únicamente en `st.session_state` durante la sesión activa. Los Excel se crean en memoria y los PNG temporales de códigos de barras se eliminan automáticamente.

## Ejecutar localmente

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Desplegar en Streamlit Community Cloud

1. Sube esta carpeta a un repositorio de GitHub.
2. Crea una nueva app en Streamlit Community Cloud.
3. Selecciona el repositorio y usa `app.py` como archivo principal.
4. Despliega.

No requiere `secrets.toml`, base de datos ni servicios externos.
