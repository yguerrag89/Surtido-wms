# Separación desde Control Operativo WMS v2.1.4

## Módulos conservados

- Parser de `BulkPickingList PDF`.
- Parser de `DeliveryList PDF`.
- Parser de `FreightOutboundAttachment ZIP`.
- Cruce de cajas entre fuentes.
- Reglas de destino válidas e incidencias de `MXRC05`.
- Clasificación de horario mañana/tarde con corte hasta 12:59.
- Clasificación de bodegas A, B, C y D.
- Clasificación de naves.
- Resumen por pedido.
- Auditoría del procesamiento.
- Exportación `plan_dashboard.xlsx`.
- Exportación `surtido_operativo_imprimir.xlsx` con código de barras.

## Módulos eliminados

- SQLite y todas sus tablas.
- `operation_id`.
- Histórico.
- Snapshots.
- Dashboard operativo.
- Carga de archivos WMS para seguimiento.
- KPIs de surtido y embarque.
- Persistencia de archivos generados.
- Carpeta permanente `data/`.

## Cambio técnico adicional para nube

La hoja de impresión ya no guarda PNG de códigos de barras en una carpeta persistente. Usa `TemporaryDirectory`; los archivos temporales se destruyen al finalizar la creación del Excel.
