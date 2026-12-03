# Jóvenes en Acción · datos del dashboard

| Archivo | Qué es | Quién lo genera |
|---|---|---|
| `periodos.csv` | Resumen histórico del programa (períodos, postulaciones, presupuesto). Alimenta la pestaña «Resumen del programa». | Se edita a mano (sin cambios). |
| `dashboard_data.json` | **NUEVO.** Foto de habilitados, pagos e inversión por edición, provincia, sexo, nacionalidad e institución ejecutora. Alimenta la pestaña «Habilitados y pagos». | `actualizar_dashboard.py` (carpeta JovenesEnAccion). |

## Cómo se actualiza `dashboard_data.json`

1. En la carpeta del proceso (JovenesEnAccion) ejecutar `py actualizar_dashboard.py`.
2. Si termina con «FOTO GENERADA CORRECTAMENTE», copiar `data/dashboard_data.json` de esa carpeta a esta (`datos/kpis/jovenes_accion/`), reemplazando el anterior.
3. Subir el cambio al repositorio.

El JSON no contiene cédulas ni nombres. No guarda histórico: cada corrida reemplaza la foto anterior.
