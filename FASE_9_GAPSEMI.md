# Fase 9 — GAP SEMI (`GAP_SEMI_Limpio.xlsx`)

> [← Volver al índice general](DOCUMENTACION_PROYECTO.md)

## 9.1 Objetivo

Genera un libro limpio con dos pestañas, sin macros ni gráficos:

- **DATA IN**: datos de `JIRA.xlsx` (`IR_VDF`).
- **SEGUIMIENTO**: datos de `seguimiento.xlsx` (`NUEVO SEGUIMIENTO`).

Salida: `resultados_app/GAP_SEMI_Limpio.xlsx`.

## 9.2 Estructura

En ambas pestañas:

- Fila 1: cabeceras.
- Fila 2: índice 1…N.
- Filas 3 y 4: reservadas.
- Datos desde **A5**.

## 9.3 Script

`automatizacion/fase9_gapsemi.py`

```bash
python automatizacion/fase9_gapsemi.py   --jira="Nueva carpeta (2)/JIRA.xlsx"   --seguimiento="Nueva carpeta (2)/resultados/seguimiento.xlsx"   --out="Nueva carpeta (2)/resultados_app/GAP_SEMI_Limpio.xlsx"
```

`--dry-run` muestra filas/columnas sin escribir.

## 9.4 App Web

Botón **📈 Actualizar GAP SEMI (Fase 9)** con campos opcionales para JIRA y
seguimiento, barra, consola y descarga del archivo.

## 9.5 Validación

- JIRA: 32.426 filas × 261 columnas.
- SEGUIMIENTO: 8.193 filas × 139 columnas.
- Archivo: 12,1 MB, 2 pestañas.
