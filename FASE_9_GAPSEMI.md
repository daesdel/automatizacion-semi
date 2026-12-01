# Fase 9 — GAP SEMI (`GAP_SEMI_Limpio.xlsx`)

> [← Volver al índice general](DOCUMENTACION_PROYECTO.md)

## 9.1 Objetivo

Genera un libro limpio en `resultados_app` con tres pestañas:

- **DATA IN**: datos de `JIRA.xlsx` (`IR_VDF`): cabeceras fila 1, índice fila 2,
  datos desde A3.
- **SEGUIMIENTO**: réplica de la estructura de `GAP semi.xlsx`:
  fila 1 índice, fila 2 cabeceras y datos desde A3.
- **GAP FY25_26 (2)**: 29 columnas calculadas con las fórmulas del original,
  filtradas por los IR de DATA IN que cumplen:
  - PIR contiene `FY27` o `FY28`.
  - Tipo de Incidencia = `Despliegue IR`.
  - Estado ∈ {Replanteo solicitado IR, CANDIDATOS, Pdte Planos M2,
    Pdte Aprobación M2, M2 Towerco, Pdte Aprobación Acta Replanteo,
    Acta Towerco}.

## 9.2 Script

```bash
python automatizacion/fase9_gapsemi.py \
  --jira="Nueva carpeta (2)/resultados_app/JIRA.xlsx" \
  --seguimiento="Nueva carpeta (2)/resultados_app/seguimiento.xlsx" \
  --original="Nueva carpeta (2)/GAP semi.xlsx" \
  --out="Nueva carpeta (2)/resultados_app/GAP_SEMI_Limpio.xlsx"
```

`--dry-run` muestra filas y número de IR sin escribir.

## 9.3 Fórmulas GAP

Las 29 fórmulas B:AD se leen de `GAP FY25_26 (2)` del original y se desplazan
a cada fila. Apuntan a `DATA IN` y `SEGUIMIENTO`, por lo que el libro limpio
se recalcula al abrirlo en Excel.

Columnas: Resumen, PIR, Ingenieria, Región, Codigo SR, Proyecto & Subproyecto,
Proyectos Radio, Pedido Ingenieria, Ingenieria, Estado, Fecha Replanteo,
Entrega acta, Aprobación Acta, Entrega Plano, Aprobación Plano, Entrega Plano,
AÑO, SEMANA, Aprobación Plano, AÑO, SEMANA, clasificación, 5G700, 5G3700,
5G1800, 4G, Plan Capacidad (Upgrade), TEC OSP y TEC VDF.

## 9.4 App Web

Botón **📈 Actualizar GAP SEMI (Fase 9)** con campos opcionales para JIRA y
seguimiento, barra, consola y descarga. La salida se guarda en
`resultados_app` de la carpeta de datos.

## 9.5 Validación

- JIRA: 32.426 filas × 261 columnas.
- SEGUIMIENTO: 8.193 filas × 139 columnas.
- GAP: 82 IR con los filtros actuales.
- Libro: 12,1 MB, 3 pestañas.
