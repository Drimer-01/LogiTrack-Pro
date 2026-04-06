# LogiTrack-Pro

Sistema de seguimiento logístico con KPIs manuales para alimentar dashboards en Power BI. Los indicadores documentados aquí no están disponibles en SAP y se capturan manualmente por el equipo operativo.

---

## 📁 Estructura del Repositorio

```
LogiTrack-Pro/
├── README.md
└── LogiTrack_Pro_Plantillas_KPI.xlsx   ← Plantillas de captura manual para Power BI
```

---

## 📊 LogiTrack_Pro_Plantillas_KPI.xlsx

Archivo Excel con **3 hojas** que sirven como fuentes de datos para Power BI. Cada hoja contiene encabezados con formato, datos de ejemplo y fórmulas reales de Excel.

### Hoja 1: `Control_ERU` — Exactitud de Registro por Ubicación

Registra los conteos cíclicos por ubicación física del almacén.

| Columna | Nombre | Tipo |
|---------|--------|------|
| A | Fecha_Conteo | Fecha (YYYY-MM-DD) |
| B | Almacen | Texto |
| C | Zona | Texto |
| D | Pasillo | Texto |
| E | Nivel | Texto |
| F | Ubicaciones_Total | Número entero |
| G | Ubicaciones_Exactas | Número entero |
| H | Discrepancias | Fórmula `=F-G` |
| I | ERU_Porcentaje | Fórmula `=G/F` (formato %) |
| J | Motivo_Discrepancia | Texto |
| K | Responsable_Conteo | Texto |
| L | Observaciones | Texto |

**KPI derivado en Power BI:**
```
ERU % = SUM(Ubicaciones_Exactas) / SUM(Ubicaciones_Total)
```

---

### Hoja 2: `Control_Picking` — Cumplimiento de Picking

Registra cada orden de picking con tiempos, errores y operador responsable.

| Columna | Nombre | Tipo |
|---------|--------|------|
| A | Fecha | Fecha (YYYY-MM-DD) |
| B | Hora_Inicio | Hora (HH:MM) |
| C | Hora_Fin | Hora (HH:MM) |
| D | ID_Orden | Texto |
| E | Operador | Texto |
| F | Zona | Texto |
| G | Almacen | Texto |
| H | Articulos_Solicitados | Número entero |
| I | Articulos_Pickeados | Número entero |
| J | Errores | Número entero |
| K | Tipo_Error | Texto |
| L | Metodo | Texto (Automático / Manual) |
| M | Tiempo_Min | Fórmula `=(C-B)*1440` |
| N | Precision_Porcentaje | Fórmula `=(H-J)/H` (formato %) |
| O | Turno | Texto (Mañana / Tarde / Noche) |

**KPIs derivados en Power BI:**
```
Precisión Picking % = (SUM(Articulos_Solicitados) - SUM(Errores)) / SUM(Articulos_Solicitados)
Tiempo Promedio     = AVERAGE(Tiempo_Min)
```

---

### Hoja 3: `Control_ERI` — Exactitud de Registro de Inventario

Registra los conteos físicos versus el stock en sistema por producto.

| Columna | Nombre | Tipo |
|---------|--------|------|
| A | Fecha_Conteo | Fecha (YYYY-MM-DD) |
| B | Almacen | Texto |
| C | Codigo_Producto | Texto |
| D | Descripcion | Texto |
| E | Categoria_ABC | Texto (A / B / C) |
| F | Stock_Sistema | Número entero |
| G | Stock_Fisico | Número entero |
| H | Diferencia | Fórmula `=G-F` |
| I | Diferencia_Valor | Moneda (valor manual) |
| J | ERI_Exacto | Fórmula `=IF(F=G,"Sí","No")` |
| K | Motivo_Diferencia | Texto |
| L | Responsable | Texto |
| M | Ubicacion | Texto |

**KPI derivado en Power BI:**
```
ERI % = COUNTROWS(FILTER(Control_ERI, ERI_Exacto = "Sí")) / COUNTROWS(Control_ERI)
```

---

## 🎨 Formato del Archivo

- **Encabezados**: fondo azul oscuro (`#1a365d`), texto blanco, negrita.
- **Porcentajes**: formato `%` (columnas ERU_Porcentaje y Precision_Porcentaje).
- **Fechas**: formato `YYYY-MM-DD`.
- **Moneda**: formato `$#,##0.00` (columna Diferencia_Valor).
- **Bordes**: bordes delgados en todas las celdas con datos.
- **Columnas**: ancho ajustado automáticamente al contenido.

---

## 🔗 Uso en Power BI

1. Abre **Power BI Desktop**.
2. Selecciona **Obtener datos → Excel**.
3. Selecciona el archivo `LogiTrack_Pro_Plantillas_KPI.xlsx`.
4. Importa las 3 hojas: `Control_ERU`, `Control_Picking`, `Control_ERI`.
5. Crea las medidas DAX usando las fórmulas indicadas arriba.
6. Conecta las tablas mediante `Fecha` y `Almacen` para filtros cruzados.
