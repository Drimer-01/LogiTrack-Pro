# LogiTrack-Pro

Sistema de seguimiento logístico con KPIs operativos para alimentar dashboards en Power BI.

- **ERI** (Exactitud de Registro de Inventario) → proviene directamente de SAP (archivo `ERI.txt`).
- **ERU** (Exactitud de Registro por Ubicación) y **Picking** (Cumplimiento de Picking) → se capturan en el Excel `LogiTrack_Pro_ERU_Picking.xlsx`.

---

## 📁 Estructura del Repositorio

```
LogiTrack-Pro/
├── README.md
├── ERI.txt                            ← Export SAP con estructura de inventario (fuente ERI)
├── generate_excel.py                  ← Script Python que genera el archivo Excel
└── LogiTrack_Pro_ERU_Picking.xlsx     ← Plantillas ERU y Picking para Power BI
```

---

## 🗂 Fuentes de Datos

### ERI — viene directamente de SAP

El archivo `ERI.txt` es un export de SAP con la siguiente estructura (21 columnas):

| Campo SAP | Descripción |
|-----------|-------------|
| Fecha | Fecha del conteo (DD-MMM) |
| Centro | Código de centro (ej: 1002) |
| Almacén | Código de almacén (ej: L041, L046, L099) |
| Material | Código de material SAP |
| Texto breve de material | Descripción del material |
| UM | Unidad de medida |
| Stock SAP | Stock según sistema |
| Inventario | Stock contado físicamente |
| Valor SAP | Valor monetario en sistema |
| Valor UN | Valor unitario |
| Responsable | Responsable del conteo |
| Deno Alm | Denominación del almacén |
| Dif UN | Diferencia en unidades (Inventario − Stock SAP) |
| Valor Dif | Valor de la diferencia |
| ABS UN | Diferencia absoluta en unidades |
| ABS Valor Dif | Diferencia absoluta en valor |
| Dif Positivo | Sobrantes en unidades |
| Dif valor Posi | Valor de sobrantes |
| Dif negativo | Faltantes en unidades |
| Dif valor nega | Valor de faltantes |
| Valor Inve | Valor del inventario físico |

> **No se necesita captura manual para ERI** — la hoja `Control_ERI` del archivo anterior ya no aplica.

---

## 📊 LogiTrack_Pro_ERU_Picking.xlsx

Archivo Excel con **2 hojas** generado por `generate_excel.py` (requiere `openpyxl`):

```bash
pip install openpyxl
python generate_excel.py
```

### Hoja 1: `ERU` — Exactitud de Registro por Ubicación

Registra los conteos cíclicos por ubicación física del almacén con **estructura estilo SAP**.

| Col | Nombre | Tipo |
|-----|--------|------|
| A | Fecha | Fecha (DD-MMM) |
| B | Centro | Número (ej: 1002) |
| C | Almacén | Texto (ej: L041) |
| D | Zona | Texto (ej: A, B, C) |
| E | Pasillo | Texto (ej: A1, B2) |
| F | Nivel | Texto (ej: 1-4) |
| G | Deno Alm | Texto |
| H | Ubicaciones Totales | Número entero |
| I | Ubicaciones Exactas | Número entero |
| J | Responsable | Texto |
| K | Dif UN | Fórmula `=H-I` |
| L | ERU % | Fórmula `=I/H` (formato %) |
| M | ABS UN | Fórmula `=ABS(K)` |
| N | Dif Positivo | Fórmula `=IF(K>0,K,0)` |
| O | Dif negativo | Fórmula `=IF(K<0,K,0)` |
| P | Motivo Discrepancia | Texto |
| Q | Tipo Conteo | Texto (Cíclico / General / Aleatorio) |
| R | Estado | Texto (Óptimo / Monitorear / Requiere acción) |
| S | Último Conteo | Fecha (DD-MMM) |
| T | Observaciones | Texto |

Los datos de ejemplo cubren **4 semanas** (09-Nov al 30-Nov) para alimentar el gráfico de tendencia *ERU – Últimas 4 Semanas*.

---

### Hoja 2: `Picking` — Cumplimiento de Picking

Registra cada orden de picking con tiempos, errores y operador con **estructura estilo SAP**.

| Col | Nombre | Tipo |
|-----|--------|------|
| A | Fecha | Fecha (DD-MMM) |
| B | Centro | Número (ej: 1002) |
| C | Almacén | Texto (ej: L041) |
| D | Deno Alm | Texto |
| E | ID Orden | Texto (ej: PICK-4567) |
| F | Material | Texto (código SAP) |
| G | Texto breve de material | Texto |
| H | UM | Texto (ej: UN) |
| I | Operador | Texto |
| J | Zona | Texto (ej: A-12) |
| K | Hora Inicio | Hora (HH:MM) |
| L | Hora Fin | Hora (HH:MM) |
| M | Artículos Solicitados | Número entero |
| N | Artículos Pickeados | Número entero |
| O | Errores | Número entero |
| P | Tipo Error | Texto |
| Q | Dif UN | Fórmula `=N-M` |
| R | ABS UN | Fórmula `=ABS(Q)` |
| S | Precisión % | Fórmula `=(M-O)/M` (formato %) |
| T | Tiempo Min | Fórmula `=(L-K)*1440` |
| U | Método | Texto (Automático / Manual) |
| V | Turno | Texto (Mañana / Tarde / Noche) |

Los datos de ejemplo cubren **todos los turnos del día** (06:15 a 20:45) para alimentar el gráfico *Picking por Hora*.

---

## 🎨 Formato del Archivo

- **Encabezados**: fondo azul oscuro (`#1A365D`), texto blanco, negrita.
- **Porcentajes**: formato `0.00%` (columnas ERU % y Precisión %).
- **Fechas**: formato `DD-MMM`.
- **Horas**: formato `HH:MM`.
- **Bordes**: bordes delgados en todas las celdas con datos.
- **Columnas**: ancho ajustado automáticamente al contenido.

---

## 📐 Medidas DAX recomendadas para Power BI

### Tabla ERI (desde SAP / ERI.txt)

```dax
// ERI % General — exacto cuando Dif UN = 0
ERI % =
DIVIDE(
    COUNTROWS(FILTER(ERI, ERI[Dif UN] = 0)),
    COUNTROWS(ERI),
    0
)

// Total de discrepancias
Total Discrepancias ERI = COUNTROWS(FILTER(ERI, ERI[Dif UN] <> 0))

// Valor absoluto de diferencias
Valor Diferencias ERI = SUM(ERI[ABS Valor Dif])
```

### Tabla ERU (desde LogiTrack_Pro_ERU_Picking.xlsx → hoja ERU)

```dax
// ERU % promedio ponderado
ERU % =
DIVIDE(
    SUM(ERU[Ubicaciones Exactas]),
    SUM(ERU[Ubicaciones Totales]),
    0
)

// ERU % por semana (para gráfico de tendencia)
ERU % Semana =
CALCULATE(
    [ERU %],
    ALLEXCEPT(ERU, ERU[Fecha])
)
```

### Tabla Picking (desde LogiTrack_Pro_ERU_Picking.xlsx → hoja Picking)

```dax
// Precisión de Picking %
Precisión Picking % =
DIVIDE(
    SUM(Picking[Artículos Solicitados]) - SUM(Picking[Errores]),
    SUM(Picking[Artículos Solicitados]),
    0
)

// Tiempo promedio de picking
Tiempo Promedio Min = AVERAGE(Picking[Tiempo Min])

// Órdenes por hora (para gráfico Picking por Hora)
Órdenes por Hora =
COUNTROWS(
    SUMMARIZE(Picking, Picking[Hora Inicio])
)
```

---

## 🃏 Cómo se alimentan las tarjetas del dashboard

| Tarjeta / Gráfico | Fuente | Medida DAX |
|-------------------|--------|------------|
| **ERU %** | Hoja `ERU` | `ERU %` |
| **Cumplimiento Picking %** | Hoja `Picking` | `Precisión Picking %` |
| **ERI %** | Archivo `ERI.txt` (SAP) | `ERI %` |
| **ERU – Últimas 4 Semanas** | Hoja `ERU` (4 semanas de datos) | `ERU % Semana` agrupado por `Fecha` |
| **Picking por Hora** | Hoja `Picking` (datos por hora del día) | `Órdenes por Hora` agrupado por `Hora Inicio` |

---

## 🔗 Cómo importar en Power BI

1. Abre **Power BI Desktop**.
2. **Obtener datos → Excel** → selecciona `LogiTrack_Pro_ERU_Picking.xlsx`.
3. Importa las hojas: `ERU` y `Picking`.
4. **Obtener datos → Texto/CSV** → selecciona `ERI.txt` para la tabla ERI.
5. Crea las medidas DAX indicadas arriba.
6. Conecta las tablas mediante `Fecha`, `Centro` y `Almacén` para filtros cruzados.
