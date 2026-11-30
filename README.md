# Práctica Módulo 6 — Conectividad y Transformación de Datos en Power BI

**Autor:** Gastón Rivarola
**Archivo fuente:** `Ventas_export_legacy.xlsx` (hoja `VENTAS_EXPORT`, 949 filas × 20 columnas)
**Herramienta:** Power BI Desktop · Power Query (lenguaje M)

Este documento explica el proceso de preparación de un reporte de ventas exportado de un sistema legacy: qué transformaciones se aplicaron, en qué orden y, sobre todo, **por qué** se tomó cada decisión.

---

## Resumen del resultado

| Tabla | Filas | Columnas | Rol |
|---|---|---|---|
| `Dim_Cliente` | 119 | 9 | Un registro por cliente (clave: `id_cliente`) |
| `Fact_Ventas` | 900 | 12 | Un registro por venta (clave: `id_operacion`; `id_cliente` como clave foránea) |

`VENTAS_EXPORT` queda como consulta base con la carga deshabilitada, para no duplicar datos en el modelo.

---

## 1. Carga del archivo

- Conector utilizado: **Libro de Excel**.
- Hoja seleccionada: `VENTAS_EXPORT`. La vista previa es coherente: 20 columnas y 949 filas.
- Se eligió **Transformar datos** (y no Cargar directamente) para revisar y limpiar antes de que los datos lleguen al modelo.

![Navegador con la hoja seleccionada](capturas/01_navegador.png)
![Editor de Power Query, estado inicial](capturas/02_power_query_inicial.png)

Power BI generó automáticamente cuatro pasos: `Origen` → `Navegación` → `Encabezados promovidos` → `Tipo cambiado` (detección automática de tipos). Como la detección automática puede equivocarse, **se revisó cada tipo** (sección 2).

---

## 2. Corrección de tipos de datos

| Columna | Tipo final | Justificación |
|---|---|---|
| `F_ALTA_CLI` | Date | Detectado correctamente. Se verificó que el formato día/mes/año se interpretó bien, sin invertir día y mes. |
| `F_VTA` | Date (antes Date/Time) | La parte horaria era siempre `00:00:00`, por lo que no aportaba información. Con `Date` se agrupa limpiamente por día, mes y año. |
| `COD_PROD` | Text (antes Whole Number) | Es un identificador: nunca se suma ni se promedia. Como texto se evitan cálculos sin sentido y problemas ante códigos con ceros a la izquierda o letras. |
| `CANT` | Whole Number | No se venden fracciones de unidad. |
| `PU_VTA` y total de venta | Decimal Number | Montos con decimales. Se evaluó `Currency` (decimal fijo, 4 decimales), que reduce errores de redondeo al sumar muchas filas; se optó por `Decimal Number` redondeando los importes calculados a 2 decimales. |
| Descuento | Percentage | Los valores (0, 0.05, 0.10…) representan porcentajes; el tipo `Percentage` los muestra como 5 %, 10 %. |
| IDs de cliente y operación, textos | Text | Son identificadores o descripciones. |

![Pasos aplicados con los cambios de tipo](capturas/03_tipos_de_datos.png)

---

## 3. Limpieza de filas vacías, duplicados y nulos

### 3.1 Filas completamente vacías
- Se detectaron **4 filas** con `COD_OP` nulo. Antes de eliminarlas se verificó, filtrando solo para mirar, que tenían **100 % de vacío en todas las columnas**. Eran filas residuales del export, no ventas sin identificador.
- Se filtraron las filas con `COD_OP` distinto de `null` y distinto de `""` (la segunda condición cubre celdas con texto vacío, que no equivalen a `null`).
- Resultado: **949 → 945 filas**.

![Filas nulas con 100 % de vacío](capturas/04_filas_vacias.png)

### 3.2 Duplicados
- La clave que identifica una venta es `COD_OP`.
- Antes de eliminar, se comparó el resultado de dos criterios:

| Criterio | Filas resultantes |
|---|---|
| Antes de quitar duplicados | 945 |
| A: duplicados sobre **todas** las columnas | 900 |
| B: duplicados solo sobre `COD_OP` | 900 |

- Como ambos criterios dan el mismo resultado, los **45 duplicados eran copias exactas** y no se pierde información. Se conservó el criterio B.

![Pasos aplicados con Quitar duplicados](capturas/05_duplicados.png)

### 3.3 Valores nulos

| Columna | Nulos | Decisión | Justificación |
|---|---|---|---|
| `MAIL_CLI` (~10 %) y `TEL_CLI` (~17 %) | Sí | Reemplazar por `"Sin datos"` | Son datos de contacto: que falten no invalida la venta, y eliminar esas filas implicaría perder ventas reales. |
| Descuento `DTO_PCT` (~5 %) | Sí | **Deducirlo** con `1 − TOT_VTA / (CANT × PU_VTA)`, redondeado a 2 decimales | Se comprobó que el total ya reflejaba el descuento aunque el campo estuviera vacío (ej.: OP-100820: 2 × 45,91 = 91,82 y total 87,23, es decir el 95 % del precio → descuento 5 %). Reemplazar por 0 hubiera sido incorrecto en esas filas. |
| Total `TOT_VTA` (~4 %) | Sí | **Recalcularlo** con `CANT × PU_VTA × (1 − descuento)`, redondeado a 2 decimales | La fórmula coincide en el 100 % de las filas que tienen los cuatro datos, por lo que es confiable. |
| 1 fila con total **y** descuento vacíos | Sí | Estimar descuento = 0 y total = `CANT × PU_VTA` | No puede deducirse sin suponer. Es una **estimación** y se declara como limitación conocida (1 fila, unos $40 sobre un total cercano a $1,8 millones). |

**Corrección de rumbo.** Inicialmente se eliminaron las filas con total vacío (900 → 860 filas). Al revisarlas se comprobó que 39 de las 40 eran recuperables y que sumaban unos $100.000 a precio de lista (≈ 5 % de las ventas). Eliminarlas subestimaba las ventas, por lo que se revirtió el filtro y se recalcularon.

**Implementación.** Se crearon las columnas `DTO_CALC` y `TOT_CALC` con un `if … then … else` anidado y `Number.Round(…, 2)`; por ejemplo, para el total:

```
if [TOT_VTA] <> null then [TOT_VTA]
else if [DTO_CALC] <> null then Number.Round([CANT] * [PU_VTA] * (1 - [DTO_CALC]), 2)
else Number.Round([CANT] * [PU_VTA], 2)
```

Luego se quitaron las columnas originales `TOT_VTA` y `DTO_PCT`, para que cada dato exista **una sola vez** (las nuevas conservan los valores originales donde existían). Resultado: 100 % válido y 0 % vacío en ambas columnas.

![Fórmula de TOT_CALC](capturas/06_formula_total.png)
![Pasos aplicados al cierre de la sección de nulos](capturas/07_nulos_resueltos.png)

---

## 4. Normalización de texto

- **`CANAL_VTA`**: tenía 7 valores (`Sucursal`, `SUCURSAL`, `Telefonico`, `TELEFONICO`, `online`, `ONLINE`, `Online`) que en realidad son **3 canales**. Se aplicó `Texto en minúsculas`, quedando `sucursal`, `telefonico` y `online`. Sin esto, un gráfico por canal los contaría como categorías distintas.
- **`NOM_CLI`**: 109 clientes tenían espacios sobrantes al final del nombre. Se aplicó `Recortar` (`Text.Trim`) para que un mismo cliente no figure como dos distintos.
- Se revisaron las demás columnas de texto (ciudades, provincias, segmento, rubro) y no presentaron variantes.

![CANAL_VTA con 3 valores](capturas/08_canal_venta.png)
![Pasos aplicados con minúsculas y recorte](capturas/09_texto_normalizado.png)

---

## 5. Renombrar columnas

Se reemplazaron los nombres técnicos del sistema por nombres descriptivos en `snake_case`, con una sola fórmula (`Table.RenameColumns`). Ejemplos: `COD_CLI` → `id_cliente`, `F_VTA` → `fecha_venta`, `PU_VTA` → `precio_unitario`, `FLG_ACT` → `cliente_activo`, `DTO_CALC` → `descuento_pct`, `TOT_CALC` → `total_venta`.

| Original | Nuevo | Original | Nuevo |
|---|---|---|---|
| COD_OP | id_operacion | RUBRO_PROD | rubro_producto |
| COD_CLI | id_cliente | CANT | cantidad |
| NOM_CLI | nombre_cliente | PU_VTA | precio_unitario |
| MAIL_CLI | email_cliente | COD_MON | moneda |
| TEL_CLI | telefono_cliente | CANAL_VTA | canal_venta |
| CIU_CLI | ciudad_cliente | DTO_CALC | descuento_pct |
| PROV_CLI | provincia_cliente | TOT_CALC | total_venta |
| SEG_CLI | segmento_cliente | F_VTA | fecha_venta |
| FLG_ACT | cliente_activo | COD_PROD | id_producto |
| F_ALTA_CLI | fecha_alta_cliente | DESC_PROD | descripcion_producto |

![Columnas renombradas](capturas/10_renombrado.png)

---

## 6. Separación en dos tablas: clientes y transacciones

**Criterio:** para cada columna se preguntó *¿es siempre igual para el mismo cliente, o cambia con cada compra?*

- **Datos del cliente** (no cambian entre compras) → `Dim_Cliente`: `id_cliente`, `nombre_cliente`, `email_cliente`, `telefono_cliente`, `ciudad_cliente`, `provincia_cliente`, `segmento_cliente`, `cliente_activo`, `fecha_alta_cliente`.
- **Datos de la transacción** (cambian con cada venta) → `Fact_Ventas`: `id_operacion`, `id_cliente`, `fecha_venta`, `id_producto`, `descripcion_producto`, `rubro_producto`, `cantidad`, `precio_unitario`, `moneda`, `canal_venta`, `descuento_pct`, `total_venta`.

**Por qué esta separación.** Con todo en una sola tabla, los datos de un cliente se repetían en cada una de sus ventas: si un cliente cambiaba de teléfono habría que corregirlo en muchas filas. Separándolos, cada dato del cliente vive en un único lugar.

**Cómo se hizo.**
- Ambas tablas se crearon con **Referencia** sobre `VENTAS_EXPORT` (no Duplicar), para que cualquier corrección en el origen se propague a las dos. La consulta base quedó con la carga deshabilitada.
- `Dim_Cliente`: `Elegir columnas` (9) + `Quitar duplicados` por `id_cliente` → **119 clientes únicos**. Se verificó que cada cliente conserva los mismos atributos en todas sus filas, por lo que no se pierde información.
- `Fact_Ventas`: `Elegir columnas` (12) → **900 filas**. No se quitaron duplicados porque esa limpieza ya se hizo en `VENTAS_EXPORT`, de la que ambas tablas derivan.
- `id_cliente` se conserva en las dos tablas: es la clave primaria en `Dim_Cliente` y la **clave foránea** en `Fact_Ventas`, que permitirá relacionarlas en el modelo de datos.

![Dim_Cliente: pasos aplicados (119 filas, 9 columnas)](capturas/11_dim_cliente.png)
![Fact_Ventas: pasos aplicados (900 filas, 12 columnas)](capturas/12_fact_ventas.png)

---

## 7. Carga final sin errores

Con **Cerrar y aplicar** las dos tablas se cargaron al modelo sin errores y aparecen en el panel de datos. `VENTAS_EXPORT` no se carga.

![Vista de datos con Dim_Cliente y Fact_Ventas](capturas/13_carga_final.png)

---

## Limitaciones conocidas

- Una fila con total y descuento vacíos se estimó asumiendo descuento 0 % (dato no verificable).
- Los datos de producto (`id_producto`, `descripcion_producto`, `rubro_producto`) quedaron dentro de `Fact_Ventas`, porque la consigna pide dos tablas. En un modelo más completo podrían formar una tercera tabla `Dim_Producto`.

## Criterios de aceptación

| Criterio | Cumplimiento |
|---|---|
| Datos cargados sin errores | Sección 7 |
| Columnas con nombres descriptivos y tipos correctos | Secciones 2 y 5 |
| Sin filas vacías ni duplicados en las tablas finales | Secciones 3.1 y 3.2 |
| Decisiones justificadas técnicamente | Todo el documento |
