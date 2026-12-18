# Guía de uso del BOM — [`BOM_Serpuga.xlsx`](../BOM_Serpuga.xlsx)

Guía práctica para trabajar con el BOM global de **Serpuga**, entender sus fórmulas y añadir o modificar piezas, columnas o categorías sin romper enlaces.

---

## 1. Cómo funciona la arquitectura (de abajo arriba)

El flujo de datos va siempre en **una sola dirección**, sin datos duplicados ni referencias circulares:

```text
Resumen!$B$2:$B$3  (N_Modulos = 2, N_Robots = 1)
        │
        ▼
┌──────────────────────────────────────────────────────────┐
│  Pestañas de trabajo (ÚNICO sitio donde editas piezas)   │
│  • Impresion_3D  -> Tabla_3D                             │
│  • Fabricacion   -> Tabla_Fab  (CNC + Chapa PSM)         │
│  • STD           -> Tabla_STD  (Comerciales + Mecánicos) │
│  • Electronica   -> Tabla_ELE                            │
└───────────────┬──────────────────────────┬───────────────┘
                │                          │
                ▼                          ▼
        BOM_Global!A2                 Resumen!A5:G10
   (1 sola fórmula VSTACK /         (CONTARA y SUMA directos
    APILARV — solo lectura)          por cada tabla)
```

- **Dónde se editan las piezas:** únicamente en las 4 pestañas de trabajo (`Impresion_3D`, `Fabricacion`, `STD`, `Electronica`) y en los multiplicadores `N_Modulos` / `N_Robots` de `Resumen`.
- **Qué NO se edita a mano:** `BOM_Global` (se rellena entero de forma automática desde `A2`), los totales de `Resumen` ni la lista maestra `Resumen!$I$2:$I$4` de estados válidos.

---

## 2. Código de colores

Se mantiene la misma convención visual sencilla en todo el libro:

- **Verde (`#92D050`):** celdas de **entrada manual** (cantidades base, unidades disponibles/impresas/en stock, datos de GCODE, costes unitarios y `N_Modulos` / `N_Robots`).
- **Azul (`#00B0F0`):** celdas de **salida calculada por fórmula** (requeridos totales, pendientes, totales en `Resumen`, tiempos/filamento y coste total). **No escribir valores encima.**
- **Sin relleno:** texto descriptivo, metadatos (`Part_Number`, `Pieza`, `Estado` desplegable, `Comentarios`, rutas) y cabeceras en negrita.

---

## 3. Estructura de hojas y fórmulas mínimas

### Bloque común (`A:I`) en las 4 tablas de trabajo

Todas las pestañas de trabajo (`Impresion_3D`, `Fabricacion`, `STD`, `Electronica`) comparten exactamente las **9 primeras columnas** para que `BOM_Global` pueda apilarlas automáticamente:

| Col | Cabecera | Qué va aquí | Fórmula / Tipo |
| :---: | :--- | :--- | :--- |
| `A` | `Part_Number` | Código único (`PAR-001`, `PSM-001`, `STD-001`, `ELE-001`...) | Texto |
| `B` | `Pieza` | Nombre legible del componente | Texto |
| `C` | `Alcance` | `Modulo` (multiplica por `N_Modulos`) o `Robot` (multiplica por `N_Robots`) | Texto |
| `D` | `Cant_Base` | Unidades por módulo o por robot | **Entrada (verde)** |
| `E` | `Total_Requeridos` | Total necesario | `=SI(C2="Modulo"; D2*Resumen!$B$2; D2*Resumen!$B$3)` *(inglés: `IF`)* (**azul**) |
| `F` | `Disponibles` | Unidades impresas, fabricadas o en stock | **Entrada (verde)** |
| `G` | `Pendientes` | Unidades que faltan | `=E2-F2` (**azul**) |
| `H` | `Estado` | Desplegable manual (`Pendiente`, `En proceso`, `Disponible`) | Validación de datos (`=Resumen!$I$2:$I$4`) |
| `I` | `Comentarios` | Particularidades de la pieza, notas o avisos | Texto |

### Columnas específicas (a partir de `J`)

| Hoja | Nombre de Tabla | Columnas propias (`J` en adelante) |
| :--- | :--- | :--- |
| `Impresion_3D` | `Tabla_3D` | `Exportar_STL` (`SI`/`NO`), `Material`, `Archivo_impresion`, `Cantidad_por_GCODE`, `GCODE`, `Tiempo_GCODE_h`, `Filamento_GCODE_g`, `Filamento_gastado_g`, `Filamento_pendiente_g`, `Tiempo_gastado_h`, `Tiempo_pendiente_h` |
| `Fabricacion` | `Tabla_Fab` | `Proceso` (`CNC`/`CHAPA`), `Material`, `Plano_Archivo`, `Proveedor_Taller`, `Coste_Unit_EUR`, `Coste_Total_EUR` (`=E2*N2`) |
| `STD` | `Tabla_STD` | `Subtipo`, `Especificacion`, `Proveedor_Enlace`, `Coste_Unit_EUR`, `Coste_Total_EUR` (`=E2*M2`) |
| `Electronica` | `Tabla_ELE` | `Subtipo`, `Especificaciones`, `Proveedor_Enlace`, `Coste_Unit_EUR`, `Coste_Total_EUR` (`=E2*M2`) |

### Hojas de consolidación

- **`BOM_Global`:** contiene las cabeceras `A1:I1` y **una única fórmula dinámica en `A2`**:
  ```excel
  =APILARV(Tabla_3D[[Part_Number]:[Comentarios]];Tabla_Fab[[Part_Number]:[Comentarios]];Tabla_STD[[Part_Number]:[Comentarios]];Tabla_ELE[[Part_Number]:[Comentarios]])
  ```
  *(En Excel en inglés: `=VSTACK(...)`).*
- **`Resumen`:** lee cada tabla directamente con `CONTARA(Tabla_X[Part_Number])` y `SUMA(Tabla_X[Columna])` (en inglés: `COUNTA` / `SUM`).

---

## 4. Cómo modificar el Excel sin romper nada *(Procedimientos paso a paso)*

### 4.1. Añadir una pieza nueva al final de una tabla

1. Ve a la pestaña que corresponda (`Impresion_3D`, `Fabricacion`, `STD` o `Electronica`).
2. Haz clic **justo en la primera fila en blanco pegada debajo de la última fila de datos** (sin dejar ninguna fila vacía en medio) y escribe el nuevo `Part_Number` en la columna `A`.
3. Al pulsar `Enter` o `Tab`, Excel **expande automáticamente la Tabla**:
   - Copiará las fórmulas (`Total_Requeridos`, `Pendientes`, costes/filamento), la lista desplegable de `Estado` (`Pendiente`, `En proceso`, `Disponible`) y los colores verde/azul a la fila nueva.
   - La fila aparecerá **sola** en `BOM_Global` y sumará en `Resumen`.
4. Rellena `Pieza`, `Alcance` (`Modulo` o `Robot`), `Cant_Base`, `Disponibles`, elige el `Estado` en el desplegable y completa las columnas propias desde `J`.

**Cómo comprobar que la fila quedó dentro de la tabla:** haz clic en la fila nueva; arriba en la cinta de Excel debe aparecer la pestaña contextual **Diseño de tabla** (y en la esquina inferior derecha de la fila anterior verás que el triangulito azul de fin de tabla bajó a la nueva última fila). Si dejaste una fila vacía por medio, no se incluirá automáticamente.

> **Importante:** al añadir filas nuevas, `BOM_Global` crecerá hacia abajo. Si las nuevas filas quedan por debajo de los bordes previos de `BOM_Global`, simplemente selecciona una fila superior en `BOM_Global` y usa la brocha (**Copiar formato**) hacia abajo para mantener bordes y relleno azul en `E:G`.

### 4.2. Insertar una fila en medio o eliminar una pieza

- **Para insertar entre dos filas:** clic derecho sobre una celda de la tabla → **Insertar** → **Filas de la tabla arriba**. Nunca insertes celdas sueltas solo en algunas columnas porque desalinearías las fórmulas.
- **Para eliminar una pieza:** clic derecho sobre la fila que quieres quitar → **Eliminar** → **Filas de la tabla**.
  - **No uses la tecla `Supr`** para "borrar" una fila: eso deja una fila vacía dentro de la tabla que aparecería con ceros en `BOM_Global`.

### 4.3. Añadir, mover o editar columnas

- **Regla de oro — NO tocar el orden ni los nombres de `A:I`:** `Part_Number`, `Pieza`, `Alcance`, `Cant_Base`, `Total_Requeridos`, `Disponibles`, `Pendientes`, `Estado` y `Comentarios` deben permanecer contiguas en `A:I` en las 4 tablas para que `APILARV` (`VSTACK`) siga apilando bloques de 9 columnas idénticas.
- **A partir de la columna `J`, total libertad:** puedes añadir, renombrar, reordenar o borrar columnas propias en una pestaña (por ejemplo, añadir `Peso_g` o `Acabado` en `Fabricacion`) sin afectar a `BOM_Global` ni a las demás pestañas.
  - Si añades una columna calculada dentro de una tabla (p. ej. `Peso_Total = E2*J2`), escribe la fórmula en la fila 2 y Excel la propagará automáticamente a toda la columna.
- **Si alguna fórmula de `Resumen` apunta por nombre a una columna** (p. ej. `Coste_Total_EUR` o `Filamento_gastado_g`), al renombrar esa cabecera Excel actualiza automáticamente la referencia estructurada; solo ten cuidado de no borrarla si `Resumen` la suma.

### 4.4. Mover una pieza de una pestaña a otra (p. ej. de `Impresion_3D` a `Fabricacion`)

1. Copia los valores de la pieza (solo texto/números de entrada, no las fórmulas) a una fila nueva al final de la tabla de destino y completa sus columnas propias (`Proceso`, `Material`, etc.).
2. En la tabla de origen, **clic derecho → Eliminar → Filas de la tabla**.
3. `BOM_Global` y `Resumen` se actualizarán automáticamente al instante.

### 4.5. Añadir una categoría (pestaña) nueva en el futuro

1. Duplica una pestaña similar (p. ej. clic derecho sobre `STD` → **Mover o copiar…** → marca **Crear una copia**).
2. Renombra la pestaña (p. ej. `Utillajes`) y cambia el nombre de su tabla en **Diseño de tabla → Nombre de la tabla** (p. ej. `Tabla_HER`), dejando intactas las columnas `A:I`.
3. En `BOM_Global!A2`, añade `;Tabla_HER[[Part_Number]:[Comentarios]]` *(en Excel en inglés usa `,`)* al final de la fórmula `APILARV` (`VSTACK`).
4. En `Resumen`, inserta una fila justo **encima de `TOTAL`** (clic derecho en fila `10` → Insertar), copia las fórmulas de la fila superior y sustituye `Tabla_ELE` por `Tabla_HER`.

---

## 5. Errores típicos y solución rápida

| Síntoma | Causa más probable | Solución |
| :--- | :--- | :--- |
| **`#¡DESBORDAMIENTO!` (`#SPILL!`) en `BOM_Global!A2`** | Alguien escribió texto, un espacio o un número en alguna celda debajo de `A2:I...` bloqueando la matriz dinámica. | Selecciona las celdas debajo de `A2` donde haya contenido escrito a mano y pulsa `Supr` (nunca borres `A2`). |
| **Añado una pieza en `STD` o `Impresion_3D` y no sale en `BOM_Global`** | Se escribió dejando una fila en blanco respecto a la tabla, o la tabla no se expandió. | Comprueba en **Diseño de tabla → Cambiar tamaño de la tabla** que el rango incluye la última fila (o mueve el dato a la fila pegada a la tabla). |
| **Aparece una fila llena de `0` en `BOM_Global`** | Se borró el contenido de una fila con `Supr` en vez de eliminar la fila de la tabla. | Ve a la pestaña origen y haz **clic derecho → Eliminar → Filas de la tabla** sobre la fila vacía. |
| **`#¿NOMBRE?` (`#NAME?`) al abrir el archivo** | Versión antigua de Excel sin soporte para `APILARV` (`VSTACK`). | Abrir en Excel 365 / Excel 2021+ o Excel Online (OneDrive). |
| **`#¡REF!` en `Resumen`** | Se eliminó una columna o una tabla que `Resumen` estaba sumando. | Deshacer (`Ctrl+Z`) o revisar la fórmula en la barra de fórmulas de `Resumen`. |
