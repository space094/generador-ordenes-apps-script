# Estructura de las hojas

El script trabaja con un libro de Google Sheets que contiene tres hojas. Los nombres se configuran al inicio de `src/Code.gs`.

## Solicitudes (registro)

Una fila por orden generada. La fila 1 es de encabezados.

| Col | Campo | Col | Campo |
|-----|-------|-----|-------|
| A | Fecha de registro | N | Material 3 |
| B | N° de orden proveedor (ticket) | O | Cantidad 3 |
| C | Prioridad | P | Material 4 |
| D | Motivo de la prioridad | Q | Cantidad 4 |
| E | N° de local | R | Resumen del trabajo |
| F | Nombre del local | S | Correlativo (`ddMMaaaa-N`) |
| G | Dirección | T | Hora de entrada |
| H | Observaciones | U | Hora de salida |
| I | Sector de trabajo | V | Fecha de inicio |
| J | Material 1 | W | Fecha de término |
| K | Cantidad 1 | X | Cantidad de técnicos |
| L | Material 2 | Y | Estado |
| M | Cantidad 2 | Z | URL de la orden generada |

Las columnas A a X también sirven como respuestas de un Formulario de Google (activador `generarDesdeFormulario`).

## Base_Locales

Catálogo de locales. El script lee estas columnas (fila 1 = encabezados):

| Col | Campo |
|-----|-------|
| A | N° de local |
| B | Formato o cadena (texto que antecede al nombre) |
| F | Nombre del local |
| G | Dirección |

Las columnas C, D y E quedan libres. Si el local no está o no tiene nombre, se usan los datos del aviso y la orden queda marcada para revisar la base.

Ejemplo ficticio:

| N° local | Formato | … | Nombre | Dirección |
|----------|---------|---|--------|-----------|
| 101 | Tienda | … | Centro Demo | Av. Ejemplo 123, Ciudad Demo |

## Orden de trabajo de servicio (plantilla)

Hoja con el formato oficial de la orden. El script la copia a un libro nuevo y llena estas celdas:

| Celda | Dato |
|-------|------|
| G8 | Correlativo |
| C9 | Local (formato + nombre + `L-` número) |
| F9 | Prioridad |
| C10 | Dirección |
| F10 | N° de orden proveedor |
| F11 | Turno |
| C12 / F12 | Hora de entrada / salida |
| C13 / F13 | Fecha de inicio / término |
| C14 | Motivo |
| C15 | Trabajo realizado |
| C16 | Sector de trabajo |
| B19:G25 | Materiales (descripción en B, cantidad en G) |
| B28:G29 | Técnicos y horas hombre |

Si tu plantilla usa otras celdas, ajusta las constantes `CELDA`, `FILA_MATERIAL` y `FILA_TECNICO`.
