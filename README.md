# Generador de órdenes de trabajo (Google Apps Script)

Aplicación web hecha en Google Apps Script que convierte los avisos de un portal de proveedores (texto copiado o una foto de la pantalla) en la orden de trabajo de servicio con el formato oficial de la empresa, lista para imprimir o exportar a PDF.

> Todos los datos de este repositorio son ficticios. Los IDs de hojas y carpetas son marcadores que debes reemplazar.

## Qué resuelve

Un equipo técnico recibe cada día varios avisos de un portal de proveedores. Antes, alguien copiaba a mano cada dato (N° de orden, local, dirección, motivo) en una plantilla de Excel, con errores de tipeo y correlativos repetidos. Esta herramienta:

- Lee el aviso pegado como texto o desde una foto o captura (con Gemini).
- Completa nombre y dirección del local desde una base maestra (`Base_Locales`).
- Arma el motivo de forma corta y sin datos de contacto.
- Asigna un correlativo diario único (`ddMMaaaa-N`) y evita órdenes duplicadas por ticket.
- Crea una copia de la plantilla por orden en una carpeta de Drive y la registra en `Solicitudes`.
- Permite completar después la orden con horario, técnicos, horas hombre y materiales.
- Exporta la orden a PDF con un botón.

## Capturas

La página está pensada para usarse desde el teléfono: pestaña **Nueva orden** (foto o texto del aviso, vista previa y botón *Crear orden*) y pestaña **Completar orden** (horario, técnicos y materiales de una orden ya creada).

| Vista previa | Órdenes creadas | Completar orden |
|---|---|---|
| <img src="docs/img/vista-previa.png" alt="Vista previa de dos avisos, uno con local fuera de la base" width="260"> | <img src="docs/img/ordenes-creadas.png" alt="Órdenes creadas con su correlativo y botón Generar PDF" width="260"> | <img src="docs/img/completar-orden.png" alt="Formulario para completar una orden después de la visita" width="260"> |

> Vista de demostración. Apps Script solo corre dentro de Google, así que estas imágenes se generaron ejecutando `Index.html` y `Code.gs` fuera de Google, con las hojas simuladas en memoria y los avisos ficticios de `ejemplos/aviso-ejemplo.txt`.

## Arquitectura

```mermaid
flowchart LR
    U[Usuario<br/>teléfono o PC] -->|foto o texto| W[Index.html<br/>página web]
    W -->|google.script.run| C[Code.gs]
    C -->|imagen| G[API de Gemini]
    G -->|campos en JSON| C
    C -->|lee| B[(Base_Locales)]
    C -->|registra| S[(Solicitudes)]
    C -->|copia| P[Plantilla de orden]
    P --> D[Carpeta de Drive<br/>orden + PDF]
```

Flujo de una orden:

1. La página reduce la foto a 1600 px y la envía a `extraerDesdeImagen`, que pide a Gemini los campos del aviso y los devuelve como texto con etiquetas.
2. `previsualizar` lee el texto, busca el local y muestra cómo quedará cada orden, con avisos (local nuevo, ticket ya registrado, datos faltantes). No crea nada.
3. `procesarTexto` toma un bloqueo (`LockService`), crea un libro por orden desde la plantilla, lo mueve a la carpeta y agrega la fila en `Solicitudes`.
4. `completarOrden` y `generarPdf` trabajan sobre una orden ya registrada, buscada por su N° de ticket.

Las funciones que terminan en guion bajo (`nombre_`) son privadas: la página no puede llamarlas.

### Etapas

- **Etapa 1 (activa):** la orden se llena con los datos del aviso y de la visita.
- **Etapa 2 (apagada):** catálogo de repuestos con medidas, trabajo armado, cierre estándar, materiales automáticos, garantía, estado final y hoja de cierre. Se activa con `ETAPA_2_ACTIVA = true` en `Code.gs`.

## Estructura del repositorio

```
.
├── src/
│   ├── Code.gs            # lógica del servidor (Apps Script)
│   ├── Index.html         # página web (HTML, CSS y JS sin dependencias)
│   └── appsscript.json    # manifiesto del proyecto
├── ejemplos/
│   └── aviso-ejemplo.txt  # dos avisos ficticios para probar
├── docs/
│   └── estructura-hojas.md  # columnas y celdas que usa el script
├── .clasp.json.example    # configuración de clasp (copiar a .clasp.json)
├── LICENSE
└── README.md
```

## Instalación

### 1. Preparar Google Sheets y Drive

1. Crea un libro de Google Sheets con las hojas `Solicitudes`, `Base_Locales` y `Orden de trabajo de servicio` (tu plantilla). El detalle de columnas y celdas está en [docs/estructura-hojas.md](docs/estructura-hojas.md).
2. Crea una carpeta en Drive para las órdenes generadas.
3. Copia los IDs (de la URL) del libro y de la carpeta.

### 2. Copiar el código

**Opción A, desde el editor:**

1. En el libro, abre *Extensiones → Apps Script*.
2. Reemplaza el contenido de `Code.gs` por `src/Code.gs`.
3. Crea un archivo HTML llamado `Index` y pega `src/Index.html`.

**Opción B, con [clasp](https://github.com/google/clasp):**

```bash
npm install -g @google/clasp
clasp login
cp .clasp.json.example .clasp.json   # pon aquí el scriptId de tu proyecto
clasp push
```

### 3. Configurar

En `Code.gs`, reemplaza los marcadores:

```js
const SPREADSHEET_ID  = 'REEMPLAZAR_ID_LIBRO_SOLICITUDES';
const CARPETA_ID      = 'REEMPLAZAR_ID_CARPETA_ORDENES';
const BASE_LOCALES_ID = 'REEMPLAZAR_ID_LIBRO_BASE_LOCALES'; // opcional
```

Si la base de locales está en el mismo libro, puedes dejar `BASE_LOCALES_ID` como está: el script usa la hoja `Base_Locales` del libro.

### 4. Clave de Gemini (lectura de fotos)

1. Crea una clave en [Google AI Studio](https://aistudio.google.com/apikey).
2. En Apps Script, abre *Configuración del proyecto → Propiedades del script*.
3. Agrega la propiedad `GEMINI_API_KEY` con tu clave.

La clave nunca va en el código. Sin ella, la herramienta funciona igual pegando el texto del aviso.

### 5. Permisos y despliegue

1. Ejecuta una vez `autorizarPermisos` desde el editor y acepta los permisos (Sheets, Drive y solicitudes externas).
2. *Implementar → Nueva implementación → Aplicación web*. El manifiesto viene con acceso `MYSELF`; cámbialo si otras personas deben usarla.
3. (Opcional) Para usarlo con un Formulario de Google, crea un activador *Al enviar el formulario* que llame a `generarDesdeFormulario`.

## Formato del aviso

El texto se lee por etiquetas, en cualquier orden, y puede traer varios avisos seguidos:

```
N° de Orden Proveedor: 10004521
Prioridad de la orden: Emergencia
Motivo de la prioridad: Equipamiento - Puertas Automáticas
N° Local: 101
Nombre de Local: Tienda Centro Demo
Dirección: Av. Ejemplo 123, Ciudad Demo
Observaciones: Problema: La puerta no cierra | Causa aparente: Sensor desalineado | Ubicación / Sector: Acceso principal
```

Con ese aviso, el motivo de la orden queda así:

```
Puertas Automáticas — La puerta no cierra | Causa: Sensor desalineado
```

Los datos de contacto (solicitante, teléfono, correo) se descartan. Hay más ejemplos en [ejemplos/aviso-ejemplo.txt](ejemplos/aviso-ejemplo.txt).

## Decisiones técnicas

- **Lectura única por ejecución:** `Solicitudes` y `Base_Locales` se leen una vez y se guardan en memoria durante la llamada.
- **Bloqueo:** `LockService` evita dos correlativos iguales si dos personas crean órdenes al mismo tiempo.
- **Reintentos con Gemini:** ante errores 429, 500 o 503 espera y reintenta, y cambia de modelo si el principal está saturado. Si se acabó el cupo diario gratis, lo dice claramente.
- **Sin dependencias en la página:** HTML, CSS y JavaScript simples, construidos con `textContent` para no inyectar HTML desde los datos.
- **Fechas como texto:** las horas y fechas se escriben con formato de texto para que Sheets no confunda día y mes.

## Privacidad

Las fotos de los avisos se envían a la API de Gemini para leerlas. Revisa las condiciones de uso de tu cuenta antes de procesar datos reales.

## Tecnologías

Google Apps Script (V8), Google Sheets, Google Drive, API de Gemini, HTML/CSS/JavaScript.

## Licencia

[MIT](LICENSE). Puedes usar, copiar y modificar el código libremente.
