# DocFlow Automator: descarga masiva de documentos y reportes automáticos

![Antes y después del proceso](portada.png)

> **In short (EN):** Python pipeline for **bulk document download and automated reporting**. It reads notification
> e-mails from Outlook, opens every link with Selenium, downloads and classifies the PDFs, extracts the key fields,
> cross-checks them by case ID against master data, applies a business-editable rules table to categorize each
> document, and delivers the daily report, the zipped evidence and the e-mail draft. It replaced a **20-step manual
> process** built on an Excel macro, screen-coordinate RPA, two loose scripts and VLOOKUPs. No real data or credentials included.

---

## Impacto

| Indicador | Resultado |
|---|---|
| Pasos manuales del proceso | **20 → 1** menú de 7 pasos |
| Herramientas reemplazadas | **4 → 1** (macro de Excel, RPA por coordenadas de pantalla, 2 scripts sueltos) |
| Copiar, pegar y BUSCARV | **0** |
| Cruce de datos | **100 % por ID de caso**, nunca por posición de fila |
| Descargas fallidas | Se reintentan **solo las pendientes**; lo descargado no se repite |
| Equipo ocupado durante la descarga | **No**: Selenium trabaja en su propia ventana |
| Entrega | **Diaria, antes de las 11:00 a. m.** |
| Pruebas automáticas | **13** |

## Sirve para cualquier empresa

- **Legal y cumplimiento:** notificaciones que llegan por correo con un enlace al documento.
- **Seguros, bancos y cobranza:** descarga de soportes, pólizas, extractos o fallos desde portales web.
- **Compras y cuentas por pagar:** facturas o certificados que se bajan de portales de proveedores.
- **Cualquier equipo** que hoy une macros, RPA de clics y BUSCARV para armar un reporte diario.

---

## El problema

Cada día llegan decenas de correos con un enlace a un documento en un portal web. Con lo que dice cada documento se arma
un reporte que dos sedes deben recibir antes de las 11:00 a. m.

El proceso original tenía **20 pasos manuales** repartidos en varias herramientas:

- una **macro de Excel** para sacar los enlaces de los correos,
- un flujo de **RPA** que abría cada enlace y hacía clic **por coordenadas de pantalla** (el equipo quedaba bloqueado),
- **dos scripts** sueltos para leer los PDF,
- y mucho **copiar, pegar y BUSCARV** para unir resultados, poner fechas y sedes, y unificar categorías.

Cada paso manual era una oportunidad de error: filas que se corrían al cruzar por posición, palabras pegadas al leer el
PDF y categorías escritas de formas distintas.

## La solución

Un solo menú (`menu.bat`) con pasos que se ejecutan en orden. Cada paso deja su resultado en un archivo, así que se puede
revisar o repetir cualquier paso sin empezar de cero.

```mermaid
flowchart LR
    A[Outlook<br/>correos con enlace] -->|paso 2| B[Control de descargas<br/>sin repetidos]
    B -->|paso 3 · Selenium| C[Portal web<br/>descarga y clasifica PDF]
    C -->|paso 4 · pdfplumber| D[Extracción de campos<br/>+ cruce por ID de caso]
    D --> E[Reporte del día<br/>filas dudosas marcadas]
    E -->|paso 5| F[Zip de soportes<br/>+ carpeta en la nube<br/>+ borrador del correo]
    F -->|paso 7| G[Archivo histórico<br/>+ índice buscable]
    G -->|paso 6| H[Consulta por lista<br/>de clientes]
```

| Paso | Qué hace | Reemplaza a |
|---|---|---|
| 1. Verificar | Revisa configuración, carpetas y archivos de referencia | Revisión manual |
| 2. Leer Outlook | Saca ID de caso, fecha y enlace de cada correo; descarta repetidos contra el histórico | Macro de Excel |
| 3. Descargar | Abre cada enlace, guarda el PDF y lo clasifica por tipo (aviso, decisión, devolución, requerimiento) | RPA + descargas a mano |
| 4. Reporte | Lee los PDF, asigna la categoría con una tabla de reglas, agrega la sede y marca lo que requiere revisión | 2 scripts + BUSCARV + formato manual |
| 5. Entregar | Calcula el día hábil anterior (salta festivos), comprime soportes, crea la carpeta compartida y deja el correo listo | Armado manual del correo |
| 6. Consulta por lista | Para una lista de clientes, busca sus documentos en el archivo y descarga solo los que falten | Búsqueda caso por caso |
| 7. Consolidar | Pasa al archivo histórico los PDF entregados y arma un índice buscable | Carpetas sueltas por día |

## Decisiones técnicas que vale la pena mirar

- **Modo prueba primero.** El paso 2 arranca sin mover correos, para comparar contra el proceso viejo antes de reemplazarlo.
- **Lectura de PDF con `x_tolerance=1.5`.** Evita palabras pegadas (`Enlainterposición` → `En la interposición`).
- **Se usa la última sección `DECIDE:` del documento.** La primera suele ser una cita de los antecedentes y engaña al extractor.
- **Reglas en una tabla, no en el código.** `referencias/reglas_categorias.xlsx` define cómo se categoriza cada documento;
  un usuario de negocio la ajusta sin programar.
- **Extractores puros:** reciben texto y devuelven diccionarios. Se prueban con `pytest` sin PDF reales (`tests/`).
- **Si el PDF no trae el contrato**, se busca por ID de caso en las bases de cada sede; si tampoco está, por nombre, y la
  fila queda marcada para revisar.
- **Descargas en paralelo con límite** (`MAX_PESTANAS_SIMULTANEAS`) para no tumbar el portal.
- **Configuración separada.** Rutas, cuentas y destinatarios viven en `config.py`, que está en `.gitignore`.
- **Entorno de Python fuera de la nube.** `instalar.bat` crea el entorno en `%USERPROFILE%`, para que OneDrive no
  sincronice miles de archivos.

## Estructura

```
├── menu.py / menu.bat               menú principal
├── paso1_verificar.py
├── paso2_leer_outlook.py            Outlook (pywin32)
├── paso3_descargar.py               portal (Selenium)
├── paso3_explorar_portal.py         utilidad para inspeccionar una página del portal
├── paso4_reporte.py                 extracción + cruce + reporte (pandas, openpyxl)
├── paso5_entregar.py                zip, carpeta compartida y borrador del correo
├── paso6_decisiones_id_cliente.py   consulta de documentos por lista de clientes
├── paso7_consolidar.py              archivo histórico + índice
├── modulos/                         outlook, navegador, portal, extractores, maestro, bases de casos, entrega...
├── referencias/reglas_categorias.xlsx
├── tests/                           pruebas unitarias (pytest)
├── config_ejemplo.py                plantilla de configuración
└── instalar.bat                     crea el entorno e instala dependencias
```

## Cómo usarlo

Requiere Windows con Outlook de escritorio y Edge o Chrome.

1. Copia `config_ejemplo.py` como `config.py` y completa rutas, cuenta de correo, portal y destinatarios.
2. Ejecuta `instalar.bat`.
3. Abre `menu.bat` y corre la opción 1 (verificar). Después, cada día: 2 → 3 → 5 (reporte) → revisar → 6 (entregar).
   Cuando haga falta: 7 (consulta por lista) y 8 (consolidar lo entregado).

Pruebas: `python -m pytest tests`

## Lo que sigue

Llevar las categorías a un tablero de BI para ver tendencias por tipo de documento y por sede.

## Sobre los datos

El repositorio no incluye correos, PDF, bases de clientes, rutas ni credenciales. Los textos de las pruebas son
inventados.

---

**Andrés Felipe Galvis** · Ingeniero industrial · Analista de datos y automatización de procesos
[GitHub](https://github.com/afgalvis29)