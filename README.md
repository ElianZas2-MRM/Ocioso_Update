# Osocio — Form Automation

App de escritorio (Windows, Python + Tkinter + Selenium) para automatizar el llenado y envío de formularios de leads en varios países, generar los Excels de datos de prueba, validar reglas de campos, programar ejecuciones recurrentes, y chequear que los concesionarios (dealers) de un formulario coincidan con un Excel de referencia.

> El historial de cambios detallado de versiones anteriores quedó guardado en `docs/README_HISTORIAL_ANTERIOR.md` (no se perdió, solo se sacó de este archivo para dejar una guía limpia).

## Arquitectura

Mapa de alto nivel — quién dispara qué y a dónde van los resultados:

![Arquitectura de la app](docs/screenshots/00_arquitectura.png)

- **Punto de entrada** (`run.py`): el único arranque. Según cómo lo llames, abre la **interfaz gráfica**, arranca el **programador autónomo**, o corre un país puntual por consola (`--run-country`) sin abrir ninguna ventana.
- **Interfaz gráfica** (`osocio/interface/`): la ventana con las pestañas de este README. Una pestaña por archivo; `main_interface.py` tiene la ventana principal y el scheduler.
- **Programador autónomo** (`osocio/autonomous_runner.py`): corre en background según el calendario semanal, sin que nadie abra la app.
- **Motor de formularios** (`osocio/core/`): el corazón de la automatización. `BaseFormFiller` abre el navegador, detecta el formulario paso a paso, lo completa y lo envía. Está partido por responsabilidad en `osocio/core/form_filler/` (navegación, casillas, desplegables, IDs dinámicos, reglas por mercado, formularios AEM).
- **BrowserStack** (`osocio/providers/browserstack/`): cuando el envío incluye iPhone, Android o Mac, corre sobre dispositivos reales en la nube en vez de un navegador local, con el mismo motor y las mismas reglas que los navegadores.
- **Validación & QA** (`osocio/validation/`, `osocio/core/dealer_comparator_runner.py`): la pestaña de Validación de Campos y el Comparador de Dealers. Abren el navegador para chequear reglas o dealers **sin llegar a enviar un lead real**.
- **Configuración** (`data/` + `json/`): los datos de prueba y el mapeo de campos por país que el motor necesita para saber qué escribir y dónde.
- **Resultados** (`resultados/`): el Excel de resultados, las capturas de cada lead y el mail final.

> Para el detalle técnico —el recorrido de una corrida, cómo se resuelven las rutas, cómo se prueba el motor sin navegador— ver [`docs/arquitectura.md`](docs/arquitectura.md).

## Instalación

1. Python 3.10+ (o el que ya tengas en `venv/`).
2. Activar el entorno virtual:
   ```powershell
   .\venv\Scripts\activate
   ```
3. Instalar dependencias:
   ```powershell
   pip install -r requirements.txt
   ```
4. Nada más: los drivers de navegador (`chromedriver.exe`, `geckodriver.exe`, `msedgedriver.exe`) los descarga la app sola la primera vez que la abrís, y los mantiene al día en cada arranque. Ver [Drivers de navegador](#drivers-de-navegador-se-actualizan-solos).

## Cómo correr la app

```powershell
python run.py
```

O usá el ejecutable ya compilado: `dist/OsocioFormAutomation.exe` (o la carpeta portable, ver [Build portable](#build-portable)).

Al abrir, vas a ver la barra superior con el logo, el campo de **Email destinatario** y el checkbox **Enviar mail** (configuración compartida por todas las pestañas), debajo las 5 pestañas de la app, y al fondo de la ventana una **consola de log** (ver más abajo). La app recuerda casi toda tu configuración entre una sesión y otra — no hace falta reconfigurar todo cada vez que la abrís (ver "La app recuerda tu configuración" en la pestaña Envío de Leads).

> **Cómo leer las capturas:** en las imágenes de cada pestaña vas a ver **recuadros rojos numerados** (①, ②, ③…). Cada número se corresponde con el punto del mismo número en el "Paso a paso" que está debajo de la imagen, así ubicás en pantalla exactamente el control del que se habla.

---

## Elementos comunes a toda la ventana

- **Email destinatario / Enviar mail**: si tildás "Enviar mail", al terminar una corrida (Envío de Leads o Programación de Tests) se manda un mail de resumen a esa dirección. Se habilitan además "Adjuntar resultados", "Adjuntar screenshots" y el modo de envío (**1 por país** o **Consolidado**, un solo mail con todo).
- **Minimizar a la bandeja al cerrar** (checkbox dentro de "⚙ Configurar" en Envío de Leads): si está tildado, al apretar la ❌ de la ventana la app no se cierra: se oculta y aparece un ícono en la bandeja del sistema (al lado del reloj de Windows). Doble click en ese ícono reabre la ventana; click derecho muestra "Restaurar" y "Salir". Si **no** está tildado, la ❌ cierra la app directamente (matando cualquier navegador que haya quedado abierto). En cualquiera de los dos casos, **si hay un envío o comparación corriendo**, la ❌ nunca cierra ni manda a la bandeja: solo minimiza la ventana a la barra de tareas, para no cortar un proceso a mitad de camino.

---

## Pestaña: Envío de Leads

Es la pestaña principal: rellena y envía los formularios reales usando los Excels de datos generados.

Para los formularios **RAQ estándar** de todos los mercados, si un envío no queda confirmado, la app recarga la landing y vuelve a completar el formulario: hasta **2 intentos totales** fuera de Brasil y **3 intentos totales** en Brasil. No aplica a formularios eléctricos, de camiones ni otros formularios que no sean el RAQ estándar. Si aparece el mensaje conocido de Brasil *“Não conseguimos concluir seu envio neste momento”*, el resultado final conserva el texto exacto del popup si se agotan los intentos. Aplica tanto al envío manual como al programado.

![Envío de Leads](docs/screenshots/01_envio_de_leads.png)

**Paso a paso:**

1. **Email destinatario** (arriba a la derecha): si querés recibir un resumen por mail, escribí el destinatario y tildá **Enviar mail**. Se habilitan "Adjuntar resultados", "Adjuntar screenshots" y el modo de envío.
2. **⚙ Configurar** (botón destacado a la derecha de las pestañas): abre la configuración avanzada unificada para toda la aplicación. Permite configurar:
   - "Un Excel por dispositivo" o "Un Excel compartido para todos los dispositivos" (con aviso naranja si es compartido).
   - **Ver navegador mientras corre**: determina si el navegador se abre visible u oculto (headless) en segundo plano de manera global (aplica tanto a envíos de leads, programación, como al Comparador de Dealers).
   - **Pausar para login manual antes de llenar el primer formulario**: al activarse, la app abre el navegador en la landing y **frena ahí** con un cartel emergente para que inicies sesión a mano (SSO, MFA, credenciales). Recién cuando apretás 'Aceptar' cierra cookies, saca la captura de la landing, detecta el formulario y arranca el llenado normal; con 'Cancelar' se corta la ejecución. Aplica a envíos manuales, programados y al Comparador de Dealers.
   - **Minimizar a la bandeja al cerrar**: controla la acción de cierre (ocultar en la bandeja del sistema o salir).

   ![Configuración avanzada](docs/screenshots/16_configuracion_global.png)

3. **MERCADOS** y **EXCELS POR DISPOSITIVO**: cada uno se pone en **Secuencial** (uno detrás del otro) o **Paralelo** (todos a la vez), y son independientes entre sí.
   - **MERCADOS** decide cómo se recorren los países: uno por vez (AR → BO → …) o todos juntos.
   - **EXCELS POR DISPOSITIVO** decide, dentro de cada país, cómo se corren los Excels de los dispositivos que tildaste: Chrome → Firefox → Edge uno detrás del otro, o los tres a la vez. Vale igual para los dispositivos de BrowserStack (iPhone → Android → Mac uno detrás del otro, o los tres a la vez).
4. **DISPOSITIVOS / NAVEGADORES**: selección múltiple — Chrome, Firefox, Edge, iPhone BS, Android BS, Mac BS (los tres últimos son dispositivos reales de BrowserStack: iPhone 14 Pro Max con Safari, Samsung Galaxy S26 Ultra con Chrome y Mac con Safari).
   - **⚡ Enviar en paralelo por URL (una sesión por URL)**: en vez de correr todo el Excel de un dispositivo como una sola sesión de a un lead por vez, abre **una ventana de navegador por cada fila** del Excel, todas al mismo tiempo — mucho más rápido para volúmenes grandes. Solo aplica a los navegadores locales (Chrome/Firefox/Edge); BrowserStack siempre corre cada Excel como una sola sesión, ignora este modo. El campo **"máx. simultáneas"** (por defecto 6, límite real de 1 a 20) controla cuántas ventanas se abren a la vez para no saturar la PC. Este modo **se desactiva solo** cuando el envío lo dispara la Programación de Tests (ahí siempre corre secuencial, aunque hayas dejado la casilla tildada).
   - **🧩 Formularios T3 2.0 (usa los Excels …_T3)**: tildalo si los formularios de este envío son la versión nueva Adobe AEM — la app busca directamente los Excels con sufijo `_T3.xlsx` en vez de los normales. 
   - **➕ Correr también los formularios T3 2.0 (AEM) del mercado**: corre el mercado normal **y además** su T3, en la misma tanda.
   - **🚗 Correr también Cadillac (CDC) del mercado**: lo mismo para Cadillac. Ver *[Variantes de un mercado](#variantes-de-un-mercado-t3-y-cadillac)* acá abajo.
   - Al elegir **iPhone BS**, **Android BS** o **Mac BS** aparece a la derecha el panel **CREDENCIALES BROWSERSTACK** con los campos **User** y **Key** (la key se ve enmascarada). Se auto-completa con tus credenciales (variables de entorno o `browserstack_credentials.txt`); si las cambiás y apretás **💾 Guardar**, se sobreescribe ese archivo. Cada persona usa **su propio** usuario y key: ver *[Seguridad — credenciales](#seguridad--credenciales)*.
   - Los dispositivos de BrowserStack de un mismo mercado van a **un mismo build** del dashboard (por ejemplo *Osocio BS - Envio Manual - Colombia - 2026-10-09 12:04*, con una sesión por dispositivo). Corren uno tras otro o a la vez según **EXCELS POR DISPOSITIVO**, igual que los navegadores locales. En Paralelo, como máximo **3 sesiones a la vez** (las sesiones del plan las comparte todo el equipo); el resto espera su turno. Se cambia en `json/config_global.json` → `"browserstack": {"max_paralelo": N}` (de 1 a 10).
   - **Marcas por lead en el video de BrowserStack:** cada sesión deja una marca en la línea de tiempo del video al empezar y al terminar cada lead (*Lead 3/10 · fila 4 · empieza · vans/n400-cargo* y *Lead 3/10 · fila 4 · enviado OK* o *FALLÓ: sin TYP*, esta última en rojo). En un video largo se va directo al lead que interesa. El estado de la sesión en el dashboard dice además el motivo, sin abrirla: *3 de 10 leads fallaron: sin TYP (filas 4, 7); dropdown no encontrado (fila 9)* (sin tildes, porque BrowserStack las borra). El nombre de la sesión ya dice dispositivo, mercado y Excel (con `_T3` / `_CDC` si es una variante), y los builds van separados por día y por manual / automatizado: para filtrar en el dashboard alcanza con buscar por ese nombre.
   - **Sitios detrás de la VPN (ej. stage) en BrowserStack:** las sesiones de Automate salen desde la nube de BrowserStack y no ven lo que solo está en la red de la empresa. Para que pasen por tu PC (y tu VPN), abrí el túnel oficial y dejalo corriendo mientras dure la corrida: `.\BrowserStackLocal.exe --key <tu access key> --force-local --local-identifier osocio-<tu nombre>` (en PowerShell hace falta el `.\` de adelante) (se descarga de la página de BrowserStack Local). `--force-local` es necesario: sin él el túnel solo lleva hosts locales/privados y un dominio público restringido a la VPN (stage.secure-developments.com) se abre igual desde la nube y da 403. El identificador evita usar el túnel de otro equipo (la cuenta es compartida): si no lo configurás, la app usa `osocio-<tu usuario de Windows>` y la ventana de pasos te muestra el comando ya armado con ese nombre. Después tildá **🔒 BrowserStack por túnel (VPN)** en Envío de Leads (queda guardado en `json/config_global.json` → `"browserstack": {"local": true}`; el identificador va en `"local_identifier": "osocio-<tu nombre>"`). Destildalo para volver a correr normal sin túnel. La app no abre el túnel sola. Si está prendido en la config y el túnel está cerrado, la sesión falla con un aviso que dice cómo abrirlo. El túnel de Live (la app o la extensión) no lo comparte Automate. Con el túnel, la sesión acepta el certificado con el que la red de la empresa firma HTTPS: funciona en **Android e iPhone**; **Mac** no (Safari no lo acepta y muestra "This Connection Is Not Private"). Con el toggle tildado, al apretar Ejecutar la app muestra los pasos para abrir el túnel (sin la access key) y recién corre cuando aceptás.

   ![Credenciales](docs/screenshots/06_credenciales_lt.png)

   *(La captura es de cuando el panel era de LambdaTest; el de BrowserStack es igual.)*

5. **PAÍSES A EJECUTAR**: hacé click en las tarjetas de los mercados que querés correr (AR/BO/BR/CL/CO/EC/PY/PE/UY) — se pueden elegir varios a la vez, cada tarjeta clickeada queda resaltada y el contador de arriba a la derecha suma. Los links **Todos** / **Ninguno** seleccionan o deseleccionan todos de un click. Recién ahí se habilita (se pone verde) el botón **EJECUTAR ENVÍO**; con 0 países elegidos queda gris y sin click.

6. **DATOS POR PAÍS**: una tabla de previsualización y edición rápida del Excel que se va a usar. Elegís el país con las solapas (Argentina, Bolivia, …) y, si ese país tiene más de un Excel (por distintos dispositivos), el combo **"Excel a revisar"** de la derecha te deja elegir cuál mirar. Botones sobre la tabla:
   - **+ Agregar**: agrega una fila vacía al final.
   - **🗑 Eliminar**: borra la(s) fila(s) seleccionada(s).
   - **📋 Clonar**: duplica la(s) fila(s) seleccionada(s).
   - **🔄 Actualizar**: descarta cambios sin guardar y vuelve a leer el Excel del disco.
   - **💾 Guardar**: escribe los cambios de la tabla de vuelta al archivo Excel.
   - **📂 Abrir Excel**: abre el archivo con Excel/la app asociada, por si preferís editarlo ahí directamente.
   - Podés editar cualquier celda con **doble click** encima (aparece un cuadro de texto editable in-line).

   Así se ve la parte de abajo de la pestaña, con la selección de países arriba y la tabla de datos debajo:

   ![Países a ejecutar y Datos por país](docs/screenshots/09_datos_por_pais.png)

7. **EJECUTAR ENVÍO**: se habilita apenas elegís al menos un país. Antes de arrancar, la app **valida que exista un Excel con al menos un lead** para cada combinación país + dispositivo elegida; si alguno falta o está vacío, no ejecuta nada y te lo dice con el detalle (ej. *"Colombia · Chrome: … (vacío / sin leads)"*). Si está todo bien, abre el **modal de ejecución** (ver abajo).
8. **Ver Resultados**: abre la carpeta `resultados/` con el Excel de resultados y las capturas de pantalla de esa corrida. Para BrowserStack, la app **no muestra el video dentro de la ventana**: el link al video de la sesión queda en la columna **"Video"** del Excel de resultados — abrilo desde ahí y hacé click en el link.

> **Capturas: solo en los navegadores locales.** Chrome, Firefox y Edge guardan las capturas de cada lead (landing, formulario completado, Thank You) en `resultados/`. **BrowserStack no saca capturas**: la evidencia es el **video completo de la sesión**, que se ve desde la columna **"Video"** del Excel de resultados (en *Formulario Inserto / Completado / TY Page* dice "✓ ver Video"). Cada captura contra un dispositivo real es lenta y no muestra nada que el video no muestre, así que la casilla "Adjuntar screenshots" no aplica a BrowserStack.

> **iPhone:** Safari en iPhone no deja que la automatización entre al iframe del formulario (es de otro dominio que la landing). La app igual lo llena **dentro de la landing**, tocando y tipeando cada campo como una persona, y detecta cada campo por su etiqueta visible ("Nombre", "Cédula", "Ciudad"…). Los datos, el `-`, los IDs dinámicos, los documentos de Brasil, los resultados y los reintentos siguen exactamente las mismas reglas que en Chrome.

> Antes de ejecutar necesitás tener generado el Excel de datos correspondiente — si falta, andá primero a la pestaña **Generar Excels con Datos**.

### ⚙ IDs Dinámicos (campos no mapeados, sin tocar el JSON)

Arriba a la derecha de la pestaña Envío de Leads está el botón amarillo **⚙ IDs Dinámicos** (se ve en la captura de arriba, debajo de "Configurar"). Abre un popup para dar de alta y administrar campos no mapeados **desde la interfaz**, sin editar `json/ids_dinamicos.json` a mano. La ruedita del mouse scrollea la lista de la solapa activa desde cualquier parte del popup.

**Solapa "Campos detectados"** — los campos nuevos que la automatización encontró en los formularios durante las corridas (los que quedan registrados en `json/nuevos_campos_<país>.json`). Elegís el país y ves cada campo con su label, ID real, tipo y si es requerido:

![IDs Dinámicos — Campos detectados](docs/screenshots/20_ids_dinamicos_campos_detectados.png)

- **Añadir un valor**: escribí en el cuadro y apretá **➕ Añadir valor** (o Enter). Cada valor se **guarda al instante** y queda como una **etiqueta** al lado de "Valores:".
- **Varios valores = rotación aleatoria**: repetí "Añadir valor" las veces que quieras. En cada envío la app **elige uno al azar**, así el campo no se llena siempre igual. Aplica a campos de texto y a dropdowns (elige al azar entre las opciones que coincidan). Si cargás uno solo, usa siempre ese.
- **Quitar un valor**: click en la **✕** de su etiqueta.
- **✔ Listo**: cuando terminás con un campo, lo saca de esta lista para que quede limpia — sus valores no se pierden: quedan en la solapa **IDs únicos**, y de ahí en más lo editás desde allá.

**Solapa "IDs únicos"** — alta manual de cualquier ID no mapeado: escribís el ID, la descripción opcional y los países donde aplica (sin tildar = todos). En **Valor** podés cargar varios: escribí uno y apretá **➕** (o Enter) — queda como etiqueta y se elige uno al azar en cada envío. Abajo se listan los configurados, con **filtro** que busca por ID, descripción, valor o país (podés escribir varias palabras: matchean las filas que contengan todas) más el combo de país, y botones **Editar** / **✕** por fila. Un mismo ID puede tener una fila por país (valores distintos según el mercado); si existieran entradas repetidas del mismo ID **y** mismo alcance de países, la app las fusiona sola en una al abrir el popup, así **Editar siempre te muestra todos los valores juntos**:

![IDs Dinámicos — IDs únicos](docs/screenshots/21_ids_dinamicos_ids_unicos.png)

**Checkboxes con SI/NO** — para un checkbox opcional (ej. `test-drive`, newsletter), cargá su ID con valor **SI** o **NO** (los mismos valores que acepta el Excel: si/no, yes/1/0, marcar/desmarcar…). La app lo marca o lo deja sin marcar en cada envío. Si le cargás SI **y** NO como dos valores, sortea entre marcar y no marcar por fila. La columna del Excel, si existe, tiene prioridad sobre esto.

**Solapa "IDs Excel"** — a diferencia de IDs únicos (valores fijos que no vienen del Excel), acá vive el mapeo entre **columnas del Excel de datos** y **campos del formulario real**: le decís a la app "la columna X del Excel va en el campo con id=Y del HTML". Es lo que usa el robot para saber, fila por fila, qué escribir en cada campo al enviar un lead.

![IDs Dinámicos — IDs Excel](docs/screenshots/22_ids_dinamicos_ids_excel.png)

- **País**: para qué país es esta fila del mapping (cada país tiene el suyo).
- **Tipo**: `Rellenable` (input/textarea de texto libre) o `Dropdown` (`<select>`).
- **ID**: el id/name real del campo en el HTML del formulario (ej. `city`, `email`, `dealer`).
- **Descripción**: el nombre de columna que vas a ver en el Excel de datos (pestañas "Generar Excels con Datos" y "Datos por país") — ej. poné `Ciudad` y esa va a ser la columna del Excel.
- **Data index**: la posición del dato, contando desde 0. Las columnas A y B del Excel están siempre reservadas a URL y Formulario; desde la C arranca el dato 0. Por eso `data_index: 0` → columna **C**, `data_index: 7` → columna **J**, etc. — el label amarillo "Columna Excel: …" te lo muestra en vivo apenas escribís el número.
- **Mapping actual**: la lista de abajo, ej. *"J (index 7) | ID: city | Ciudad | Dropdown | requerido"* — se lee: "la columna J del Excel, que se llama Ciudad, va al `<select id="city">` del form, y es un campo obligatorio".

**Ejemplo concreto**: querés que el robot cargue el modelo del auto desde una columna nueva del Excel. En IDs Excel elegís el país, tipo `Dropdown`, ID `model` (el id real del `<select>` en el HTML), descripción `Modelo`, y el próximo `data_index` libre. Guardás, y automáticamente:
1. Se agrega una columna nueva llamada "Modelo" al Excel de datos de ese país (la ves en "Generar Excels con Datos" / "Datos por país").
2. En cada envío, el robot toma lo que haya en esa columna de la fila y lo selecciona en el `<select id="model">` del formulario real.

**Solapa "Dependencias"** — registrá qué ID hijo depende de un ID padre por país, para que la app los llene en orden (ej. `city` depende de `region`: hasta que no se elige la región, el dropdown de ciudad no trae opciones). Elegís el país, el **ID padre** y el **ID hijo**, y quedan listadas abajo para editar o borrar:

![IDs Dinámicos — Dependencias](docs/screenshots/23_ids_dinamicos_dependencias.png)

> **Si un campo queda sin valor al enviar, la app te avisa.** Cuando una corrida no puede completar campos porque no tienen valor asignado:
> - **Campos requeridos sin completar** → la fila cuenta como **FAIL** en el Excel de resultados (columna Resultado: *"Campos sin completar (sin valor asignado): …"*) y aparece como error en el mail.
> - **Campos opcionales que quedaron vacíos** → la fila sigue PASS pero la columna Resultado suma el aviso *"campos opcionales vacíos (sin valor asignado): …"*, y el mail incluye la sección **⚠ CAMPOS SIN VALOR ASIGNADO** con línea y campos.
>
> En ambos casos la solución es la misma: abrí **⚙ IDs Dinámicos → Campos detectados** y asignale valor(es) a esos campos.

### Variantes de un mercado: T3 y Cadillac

Una **variante** es el mismo mercado corrido contra otro tipo de formulario. No es un mercado nuevo: comparte los ids, el mapeo de campos y el generador de datos. Lo único propio es contra qué formularios corre, y por eso se resuelve con un sufijo en el nombre del Excel.

Hay dos:

- **T3** — los formularios 2.0 de Adobe AEM. Se están migrando y van a terminar iguales a los T1, pero mientras tanto se corren aparte.
- **CDC (Cadillac)** — usa los mismos ids que Brasil y el mismo generador de datos, pero **es T1**.

Esa diferencia es la que decide dónde termina todo:

| Excel de entrada | Resultado | En el mail |
|---|---|---|
| `…_Brasil_Chrome.xlsx` | `resultados/t1/resultados_Brasil_Chrome1.xlsx` | Brasil |
| `…_Brasil_Chrome_T3.xlsx` | `resultados/`**`t3`**`/resultados_Brasil_T3_Chrome1.xlsx` | Brasil T3 |
| `…_Brasil_Chrome_CDC.xlsx` | `resultados/`**`t1`**`/resultados_Brasil_CDC_Chrome1.xlsx` | CDC |

**Cómo usarlo, en dos pasos:**

1. En *Generar Excels con Datos*, tildá **🚗 Es Cadillac** (o **🧩 Es formulario T3 2.0**) antes de generar. El archivo sale con el sufijo correspondiente.
2. En *Envío de Leads*, tildá **🚗 Correr también Cadillac (CDC) del mercado**. Por cada dispositivo elegido se agrega una sesión más, que usa ese Excel.

> **La casilla se puede dejar tildada siempre.** Un mercado que no tiene Excel de esa variante simplemente no suma sesiones — no falla ni avisa de un "Excel faltante".

Dos cosas para tener en cuenta:

- **La programación todavía no corre Cadillac.** No tiene casilla propia en *Programación de Tests*, y leer la de la pantalla haría que una corrida automática dependiera de lo que quedaste tildando a mano. Si lo necesitás programado, hay que agregarle su casilla ahí.
- **Cadillac no es "el T3 de Brasil".** Lo fue por un tiempo, porque era el único lugar donde se podía declarar una variante: en los mails, el T3 de Brasil aparecía como *"CADILLAC BR"*. Ahora son dos cosas distintas y el T3 de Brasil se llama *"Brasil T3"*.

### De dónde sale el valor de cada campo

Esta es **la regla que manda** sobre todo lo que sigue. Las secciones de abajo son el detalle de cada caso.

Cuando la app llena un campo, busca el valor en este orden y se queda con el primero que encuentra:

| # | De dónde | Cuándo aplica |
|---|---|---|
| 1 | **Valor forzado por formulario** | Solo para formularios puntuales que exigen un dato real (hoy: `clubemyev` fuerza el modelo). Está en el código, gana sobre todo. |
| 2 | **La celda del Excel** | Siempre que tenga algo escrito. **Es lo que manda en el uso normal.** |
| 3 | **IDs Dinámicos** (`json/ids_dinamicos.json`) | **Solo si la celda está vacía.** Para campos que el Excel no cubre. |
| 4 | **Al azar** | Solo en `<select>`, y solo si no hubo nada de lo anterior: elige una opción válida del formulario. |
| 5 | **Vacío** | Un campo de texto sin dato queda vacío. |

> **Lo que escribiste en el Excel le gana a cualquier valor guardado.** Si un campo tiene dato en la celda, ni los IDs Dinámicos ni el sorteo lo pisan. (Esto estuvo roto hasta septiembre de 2026: un autovalor que la app se había guardado sola le ganaba al Excel, y el dato cargado a mano no llegaba nunca al formulario.)

#### Qué significa dejar una celda vacía

Depende del tipo de campo, y la diferencia importa:

| | celda vacía | celda con un **`-`** |
|---|---|---|
| **Texto** (Nombre, CPF, CEP…) | queda vacío (o toma el valor de IDs Dinámicos, si hay uno) | queda vacío, y el resultado dice que fue a propósito |
| **Dropdown** (Modelo, Concesionario…) | **elige una al azar** | no lo toca |
| **Checkbox** | se marca si es obligatorio o de términos | no lo toca (y si no, `SI`/`NO`, ver abajo) |
| **Radio** | una opción al azar | no lo toca |

Por eso los Excels generados dejan **Modelo y Fecha estimada vacíos a propósito**: para que roten solos entre corridas.

#### Campos que no están en el Excel

El formulario puede tener campos que el mapping del país no conoce. Con esos la app hace algo distinto:

- Solo toca los que están **visibles, habilitados, vacíos y no son de solo lectura**. Un buscador o un newsletter de la landing no son parte del lead.
- Si hay un valor cargado en **IDs Dinámicos** para ese id, usa ese.
- Si no, **inventa uno plausible** a partir de las reglas de validación del campo (su `pattern`, su `maxlength`, su etiqueta).
- Si el campo es **obligatorio**, lo completa siempre. Si es **opcional**, lo echa a suerte (50%): un campo opcional a veces lo llena una persona y a veces no, y las corridas tienen que cubrir los dos casos. La decisión se toma una vez por campo y por fila, así que no queda lleno en un paso y vacío en el siguiente.

> Si un campo importante te aparece con un valor inventado, es que **no está mapeado**. Agregalo desde la pestaña *IDs Dinámicos*, o —si el formulario usa un `id` distinto al del mapping— avisá para agregar el alias (ver abajo).

#### Cuando el formulario llama distinto al campo

El mapping de cada país está escrito con los `id` clásicos, pero los formularios nuevos (`gm_frontend`) usan otros. Si un `id` del mapping no aparece en el DOM, la app reintenta con su equivalente antes de dar el campo por ausente:

| mapping | formularios nuevos |
|---|---|
| `firstname` | `name` |
| `telephone` | `phone` |
| `models` | `model` |
| `ci` / `cpf` | `document` |
| `cep` | `zip_code` |
| `estimated-date-purchase` | `estimated-day` |

La lista vive en `osocio/utils/field_id_aliases.py` y es la única fuente: si en una migración aparece un `id` nuevo, se agrega ahí. **Sin el alias, el campo cuenta como "no mapeado"** y le pasa lo de la sección anterior: se llena con un valor inventado y tu dato del Excel no se usa.

#### Documentos de Brasil (CPF, CNPJ, CEP)

- **No se generan durante la corrida.** Se generan al crear el Excel, en la pestaña *Generar Excels con Datos*, y la corrida usa exactamente lo que está ahí.
- Lo único que les hace es **sacarles el formato** (puntos y guiones) y **devolverles el cero inicial** que Excel se come cuando la celda es numérica (CPF de 10 dígitos → 11, CNPJ de 13 → 14, CEP de 7 → 8).
- Si el documento está mal cargado, **llega así al formulario y el formulario lo rechaza**. Eso es a propósito: taparlo con uno generado escondería el problema.

### Columnas especiales del Excel: radios y checkboxes

Por defecto la app **marca los checkboxes** que reconoce (términos, privacidad, y cualquier otro que el formulario declare como obligatorio) y en cada **radio** elige una opción al azar. Si querés decidir vos, agregá una columna al Excel cuyo **encabezado** es el atributo `name` del campo (o su `id`), tal cual figura en el HTML del formulario. Lo que va en la celda depende del tipo:

| Campo | Celda | Ejemplo |
|---|---|---|
| **Radio** (una sola opción) | la opción | `have-interest` = `Renovar` |
| **Grupo de checkboxes** (varios con el mismo `name`) | las opciones a marcar, **separadas por coma**. Las demás quedan sin marcar | `contact-channels` = `WhatsApp, Llamada` |
| **Lista de selección múltiple** (`<select multiple>`, ej. Pasatiempos) | las opciones, separadas por coma | `hobbies[]` = `Viajes, Cine` |
| **Checkbox suelto** | `SI` o `NO` | `test-drive` = `NO` |
| Cualquiera de los anteriores | `-`: no lo toca | `have-chevrolet` = `-` |

- **La opción se escribe como se ve en el formulario** (el texto) o con su `value` del HTML. No importan mayúsculas ni acentos. Si no hay una igual, vale una que la contenga como palabra completa: `Correo` encuentra "Correo electrónico".
- **Las opciones se leen del formulario en cada corrida**: no hay ninguna lista cargada en la app. Si mañana el form agrega una opción (ej. "Telegram"), ya se puede pedir desde el Excel, y el azar también la tiene en cuenta.
- Si pedís una opción que el formulario no tiene, el resultado lo dice (*"Opción no encontrada"*) y ese campo se completa como si la celda estuviera vacía.
- Radios con **más de dos opciones** o varias preguntas con el mismo *Sí / No* funcionan igual: cada columna apunta a su grupo por el `name`.

Ejemplo con un checkbox suelto: los formularios RAQ de Brasil tienen `<input type="checkbox" name="test-drive">` ("Tenho interesse em realizar um test-drive"). Para que **no** se tilde:

Ejemplo: los formularios RAQ de Brasil tienen `<input type="checkbox" name="test-drive">` ("Tenho interesse em realizar um test-drive"). Para que **no** se tilde:

| URL | … | Email | **test-drive** |
|---|---|---|---|
| https://www.chevrolet.com.br/solicitar-contato | … | veronica@mrm.com | **NO** |

Detalles:

- Es **por fila**: podés tener un lead con el test-drive tildado y otro sin él.
- Valores aceptados: `SI` / `NO`, `YES` / `NO`, `TRUE` / `FALSE`, `1` / `0`, `X`.
- Si la columna no corresponde a ningún radio ni checkbox del formulario, **se ignora sola** (no rompe nada).
- Un `SI` tilda el checkbox aunque no sea obligatorio; un `NO` lo destilda y evita que la app lo vuelva a marcar antes de enviar.
- No hace falta recompilar el portable: los Excels viven en `data/`, afuera del `.exe`.
- Funciona en Chrome, Firefox, Edge, Android BS, Mac BS **y iPhone BS**. En el iPhone el form se toca desde la pantalla, que muestra los textos pero no el `name`: por eso, en las filas que traen columnas de este tipo, la app lee antes el `name` y las opciones de cada radio / checkbox / lista desde la URL del form (del HTML si los trae; si el form se arma por JavaScript, abriéndolo solo en el iPhone) y recién ahí abre la landing y llena como siempre (suma unos segundos sólo en esas filas). Las preguntas *Sí / No* repetidas se distinguen por su título.

> **Solo aplica a radios, checkboxes y listas múltiples.** Para campos de texto o selects el Excel funciona distinto: la columna se mapea al campo por el **nombre del campo** o por el **`id` del HTML**, pero el campo tiene que estar declarado en el `field_mapping` del país (`json/fixed_field_mappings.json`). Si querés que un campo se llene siempre con un valor fijo sin tocar el Excel, usá `json/ids_dinamicos.json` (ver la sección *Qué hay adentro de `json/`*).

### Dropdowns (Modelo, Fecha estimada, Región…): primero el Excel, si no aleatorio

Para los campos `<select>` mapeados (Modelo, Fecha estimada, Región, Ciudad, Concesionario, etc.) la app respeta **siempre primero lo que pusiste en el Excel**:

1. **Si la celda tiene valor** → busca esa opción en el dropdown y la selecciona. El match es por texto: primero exacto, y si no, tolerante ("contiene"), así `Onix` matchea con `Chevrolet Onix`.
2. **Si la celda está vacía** → recién ahí elige una opción al azar (Modelo, Fecha) o la primera válida.

Esto vale para los **tres motores**: navegadores locales (Chrome/Firefox/Edge), BrowserStack y los formularios **AEM / T3 2.0**. Por defecto los Excels generados dejan **Modelo y Fecha estimada vacíos a propósito** (para que roten al azar); si querés fijar uno, escribilo en su columna.

#### Región, Ciudad y Concesionario no se repiten en el día

Cuando el Excel deja vacíos **Región / Ciudad / Concesionario** (o Provincia, Estado, Cidade, Concessionária…), el azar **rota**: en las corridas del día se elige entre las opciones **menos usadas hoy**, así el mismo concesionario no sale en dos forms distintos ni dos veces en el mismo form.

- Si el concesionario que quedó ya se usó hoy (todos los de esa ciudad están usados), la app **cambia de ciudad y, si hace falta, de región** hasta encontrar uno sin usar.
- Si no queda ninguno sin usar (es el único que ofrece el form, o ya se usaron todos), deja uno y lo aclara en el resultado: *"Aviso — concesionario repetido hoy: …"*.
- **El Excel siempre manda**: si la celda tiene valor se usa ese, y cuenta como usado para que el azar lo evite.
- Vale para todos los dispositivos (Chrome, Firefox, Edge, iPhone, Android y Mac). La cuenta del día es por país y por PC (`temporales/rotacion/<fecha>.json`) y arranca de cero cada día. Las corridas de prueba sin envío no la consumen.

**El modelo elegido queda en el Excel de resultados** (columna Modelo), sea el que pusiste vos o el aleatorio. Y si el formulario **no tiene dropdown de modelo** (el modelo viene fijado en la URL), la app toma el valor de `?model=` de la URL del form y lo escribe igual en esa columna — así siempre sabés con qué modelo se envió el lead.

### Decirle que **no** complete un campo

Por defecto la app completa todo lo que puede con lo que hay en el Excel, y si un **dropdown** mapeado quedó sin valor **elige una opción**. Casi siempre es lo que querés.

Cuando no lo es, escribí un **guion** en la celda de ese campo:

| Modelo | CPF | CEP | Concesionario |
|---|---|---|---|
| Onix | 41863799025 | 04538-133 | Cadillac São Paulo |
| Onix | **-** | 04538-133 | **-** |
| *(vacía)* | 41863799025 | 04538-133 | *(vacía)* |

- La **primera fila** completa los cuatro campos con lo que dice el Excel.
- La **segunda** deja el CPF vacío y no toca el dropdown de concesionario.
- La **tercera** elige Modelo y Concesionario al azar entre las opciones del formulario.

La diferencia entre dejar la celda vacía y poner un guion:

| | celda vacía | guion |
|---|---|---|
| **Campo de texto** (CPF, CEP…) | queda vacío | queda vacío, y el resultado dice que fue a propósito |
| **Dropdown** (Modelo, Concesionario…) | elige una al azar | no lo toca |

> **En los dropdowns la diferencia importa mucho.** Si el `<select>` está bloqueado (`disabled`), con la celda vacía la app **le saca el bloqueo a la fuerza** y elige igual — porque muchos formularios dejan el hijo bloqueado hasta que elegís el padre (región → ciudad → concesionario) y hay que esperarlos. En un formulario donde el dropdown está bloqueado *a propósito*, eso manda un lead con una opción que nadie hubiera podido elegir. El guion es la forma de distinguir *"elegí vos"* de *"no lo toques"*.

> **Los CPF, CNPJ y CEP no se generan durante la corrida.** Se generan al crear el Excel, en la pestaña *Generar Excels con Datos*, y la corrida usa exactamente lo que está ahí. Lo único que hace con ellos es sacarles el formato (puntos y guiones) y devolverles el cero inicial que Excel se come cuando la celda es numérica. Si la celda está vacía, el campo va vacío.

Para qué sirve, con los dos casos que lo motivaron (formulario de Cadillac Brasil T1):

- **Campos opcionales que querés probar vacíos.** CPF y CEP no son obligatorios en ese form; con el guion podés mandar el lead sin ellos y ver qué hace.
- **Campos que el formulario tiene bloqueados.** Ahí el dropdown de concesionario viene `disabled` a propósito. Sin el guion, la app lo anota como *"quedó sin elegir"* y marca la corrida como sucia, cuando en realidad estuvo bien.

Detalles:

- Es **por fila**, o sea por URL: el mismo campo puede omitirse en un formulario y completarse en otro.
- Sirve para **campos de texto y para dropdowns** por igual.
- Además del guion se aceptan `--`, `vacio`, `omitir`, `skip` y `n/a`, en mayúsculas o minúsculas. El guion es el recomendado.
- **`NO` no sirve como marca**, a propósito: en las columnas de checkbox ya significa *destildar la casilla* (ver la sección de arriba), y la misma palabra con dos significados en el mismo Excel es una trampa.
- **No hace falta agregar ninguna columna** ni regenerar los Excels: la marca va en la celda del campo, que ya existe.
- Lo omitido queda anotado en el Excel de resultados — `OK (omitidos por el Excel: cpf, dealer)` — **sin** marcar la corrida como fallida: es lo que pediste que pasara.

### El modal de ejecución

Mientras corre el envío, la app abre una ventana "Ejecución de Test" que es tu único tablero de control: te dice qué está pasando y es lo que usás para frenar.

![Modal de ejecución](docs/screenshots/11_modal_ejecucion.png)

Qué muestra, de arriba abajo:

- **Ejecutando… / N de M mercado(s) completados**: el avance general de la corrida.
- **Detener**: corta todo. Al apretarlo (igual que la ✕ de cerrar) **pide confirmación** antes de frenar. No mata el proceso de golpe: le avisa a las sesiones que frenen, así que puede tardar unos segundos en cerrar los navegadores que estén a mitad de un lead.
- **Las tres pastillas** (*Mercados: Secuencial · Excels: Secuencial · N mercado(s)*): un recordatorio de con qué configuración arrancó **esta** corrida. Sirve para no confundirte si después cambiás los selectores de atrás.
- **Una barra por mercado + dispositivo** (`Bolivia — Chrome`, `Brasil — Chrome`, …): cada una avanza sola. A la derecha ves el estado: mientras corre dice cuántos leads van (`0/1 lead(s) listos`) y al terminar cambia al resultado (`✓ 1 OK · 0 error(es)`). La barra queda **verde** cuando el mercado terminó y **naranja** mientras está en curso.

Mientras el modal está abierto, **la ventana de atrás queda bloqueada** (no podés tocar los selectores ni cambiar de pestaña) para que no le muevas la configuración a una corrida en progreso — por eso el aviso amarillo *"No podés cerrar esta ventana mientras se ejecuta. Para correr otro test ahora, abrí otra ventana de la app."* El botón EJECUTAR ENVÍO de atrás también se deshabilita y pasa a decir **"EN CURSO…"**:

![Modal sobre la app](docs/screenshots/17_modal_sobre_app.png)

**Cuando termina**, el modal no se cierra solo: se le agregan abajo tres cosas y espera a que las leas.

1. Un **banner de email**: verde con *"✉ Email de resultados encolado a: …"* si tenías "Enviar mail" tildado, rojo si lo tildaste pero **te olvidaste del destinatario** (*"Falta el destinatario: no se envió email"*), o gris si el envío de mail estaba apagado.
2. El **resumen final**: `🟢 N OK` / `🔴 N con error`, sumando todos los mercados.
3. El botón **Cerrar resultados**, que es el que libera la ventana de atrás.

**Qué capturas deja cada lead** (en `resultados/screenshots_<País>_<Navegador><N>/`):

1. `landing_inicial_…` — la landing con el formulario inserto. Si está tildada la pausa para login manual, se toma **después** de que aceptás el cartel (así queda con la sesión ya iniciada).
2. `form_errores_…` — la app aprieta primero **Enviar/Siguiente con el formulario vacío** para forzar las validaciones y captura los mensajes de error. En formularios de varios pasos hay una por paso: `form_errores_paso1`, `form_errores_paso2`, …
3. `form_completado_paso1`, `form_completado_paso2`, … — cada paso ya cargado con los datos del Excel, justo antes de pasar al siguiente (solo en formularios multi-paso).
4. `form_completado_…` — el formulario completo con todos los datos, antes de enviar.
5. `landing_typage_…` — la Thank You page.

Las capturas del formulario recortan **solo el área del form** (en varias partes unidas si es más alto que la pantalla), así que no arrastran toda la landing cuando ésta es kilométrica, y los PNG largos se comprimen para que la carpeta de una corrida pese poco (~1-2 MB por lead).

**Chequeo de la Thank You page (columnas "TYP con CTA" y "LINK ISSUE TYP")**

Después de enviar el lead, la app no se queda solo con la captura de la TY page: revisa los links que hay adentro y deja el resultado en dos columnas del Excel de resultados.

- **TYP con CTA**: busca los `<a>` dentro de la TY (`div#thank-you` / `div.rp-wrapper`). Si no hay ninguno queda en `NO`; si hay, los abre uno por uno y anota, por cada link, el texto, el `href`, el `target`, a qué URL terminó llegando y el nombre de la captura que dejó. Si hay varios, van todos separados por ` || ` (`SÍ (2 links) || …`).
- **LINK ISSUE TYP**: detecta links **rotos por HTML mal escapado** — un `href`/`data-href`/`data-url`/`src` cuyo valor trae adentro un tag literal (`</span`, `&lt;`, etc.), típico de una inyección de contenido mal armada. Si aparece, marca `SÍ` con la descripción, una captura señalando dónde está el link, y adónde llevó al clickearlo. Si no hay nada raro, queda en `-`.

Las capturas de este chequeo se guardan aparte, en `cta_evidence/`. En BrowserStack el CTA se reporta igual en el Excel, pero **sin** captura de evidencia (en iPhone, *TYP con CTA* queda en `-`: la capa nativa no ve los links).

### 🔁 Reintentar Fallidos

Al lado de **EJECUTAR ENVÍO** está el botón **REINTENTAR FALLIDOS**. Sirve para volver a correr únicamente las filas que fallaron en la última corrida manual, sin tener que mandar de nuevo el lote completo.

- Solo tiene sentido **después de correr un envío manual en esta misma sesión** de la app — la app recuerda, país por país y dispositivo por dispositivo, qué filas exactas fallaron (no solo cuántas).
- Al apretarlo, cruza los países/dispositivos que tenés **tildados en pantalla ahora mismo** con los que tuvieron fallas en la última corrida, y te muestra un resumen (ej. *"Argentina · Chrome: 5 fila(s)"*) antes de arrancar.
- Arma un Excel temporal solo con esas filas y corre el envío real apuntando a él — no vuelve a tocar los leads que ya salieron bien.
- El resultado va a un **Excel nuevo, separado** del original, así conservás la evidencia de ambas corridas.
- Si reintentás dos veces seguidas, la segunda vez **solo toma lo que sigue fallando**, no vuelve sobre lo que ya se arregló.
- Cubre los tres navegadores locales (Chrome/Firefox/Edge) y también **iPhone BS / Android BS / Mac BS**.
- Es una acción manual: no aplica a los envíos programados/desatendidos (ahí no hay nadie tildando pantalla).

**La app recuerda tu configuración:** todo lo que elegís en esta pestaña (dispositivos tildados, modo Mercados/Excels, "enviar en paralelo por URL" + su máximo, "T3 2.0", y toda la config de email) se guarda solo, apenas lo cambiás, en `json/config_global.json`. Si cerrás la app y la volvés a abrir, la encontrás tal cual la dejaste — no hace falta volver a tildar todo de nuevo.

---

## Pestaña: Programación de Tests

Esta pestaña cuenta con dos sub-pestañas internas:
- **📅 Programación Semanal**: Programa la ejecución automática y recurrente de "Envío de Leads" (por ejemplo, todos los martes a las 03:00) sin que tengas que apretar nada.
- **🔍 Revisión Masiva de Forms**: Auditoría y verificación rápida de formularios masivos mediante matriz de URLs.

![Programación de Tests](docs/screenshots/04_programacion_tests.png)

**Paso a paso:**

1. **MERCADOS** y **DISPOSITIVOS / NAVEGADORES**: se pueden combinar Chrome/Firefox/Edge locales con **iPhone BS, Android BS y Mac BS**. Las ejecuciones cloud usan las credenciales locales de BrowserStack; no se guardan en la programación.
2. **⚙ Configurar automatización**: abre el calendario semanal.
   - **Días (Lun a Dom)**: hacé click en un día para abrir su panel de horarios (vuelve a hacer click para cerrarlo). Debajo de cada día ves un estado: `—` (nada programado), `N sel.` (N horarios elegidos), o `● abierto` (el que tenés desplegado ahora).
   - **Horarios del día abierto**: una grilla de botones cada 15 minutos (00:00 a 23:45) — click para tildar/destildar un horario, se pone de color y con relieve "apretado" cuando está activo. Podés elegir tantos horarios como quieras en el mismo día.
   - **Agregar horario personalizado**: un campo `HH:MM` + botón **+ Agregar** (o Enter) para un horario que no caiga justo en el grillado de 15 minutos.
   - **Horarios elegidos**: aparecen como chips "✕ HH:MM" debajo de la grilla — click en el chip para sacar ese horario puntual.
   - **Aplicar a otros días**: con al menos un horario tildado en el día abierto, aparece la fila **"Aplicar estos horarios a otros días"** — botón **Todos** (copia instantánea a los 7 días) o elegir días puntuales y confirmar con **"✓ Aplicar a N días"** (si un día ya tenía horarios, se avisa "(se reemplaza)").

     ![Aplicar horarios a otros días](docs/screenshots/15_aplicar_otros_dias.png)

   - **Modo "Solo este día" / "Todos los días"**: si activás "Todos los días", cualquier horario que toques en el día abierto se replica en vivo a todos los demás días (aparece un aviso "⚠ Cambios aplican a TODOS los días"). Es distinto de "Aplicar a otros días", que es una copia puntual de una sola vez.

   ![Calendario de horarios](docs/screenshots/08_calendario_horarios.png)

   - **PAÍSES A TESTEAR**: tildá los países que se van a correr en cada disparo programado (link **"Seleccionar todos"** para marcarlos todos juntos). Abajo de todo, **Guardar configuración**:

     ![Programación — países a testear](docs/screenshots/45_programacion_paises.png)
   - **Guardar configuración**: guarda el calendario armado. Antes de guardar, la app valida que ya existan los Excel necesarios en `data/` para cada combinación país + dispositivo elegida (si falta alguno, avisa "Archivos Excel Faltantes").
3. Una vez guardada, en la pestaña principal aparece la tarjeta **"Programado en background"** con un resumen del próximo disparo (día, hora, modo, mercados).
4. **Programar test automático**: activa la programación. El botón cambia a **Iniciar ahora** (para disparar ya, sin esperar el horario) + **Desactivar**.
5. El monitor interno necesita que la app esté abierta. También se puede registrar el **Programador de Windows** para disparar la ejecución con Osocio cerrado; Windows requiere que la sesión esté iniciada y que el equipo no esté suspendido.
6. **Reintentar fallidos programados**: desde el footer de esta pestaña se pueden volver a ejecutar solo las filas fallidas de los mercados y dispositivos programados. Se crea un resultado nuevo y se manda un resumen consolidado por email.

---

## Pestaña: Validación de Campos

Chequea que las reglas de validación (regex, largo, campo obligatorio, etc.) de cada campo del formulario real coincidan con lo esperado — sin llegar a enviar un lead real.

![Validación de Campos](docs/screenshots/03_validacion_campos.png)

**Paso a paso:**

1. **Tabla de URLs**: se carga desde un Excel (columnas País / URL / Formulario). Usá **Abrir Excel** para editarlo por fuera, o **Actualizar** para recargarlo después de un cambio. **Ver navegador**: tildalo si querés ver el browser mientras corre la validación.
2. **▶ Configuración de ID**: desplegá esta sección para mapear cada campo del formulario. Al abrirla ves:
   - **ID**: el id real del elemento HTML en el formulario.
   - **Descripción**: nombre legible del campo (ej. "NOMBRE").
   - **Dropdown**: tildalo si el campo es un `<select>` (desactiva los campos de regex, que no aplican).
   - **Inputmode = "numeric"**: marca que el campo muestra teclado numérico en mobile.
   - **Regex full** / **Regex char**: la expresión regular completa del valor válido, y la de caracter-por-caracter (para bloquear teclas inválidas mientras se escribe).
   - **Texto de prueba**: el valor que se va a tipear en ese campo durante la validación, más una fila de checkboxes por país (AR/BO/BR/CH/CO/EC/PA/PE/UY) para que la regla aplique solo a algunos mercados.

   ![Configuración de ID — detalle](docs/screenshots/07_configuracion_id_detalle.png)

   - **Filtro** (texto libre) + combo de **País** + **Limpiar filtros**: filtran la tabla de reglas de abajo.
   - **Generador regex**: abre un asistente para armar la expresión regular sin escribirla a mano — tildás combinaciones de **Letras minúsculas, Letras mayúsculas, Acentos, Espacios, Símbolos, Números, Máx. 2 iguales seguidos, No todos iguales, Todos iguales, Al menos una vocal, Al menos una consonante, Email, Campo obligatorio**, y definís **Mín./Máx. largo**. Va mostrando en vivo el "Regex full" y "Regex char" resultantes, con botones **Copiar regex full** / **Copia regex char** para pasarlos al portapapeles y pegarlos en los campos de arriba.

     ![Generador de regex](docs/screenshots/12_generador_regex.png)

   - **Limpiar campos**: vacía el formulario de arriba para cargar una regla nueva desde cero.
   - **Mensaje de error**: abre un popup para definir qué mensaje de error espera ver la app cuando el campo falla. Si el campo es Dropdown, es un único mensaje; si no, podés cargar **varias reglas regex → mensaje** (distintos mensajes según qué regla de formato se rompa) — ojo, primero tenés que tener un ID cargado/seleccionado, si no la app avisa "Completá o seleccioná un ID antes de configurar mensajes." en vez de abrir el popup vacío.

     ![Mensaje de error](docs/screenshots/13_mensaje_error.png)

   - **Dependencia**: abre un popup para decir que este campo depende del valor de otro (ej. "Ciudad" solo tiene sentido si "Región" ya tiene un valor elegido) — se arma como una lista de pares (ID dependiente, Valor), con botones **Agregar / Editar dependencia** y **Eliminar dependencia**.

     ![Dependencia](docs/screenshots/14_dependencia.png)
   - **Agregar regla / Editar regla**: guarda el formulario de arriba como una regla nueva, o actualiza la seleccionada (el botón cambia de nombre solo según si hay una fila elegida en la tabla).
   - **Eliminar regla**: borra la regla seleccionada de la tabla.
   - **Tabla de reglas**: lista todo lo cargado (ID, Dropdown, Descripción, Dependencias, Regex full, Regex char, Texto de prueba, Países, Teclado mobile) — click en una fila para traerla al formulario de edición.

     ![Validación — tabla de reglas](docs/screenshots/42_validacion_reglas.png)
3. **Ejecutar validación**: corre la validación real contra el/los formularios configurados.
4. **Resultados**: abre la carpeta con el detalle de la validación.

---

## Pestaña: Generar Excels con Datos

Genera el Excel de datos de prueba (nombre, documento, teléfono, email, modelo, ciudad, dealer, etc.) que después usan "Envío de Leads" y "Programación de Tests".

![Generar Excels con Datos](docs/screenshots/02_generar_excels.png)

**Paso a paso:**

1. **MERCADO A GENERAR**: elegís un país a la vez (se genera un Excel por mercado). **Al pegar las URLs, el mercado se elige solo**: lo saca del dominio (`.com.br`, `.cl`…), de la ruta (`/commonwealth/chile/`, `/cadillac/t1/brasil/`) o del dominio de preview de AEM (`cadillacbrasil-com-br-preview`), y lo muestra en verde. Si las URLs son de **varios mercados**, aparece un aviso en rojo y **GENERAR EXCELS** da un error con qué URL es de cuál, sin generar nada. Si en un par la landing es de un mercado y el form de otro (por ejemplo un preview de Brasil con un form de Chile), el error dice el par exacto. Las URLs que no dicen el país (por ejemplo `oss.gm.com`) no cuentan: con esas se elige el mercado a mano.
2. **DISPOSITIVOS PARA EL EXCEL**: selección múltiple (Chrome, Firefox, Edge, iPhone BS, Android BS, Mac BS) — se genera un Excel por dispositivo elegido. Tildá **"Es formulario T3 2.0"** si el form es la versión nueva Adobe AEM (sufijo `_T3.xlsx`), o **"Es Cadillac"** para la variante CDC (sufijo `_CDC.xlsx`). Son excluyentes: un Excel es de un mercado, o de su T3, o de Cadillac. Ver *[Variantes de un mercado](#variantes-de-un-mercado-t3-y-cadillac)*.
3. **URLS A PROCESAR**: elegí el formato con las pills — **"URL Landing + URL Form"** (`url landing • url form • ...`) o **"Solo URL Form"** — y pegá las URLs en el cuadro de texto.
4. Botones de la barra inferior:
   - **GENERAR EXCELS**: crea los archivos con datos aleatorios nuevos.
   - **REGENERAR DATOS**: recrea los datos manteniendo las URLs ya cargadas.
   - **Borrar URLs**: limpia el cuadro de texto.
5. Los archivos quedan en `data/`, con el patrón `Lead_information_Formulario_<País>_<Dispositivo>.xlsx` (o `_T3.xlsx` / `_CDC.xlsx`).

La parte de abajo de la pestaña, con el cuadro de URLs y la barra de acciones:

![Generar Excels — parte inferior](docs/screenshots/41_generar_excels_abajo.png)

---

## Pestaña: Extraer Dealers Brasil

Exporta a Excel los catálogos de regiones, ciudades y dealers de los formularios brasileños soportados. Está en **Herramientas → Extraer Dealers Brasil**, separada de **Comparar Dealers vs Form**.

1. Elegí el origen **GM Forms**, **GM Front** o ambos.
2. Para GM Front, elegí el navegador local que se usará para consultar el catálogo.
3. Apretá **Extraer Dealers** y seleccioná dónde guardar el Excel.

Se extraen los tres formularios disponibles (Spark EUV, Blazer EV y RAQ Elétricos). El Excel resultante incluye IDs y nombres, con una pestaña por formulario y por origen cuando se extraen ambos. Después podés elegir ese archivo manualmente en **Comparar Dealers vs Form**.

## Pestaña: Comparar Dealers vs Form

Chequea que los concesionarios (dealers) de una marca estén correctamente cargados en un formulario real, comparando contra un Excel de dealers esperados — reemplaza el bookmarklet manual que antes se pegaba en la consola del navegador. Todo se valida **en conjunto** (Región → Ciudad → Dealer), nunca un dealer suelto: un mismo nombre en otra provincia no genera falsos positivos.

La pestaña sigue una **mini-guía numerada ①→⑤**, toda arriba de la barra de EJECUTAR. Se ve en dos partes:

![Comparar Dealers — parte superior](docs/screenshots/30_dealers_tab_top.png)

**Paso a paso:**

1. **① MERCADO A CHEQUEAR** — tarjeta del país. Cada país guarda su propia configuración (columnas, Excels, filtro) automáticamente al cambiar de mercado.
2. **② NAVEGADOR** — Chrome / Firefox / Edge. iPhone BS / Android BS / Mac BS figuran como *próximamente* (el Comparador solo usa navegadores locales). Que el navegador se vea o no se controla globalmente con **⚙ Configurar**.
3. **③ EXCEL DE URLs** — cargás un Excel (mismo formato que Envío de Leads) con columnas **`URL`** (landing) y **`Formulario`** (form). Por fila: si `URL` tiene valor → abre landing + form; si está vacía → solo form. Solo se toman filas cuyo `Formulario` es una URL real (así, si elegís otro Excel por error, no genera reportes basura). **Cada form del Excel genera su propia carpeta de reporte.**
4. **④ EXCEL DE DEALERS A CHEQUEAR** — **"Seleccionar Excel"** (.xlsx/.xls), **"Fila encabezados"** (número de fila donde arrancan los títulos; el Excel real no siempre arranca en la 1), y el modo del Excel:
   - **Tiene columna de filtro**: definís **Columna filtro** (nombre o letra, ej. `K`), **Valor filtro** (ej. `No`) y la **Condición**:
     - **Incluir** → esos dealers **deben estar** en el form.
     - **Excluir** → esos dealers **NO deben estar** (se verifica la ausencia; si aparecen, es FAIL).
   - **No tiene filtro (usar todas las filas)**: compara todo el Excel contra el form, con la misma lógica de conjunto. Sirve para validar el mapeo Región/Ciudad/Dealer sin depender de una columna de filtro.

![Comparar Dealers — filtro, columnas, salida, email y presets](docs/screenshots/31_dealers_tab_mid.png)

5. **⑤ COLUMNAS DEL EXCEL** — las píldoras **region / city / dealer** son los **ids reales del `<select>` en el HTML** del form (no cambian de país a país, aunque el texto visible sí: "Provincia" en AR sigue siendo `region`). Desmarcá el nivel que tu form no tenga (ej. sin `dealer`, valida solo región+ciudad). Debajo mapeás qué **columna de tu Excel** es cada nivel (Región=`PROVINCIA`, Ciudad=`CIUDAD`, Dealer=`NOMBRE`, etc.).
   - **Columnas adicionales a comprobar**: agregás cualquier campo extra (columna del Excel → id del form, ej. `CEP` → `customer-cep`); quedan como píldoras-checkbox activables. Todo se guarda por país.
6. **Modelos** (opcional) — tildá **"Tiene selector de Modelo"** **solo si la lista de dealers cambia según el modelo**. El bot prueba tanto el id `models` como `model` (según cómo esté armado el form); si tildaste esta opción y el form no tiene ninguno de los dos, esa fila da **FAIL** en vez de compararse mal en silencio. Elegís "Todos los modelos" o "Modelo(s) específico(s)": el comparador repite la revisión de dealers **para cada modelo**. Si los dealers son los mismos sin importar el modelo, **dejalo destildado** — al avanzar el form, si hay un dropdown de modelo, el comparador elige la primera opción válida solo para pasar de paso (si ya viene uno preseleccionado, lo respeta). Con capturas activadas, cada modelo guarda las suyas en su **propia subcarpeta** (`.../Spark_EUV/`, `.../Captiva_EV/`, …) dentro de la carpeta del form, para que no se mezclen ni se pisen entre sí.
7. **💳 FORMA DE COMPRA** (opcional, **solo Argentina** — la card aparece únicamente con ese mercado seleccionado) — tildá **"Tiene ¿Cómo deseas realizar la compra?"** si el form tiene ese campo (id `buy_pda`, ej. `.../gm_front/form/pda-raq`) y elegí con cuál de las dos opciones se chequean los dealers: **Compra al contado/Financiación** o **Plan de ahorro**.
   - **Por qué es un campo aparte del de Modelo**: no es un campo más del form, **gatea toda la cascada**. Hasta que no se elige una opción, `region`, `city` y `dealer` vienen con `disabled=true` (región ya trae sus opciones en el DOM; city y dealer, solo el placeholder). Y al elegirla, el form **repuebla** ciudades y dealers, porque las listas **son distintas entre una opción y la otra** (ej. en CABA, `LINIERS` y su dealer solo existen con *Plan de ahorro*).
   - Por eso el comparador lo selecciona **primero de todo**: antes que el selector de Modelo y antes de avanzar los pasos del form. Aplica **con o sin** selector de Modelo tildado (si están los dos, va este primero).
   - Como los dealers cambian según la opción, **hacé una corrida por cada una**, combinándolo con la columna de filtro del Excel (ej. `PDA` = `Sí` con *Plan de ahorro*, `VENTA 0KM` = `Sí` con *Compra al contado/Financiación*).
   - Si tildaste la opción y el form no tiene el campo —o no tiene la opción elegida— ese form da **FAIL** completo con el motivo, en vez de compararse mal en silencio contra la cascada trabada (mismo criterio que el selector de Modelo).
8. **📦 MODO DE SALIDA** — **"Solo Excel"** o **"Excel + Capturas"**. Con capturas, quedan como PNG sueltos **junto al Excel dentro de la misma carpeta** del form (sin ZIP; lo comprimís vos si querés).
9. **Envío por email** — no hay configuración de mail dentro de esta pestaña: se controla **solo desde la barra superior de la app** (campo **Email destinatario** + checkbox **Enviar mail**), igual que para el resto de las pestañas. Si al ejecutar el Comparador tenés "Enviar mail" tildado, al terminar **cada form** se manda un mail con su reporte: adjunta la **carpeta completa (Excel + capturas) en un ZIP** si elegiste "Excel + Capturas", o **solo el Excel** si elegiste "Solo Excel". El cuerpo trae el resumen PASS/FAIL/EXTRA/DUPLICADO/OCULTO/NOTA.

   > Antes esta pestaña tenía su propio bloque "✉ ENVIAR RESULTADOS POR EMAIL" abajo de todo. Se quitó porque escribía en la **misma** configuración global que la barra de arriba: eran dos lugares para lo mismo. Ahora el flag de arriba aplica a la pestaña que estés ejecutando.
10. **💾 CONFIGURACIONES GUARDADAS** — guardá el mapeo completo con un nombre y reusalo (incluye el toggle y la opción de **Forma de compra**):
   - **💾 Guardar configuración**: crea una nueva (pregunta antes de sobrescribir si el nombre ya existe).
   - **📂 Cargar**: aplica el preset elegido y copia su nombre al campo Nombre, listo para editar.
   - **✏ Editar**: reescribe el preset seleccionado con los valores actuales; si cambiaste el texto del campo Nombre, lo renombra.
   - **🗑 Eliminar**: borra el preset (con confirmación).
La parte de abajo de la pestaña, con los presets guardados y la barra de EJECUTAR:

![Comparar Dealers — parte inferior](docs/screenshots/44_dealers_abajo.png)

10. **EJECUTAR** — se habilita con el Excel de URLs, el de dealers y las columnas mapeadas. Corre en **2 fases** por cada form: **Fase 1** compara y **guarda el Excel de resultados enseguida**; **Fase 2** (si elegiste capturas) toma las capturas. Cada form deja su **carpeta propia** nombrada `país_form_columna(o sinfiltro)_incluidos|excluidos_timestamp` dentro de `resultados/dealers/`.

> **Funciona con formularios de 1, 2 o 3 pasos.** Si los dropdowns `region/city/dealer` están en el primer paso, los usa al instante. Si el form es **multi-paso** (los dropdowns aparecen más adelante), el comparador **avanza los pasos** igual que Envío de Leads: completa los campos requeridos de cada paso con valores sintéticos (selects: primera opción válida; textos: dato dummy; checkboxes/radios: los marca) **sin tocar** region/city/dealer, aprieta *Siguiente/Next*, y **recién empieza a comparar cuando aparece el nivel más alto que elegiste** (region si la activaste, si no city, si no dealer). Nunca envía el formulario. Si el form se traba (un campo requerido que no reconoce), lo detecta y corta en vez de quedar en loop.
>
> Importante: activá **solo los niveles que el form realmente tiene**. Si un form tiene `city + dealer` pero no `region`, dejá **region apagado** — si no, cada fila fallará buscando una región inexistente.

**Estados del reporte** (colores en el Excel):

| Estado | Color | Qué significa |
|---|---|---|
| **PASS** | verde | El dealer/combinación está como debe (o correctamente ausente en modo Excluir). |
| **FAIL** | rojo | No está cuando debía (Incluir) o está cuando no debía (Excluir). |
| **MISSING** | violeta | Está declarado en tu Excel pero **no se encontró en el form** — a diferencia de FAIL (que sí está, pero algo no coincide), acá directamente no apareció. |
| **EXTRA** | amarillo | Aparece en el form pero **no está declarado en el Excel** (por su combinación región/ciudad). |
| **DUPLICADO** | naranja claro | Aparece **más de una vez** en el mismo dropdown del form. |
| **OCULTO** | naranja | Está en el form pero declarado **solo en filas que no se ven** del Excel (ocultas o filtradas) — todo lo relacionado con filas/columnas no visibles se marca en naranja. |
| **NOTA** | celeste | Mismo dealer, el nombre difiere solo en **detalles menores** (mayúsculas, apóstrofes/comillas, guiones, paréntesis, sufijos tipo `(1000km)`). Cuenta como OK, con el disclaimer en la columna **"Nota Nombre"**. |

> **FAIL, MISSING, EXTRA y DUPLICADO son todos fallos del chequeo**: los cuatro significan que el form no coincide con lo declarado en el Excel. El Resumen los suma en un único **`🔴 FAIL (total)`** para que se lea de una si la corrida está bien o mal, con el desglose por tipo indentado abajo. Cada fila conserva igual su etiqueta y su color en la hoja de resultados, porque el tipo de fallo es justo lo que te dice qué ir a mirar (falta / sobra / está repetido).
>
> **OCULTO y NOTA quedan fuera de ese total**, en una sección aparte del Resumen ("No cuentan como fallo del form"): OCULTO es un dealer correcto cuya fila del Excel está oculta o filtrada —o sea, un problema del Excel, no del form— y NOTA es un dealer que **sí está**, solo escrito distinto en detalles menores.

> **Columnas "Posición Dealer" / "Posición Ciudad".** El reporte no solo dice si el dealer/ciudad está bien cargado: también anota en qué lugar del `<select>` real aparece (1º, 2º, 3º…), para comparar contra el orden que esperabas en el Excel. Y el reporte en sí se ordena por el **orden real en que las ciudades aparecen en el dropdown del form** (agrupadas por región), no por el orden de las filas del Excel de origen — queda mucho más fácil de leer.

> **Reintento automático si el form no cargó bien.** Si al abrir el form aparece un mensaje de error de carga (el widget no terminó de inicializar), la app recarga y reintenta hasta 2 veces (esperando 4s y después 8s) antes de dar la fila por perdida; si sigue sin cargar, la omite y lo avisa en el reporte.

> **Nombres con caracteres especiales.** El matching tolera diferencias de puntuación y espaciado: `DANTE D'AMICO S.A. - MATADEROS` matchea con `DANTE D AMICO S.A. – MATADEROS`, y `HCH S.A. - RPM` con `HCH S.A. (RPM)`. Cuentan como PASS con **NOTA**. Lo que **sí** da error es contenido de más o de menos (ej. "Pepito" vs "Pepito Hernández").

> **Filas que no se ven: ocultas vs filtradas.** El Excel a veces viene con filas que no se ven. La app distingue las dos causas y lo aclara en el reporte:
> - **🔎 Filtradas** — escondidas por un **AutoFilter activo** (guardaste el Excel con un filtro aplicado); reaparecen si sacás el filtro.
> - **🙈 Ocultas** — escondidas **a mano** (fila oculta manualmente), sin filtro de por medio.
>
> En la hoja **Resumen** del reporte van en secciones separadas con sus números de fila, y en modo Excluir cada fila afectada dice si está *FILTRADA (AutoFilter)* u *OCULTA (a mano)*. (Los filtros de Excel esconden filas, no columnas; por eso las columnas que no se ven siempre son "ocultas".)

**Evidencia de exclusión (modo Excluir + capturas).** Para probar que un dealer NO está, la app **despliega el dropdown correspondiente dentro del form** (convierte el `<select>` en lista abierta, ya que el popup nativo no es fotografiable) y saca la captura. Se abre el **primer nivel de la cadena que falta**: si la región no está → dropdown de Regiones; si la región está pero la ciudad no → dropdown de Ciudades; si ambas están y el dealer no → dropdown de Dealers. Si el dealer está cuando no debía, aparece **resaltado en amarillo**. Cada captura lleva arriba un banner conciso: URL landing, URL form, **Revisado:** Región · Ciudad · Dealer, y **Estado:** PASS/FAIL con el motivo.

### El modal del Comparador

La comparación corre dentro de un modal que bloquea la ventana de atrás:

![Modal del Comparador](docs/screenshots/18_modal_comparador.png)

- **Comparando dealers… / país**: sobre qué mercado corre.
- **Barra de progreso** sobre el total.
- **Línea de estado**: la combinación exacta en curso → `Región: CABA · Ciudad: MATADEROS · Dealer: DANTE D'AMICO S.A.` (los niveles activos, form por form).
- **Resumen final**: PASS/FAIL bien grande, más EXTRA/DUPLICADO/OCULTO/NOTA si los hay, el total chequeado y un veredicto (`✓ Todo OK` o `⚠ N con problemas`).
- **Detener**: pide **confirmación** antes de cortar (igual que la ✕ de cerrar). Como el Excel se guarda al terminar la Fase 1 de cada form, si frenás en la Fase 2 (capturas) el reporte igual queda.

Mientras corre, la ventana de atrás queda bloqueada (igual que en Envío de Leads):

![Modal del Comparador sobre la app](docs/screenshots/19_modal_comparador_sobre_app.png)

### 🔁 Reintentar Fallidos

Al lado de **EJECUTAR** está el botón **REINTENTAR FALLIDOS**: re-chequea únicamente las filas que quedaron en **FAIL** o **MISSING** en la última corrida, sin correr todo el Excel de nuevo.

- Solo funciona sobre la corrida que acabás de hacer en esta misma sesión — necesita la carpeta/reporte original en memoria; si cerraste y volviste a abrir la app, corré la comparación completa de nuevo.
- Actualiza el **mismo Excel** de resultados (no genera uno aparte) y reemplaza solo las capturas de las filas reintentadas.
- Trata FAIL y MISSING como el mismo tipo de fallo a los fines del reintento: cualquiera de los dos entra.

---

## Pestaña: Revisión Masiva (sin envío)

> ⚠️ **Esta pestaña todavía debe testearse al 100% para verificar su correcto funcionamiento.**
> Se validó el flujo principal sobre Perú (2 URLs, PASS), pero **falta cubrir el resto de los
> mercados, el modo paralelo, "solo fails", la sincronización con la matriz y los reportes
> consolidados**. Tratá sus resultados como orientativos hasta terminar esa validación.

Recorre en masa el Excel maestro de forms (`GM Forms - <año>.xlsx`) y verifica, **sin enviar
ningún lead**, que cada URL responda bien y que el formulario esperado esté realmente inserto
en la landing. Rellena solo un par de campos para comprobar que el form es interactivo.

**Paso a paso:**

1. **MERCADOS**: tildá los países a revisar (las tarjetas con el código: AR, BR, PE…).
2. **SELECCIONAR EXCEL DE FORMS**: por defecto toma `data/GM Forms - 2026.xlsx` si existe;
   si no, buscalo con **Buscar archivo**.
3. **CONFIGURACIÓN DE COLUMNAS**: los nombres de las columnas del Excel maestro. Por defecto
   `SEGMENTO`, `ESTADO`, `URL LIVE`, `URL SECURE`.
4. Opciones: **tomar capturas**, **borrar comentarios**, **solo fails** (reusa los PASS de la
   corrida anterior) y **ejecución en paralelo** (un navegador por mercado).

Las filas con `ESTADO` en **OFF** se saltean y quedan marcadas como `SKIPPED` en gris.

**Qué devuelve** — en `resultados/resultado_urlsinsertas/`, un Excel consolidado más uno por
mercado (`resultadoMasivo_<País>/`) con las columnas:

| Columna | Qué informa |
|---|---|
| `currentUrl` | URL final tras redirecciones |
| `LandingStatus` | HTTP de la landing (PASS / FAIL / redirect) |
| `Secure_Inserted` | URL del form realmente encontrada en la landing |
| `Excel==Inserted?` | Si el form inserto coincide con el del Excel |
| `Displayed?` | Si el formulario se pudo rellenar (es interactivo) |
| `statusInserted` | HTTP de la URL secure del Excel |
| `formsCount` | Cuántos iframes de form GM hay en la página |

> Esta pestaña trabaja **solo con el formato landing + form**. Las URLs sueltas (formulario
> standalone, sin landing donde esté inserto) no aplican acá: para ésas usá Envío de Leads.

---

## Estructura de carpetas

Todo el código cuelga de un único paquete `osocio/`:

```
run.py                     punto de entrada unico
osocio/
  core/                    motor de llenado de formularios
    form_filler/           BaseFormFiller partida en mixins por responsabilidad
    browser/               acciones sobre el navegador
  interface/               la UI, una pestaña por archivo
  validation/              motor de la pestaña Validación de Campos
  providers/               BrowserStack (iPhone, Android y Mac); LambdaTest queda hasta retirarlo
  utils/                   rutas, datos, drivers, programación, scroll dinámico
  forms/                   runner compartido de los países
  autonomous_runner.py     el programador que corre en background
tests/                     503 tests
docs/                      documentación
Asset/                     iconos e imágenes que se empaquetan en el .exe
```

Las que la app crea y llena sola (no se versionan):

- **`data/`** — Excels de entrada por país. Los generás desde la pestaña "Generar Excels con Datos".
- **`json/`** — configuración persistente. Ver [la sección de abajo](#qué-hay-adentro-de-json-no-la-borres).
- **`drivers/`** — drivers de navegador. Los descarga y actualiza la app sola.
- **`temporales/`** — logs y respaldos de tus Excels antes de modificarlos.
- **`resultados/`** — **todo** lo que la app produce, en subcarpetas:

  ```
  resultados/
    screenshots_<Pais>/        capturas del envío de leads
    resultados_<Pais>.xlsx     el Excel de resultados (BrowserStack: …_<Pais>_BS_iPhone1.xlsx, …_BS_Mac1.xlsx)
    dealers/                   reportes del Comparador de Dealers
    resultado_urlsinsertas/    reportes de Revisión Masiva
  ```

## Qué hay adentro de `json/` (no la borres)

Es la memoria de la app: sin esta carpeta, la app abre pero **no sabe cómo llenar los formularios**. Se divide en dos grupos.

**1. Conocimiento de los formularios — la app no funciona sin esto.** Viaja dentro del portable y del ZIP, y es lo que hace que el `.exe` sirva apenas lo abrís:

| Archivo | Para qué sirve |
|---|---|
| `field_validation_rules.json` + `field_validation_rules_<país>.json` | Las reglas de la pestaña **Validación de Campos** (regex, largos, mensajes de error esperados, dependencias). Una por país, más la general. |
| `ids_dinamicos.json` | Campos que hay que llenar con un valor fijo tuyo y no con un dato aleatorio (ej. "Número de contrato" = `324` en Argentina). Admite varios valores por campo (rota al azar). Se administra desde el botón **⚙ IDs Dinámicos** de Envío de Leads — no hace falta editarlo a mano. |
| `fixed_field_mappings.json` | Mapeos fijos de campo → valor, para formularios que necesitan siempre lo mismo. |
| `nuevos_campos_<país>.json` | Campos extra que aparecieron en el form de ese país y no estaban en la configuración base. Se ven en la solapa **Campos detectados** de ⚙ IDs Dinámicos, donde les podés asignar valor. |

**2. Tu configuración personal — se regenera sola.** Si borrás alguno, la app lo vuelve a crear vacío la próxima vez. **Ninguno de estos entra en el portable**, a propósito (así el ZIP que le pasás a otro no se lleva tu email, tu access key ni tus horarios):

| Archivo | Qué guarda |
|---|---|
| `config_global.json` | Email destinatario, dispositivos tildados y todas tus preferencias de la UI. **No guarda credenciales de BrowserStack** (ésas van en `browserstack_credentials.txt` o en variables de entorno). Puede tener `"browserstack": {"max_paralelo": N, "local": true, "local_identifier": "X"}` (túnel para la VPN). Está en `.gitignore`: nunca se sube ni se distribuye. |
| `programacion_test.json` | El calendario semanal de la pestaña Programación de Tests. |
| `scheduler_triggered.json` | Marca qué horarios ya se dispararon hoy (para no repetir una corrida). |
| `dealer_comparator_settings.json` | Los presets guardados del Comparador de Dealers, por país. |
| `ejecutor_autonomo.log` | Log del modo autónomo (`python run.py --autonomous`). Basura regenerable. |

## Drivers de navegador (se actualizan solos)

Los drivers viven en `drivers/` (junto al proyecto, o junto al `.exe` al compilar), pero **no se versionan en el repo ni se reemplazan a mano**: los gestiona `osocio/utils/driver_updater.py`.

**Qué pasa al abrir la app:**

1. Compara el major del navegador instalado contra el `--version` del driver que está en `drivers/`. Es un chequeo **offline** y cacheado contra el `mtime` del `.exe`, así que en el caso normal cuesta ~1 ms y no toca la red.
2. Si el driver está al día, la app abre derecho: no aparece ninguna ventana extra.
3. Si quedó desfasado o falta, se abre una ventana de progreso con una fila por driver (versión, estado y barra de descarga) y se baja el correcto. Al terminar se cierra sola.

**Botón "Actualizar drivers" (barra superior):** fuerza el chequeo en el momento. A diferencia del arranque, la ventana se muestra **siempre** y **siempre contesta**: si no había nada que hacer dice *"Todo al día: no había nada que actualizar"*, y si actualizó algo dice qué. También ignora el caché semanal de geckodriver: si alguien aprieta el botón espera un chequeo de verdad, no la respuesta guardada de hace tres días. Sirve sobre todo para el caso que el arranque no puede cubrir — que el navegador se autoactualice con Osocio ya abierto — sin tener que cerrar y volver a abrir.

**De dónde sale cada driver:**

| Driver | Fuente | Criterio |
|---|---|---|
| `chromedriver.exe` | Chrome for Testing | La build de Chrome instalada; si esa build puntual no está publicada, la última del mismo major |
| `msedgedriver.exe` | `msedgedriver.microsoft.com` | `LATEST_RELEASE_<major>` del Edge instalado |
| `geckodriver.exe` | Releases de `mozilla/geckodriver` | Último release (geckodriver versiona aparte de Firefox) |

**Detalles que importan:**

- Solo se gestionan los drivers de los navegadores **realmente instalados**. Si no hay Firefox en la PC, no se baja geckodriver.
- geckodriver no se puede deducir de la versión de Firefox, así que se consulta a lo sumo **una vez por semana**. El resultado queda cacheado en `json/driver_check.json` (no se versiona).
- Las **corridas autónomas** (`run.py --autonomous`, las que dispara el Programador de tareas) hacen el mismo chequeo **sin ventana**: se actualiza en silencio y queda en `temporales/runtime.log`. Antes, un salto de major de Chrome dejaba fallando todas las corridas programadas hasta que alguien lo notaba.
- **Nada de esto puede romper el arranque.** Sin internet, con el proxy bloqueando o con el driver en uso, se loguea el error y la app abre igual con el driver que ya tenía. La ventana además tiene un botón "Omitir y abrir la app".
- La verificación TLS va **activada**: `run.py` inyecta `truststore`, así que en oficinas con proxy que inspecciona TLS (Netskope/Zscaler) Python confía en el mismo certificado que ya confía Windows. No hay ningún `verify=False`.

> Si el navegador se actualiza **con Osocio ya abierto**, la corrida puede fallar con "Driver desactualizado". Apretá **Actualizar drivers** en la barra superior (o cerrá y volvé a abrir la app).

## Build portable

```powershell
.\build.bat
```

Genera **solo la carpeta portable**:

- `dist/OsocioFormAutomation_portable/` — con el `.exe` adentro más `data/`, `drivers/`, `json/`, `resultados/` y `temporales/`. Se abre con `Abrir_Osocio_Form_Automation.bat`.
- `dist/OsocioFormAutomation_portable.zip` — la misma carpeta comprimida, para mandarla de una.

**Qué NO viaja en el portable:**

- **Ningún Excel de datos**, salvo `data/Field_Validation_URLs.xlsx` (la pestaña de Validación de Campos lo espera ahí). Los Excels de leads los genera la propia app desde "Generar Excels con Datos", el Excel matriz de Revisión Masiva lo elige el usuario, y los listados de dealers son datos reales de clientes.
- **Ningún resultado, captura ni reporte** de la PC donde se compiló: `resultados/` y `temporales/` se crean **vacías** (con sus subcarpetas adentro).
- El estado local del scheduler (`programacion_test/leads/masivo.json`, `scheduler_triggered.json`), `dealer_comparator_settings.json` y `config_global.json`.

Los **drivers sí viajan** (`chromedriver`, `geckodriver`, `msedgedriver`): `build.bat` los actualiza justo antes de empaquetar, así el portable sale con los que corresponden. Si igual quedan desfasados en la PC de destino, el portable los actualiza solo al abrirse.

### Un solo `.exe` (modo onefile)

El build se hace en modo **onefile**: el portable tiene **un único `OsocioFormAutomation.exe`**
con todas las librerías comprimidas adentro. No hay carpeta `_internal/` con archivos sueltos
al lado.

En julio 2026 se había pasado a *onedir* (el `.exe` + una carpeta `_internal/`) porque en onefile
el ejecutable **descomprime todo a `%TEMP%\_MEIxxxxx` en cada arranque**, y eso hacía que la app
tardara unos segundos más en abrir (onedir mostraba la ventana en ~3 s). Se volvió a onefile en
agosto 2026: la carpeta `_internal/` confundía al entregar la app y se rompía si alguien copiaba
solo el `.exe`. Se acepta el arranque más lento a cambio de repartir un archivo.

**Igual el `.exe` no va solo:** necesita `data/`, `json/`, `drivers/` y las carpetas de salida al
lado. Lo que se entrega es la carpeta portable (o su `.zip`), no el `.exe` suelto.

> **Ojo:** el `.exe` del portable se compila desde el código fuente **en el momento del build**. Si cambiás código, tenés que volver a correr `build.bat` para que el portable lo tome — abrir el `.exe` viejo sigue ejecutando la versión anterior. Para probar cambios al toque, corré `python run.py` desde la carpeta del proyecto.

`osocio/providers/browserstack/` va empaquetado por PyInstaller **adentro del `.exe`**, no como carpetas sueltas al lado — no hace falta copiarlos a mano.

El portable arranca siempre limpio: sin schedule activo, sin configuración personal del Comparador Dealers, y sin `config_global.json` (evita llevarse el email del destinatario de la PC donde se compiló).

## Seguridad — credenciales

- `browserstack_credentials.txt` y `json/config_global.json` están en `.gitignore` — nunca se suben al repositorio. (`config_global.json` guarda el email destinatario y tus preferencias de UI; **no** guarda la access key.)
- El build portable tampoco los incluye (ver arriba).

**Quién puede correr en BrowserStack:** cualquier persona **invitada a la organización de BrowserStack** (el plan Automate incluye usuarios ilimitados). Cada una usa **su propio** usuario y access key —se ven en *Account → Settings* de BrowserStack— y todas comparten las sesiones en paralelo del plan. No compartas una misma key entre varias personas. Las corridas de todos caen en el mismo proyecto del dashboard (*Osocio Form Automation [Local]*).

Las credenciales de BrowserStack se buscan **en este orden**:

1. **Variables de entorno** (recomendado): así la access key no queda escrita en claro en un archivo del disco.
   ```powershell
   setx BROWSERSTACK_USERNAME    "TU_USUARIO"
   setx BROWSERSTACK_ACCESS_KEY  "TU_ACCESS_KEY"
   ```
   Hay que **reabrir la terminal o la app** (si usás VS Code, VS Code entero) para que `setx` tome efecto. Si solo una de las dos está definida, se ignora el entorno y se pasa al archivo.
2. **`browserstack_credentials.txt`** en la raíz del proyecto (o al lado del `.exe`):
   ```
   username=TU_USUARIO
   access_key=TU_ACCESS_KEY
   ```
   o cargalas directo desde la app (panel **CREDENCIALES BROWSERSTACK** en la pestaña Envío de Leads, ver arriba). Si el archivo quedó con la plantilla (`TU_USUARIO`), la corrida avisa que hay que completarlo.

> Si usás el archivo, **no compartas la carpeta portable con el archivo lleno**: `build.bat` genera una plantilla vacía, pero si lo completaste ahí adentro viaja con la carpeta.

---

## Cómo colaborar

`main` está protegida: todo cambio entra por Pull Request.

El detalle —permisos, flujo con y sin acceso de escritura, convención de commits y las
reglas que los tests hacen cumplir— está en [CONTRIBUTING.md](CONTRIBUTING.md).
