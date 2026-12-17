# Informe de evolución de Osocio

**Repositorio:** [ElianZas2-MRM/Ocioso_Update](https://github.com/ElianZas2-MRM/Ocioso_Update)  
**Fecha de corte:** 15 de diciembre de 2026  
**Alcance:** primer commit, estado de `main` en GitHub y los 10 PRs cerrados más recientes consultados (#50–#59).

## Resumen ejecutivo

Osocio no empezó como un proyecto vacío: desde su primer commit ya era una aplicación de escritorio en Python que automatizaba formularios de varios países con Selenium, recibía datos desde Excel, ofrecía una interfaz administrativa y guardaba resultados y capturas. También documentaba una ejecución programada.

La evolución principal fue pasar de esa aplicación organizada en carpetas raíz a un producto más modular y operativo: motor común, adaptadores para navegadores y dispositivos en la nube, configuración por mercado, QA sin envío de leads, pruebas automatizadas, documentación y empaquetado. Los PRs recientes muestran una etapa de consolidación: evitar falsos errores o envíos no deseados, mejorar la entrada al formulario y hacer más clara la operación.

## Alcance y fuentes

- **Inicio:** commit [`d66c8e7`](https://github.com/ElianZas2-MRM/Ocioso_Update/commit/d66c8e776ac6113cb3476412640d6ca4c955bcf2), “Primer commit”, del 25 de junio de 2026.
- **Último `main` observado en GitHub:** commit [`5ba8446`](https://github.com/ElianZas2-MRM/Ocioso_Update/commit/5ba8446795714429ea29991d32e71ec7768bed2f), merge del PR #59, del 19 de noviembre de 2026.
- **PRs:** los 10 PRs cerrados más recientes, #50–#59. Nueve se integraron; el #51 quedó cerrado sin merge y no forma parte del estado de `main`.
- **Documentación del proyecto:** [`README.md`](../README.md), [`arquitectura.md`](./arquitectura.md) e [`historial anterior`](./README_HISTORIAL_ANTERIOR.md).

### Diferencia entre `main` remoto y la copia local

La copia local revisada tiene un commit posterior al `origin/main` de GitHub y también cambios sin commit. Por eso, este informe separa el estado publicado en GitHub de los cambios en desarrollo local. Entre estos últimos está el trabajo de GM Wrapped para Colombia y Ecuador; no debe interpretarse como parte del PR #59 ni como una versión ya publicada.

## Cómo empezó

El README del primer commit describía:

- Automatización de formularios para varios países mediante Selenium.
- Ejecución desde `python run.py` con una interfaz de escritorio.
- Carga y edición de Excels de datos, ejecución de formularios y consulta de resultados y capturas.
- Un ejecutor autónomo y programación de pruebas.
- Módulos de lógica, formularios, interfaz, datos, utilidades y validación en carpetas de nivel raíz.
- Uso de drivers locales de navegador.

En otras palabras, la propuesta central ya estaba definida: preparar datos, completar formularios y revisar el resultado desde una app de escritorio. La evolución posterior amplió su arquitectura, cobertura de plataformas, controles de operación y herramientas de QA.

## Estado actual de `main` en GitHub

La documentación actual describe una app Windows de Tkinter que conserva el motor común y admite distintos caminos de ejecución: interfaz, ejecución por país, programación autónoma y BrowserStack. El código está agrupado bajo `osocio/`, con responsabilidades diferenciadas:

- **Motor:** `osocio/core/`, con `BaseFormFiller` y lógica separada por tareas, como navegación, desplegables, checkboxes, reglas por mercado e integración AEM.
- **Interfaz:** `osocio/interface/`, con envío de leads, generación de Excels, configuración y herramientas de QA.
- **Dispositivos:** `osocio/providers/browserstack/`, para ejecuciones en iPhone, Android y Mac; el iPhone usa además controles nativos de iOS por las limitaciones de Safari con iframes.
- **Configuración:** `json/` y archivos de datos por mercado para mapeos y reglas de campos.
- **QA:** validación de campos y comparación de dealers, separadas del flujo que envía leads.
- **Calidad y distribución:** suite de pruebas, documentación técnica y build portable. El PR #57 centralizó la versión visible como **3.1** y anunció el tag/release `v3.1`.

La documentación actual también indica que BrowserStack reemplazó a las integraciones antiguas de LambdaTest y que la app administra los drivers locales al iniciar.

## Comparación resumida

| Área | Inicio | Estado descrito en `main` |
|---|---|---|
| Organización | Carpetas de aplicación en la raíz (`core/`, `forms/`, `interface/`, `utils/`, `validation/`). | Paquete `osocio/` con capas de motor, interfaz y proveedores, además de `tests/` y `docs/`. |
| Automatización | Selenium, formularios de varios países y flujo lanzado desde la app. | Motor común para navegadores locales y BrowserStack, reglas por mercado y soporte de formularios con estructuras distintas. |
| Datos | Excel como entrada y resultados/capturas como salida. | Configuración persistente por mercado, mapeos de campos, resultados y herramientas para validar datos y dealers. |
| Operación | Interfaz administrativa y programación ya estaban presentes. | Varios modos de ejecución, controles de detención, estado de resultados más preciso y mejor feedback visual. |
| QA | Existía una carpeta de validación en la estructura inicial. | Validación de campos y comparación de dealers están documentadas como flujos de verificación que no envían leads. |
| Distribución | Drivers locales y ejecución desde el entorno Python. | Build portable documentado, versión centralizada y actualización de drivers locales al iniciar. |

## Evolución reciente: PRs #50–#59

| PR | Estado | Aporte integrado |
|---|---|---|
| [#50 — Scroll en páginas cortas](https://github.com/ElianZas2-MRM/Ocioso_Update/pull/50) | Merged | Ajustó el área de scroll para que un panel cuyo contenido cabe en pantalla no se desplace dejando espacio vacío. |
| [#51 — Progreso visual, iteración anterior](https://github.com/ElianZas2-MRM/Ocioso_Update/pull/51) | Cerrado, no merged | Proponía spinner, barras y cronómetro. Es una iteración anterior de la mejora que terminó integrada mediante el PR #52. |
| [#52 — Progreso visual](https://github.com/ElianZas2-MRM/Ocioso_Update/pull/52) | Merged | Incorporó spinner, barra redondeada y cronómetro en envío de leads, chequeo masivo y comparación de dealers. |
| [#53 — Comparador de dealers](https://github.com/ElianZas2-MRM/Ocioso_Update/pull/53) | Merged | Separó con más claridad el Excel de los formularios y la matriz de dealers, y ordenó las opciones de configuración. |
| [#54 — Detener de verdad](https://github.com/ElianZas2-MRM/Ocioso_Update/pull/54) | Merged | Hizo que “Detener” llegue al motor: se frena antes de pulsar Enviar y no se procesan las filas restantes. Incluye navegadores y BrowserStack. |
| [#55 — Alternativas de CTA](https://github.com/ElianZas2-MRM/Ocioso_Update/pull/55) | Merged | Si un camino de CTA desde una landing no llega al formulario, vuelve a la landing y prueba otras opciones con un límite de intentos. |
| [#56 — Detección de formulario](https://github.com/ElianZas2-MRM/Ocioso_Update/pull/56) | Merged | Evitó confundir un pixel publicitario que contiene la URL del formulario en sus parámetros con el formulario real; reinicia la búsqueda desde la landing. |
| [#57 — Versión 3.1](https://github.com/ElianZas2-MRM/Ocioso_Update/pull/57) | Merged | Centralizó `VERSION = "3.1"` y la mostró en el título de la ventana y el menú lateral. |
| [#58 — IDs y campos](https://github.com/ElianZas2-MRM/Ocioso_Update/pull/58) | Merged | Añadió a la configuración de Chile campos dinámicos como tipo de empresa, tamaño de flota, fecha y requerimiento de compra. |
| [#59 — Ajustes de dealers y envío](https://github.com/ElianZas2-MRM/Ocioso_Update/pull/59) | Merged | Evitó convertir un lead ya confirmado por la thank-you page en error si falla una captura posterior. También mejoró la clasificación del Comparador de Dealers para distinguir OK, avisos y errores. |

## Qué revela esta etapa

1. **La confiabilidad del envío se volvió prioritaria.** Los PRs #54, #56 y #59 protegen momentos delicados del flujo: detener antes del envío, identificar el iframe correcto y conservar el éxito cuando el lead ya fue confirmado.
2. **La navegación se adapta a sitios reales, no solo a selectores ideales.** El PR #55 contempla que una landing ofrezca caminos distintos y que algunos no lleven al formulario.
3. **La lógica se vuelve más configurable por mercado.** El PR #58 incorpora campos sin obligar a codificar cada valor dentro del motor.
4. **La experiencia de operación acompaña al motor.** Los PRs #50, #52 y #53 mejoran desplazamiento, progreso y selección de archivos.
5. **La validación de resultados es más precisa.** El PR #59 distingue errores de ejecución de fallos posteriores a un envío que ya se confirmó.

## Trabajo local que todavía no figura en esos PRs

Al momento de revisar la copia local, hay cambios sin commit relacionados con GM Wrapped. Ese trabajo busca detectar el formulario por URL, priorizar datos de Excel, usar fechas configuradas cuando falten datos, seleccionar la ubicación y dar soporte al recorrido nativo de iPhone. Es una línea de desarrollo posterior al historial de PRs revisado y debe documentarse aparte cuando se publique.

## Conclusión

Osocio pasó de una primera app de automatización multi-país con Selenium y Excel a una plataforma de escritorio más modular, con ejecuciones locales y en dispositivos de nube, reglas configurables, herramientas de QA y controles más seguros para operar formularios reales. El cambio no fue reemplazar la idea original, sino robustecerla: hoy el proyecto se ocupa de elegir correctamente el formulario, completar cada mercado, distinguir éxito real de problemas de evidencia y dar al usuario más control durante la ejecución.

Este informe detalla los PRs #50–#59; no pretende resumir individualmente los PRs anteriores. Para una cronología completa, el historial y los commits previos requerirían un análisis adicional.
