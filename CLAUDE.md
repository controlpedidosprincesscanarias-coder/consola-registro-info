# CLAUDE.md — Consola Registro Info SAP (TARIFA Finder)

> **Autoría:** la idea y el desarrollo de la aplicación, incluidas sus pruebas, son de **Víctor Alejandro Martín Andrade**, para el Departamento de Central de Compras de Princess Hotels en Canarias. Ver `AUTORIA.md`.

Instrucciones para Claude Code en este repositorio. Responde siempre en **español**.

## Qué es
App de escritorio para Windows (Python + Tkinter) de la Central de Compras: prepara las tarifas de los proveedores y genera los **Registros de Información de compras de SAP (RINFO)** a partir de la tarifa y del «Purchasing Info Records» descargado de SAP. Mantiene también los listados de artículos DALI y de materiales SAP. Ventana «CREACIÓN REGISTRO INFO SAP»; ejecutable `TARIFA_Finder.exe`.
- **Numeración de las acciones (v10.2.86, petición de Víctor, 20 nov 2026):** los botones van del 1 al 6 (el 7, RINFO exprés, llegó en la v10.4.06). Antigua → nueva: 1 → 1, 3 → **2**, 4 → **3**, 6 → **4**, 8 → **5**, 7 → **6**; la 5 («Abrir archivo última TARIFA procesada», sin uso) se quitó (y con ella `_abrir_resultado`). La **Acción 4** (antes 6) sale sombreada mientras no haya tarifas [INCOMPLETO] en TARIFAS: `interfaz._refrescar_btn_incompletos` con `app/comun/incompletos.py` (al cambiar de proyecto o de TARIFA, al terminar una TARIFA y cada 10 s, `_vigilar_incompletos`). Los textos que ve el usuario y el manual usan ya la numeración nueva; **los métodos conservan su nombre** (`_accion_3_guiada`, `_crear_registro_sap`, `AccionAsignarSap`…) y los nombres internos `accion2/3/4` del envío a la web no cambian (son contrato con Catálogo Asignaciones). **En el historial, en `docs/FUNCIONAMIENTO.md` y en los comentarios del código anteriores a la v10.2.86, «Acción N» es la numeración antigua** (tabla de equivalencias al principio de `docs/FUNCIONAMIENTO.md`); este archivo usa la nueva. Pruebas: `tests/test_renumeracion_acciones.py`.
- **Compilación en GitHub** (desde nov 2026, como el Organizador): `.github/workflows/compilar.yml`, **solo a mano** desde la pestaña Actions («Compilar Consola Registro Info»). Corre en Windows y hace esto:
  1. Calcula la versión.
  2. Pasa las pruebas.
  3. Compila con `build_exe.py`, que llama a PyInstaller con `--onefile --windowed` y genera `dist/TARIFA_Finder.exe` con su `.sha256`.

  Tiene dos destinos:
  - «solo-descarga»: el `.exe` queda como descarga del propio workflow.
  - «borrador»: además crea una Release en **borrador**, con las novedades generadas a partir de los PR. Se publica a mano con «Publish release».

  Nunca publicar una Release directamente desde el workflow ni lanzarlo al subir código. (v10.4.76) Las acciones de los workflows van **fijadas por su commit** (la versión, en el comentario; lo vigila `tests/test_workflows.py`): para subir una, poner el commit de la nueva. **Firma del `.exe`**: si existen los secretos `FIRMA_PFX_BASE64` (certificado `.pfx` en base64) y `FIRMA_PFX_CLAVE`, se firma con `signtool` antes de calcular el `.sha256`; sin ellos, sin firmar como hasta ahora. Dependencias de la compilación: `compilacion/requisitos.txt`, **con versiones fijas** (las de la v10.2.70): para subir una, cambiarla allí y probar el `.exe` de una compilación «solo-descarga» antes de publicar.
- **Versión automática** (`compilacion/version.py`, pruebas en `tests/test_version.py`):
  - La versión de cada compilación es la última Release ya creada (también los borradores) **+2**, siempre par y con el último número de **dos cifras** como mínimo: 10.4.00 → 10.4.02 … 10.4.98 → 10.4.100.
  - **Salto de versión** (petición de Víctor, 23 nov 2026: «la siguiente versión sumamos dos al del centro y 0 al final, v 10.4.00»): si `APP_VERSION` de `tarifa_app.py` es **mayor** que todas las Releases, se usa tal cual. Así, tras la v10.2.100 la siguiente compilación es la **v10.4.00** (`APP_VERSION = "v 10.4.00"`). Para el próximo salto, poner la nueva en `APP_VERSION` (p. ej. `"v 10.6.00"`). `actualizaciones.notas_de_version` busca la etiqueta con las cifras tal cual (`v10.4.00`, no `v10.4.0`).
  - Se escribe en la copia que se compila, así que el `.exe` la muestra y la Release lleva esa etiqueta (`v10.2.38`). El workflow **no** sube ese cambio al repositorio: las versiones publicadas quedan en las etiquetas de las Releases.
  - El campo «version» del workflow permite forzar otra (por ejemplo, 10.6.00); tiene que ser mayor y par.
  - `APP_VERSION` (formato `"v X.Y.Z"`) sigue en `tarifa_app.py`, que es de donde lo leen el workflow, `_bat_helper.py` y `build_exe.py`.
- **Compilación local** (en Windows, si hace falta): `COMPILAR_TARIFA.bat` → `build_exe.py`. Ya no hace falta para poner la versión. El `.spec` lo genera PyInstaller y no se sube.
- **Actualizaciones automáticas** (desde nov 2026; lógica en `app/comun/actualizaciones.py`, ventana en `app/ui/ventana_actualizacion.py`, pruebas en `tests/test_actualizaciones.py`). Cada compañero tiene su propia copia del `.exe` en su PC.
  1. Al arrancar, en segundo plano y sin iniciar sesión, se consulta `releases/latest`. Los borradores no salen ahí, así que una versión no llega a nadie hasta que se pulsa «Publish release».
  2. Si hay una más nueva, se avisa con las novedades. «Actualizar ahora» descarga `TARIFA_Finder.exe` a la **misma carpeta** (`.nuevo.exe`) y comprueba el SHA-256 con el `.sha256` publicado: sin `.sha256` o con hash distinto no se instala.
  3. Después renombra el `.exe` en uso a `.anterior.exe`, coloca el nuevo, lo abre con el entorno de PyInstaller limpio (`entorno_limpio`) y cierra el viejo.
     En una unidad de red (G:) Windows no deja renombrar el `.exe` abierto ([WinError 32], 13 nov 2026): `sustituir_exe` lanza `ExeEnUso` sin tocar nada y `sustituir_al_cerrar` lanza oculto un `.cmd` de `%TEMP%` que espera a que se cierre la Consola, mueve `.nuevo.exe` sobre el `.exe`, lo abre y se borra solo (espera con `ping`, no con `timeout`, que sin consola no espera).
  4. Al arrancar, la versión nueva borra el `.anterior.exe` y lo dice en la consola. Si aún está en uso, lo reintenta cada 10 s, hasta 6 veces.

  5. (v10.4.22, petición de Víctor, 2 dic 2026) El aviso **prevalece**: siempre delante y modal (`VentanaActualizacion`, `al_cerrar`; «Más tarde» devuelve el control a la ventana modal anterior), y mientras hay versión nueva la ventana de elegir tarifa no sale (`_estado_actualizacion`, `_abrir_seleccion_si_procede`, `_tras_aviso_actualizacion`; si ya estaba abierta, se cierra y se aplaza). Pruebas: `tests/test_actualizacion_por_delante.py`.

  Un 404 (ninguna Release publicada) no es un error. Desde el código (`python tarifa_app.py`) nunca se actualiza. **El repositorio tiene que seguir siendo público** y no se borran ni se renombran Releases sin que Víctor lo confirme, igual que en el Organizador.
- **Datos:** carpeta de proyecto en la unidad de red (`TARIFAS/`, `RECURSOS/`), elegida en la app y guardada en `tarifa_config.json`, junto al `.exe` o al script. Ese archivo **no se sube nunca** (está en `.gitignore`).
- **Catálogo Asignaciones** (repo `dali-sap-articulos-app`): antes de algunas acciones se descarga su catálogo a través del Worker `DALI_APP_API_BASE` (`app/principal/catalogo_dali.py`), con el usuario y la contraseña de cada persona.
- **Cómo funciona cada parte** (cambios en la web, Acción 1 y ARTICULOS.htm, listados de SAP, catálogo único, teléfono y hoteles, plantilla desde RINFO, columna REGISTRO INFO, Purchasing al día, bajas por hotel, sesión diaria, RINFO exprés y sustituciones, contadores de los botones, materiales a reactivar, varias Consolas, equivalencias, lectura rápida de Excel, botón derecho, inicio de sesión y envío a Catálogo Asignaciones): **`docs/FUNCIONAMIENTO.md`**, con la tabla de la numeración antigua y la nueva. Leer el apartado de una acción antes de tocarla.

## Reglas que no hay que romper
Resumen de lo que dicen los apartados de `docs/FUNCIONAMIENTO.md` (allí, el porqué y el caso real que lo originó). Numeración de los botones de hoy.

**Catálogo y Catálogo Asignaciones (la web)**
- `RECURSOS/catalogo-dali-completo.xlsx` es el **único** archivo de artículos: no volver a leer ni escribir el antiguo «LISTADO CODIGOS DALI - SAP». Se escribe bajo `App._catalogo_lock` (un `BloqueoCatalogo`: también entre Consolas de distintos PC) y cambiando **solo sus celdas** (`catalogo_cambios`, `catalogo_local.escribir_campos`); los DALI se casan siempre por código, nunca por posición de fila.
- En la web nunca se borra nada; un precio o código de proveedor vacío en el Excel no borra el de la web; el código DALI y su descripción solo se cargan desde la Consola (la descripción local manda). Lo cambiado en la web baja al Excel antes de cada envío y, en cada dato, gana la última modificación (`catalogo_web.fusionar`, con la «base»). En las equivalencias, si difieren, **manda la web**.
- Los nombres internos `accion2/3/4` del envío y las rutas `/admin/catalogo/…` son contrato con `dali-sap-articulos-app`: no cambiarlos sin adaptarla.
- Si «Listas de productos.xlsx» no casa con Productos.xlsx, la Acción 2 se para **antes de escribir** (`_leer_categoria_valoracion` lanza `ValueError`): no quitar esa protección.
- Si los códigos SAP guardados no están en Productos.xlsx, el envío a la web espera a la guía de los listados (`_sap_esperando_listados`).
- El código del proveedor siempre como **texto** (`codigo_como_texto` y formato «@»), nunca como número.
- Una lectura de un Excel grande en solo lectura va con `lector_excel` (python-calamine); para escribir, openpyxl.

**Hilos, ventanas y avisos**
- Nunca llamar a Tk desde un hilo: se vuelve al hilo principal con `after` o sondeando. Desde un hilo, la carpeta del proyecto se lee de `App._carpeta_proyecto_txt`, no de la StringVar.
- Una acción que trae lo de la web o lee el catálogo en un hilo pone la barra en marcha (`indeterminate`) **antes** de lanzarlo; un trabajo que completa datos SAP en un hilo se cuenta con `datos_sap_en_marcha` (la ventana de equivalencias lo espera).
- Una ventana (`messagebox`) solo para pedir una decisión, para un error que impide seguir o para lo que hay que corregir antes de seguir; lo que solo informa va a la consola (`log_consola`, en WARN si conviene revisarlo). Sin «Completado con advertencias» (lo vigila una prueba) ni ventanas de resumen antes del envío a la web.
- La Consola **no se oculta** al terminar un RINFO: `_ocultar_sin_tocar_la_consola` y, en las ventanas finales, `_encima_de_la_consola`. La ventana de equivalencias sale siempre al terminar una tarifa y ninguna ventana final va antes que ella.
- La rueda del ratón de una tabla se enlaza con `app/ui/rueda_raton.activar` (no con `<Enter>`/`<Leave>` del Canvas); un botón de color que se desactive se pinta con `estado_boton`.
- Las fechas de los archivos de G: se comparan entre sí, **nunca con la hora del PC**.
- Las fórmulas de la ventana de equivalencias se calculan con `ast`, **nunca con `eval`**.
- `app/ui/dnd_windows.py` es copia literal del Organizador.
- Las tareas de `after` se cancelan solas al cerrar su ventana (`app/comun/tareas_tk.py`, v10.4.76, instalado al importar `tarifa_core`): no hace falta cancelarlas a mano.

**RINFO y SAP**
- «OC ISLAS CANANARIAS» es correcto así (confirmado el 1 dic 2026): no tocarlo.
- «¿Purchasing al día?» avisa pero no impide seguir. Las bajas «sin tarifa» solo en los hoteles de la tarifa (H1 AJ = X borra el Registro Info en **todos** los centros).
- El RINFO exprés excluye los materiales con escalado (las escalas van unidas a la columna K de la H3).


## Estructura
Desde la etapa 2 (nov 2026) el código está en el paquete `app/`, y `tarifa_app.py` sigue en la raíz como punto de arranque: lo usan `COMPILAR_TARIFA.bat`, `_bat_helper.py` (lee `APP_VERSION`) y `build_exe.py`. Cada módulo conserva su nombre de siempre; para encontrar una función: `grep -rn "def nombre" tarifa_app.py app`.
- `tarifa_app.py` (~240 líneas) — punto de arranque y clase `App(InterfazApp, AccionOrganizarDali, AccionListadoDali, AccionListadoSap, CatalogoDali, AccionesTarifa, PublicarCatalogoWeb, AccionAsignarSap, tk.Tk)`. Aquí quedan `__init__`, la cabecera y el pie, porque usan `APP_VERSION`, que **tiene que seguir en este archivo** (lo leen `_bat_helper.py` y `COMPILAR_TARIFA.bat`).
- `app/principal/` — los métodos de `App`, repartidos por temas en clases *mixin* (etapa 4, nov 2026, sin cambiar el código). Se llaman siempre como `self.metodo()`, así que un método puede vivir en cualquiera de ellas:
  - `interfaz.py`: construcción de la ventana, consola de log, botones y acciones sencillas (carpeta, buscar `TARIFA.xls`). El botón 6 abre la Acción 6, «Generar plantilla Tarifa desde RINFO» (v10.2.94).
  - `accion_organizar_dali.py`: Acción 1. Su lógica está en `app/acciones/organizar_dali.py`.
  - `accion_listado_dali.py`: `_volcar_articulos_dali_al_catalogo`, el paso de `ARTICULOS_DALI.xlsx` al catálogo y a la web (antes, Acción 2; desde el 13 nov 2026 lo lanza el final de la Acción 1).
  - `accion_listado_sap.py`: Acción 2 (antes 3), listado de materiales SAP, y la guía de los listados.
  - `accion_tarifa.py`: Acciones 3 y 4 (antes 4 y 6: TARIFA final, archivos INC / [INCOMPLETO], reinscripción SAP, botón Registro Info) y la Acción 6, «Generar plantilla Tarifa desde RINFO» (v10.2.94). Es el archivo más grande de `app/principal/` (~1.900 líneas).
  - `catalogo_dali.py`: Catálogo DALI completo y Catálogo Asignaciones (`DALI_APP_API_BASE`, que desde v10.2.50 vive en `app/comun/catalogo_web.py`).
  - `publicar_catalogo_web.py`: envío a Catálogo Asignaciones de lo cambiado (etapa 6, v10.2.50).
  - `accion_asignar_sap.py`: Acción 5 (antes 8), Asignar SAP pendientes (v10.2.50).
  - `accion_rinfo_expres.py`: Acción 7, RINFO exprés (v10.4.06).
  - Un método nuevo va al mixin de su tema. Dos mixins no pueden tener un método con el mismo nombre, porque ganaría el primero de la lista sin avisar.
- `app/comun/` — `datos_tarifa.py` (teléfono, hoteles y columnas del proveedor de la TARIFA, sin tkinter, v10.2.94), `plantilla_rinfo.py` (Acción 6, sin tkinter, v10.2.94), `comprobar_purchasing.py` (¿Purchasing al día?, sin tkinter, v10.2.98), `asignar_sap.py` (Acción 5, antes 8, sin tkinter, v10.2.50), `catalogo_local.py` (el catálogo como único archivo de artículos, v10.2.50), `catalogo_web.py` (envío a Catálogo Asignaciones, v10.2.50), `manual.py` (abrir y consultar el manual), `tarifa_constants.py` (colores, fuentes, tablas fijas, `resource_path` y `RAIZ_PROYECTO`), `tarifa_core.py` (configuración, consola de log, barra de progreso), `sap_helpers.py` (funciones de negocio puras, sin tkinter), `credenciales.py` (DPAPI, sin tkinter) y `actualizaciones.py` (actualización automática, sin tkinter).
- `app/ui/` — `tarifa_dialogs.py` (ventanas modales: selección de .xls, crear proyecto, SAP duplicados y SAP faltantes), `ventana_actualizacion.py` (aviso de versión nueva), `ventana_plantilla_rinfo.py` y `dnd_windows.py` (Acción 6 y arrastrar y soltar, v10.2.94), `ventana_consulta_manual.py` («Consultar el manual»), `ventana_login.py` (inicio de sesión al abrir, v10.2.50), `ventana_asignar_sap.py` (Acción 5, antes 8, v10.2.50), `ventana_publicar_catalogo.py` (resumen de cambios para la web, v10.2.50), `ventana_sin_conexion.py` (aviso cuando no se puede acceder a Catálogo Asignaciones, con «Reintentar»; la lógica y el indicador de la cabecera, en `app/comun/estado_web.py`, 18 nov 2026) y `ventana_notas_version.py` (novedades de la versión al pulsar el número de versión de la cabecera o del pie; las pide a la Release de GitHub de esa versión con `actualizaciones.notas_de_version`).
- **Manual de usuario** (nov 2026): `assets/Manual_Usuario_ConsolaRegistroInfo.pdf` (desde v10.4.70 la única copia: ni el PDF en `docs/` ni el `.docx`, que pesaban ~17 MB por regeneración; el `.docx` está en `.gitignore`), con el estilo de los de Control Pedidos y el Organizador. Se regenera con `docs/manuales_fuente/` (capturas reales con datos inventados en Xvfb y maquetación con `docx` de Node; ver su README). El PDF y `manual_indice.json` van en `assets/` (dentro del `.exe`): el acceso rápido «Manual de usuario» abre el PDF y la barra «🔎 Consultar el manual» busca en el índice (`app/comun/manual.py`, sin tkinter, pruebas en `tests/test_manual.py`). Si un cambio altera una pantalla o un texto del manual, regenerarlo (y copiar el PDF y el índice a `assets/`).
- `app/rinfo/` — motor de RINFO, repartido en la etapa 4 (nov 2026) sin cambiar el código:
  - `comun_rinfo.py`: constantes, `_log`, `_safe_after` y funciones auxiliares (Excel, similitud de nombres, búsqueda de tarifas, Purchasing y listados). No importa de otros módulos de `app.rinfo`.
  - `ventanas_rinfo.py`: ventanas que no dependen de otras (fechas, centros, teléfono, confirmaciones, materiales sin tarifa / para reactivar…). Importa solo de `comun_rinfo`.
  - `creador_rinfo.py` (`CreadorRINFO`, RINFO nuevo) y `generador_existente.py` (`GeneradorDesdeExistente`, desde un Purchasing existente).
  - (v10.4.72) `GeneradorDesdeExistente` está repartido por temas, sin cambiar el código: `generador_existente.py` (~1.000 líneas: `__init__`, orquestador `_ejecutar`, lectura del Purchasing, la tarifa y el listado, preparación del archivo y resumen final) hereda de `GeneradorHoja1` (`generador_hoja1.py`), `GeneradorHoja2` (`generador_hoja2.py`), `GeneradorHoja3` (`generador_hoja3.py`: periodos nuevos, UM, fechas de fin, absorbidas y columna K), `GeneradorHeredadosH3` (`generador_heredados_h3.py`: pasos 6a-6c y `_EstadoIndicesH3`, que `generador_existente` reexporta) y `GeneradorBajas` (`generador_bajas.py`). Un paso nuevo va al módulo de su hoja; dos partes no pueden tener un método con el mismo nombre (lo vigila `tests/test_generador_partido.py`, que también exige menos de 1.100 líneas por parte). Las constantes de la clase (`HOJA_*`, `COLUMNAS_FIJAS_H2*`) siguen en `generador_existente.py` y se leen como `self.X`. Importan de `comun_rinfo` y de `ventanas_rinfo`.
  - `crear_registro_info.py`: las ventanas del flujo (selección de tarifa, Purchasing encontrado, opciones sin Purchasing), que unen el Creador y el Generador, e `iniciar_crear_registro_info`. **Reexporta todos los nombres**, así que `from app.rinfo.crear_registro_info import X` sigue valiendo.
  - En las pruebas, una función como `_log` se parchea con `_parchear_rinfo()`, que la cambia en todos los módulos de `app.rinfo` (cada uno tiene su propia referencia).
  - El antiguo autotest `--test` está en `tests/test_casos_limite_pir.py`.
- `app/tarifas/transformar_tarifa.py` — transforma la tarifa del proveedor al formato de trabajo. `app/tarifas/plantilla_tarifa.py` — escribe la plantilla de revisión de precios de la Acción 6 (v10.2.94).
- `app/acciones/organizar_dali.py` — lógica de la Acción 1, sin tkinter.
- `assets/` (en la raíz): `logo.png`, `logo.ico`, `logo_dali_articulos.png`, `logo_sap.png`, las guías de SAP (`guia_sap_*.png`, `guia_borrar_registro_*.png`) y el manual. Todos se usan y van dentro del `.exe` (`ASSETS_NECESARIOS` en `build_exe.py`). Las imágenes van en `assets/` y se cargan con `resource_path()`; no se incrustan en base64 en el código.
- `tests/`.
- **Arranque:** lo pesado (pandas) se importa dentro de la acción que lo usa, no al arrancar. No volver a importarlo arriba del todo en `tarifa_app.py`.
- **Icono** (`assets/logo.ico`, nov 2026): corona dorada sobre un cuadrado azul marino con borde dorado, para distinguirlo del Organizador (la corona sola). Se genera con `python compilacion/generar_icono.py` a partir de `compilacion/corona_icono.png`, un tamaño a la vez para que se vea nítido a 16 y 32 px. Lo ponen en las ventanas y en la barra de tareas `poner_icono_aplicacion()` y `cargar_icono_ventana()` (`tarifa_core.py`).
- **Dependencias** (sin importaciones circulares, siempre con la ruta completa `from app.comun.tarifa_core import …`): `app.comun` no importa de otros paquetes del proyecto; `app.ui`, `app.rinfo` y `app.tarifas` importan de `app.comun`; `app.principal` importa de los anteriores, y `tarifa_app.py` de `app.principal`. Los módulos sin tkinter (`sap_helpers`, `credenciales`, `app/acciones`) no importan de la interfaz. Nada importa de `tarifa_app.py`.
- **Trampa conocida:** no usar `__file__` para localizar archivos del proyecto (assets, `tarifa_config.json`). Usar `resource_path()` y `RAIZ_PROYECTO`, porque los módulos ya no están en la raíz.
- **Saltos de línea:** `.gitattributes` guarda LF en el repositorio y Git pone CRLF al sacar los archivos en Windows; los `.bat` siempre con CRLF. Al editar desde Linux, no convertir archivos enteros.

## Seguridad
- **Nunca** escribir contraseñas, tokens, claves ni correos de cuentas en el código, en los commits ni en los documentos. El 9 nov 2026 se subió por error `tarifa_config.json` con la contraseña de Catálogo Asignaciones en claro; desde entonces está en `.gitignore` y la contraseña va cifrada (`credenciales.py`).
- La contraseña de Catálogo Asignaciones solo se guarda cifrada con DPAPI. Si no se puede cifrar, no se guarda. No reintroducir el guardado en claro.
- Datos reales (tarifas, Purchasing, listados `.xls`/`.xlsx`, logs) **nunca** al repositorio.

## Forma de trabajar con Víctor (común a todas las aplicaciones)
> Esta sección es **la misma en los siete `CLAUDE.md`**: Control Pedidos, chat (`control-pedidos-chat`), chat móvil (`chat-movil-princess`), Organizador, Catálogo Asignaciones (`dali-sap-articulos-app`), Activo Operacional y Consola Registro Info. Si cambia, se cambia igual en todos (decisión de Víctor, 18 nov 2026). Lo propio de cada aplicación está en el resto de este archivo y manda sobre lo general.

**Las aplicaciones y cómo se publican** (todo el acceso público, a través de los Workers de Cloudflare; nunca directo a onrender.com):

| Repositorio | Qué es | Cómo llega a producción |
|---|---|---|
| `control-pedidos-princess` | Control Pedidos (web, Flask) | Render, al fusionar en `main` |
| `control-pedidos-chat` | Servidor del chat | Render, al fusionar en `main` |
| `dali-sap-articulos-app` | Catálogo Asignaciones (web) | Render (`autoDeploy`), al fusionar; migraciones SQL **a mano** |
| `activo-operacional-princess` | Activo Operacional (web) | Render (`autoDeploy`), al fusionar; migraciones SQL **a mano** |
| `organizador-princess` | Organizador (Windows) | Workflow `compilar.yml` a mano → Release en **borrador** → Víctor pulsa «Publish release» |
| `consola-registro-info` | Consola Registro Info (Windows) | Igual que el Organizador |
| `chat-movil-princess` | Chat en el móvil (Android) | Igual que el Organizador |

**Al empezar un hilo:** leer este archivo y el de los repositorios que toque. Si la tarea afecta a otra aplicación (contrato del chat o del puente, base de datos compartida, historial compartido), añadir ese repositorio al hilo en vez de suponer cómo está. Responder siempre en **español**, claro y sin jerga: Víctor no siempre ve los comandos ni su salida.

**Cada sesión trabaja sola, de punta a punta** (decisión de Víctor, 20 nov 2026: «cuando pido hacer algo en cualquiera de los 7 proyectos, trabajar directamente en el que corresponda, abrir automáticamente las PR necesarias y solo pedir fusionar»):
- Cualquier sesión de Claude Code trabaja igual, la abra Víctor desde donde la abra. Decide ella sola en qué repositorio va cada cosa, mirando la tabla de arriba y el código.
- **Repositorio que falta en la sesión:** si la petición toca un repositorio que no está en la sesión (también el historial compartido, que está en Control Pedidos y en el Organizador), lo añade ella misma con la herramienta para añadir repositorios y lo clona, sin esperar a que se lo pida. Si no puede, dice qué paso de GitHub falla (clonar, subir la rama o abrir la PR) y cómo arreglarlo: conectar GitHub en https://claude.ai/connect-github e instalar la app de Claude en la organización `controlpedidosprincesscanarias-coder`, con acceso a todos los repositorios.
- **Al terminar el trabajo, abre siempre las PR** (la del cambio y las del historial compartido) sin preguntar, y da los enlaces. **Nunca fusiona** hasta que Víctor diga «fusionar». Tampoco hace push a `main`.
- **Pregunta solo** lo que únicamente puede decidir Víctor (criterio de negocio, qué manda sobre qué, dónde va algo en pantalla), con opciones y una recomendada. Lo demás lo decide y lo dice.
- **Para que funcione así**, Víctor abre las sesiones en **claude.ai/code** (no en un chat normal de Claude, que no puede tocar los repositorios), con los 7 repositorios seleccionados (o al menos el principal de la tarea), el entorno «Default» y los permisos en modo automático.

**Cómo se trabaja una petición:**
1. Investigar en el código real antes de proponer. Lo que solo puede decidir Víctor (un criterio de negocio, qué manda sobre qué) se le pregunta con opciones y una recomendada; lo demás se decide y se dice.
2. Rama nueva desde `main` al día, commits pequeños con la versión en el mensaje y cada error encontrado en su **propio commit**.
3. Cada entrega lleva, sin esperar a que se pida: versión (con la regla de numeración de cada repositorio), CHANGELOG, historial, README, pruebas al día y, si cambia una pantalla que sale en un manual, **regenerar el manual** con el generador del repositorio (`docs/manuales_fuente/` o el que diga su apartado), siempre con **datos inventados**.
   **CHANGELOG, historiales y notas de versión** (decisión de Víctor, 5 dic 2026): describen solo la actualización realizada (qué cambia, la causa si la hay, lo probado y lo no probado), sin «Víctor pide», «Víctor dice», «petición de Víctor» ni citas suyas. No se reescriben las entradas anteriores.
4. **Historial compartido:** el mismo texto en `docs/HISTORIAL_CAMBIOS.md` de Control Pedidos y en `HISTORIAL_CAMBIOS.md` del Organizador (entrada nueva arriba, `## AAAA-MM-DD HH:MM — [Componente] Título (versión)`), aunque la entrega sea de otra aplicación: entonces hay PR también en esos dos repositorios. Comprobar que quedan idénticos.
5. Pruebas siempre en **local** (nunca contra Supabase, Render ni Control de Pedidos de producción). Decir siempre qué se ha probado y qué no (y qué queda por probar en Windows, en el móvil o con datos reales).
6. Abrir la PR con `gh api repos/controlpedidosprincesscanarias-coder/<repo>/pulls`. Cuerpo: qué cambia (con la petición de Víctor), «Probado» y «No probado», y las dependencias con otras PR o aplicaciones. Citar siempre las PR como enlace completo (`owner/repo#n`).
7. Mantener informado: una frase cuando un trabajo largo va por la mitad. Al terminar, resumen corto: qué cambia, enlace a la PR, qué queda por probar y qué tiene que hacer Víctor (aplicar una migración, lanzar una compilación, publicar una Release, comprobar un despliegue).

**Qué quiere decir Víctor con…**
- «Sí», «adelante», «prepara la PR»: hacer el trabajo y abrir la PR, **sin fusionar**.
- «Fusionar» / «fusionar todo»: fusionar las PR abiertas de lo hablado («todo»: todas las del hilo). Antes, comprobar `mergeable_state` (si sale `unknown`, esperar y volver a mirar); método `merge`; en orden de dependencia (la que contiene a otra, después; el servidor antes que los clientes). Después, decir qué se despliega solo y qué hay que compilar o publicar.
- «Regenerar»: los manuales afectados, con su generador.
- Un log o una captura de Render, GitHub, Cloudflare o cron-job.org: diagnosticarlo y decirle el paso concreto que tiene que dar en esa pantalla.

**Nunca sin que Víctor lo confirme:** push a `main`; publicar una Release (los workflows solo crean borradores) o borrar o renombrar Releases y etiquetas; cambiar datos de producción (y entonces idempotente, avisado y con ⚠️ en el historial); credenciales, tokens o correos de cuentas en el código, commits o documentos.

**Después de fusionar:** las apps de Render se despliegan solas (pedir que confirme «Live», o revisar el log si lo pega). Las de Windows y Android esperan a que Víctor lance la compilación y publique el borrador. Recordar las migraciones SQL que haya que aplicar a mano y anotar lo que quede pendiente (pruebas del lunes, logs que va a mandar…) en el apartado de pendientes del repositorio.

## Reglas de trabajo
1. Leer el código real antes de proponer cambios y buscar todos los usos de una función antes de modificarla.
2. Trabajar en rama y con PR; **no hacer push a `main` sin confirmación de Víctor**. Commits pequeños con mensaje claro.
3. Los errores que se encuentren se reparan en un **commit propio**, aunque ya estuvieran, sin mezclarlos con código que solo se mueve.
4. **`HISTORIAL_REORGANIZACION_RINFO.md` es el historial de esta app**: se le añade una sección numerada por cada tanda de trabajo, y se mantiene al día «Próximos pasos». Antes de empezar, leer **solo** sus secciones «Patrón de trabajo» y «Próximos pasos»: el archivo pesa más de 200 KB, así que se buscan con `grep -n "^## " HISTORIAL_REORGANIZACION_RINFO.md` y se leen desde esa línea.
5. Al trocear un método largo, auditar **todas** las variables del bloque extraído (si se usan después). Ya hubo dos fallos así. Muchos procesos corren en hilos: desde la v10.4.70 un error sin capturar en un hilo o en una llamada de Tk sale en la consola (ERROR) y completo en `RECURSOS/consola_errores.txt` (`app/comun/errores.py`, `InterfazApp._registrar_error_inesperado`); si la app «se queda colgada», mirar primero ese archivo. No quitar esos ganchos.
6. Sin Windows ni datos reales no se prueba de verdad: compilar, pasar las pruebas y probar la lógica aislada (`object.__new__(Clase)`, ver el historial). Después, decir claramente qué queda por probar con datos reales en Windows.
7. Conservar siempre la línea de autoría en documentos y cabeceras, y añadirla en los nuevos.

## Pruebas
```bash
python -m unittest discover -s tests -v
```
- 646 pruebas (desde la raíz). Desde la v10.4.70 se pasan solas en cada PR (`.github/workflows/pruebas.yml`, Windows, mismas dependencias que la compilación). 25 de ellas importan `crear_registro_info` (que usa tkinter): sin tkinter se saltan. En Linux hay que lanzarlas con un Python que tenga tkinter y con `xvfb-run`.
- Dependencias para probar: `pandas openpyxl xlrd pillow psutil python-calamine`. Para compilar, además `pyinstaller pywin32`.
- Código muerto: `vulture tarifa_app.py app --min-confidence 60`, comprobando cada resultado con `grep` (también en cadenas) antes de quitar nada.
- Nada de `shell=True` en `app/` (lo vigila `tests/test_errores.py`): para abrir un archivo, `abrir_con_su_programa`.
- **Errores que no se callan** (v10.4.74): un `except Exception: pass` (o `BaseException`, o desnudo) solo para lo que de verdad no importa (color al pasar el ratón, icono, barra o ventana ya cerrada) y con el motivo en la misma línea (`# noqa: BLE001 — motivo`); lo vigila `tests/test_errores_silenciosos.py`. Si el error puede dejar algo mal hecho, se dice en la consola (WARN). Lo que falla al leer o guardar `tarifa_config.json` se apunta en `tarifa_core.AVISOS_CONFIG` (la consola aún no existe al leerla) y `InterfazApp._avisos_de_configuracion` lo enseña al entrar y cada 10 s; un archivo dañado se copia a `tarifa_config.dañado.json`.
- `tests/test_crear_registro_info.py` prueba el código real a través de `sap_helpers.py` y de `crear_registro_info`; no se deben reimplementar funciones dentro de la prueba.
- Comprobación de la compilación: `build_exe.py` también funciona en Linux (genera un ejecutable de Linux). Sirve para ver que PyInstaller incluye todo `app/` y que la app arranca.
