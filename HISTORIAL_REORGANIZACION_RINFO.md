# Historial de reorganización — Consola Registro Info SAP

> **Autoría:** la idea y el desarrollo de la aplicación, incluidas sus pruebas, son de **Víctor Alejandro Martín Andrade**, para el Departamento de Central de Compras de Princess Hotels en Canarias. Ver `AUTORIA.md`.

Historial de la Consola: una sección numerada por cada tanda de trabajo (la más reciente, al final) y, después, «Próximos pasos». Al empezar una sesión, leer «Patrón de trabajo» y «Próximos pasos»; para cómo funciona hoy cada parte, `CLAUDE.md` y `docs/FUNCIONAMIENTO.md`.

**Secciones 1 a 41** (agosto a octubre de 2026, antes del repositorio en GitHub, con la numeración antigua de las acciones y los archivos de entonces: `tarifa_app.py` y `crear_registro_info.py` sueltos, rama `master`): en `docs/archivo/HISTORIAL_RINFO_hasta_octubre_2026.md` (movidas en la v10.4.76, sin cambiar el texto). Cuando una sección de aquí cita «sección N» con N ≤ 41, está allí.

---

## Patrón de trabajo establecido (repetir en cada tanda nueva)

1. Buscar primero código duplicado o bloques aislables de bajo riesgo antes de trocear un método gigante de golpe (probado en `_organizar_dali` de `tarifa_app.py` y en `crear_registro_info.py`).
2. Extraer a función/método con un contrato de entrada/salida claro.
3. **Auditoría sistemática de variables**: antes de dar por bueno un troceo, listar TODAS las variables asignadas en el bloque extraído y comprobar una por una si se usan después en el código que se queda fuera. Dos bugs reales de este tipo ya han ocurrido (`output_cols`/`errores` en tarifa_app.py, `nombre_nuevo` en crear_registro_info.py) — en ambos casos, el fallo no se detectó hasta ejecutar en real, porque corría en un hilo sin captura de excepción y moría en silencio.
4. Probar con datos reales de forma aislada cuando sea posible (instanciar la clase con `object.__new__()` saltándose `__init__`, rellenar solo los atributos necesarios, invocar el método directamente sin hilo — así se ven los `tracebacks` al momento).
5. Añadir tests automáticos cuando la función se preste a ello (sin tkinter).
6. Entregar, el usuario prueba en real con `python tarifa_app.py`, compara logs, confirma.

---

## Técnica usada para probar métodos de `GeneradorDesdeExistente` fuera de la UI (sin lanzar la app completa)
```python
from app.rinfo.generador_existente import GeneradorDesdeExistente
gen = object.__new__(GeneradorDesdeExistente)  # salta __init__ (que lanza un hilo real)

class ParentFake:
    def after(self, ms, fn): pass
    def withdraw(self): pass

gen._parent = ParentFake()
gen._app_root = None
gen._ruta_tarifa = ruta_tarifa
gen._nombre_archivo = os.path.basename(ruta_tarifa)
gen._nombre_sap = "..."
gen._codigo_sap = "..."
gen._purchasing = {"ruta": ruta_purchasing, "archivo": "..."}
gen._carpeta_tarifas = carpeta_tarifas
gen._telefono_proveedor = "..."
gen._fecha_inicio = "..."
gen._fecha_fin = "..."
gen._centros_activos = [(cod, cod) for cod in [...]]

gen._ejecutar()   # síncrono, sin hilo — los errores salen al momento como traceback normal
```
(`self._audit` y `self._fila_h1_por_codigo` se autoinicializan dentro de `_ejecutar`, no hace falta prepararlos.)

---

## 42. Repositorio en GitHub: seguridad y etapa 1 de la reorganización (9 nov 2026) — PR en GitHub

El proyecto se subió a GitHub (`controlpedidosprincesscanarias-coder/consola-registro-info`, un solo commit «Add files via upload»). Se sigue el mismo método que con el Organizador Princess: por etapas, una rama y un PR por etapa, sin push a `main` sin confirmación de Víctor.

### Seguridad (PR #1, fusionado)
- `tarifa_config.json` se subió por error con el correo y la contraseña de Catálogo Asignaciones en claro (el `.gitignore` local no se subió). Se quita del repositorio y se añade `.gitignore` (mismo criterio que el local, más `TARIFA_Finder.spec`, `Thumbs.db` y `__pycache__`). Víctor confirma que esa contraseña no sirve para nada.
- Nuevo `credenciales.py` (sin tkinter): la contraseña se guarda cifrada con DPAPI de Windows (`dali_app_password_cifrada`, prefijo `dpapi1:`), como el Organizador. Una antigua en claro se cifra y se borra al arrancar; si no se puede cifrar, no se guarda. `test_credenciales.py` (8 pruebas).

### Etapa 1 (base del repositorio)
- **Bug de pruebas** (commit propio): TC25 no tenía `@unittest.skipIf(_CRI is None, …)` y en un Python sin tkinter daba 2 errores en vez de saltarse.
- **Importaciones sin usar** (pyflakes, unas 70) quitadas. pyflakes no encuentra ningún nombre sin definir (solo una anotación de tipo en texto en `sap_helpers.py`). Variables asignadas y sin usar revisadas: son restos inofensivos (`val_col5`, `mejor_tipo`, `df1`, `COL_*`…), sin errores escondidos.
- **Archivos muertos fuera:** `organizar_dali_metodo.py` (fragmento de integración de la antigua Acción 1, ya integrada) y `TARIFA_Finder.spec` (lo genera PyInstaller con rutas de G:).
- **Documentación nueva:** `CLAUDE.md` (reglas para Claude Code), `AUTORIA.md` y README reescrito (el anterior era de «TARIFA Finder v2» y tenía los acentos rotos).
- **Pruebas:** 103 en verde con tkinter (`xvfb-run` en Linux); las 18 que importan `crear_registro_info` se saltan sin tkinter.

---

## 43. Etapa 2: código en carpetas por temas (10 nov 2026) — PR en GitHub

- **Saltos de línea** (commit propio): los archivos mezclaban CRLF y LF. Ahora `.gitattributes` (`* text=auto`, `.bat` con CRLF): el repositorio guarda LF y Git pone CRLF al sacarlos en Windows. Solo cambian los saltos de línea.
- **Movimiento** (commit de solo renombrados, para que `git log --follow` siga funcionando): `app/comun` (`tarifa_constants`, `tarifa_core`, `credenciales`, `sap_helpers`), `app/ui` (`tarifa_dialogs`), `app/rinfo` (`crear_registro_info`), `app/tarifas` (`transformar_tarifa`), `app/acciones`, y las pruebas a `tests/`. `tarifa_app.py` se queda en la raíz (lo usan el `.bat`, `_bat_helper.py` y `build_exe.py`).
- **Importaciones** con la ruta completa (`from app.comun.tarifa_core import …`).
- **Rutas:** `resource_path()` y `get_config_path()` usaban la carpeta del propio módulo (`__file__`). Ahora usan `RAIZ_PROYECTO` (`tarifa_constants.py`), así que `assets/` y `tarifa_config.json` siguen en la raíz, junto a `tarifa_app.py`.
- **`build_exe.py`:** ya no añade los `.py` como datos. Incluye el paquete con `--collect-submodules app` y solo comprueba que estén todos los módulos.
- **Comprobado:** 103 pruebas (18 se saltan sin tkinter); autotest `python -m app.rinfo.crear_registro_info --test` (9 OK); la app arranca con su logo y lee la configuración de la raíz. Además, compilado con PyInstaller en Linux con el mismo `build_exe.py`: el ejecutable incluye todo `app/` y arranca.
- **Visto de paso (ya pasaba antes de la etapa):** en el ejecutable de Linux la cabecera muestra «P» en vez del logo (lo mismo compilando `main`). Hay que confirmar que en el `.exe` de Windows sale el logo.

---

## 44. Etapa 3: limpieza a fondo y arranque más rápido (11 nov 2026) — PR en GitHub

Petición de Víctor: «limpiar bien la aplicación, hacerla más ágil, reorganizar y quitar los archivos que no correspondan».
- **Código muerto (~1.090 líneas)**, comprobado con `vulture` y con `grep` (también en cadenas):
  - en `tarifa_dialogs.py`, `VentanaSeleccionTarifaRI` (~670 líneas) y `VentanaAbrirTarifaEdicion` (~150), que no se abrían desde ningún sitio;
  - `App._ejecutar_transformacion_inc` (~220 líneas, sin llamadas);
  - `escribir_fila_con_formato`, `_sanear_nombre_archivo` y `get_subcarpetas`.
- **Autotest PIR fuera del programa:** el bloque «TESTS EDGE CASES SAP PIR» (~300 líneas, T01–T09, `--test`) vivía al final de `crear_registro_info.py` y se cargaba en cada arranque. Pasa sin cambios a `tests/test_casos_limite_pir.py`. T07–T09 no estaban cubiertos en otro sitio.
- **Imágenes fuera del código (~95 KB de base64):**
  - la captura de `VentanaMaterialesParaReactivar` pasa a `assets/marcar_borrado_sap.png`;
  - el logo SAP, a `assets/logo_sap.png`;
  - el logo de la tarifa en Excel era idéntico a `assets/logo_dali_articulos.png` y ahora se lee de ahí;
  - sobraba el respaldo en base64 del logo de la cabecera.
- **Assets que no se usaban** (~4,4 MB): `corona.png`, «logo princess.png», «logo blanco horizontal.png» y el `.jpg` del logo negativo. `build_exe.py` mete todos los assets necesarios y se para si falta alguno.
- **Bug real** (commit propio): al `.exe` le faltaba el *hidden import* `PIL._tkinter_finder`. ImageTk fallaba dentro del ejecutable y la cabecera mostraba «P» en vez del logo. Visto compilando con PyInstaller en Linux, también con `main`. **Confirmar en Windows** que ahora sale el logo (seguramente ya pasaba en el `.exe` de Windows).
- **Arranque:** pandas solo se carga al usar la Acción 1. Importar `tarifa_app.py` pasa de 0,29 s a 0,14 s.
- **Comprobado:** 104 pruebas; el logo se inserta en una hoja de tarifa; la app arranca; el ejecutable compilado muestra el logo.
- **Propuesta, sin hacer:** el `.exe` es `--onefile` (48 MB) y en cada arranque descomprime todo en una carpeta temporal, que es lo que más tarda. Con `--onedir` arrancaría bastante más rápido, pero se distribuiría una carpeta en vez de un solo archivo. Lo decide Víctor.

---

## 45. Etapa 4 (primera parte): crear_registro_info.py repartido en módulos (11 nov 2026) — PR en GitHub

`crear_registro_info.py` (~9.000 líneas) pasa a cinco módulos de `app/rinfo/`, sin cambiar el código:

| Módulo | Contenido | Líneas |
|---|---|---|
| `comun_rinfo.py` | constantes, `_log`, `_LogAgrupado`, `_safe_after` y funciones auxiliares (plantilla Purchasing, formato de filas, similitud de nombres, búsqueda de tarifas, Purchasing y listados) | ~1.100 |
| `ventanas_rinfo.py` | 9 ventanas que no dependen de otras | ~1.500 |
| `creador_rinfo.py` | `CreadorRINFO` | ~1.100 |
| `generador_existente.py` | `GeneradorDesdeExistente` y `_EstadoIndicesH3` | ~4.300 |
| `crear_registro_info.py` | las 3 ventanas del flujo, `iniciar_crear_registro_info` y la reexportación de todos los nombres | ~900 |

- **Hecho con un script** (cada definición con sus comentarios de encima). Las 55 definiciones se han comparado por AST con las originales: son idénticas. No hay importaciones circulares (`comun_rinfo` ← `ventanas_rinfo` ← `creador_rinfo` / `generador_existente` ← `crear_registro_info`) ni variables `global`.
- **Pruebas:** parcheaban `_log`, `_safe_after` y `_ventana_sin_tarifa` en `crear_registro_info`. Ahora cada módulo tiene su propia referencia, así que se parchean en todos con `_parchear_rinfo()`. Sin ese cambio, 4 pruebas abrían la ventana real de «materiales sin tarifa». 104 pruebas OK y la app arranca.
- **Siguiente:** trocear `tarifa_app.py` (clase `App`, ~5.200 líneas) por acciones, con clases *mixin* (`App(AccionDali, AccionSap, …)`), siguiendo el mismo método.

---

## 46. Etapa 4 (segunda parte): la clase App de tarifa_app.py repartida en mixins (11 nov 2026) — PR en GitHub

`tarifa_app.py` (~5.300 líneas) queda en ~200: la clase `App` hereda de seis *mixins* de `app/principal/`, sin cambiar el código.

| Mixin (módulo) | Contenido | Métodos | Líneas |
|---|---|---|---|
| `InterfazApp` (`interfaz.py`) | ventana, consola, botones, acciones sencillas | 23 | ~880 |
| `AccionOrganizarDali` | Acción 1 | 1 | ~380 |
| `AccionListadoDali` | Acción 2 | 1 | ~350 |
| `AccionListadoSap` | Acción 3 | 6 | ~830 |
| `CatalogoDali` | catálogo DALI completo y Catálogo Asignaciones (`DALI_APP_API_BASE`) | 15 | ~1.420 |
| `AccionesTarifa` | Acciones 4 y 6 | 11 | ~1.600 |

- En `App` quedan `__init__`, `_build_header` y `_build_footer`, porque usan `APP_VERSION`, que sigue en `tarifa_app.py` (lo leen `_bat_helper.py` y el `.bat`). Comprobado que `_bat_helper.py leer` da `v 10.2.36`.
- Los 60 métodos se han comparado por AST con los originales: son idénticos, y ninguno está repetido entre mixins (si lo estuviera, ganaría el primero en silencio).
- **Limpieza de la parte anterior** (commit propio): en `app/rinfo` quedaban importaciones que no se usaban, porque la de `sap_helpers` llevaba `# noqa: E402` y autoflake no la tocó.
- **Comprobado:** 104 pruebas; la app arranca; compilado con PyInstaller, el ejecutable incluye los 6 módulos y muestra el logo.

---

## 47. Compilación en GitHub con versión automática (11 nov 2026) — PR en GitHub

Petición de Víctor: compilar desde GitHub, igual que el Organizador, y que la versión suba sola en cada versión nueva, sin el `.bat`.
- **Workflow** `.github/workflows/compilar.yml` («Compilar Consola Registro Info»), solo a mano, en Windows:
  1. calcula la versión;
  2. instala `compilacion/requisitos.txt`;
  3. compila y lanza todas las pruebas (`unittest discover`);
  4. ejecuta `build_exe.py` y genera `TARIFA_Finder.exe` y su `.sha256`.

  Tiene dos destinos: «solo-descarga» (deja el `.exe` como artefacto) y «borrador» (crea una Release en borrador con `--generate-notes`).
- **Versión automática** (`compilacion/version.py`, 8 pruebas en `tests/test_version.py`):
  - toma la mayor entre `APP_VERSION` y las Releases, +2 (siempre par): la primera será **10.2.38**;
  - se escribe en la copia que se compila y no se sube al repositorio;
  - el campo «version» permite forzar otra, que tiene que ser mayor y par.
- `COMPILAR_TARIFA.bat` se queda para compilar en local, pero ya no hace falta para la versión.
- **Pendiente:** probar la primera ejecución en GitHub, que solo se puede lanzar cuando el workflow esté en `main`. Después, las actualizaciones automáticas a los compañeros (como el Organizador, con `releases/latest`); antes hay que decidir si el repositorio vuelve a ser público.

---

## 48. Actualizaciones automáticas para los compañeros (11 nov 2026) — PR en GitHub

**Validación previa** de la v 10.2.38 compilada en GitHub, con datos reales. Víctor pasó las mismas tarifas con la versión anterior y con la nueva, y se compararon los logs y los Excel celda a celda:
- ORION: tarifa, INC, reinscripción y RINFO nuevo con 2 centros.
- Acciones 1–3 y catálogo DALI.
- OFIPAPEL: alta de SAP faltantes, resolución de duplicados, Acción 3 a mitad de proceso y RINFO nuevo con 3 centros.
- ANDROMEDA: RINFO desde Purchasing existente, con 92 materiales heredados y 3 nuevos.

En todos los casos, **0 diferencias** en los datos. Solo cambian el mensaje del logo (paso 14b), las fechas «Generado el…», la celda seleccionada al abrir y el orden interno de la tabla de estilos.

**Actualización automática.** Cada compañero tiene su copia del `.exe` (respuesta de Víctor).
- `app/comun/actualizaciones.py` (sin tkinter): consulta `releases/latest` sin iniciar sesión (un 404, sin Releases publicadas, no es error), descarga junto al `.exe`, comprueba el SHA-256 (sin `.sha256` no instala), sustituye el `.exe` renombrando el actual a `.anterior.exe` y vuelve atrás si falla, y abre el nuevo con `PYINSTALLER_RESET_ENVIRONMENT=1` y sin las variables `_PYI_*`.
- `app/ui/ventana_actualizacion.py`: aviso con las novedades de GitHub en castellano, «Actualizar ahora» y «Más tarde».
- `InterfazApp._comprobar_actualizaciones` se lanza 3 s después de arrancar. En la consola aparece «Versión al día» o «Nueva versión disponible».
- **Pregunta de Víctor: ¿se verifica el borrado de la versión anterior?** Ahora sí: al arrancar la versión nueva se borra el `.anterior.exe` y la consola lo indica («Versión anterior borrada»). Si la vieja aún se está cerrando, se reintenta cada 10 s, hasta 6 veces; si no, se avisa y se reintenta en el próximo arranque. En el Organizador, el instalador se instala encima, en la misma carpeta y con el mismo identificador, pero el instalador descargado se queda en `%TEMP%\OrganizadorPrincess_actualizacion` hasta la actualización siguiente (propuesto borrarlo).
- 13 pruebas nuevas en `tests/test_actualizaciones.py` (125 en total).
- **Por probar en Windows:** publicar la v10.2.38, compilar y publicar después otra (10.2.40) y abrir la 10.2.38: debe avisar, actualizarse, abrirse sola y borrar el `.anterior.exe`.
- ~~**Pendiente:** el aviso de GitHub «Node.js 20 is deprecated» en el workflow~~ resuelto (sección 58).

---

## 49. Manual de usuario, botón «Manual» y «Consultar el manual» (11 nov 2026) — PR en GitHub

Petición de Víctor: manual de usuario con las mismas pautas que los de Control Pedidos y el Organizador, un botón para abrirlo y una celda de consulta que busque las respuestas en el manual (elegidos: búsqueda en el manual y botón en «Accesos rápidos»).
- **Manual** (`docs/Manual_Usuario_ConsolaRegistroInfo.docx` / `.pdf`, 22 páginas, 9 capítulos): qué es y flujo, ponerla en marcha (un solo `.exe`, sin instalar; `tarifa_config.json` junto a él), ventana principal, preparar el proyecto (qué archivo va en TARIFAS y en RECURSOS), Acciones 1–3 y catálogo, Acciones 4–6 (SAP faltantes y duplicados, [INCOMPLETO]), Registro Info (todas sus ventanas), consulta del manual y actualizaciones, y tablas de problemas frecuentes. Cada dato se comprobó en el código.
- **Fuente** en `docs/manuales_fuente/` (ver su README): 21 capturas reales de la consola en Xvfb con un proyecto de datos inventados y sin red (`capturas.py`), y maquetación con `docx` de Node (`lib.js`, adaptado del Organizador). `lib.js` genera además `manual_indice.json` (apartados con capítulo y texto) y `paginar_indice.py` les pone la página del PDF. Corregido en `lib.js`: el párrafo separador tras una tabla, si caía al final de una página, dejaba una página en blanco antes del capítulo siguiente.
- **En la app:** tarjeta «📘 Manual de usuario» en Accesos rápidos (abre el PDF del propio `.exe`, copiado a `%TEMP%\ConsolaRegistroInfo`) y barra «🔎 Consultar el manual» encima de la consola: con Intro abre `VentanaConsultaManual` con los apartados que mejor encajan (capítulo, página y fragmento), «Abrir el manual» y «Guardar una copia…». La búsqueda (`app/comun/manual.py`) normaliza acentos, quita palabras vacías, usa raíces sencillas («creo»/«crear», «tarifas»/«tarifa») y puntúa más el título y las palabras poco frecuentes. Sin Internet ni claves.
- `build_exe.py`: el PDF y el índice pasan a `ASSETS_NECESARIOS`.
- **Error corregido** (commit propio): las etiquetas «Email» y «Contraseña» de la ventana de Catálogo Asignaciones salían en un color casi invisible sobre el fondo oscuro.
- **Icono de la barra de tareas** (pregunta de Víctor: salía la pluma de Tk): `poner_icono_aplicacion()` (`tarifa_core.py`) pone el `.ico` como icono por defecto de todas las ventanas y sus tamaños grandes con `iconphoto`, que es el que usa la barra de tareas. **Por probar en Windows.**
- **Pregunta de Víctor: ¿el `.exe` tiene que estar siempre en el mismo sitio?** Sí, conviene: la actualización lo sustituye en la misma carpeta y con el mismo nombre, así que el acceso directo del Organizador sigue valiendo. Explicado en el capítulo 2 del manual.
- 6 pruebas nuevas en `tests/test_manual.py` (131 en total), incluida una contra el índice real.

---

## 50. Icono propio de la Consola en la barra de tareas (11 nov 2026) — PR en GitHub

Con la v10.2.42, Víctor vio en la barra de tareas la corona gris, borrosa y sin recuadro, casi igual que la del Organizador. Pidió el icono con el recuadro para distinguirlas.
- `assets/logo.ico` nuevo: corona dorada sobre un cuadrado azul marino de esquinas redondeadas con borde dorado, en 256, 128, 64, 48, 32, 24 y 16 px. Cada tamaño se dibuja aparte a 8x y se reduce; en los pequeños el borde es más grueso y la corona algo mayor, para que se vea nítido.
- Se genera con `compilacion/generar_icono.py` (la corona de partida está en `compilacion/corona_icono.png`, sacada del icono anterior).
- `poner_icono_aplicacion()` pasa también los tamaños 48 y 24 a la barra de tareas, que los usa con el zoom de Windows al 125–150 %.
- **Por probar en Windows:** la barra de tareas, el `.exe` en el Explorador y las ventanas. Windows guarda en caché los iconos: si se sigue viendo el antiguo, quitar el anclado y volver a anclar.
- La actualización de la 10.2.40 a la 10.2.42 funcionó (confirmado por Víctor).

---

## 51. Novedades de la versión al pulsar sobre ella (11 nov 2026) — PR en GitHub

Petición de Víctor: en todas las aplicaciones se pueden ver las notas de la versión pulsando sobre ella (Organizador v4.18.44, móvil v1.0.6, Control Pedidos v12.34.20 y aquí).
- El número de versión de la cabecera (subrayado) y el del pie se pueden pulsar y abren «Novedades de la versión» (`app/ui/ventana_notas_version.py`), con el mismo formato que el aviso de versión nueva (`_notas_legibles`) y un botón «Todas las versiones».
- Las notas son las de la Release de esa versión en GitHub (generadas a partir de los PR). Se piden en segundo plano y sin iniciar sesión con `actualizaciones.notas_de_version()` (`/releases/tags/v…`). Sin conexión, o desde el código (sin Release, 404), se dice y se ofrece la página de versiones.
- Manual: la leyenda 11 de la ventana principal lo explica; PDF e índice regenerados (también en `assets/`).
- 2 pruebas nuevas en `tests/test_actualizaciones.py` (133 en total). Ventana probada en una pantalla virtual con notas simuladas.
- **Por probar en Windows:** pulsar la versión en el `.exe` publicado (la de la Release que se compile).

---

## 52. Etapa 6: la Consola envía sus cambios a Catálogo Asignaciones (12 nov 2026) — PR en GitHub

Petición de Víctor: que el LISTADO DALI–SAP y el catálogo completo dejen de ser Excel compartidos y la Consola escriba directamente en la web, **solo con las modificaciones** («que la comunicación sea solo la necesaria»). La parte de la web es Catálogo Asignaciones v1.20.63 (`POST /admin/catalogo/lote`, `GET /admin/catalogo/cambios`, permiso «Escribir desde la Consola Registro Info»). Esto es la fase 1 (doble escritura).
- `app/comun/catalogo_web.py` (sin tkinter): conexión con la web (misma sesión por cookie que la descarga del catálogo), copia de la web en el PC (`%LOCALAPPDATA%\ConsolaRegistroInfo\catalogo_web.json`: la primera vez se descarga entera, después solo lo cambiado), lectura de `catalogo-dali-completo.xlsx` por cabecera, normalización igual que la web (también el redondeo del precio), diferencias por grupo (datos DALI, datos SAP, precio y código de proveedor por proveedor) y envío por lotes de 400.
- `app/principal/publicar_catalogo_web.py`: se lanza tras `_regenerar_catalogo_dali_completo` (Acciones 2 y 3), `_actualizar_codigo_proveedor_catalogo` (Acción 4) y `_refrescar_sap_catalogo_para_dali` (SAP duplicado), en su propio hilo. Si ya hay un envío en marcha, se repite una sola vez al acabar (dos tarifas seguidas = una ventana más, no dos a la vez). Las credenciales son las de siempre (DPAPI).
- `app/ui/ventana_publicar_catalogo.py`: resumen tras simular. Lo editado en la web desde el último envío queda fuera por defecto (casilla para incluirlo) y sigue protegido en los envíos siguientes; los irregulares que la web no aplica (proveedor asignado distinto, código de proveedor distinto) se listan para corregirlos (decisión 5). «Ahora no» no envía nada: la diferencia sigue ahí y vuelve a salir.
- Orden de aplicación: altas y datos DALI → datos SAP → precio y código de proveedor (un artículo nuevo lleva todo en el mismo envío). Un precio o código de proveedor vacío en local no borra el de la web. Nunca se borra nada en la web.
- Decisión de Víctor (12 nov 2026, durante el trabajo): el código DALI y su descripción solo se cargan desde la Consola; en la web solo se edita lo de SAP. Por eso la descripción local siempre se envía, aunque el artículo se haya tocado en la web. (La web se adapta en su v1.20.64.)
- Al terminar se vuelve a comparar y la consola dice si la web y el catálogo local coinciden, o cuántos quedan distintos y por qué (comparación de la fase 1).
- Un 403 explica que falta el permiso; un 401 borra las credenciales guardadas, como la descarga.
- Pruebas: `tests/test_catalogo_web.py` (12) y `tests/test_publicar_catalogo_web.py` (7), con una web falsa; 152 en total. Ventana vista en pantalla virtual.
- **Por probar en Windows con datos reales:** la primera sincronización (~30.000 artículos, una sola vez por equipo), una Acción 2 o 3 y una tarifa reales con un usuario con el permiso, y comprobar en la web (Administración) el registro de envíos.
- **Manual:** pendiente de regenerar con la próxima versión (ventana de resumen y textos nuevos de la consola).

---

## 53. Inicio de sesión de Catálogo Asignaciones al abrir la Consola (13 nov 2026) — PR en GitHub

Petición de Víctor: «incluir el login de Catálogo Asignaciones también en la Consola; solo usuario con login administrador y activo para escribir consola tendrá permiso. No hace falta anotar nada: si el login no se corresponde, mensaje de usuario no autorizado».
- La web ya devuelve lo necesario al iniciar sesión (`POST /auth/login`): solo deja entrar a cuentas activas y trae `rol`, `esAdminPrincipal` y `permisos`. No hace falta tocar la web.
- `catalogo_web.usuario_autorizado` / `comprobar_acceso` (sin tkinter): entra quien tiene rol `admin` y el permiso `admin-catalogo-escribir`, o es administrador principal (como en la web). Estados: correcto, no autorizado, email o contraseña incorrectos, verificación por email pendiente, sin conexión y otro error.
- `app/ui/ventana_login.py`: la ventana; la comprobación va en un hilo, para que no se congele. La ventana principal arranca oculta y solo se enseña si se entra; «Salir» o cerrar la ventana cierra la Consola. Las credenciales guardadas (cifradas) se prueban solas; si son incorrectas o la cuenta ya no está autorizada, se borran. Sin conexión no se borran y se puede reintentar. No se anota nada.
- Tras entrar, las credenciales de la sesión sirven para todo lo demás (descarga del catálogo y envío de cambios), aunque no se hayan podido cifrar.
- La comprobación de actualizaciones va **antes** del inicio de sesión, y su ventana sale aunque la principal esté oculta: si algún día el inicio de sesión fallara (web caída, un error), la versión que lo arregle llegaría igual.
- Pruebas: 2 nuevas en `tests/test_catalogo_web.py` (quién está autorizado y cada respuesta de la web) y `tests/test_login_consola.py` (5, con tkinter: credenciales guardadas, no autorizado, sin conexión y reintento, entrar y salir). 159 en total. La Consola completa probada en pantalla virtual con una web simulada (no autorizado: no se abre; autorizado: se abre).
- **Por probar en Windows:** entrar con una cuenta autorizada, con una de administrador sin el permiso y con una de hotel; y que la descarga del catálogo y el envío de cambios ya no vuelvan a pedir la contraseña.
- **Manual:** pendiente de regenerar con la próxima versión (pantalla de inicio de sesión).
- **Ojo al publicar:** hasta que cada comprador tenga el permiso «Escribir desde la Consola Registro Info», no podrá abrir la Consola.

---

## 54. Un solo archivo de artículos: adiós al LISTADO CODIGOS DALI - SAP (13 nov 2026) — PR en GitHub

Petición de Víctor: «¿Podríamos prescindir de uno de los Excel y mantener únicamente el catálogo completo que se guarda en RECURSOS? Creo que este listado realmente es el completo y reúne todo lo necesario». Confirmado: el catálogo tiene todas las columnas del LISTADO (A-C datos DALI, D código SAP, E-N datos SAP, O activo) y además proveedor, clasificación, código de proveedor y precio. Respuestas: nadie abre el LISTADO fuera de la Consola; primero esto y después la acción «Asignar SAP pendientes».

**Riesgo que se corrige:** la Acción 2 escribía código, descripción, unidad y activo en el LISTADO por **posición de fila** (fila 8+n, en el orden de ARTICULOS_DALI) y el código SAP de la columna D se quedaba en su fila. Si DALI quitaba un código de en medio o intercalaba uno, todos los SAP de debajo quedaban emparejados con el artículo de al lado. Ahora todo va por código DALI (prueba `test_sap_por_codigo_aunque_dali_quite_e_intercale_codigos`).

**Cómo (para cambiar lo menos posible la lógica que ya funcionaba):** `app/comun/catalogo_local.py` ofrece el catálogo con la misma forma que el LISTADO (filas desde la 8, columnas A..O).
- Solo leían (cambia la línea que abría el archivo): Acción 4 e INC (`_leer_tabla_cruce_listado_sap`, búsqueda del archivo para la ventana de faltantes), paso 27b de la transformación de la tarifa, y RINFO (`_localizar_ruta_listado_dali` → `_localizar_ruta_catalogo`, con el nombre antiguo como alias; 3 lecturas en `creador_rinfo` y 1 en `generador_existente`).
- Acción 3: el cruce de siempre sobre un libro en memoria sacado del catálogo; al final, `tabla_sap_desde_libro` y regenerar el catálogo con esos datos. La auditoría de SAP duplicados sigue igual (va antes).
- Acción 2: regenera el catálogo (DALI de ARTICULOS_DALI; SAP, código de proveedor y precio del catálogo anterior, por código DALI).
- Ventana de SAP faltantes: escribe el código SAP en el catálogo, con el bloqueo del catálogo (se suelta pase lo que pase) y, al guardar, envía los cambios a la web (`_tras_cambiar_sap_en_catalogo`). Se quita `_refrescar_sap_catalogo_para_dali`, que copiaba del LISTADO al catálogo. «Modificar directamente en el Excel» abre ahora el catálogo.
- Paso único: `_pasar_listado_al_catalogo()` al iniciar sesión y al regenerar. Si hay LISTADO, sus datos SAP pasan al catálogo (manda el LISTADO, como en cada Acción 2/3 hasta ahora), queda un informe `RECURSOS/paso_listado_a_catalogo_<fecha>.txt` con las diferencias y el LISTADO se renombra a «LISTADO CODIGOS DALI - SAP (antiguo, ya no se usa).xlsx» (no se borra). Lo hace el primer PC que abra esta versión.
- Nuevo riesgo cubierto: «descargar el catálogo de Catálogo Asignaciones» sustituye el archivo local. Sin LISTADO, un código SAP escrito en la Consola y aún no enviado («Ahora no», sin conexión) solo está en el catálogo local: al descargar, si la web no tiene SAP para ese artículo, se conserva el local (`conservar_sap_local`); si los dos tienen y no coinciden, manda la web.
- Se quita `_proteger_hoja_destino` y la contraseña de protección de hojas que estaba escrita en el código (4 sitios; el repositorio es público).
- Fallo encontrado y corregido en su propio commit: el paso 27b de la tarifa leía la «unidad SAP» de la columna F del LISTADO, que desde agosto es «Texto UM»: la descripción salía «… - Kilogramo» en vez de «… - KG» (como el de la sección 496, que se quedó sin corregir aquí).
- También en su propio commit: se recupera el encabezado «Próximos pasos» de este historial, borrado por error al añadir la sección 53.
- Pruebas: `tests/test_catalogo_local.py` (10) y `tests/test_catalogo_unico.py` (5, de punta a punta con las clases reales: regeneración, paso del LISTADO, primera vez sin catálogo, Acción 3 y la ventana de SAP faltantes). 174 en total.
- **Por probar en Windows con datos reales:** el paso del LISTADO al abrir (revisar el informe de diferencias), una Acción 2 y una 3 completas, una tarifa con SAP faltantes y un RINFO (nuevo y desde Purchasing existente).
- **Ojo al publicar:** las copias antiguas de la Consola siguen buscando el LISTADO. Cuando el primer PC lo haya pasado al catálogo, una Consola sin actualizar dirá «Listado no encontrado» en las Acciones 2, 3 y 4 (sin estropear nada): conviene que todos actualicen.
- **Manual:** pendiente de regenerar con la próxima versión (la sección 5 habla del LISTADO).

---

## 55. Acción 8: Asignar SAP pendientes (13 nov 2026) — PR en GitHub

Petición de Víctor: «una nueva acción, parecida a cuando se abre la ventana para introducir los códigos SAP faltantes en una tarifa, pero con todos los códigos DALI activos sin SAP, para que el usuario vaya grabando los SAP en el orden que quiera». Decisiones: desde la Consola (no desde la web: el código SAP y sus datos salen de los listados de SAP que solo tiene la Consola); botón nuevo (8); un código que no esté en `Productos.xlsx` se anota igualmente y se informa de que hasta que no se descarguen de nuevo `Productos.xlsx` y `Listas de productos.xlsx` en RECURSOS y se pulse otra vez la Acción 3 no quedará todo cumplimentado.
- `app/comun/asignar_sap.py` (sin tkinter): pendientes (activos sin SAP), filtros sin acentos ni mayúsculas, validación del código, consulta en `Productos.xlsx`, códigos repetidos (con la misma forma que usa `VentanaResolverSAPDuplicados`) y aplicar al catálogo.
- `app/ui/ventana_asignar_sap.py`: tabla con buscador y filtros por proveedor y familia (pueden ser cientos o miles: no una casilla por fila como en la ventana de faltantes). Se elige una fila, se escribe el código y con Intro se asigna y pasa al siguiente sin asignar; al lado, lo que dice `Productos.xlsx` (verde si está, naranja si no). «Guardar en el catálogo» en un hilo; las filas guardadas desaparecen y se sigue. Al cerrar con códigos sin guardar, pregunta. La pregunta de códigos repetidos y el final del guardado los atiende la ventana desde el hilo principal (sondeo), sin tocar Tk desde el hilo de fondo.
- `app/principal/accion_asignar_sap.py`: guarda bajo el bloqueo del catálogo y después completa los datos SAP con el mismo cruce de la Acción 3 (que regenera el catálogo y envía a Catálogo Asignaciones). Si falta `Productos.xlsx`, `Listas de productos.xlsx` o `ARTICULOS_DALI.xlsx`, solo se envían los códigos.
- La lectura de `Productos.xlsx` se movió sin cambios a `sap_helpers.leer_productos_xlsx` (commit propio) para compartirla.
- Pruebas: `tests/test_asignar_sap.py` (6) y `tests/test_accion_asignar_sap.py` (5: guardado con repetidos resueltos o cancelados, completar los datos con el cruce de la Acción 3 con archivos inventados, y la ventana en pantalla virtual). 185 en total. Ventana vista en pantalla virtual con datos inventados.
- **Por probar en Windows con datos reales:** abrir la acción con el catálogo real (cuántos pendientes salen y si la tabla va fluida), asignar algunos códigos (uno que esté y otro que no esté en `Productos.xlsx`) y comprobar el catálogo, el resumen de la Acción 3 y la ventana de cambios para Catálogo Asignaciones.
- **Manual:** pendiente de regenerar con la próxima versión (botón 8).

---

## 56. Manual de usuario al día (13 nov 2026) — PR en GitHub

Petición de Víctor: «revisar los manuales de Catálogo Asignaciones y Consola y actualizarlos».
- **Capturas** (`docs/manuales_fuente/capturas.py`): la consola se arranca sin el inicio de sesión real y su ventana se fotografía aparte; el proyecto de ejemplo ya no lleva LISTADO sino un catálogo inventado; capturas nuevas `c_login`, `c_publicar` (cambios para Catálogo Asignaciones) y `c_asignar_sap` (Acción 8); `c_sap_faltantes` con «Guardar en el catálogo»; la principal con el botón 8 y la versión del `.exe` que llevará el manual (v 10.2.52); fuera `c_credenciales` (ya lo hace el inicio de sesión).
- **Texto** (`manual_usuario.js`): inicio de sesión (capítulo 2), archivos del proyecto sin LISTADO (4), capítulo 5 «El catálogo DALI / SAP» (Acciones 1, 2, 3 y 8, descarga del catálogo y nota del paso del LISTADO), códigos SAP faltantes en el catálogo (6), capítulo 8 nuevo «Cambios en Catálogo Asignaciones» y tabla de problemas frecuentes al día (10). 27 páginas, 31 apartados en el índice de la consulta.
- Regenerados `docs/Manual_Usuario_ConsolaRegistroInfo.docx` / `.pdf` y copiados el PDF y `manual_indice.json` a `assets/` (van dentro del `.exe`). La consulta del manual encuentra los apartados nuevos («usuario no autorizado», «asignar sap pendientes», «enviar cambios a la web»).
- En commits propios: (1) los comentarios y la documentación decían v10.2.52 / v10.2.54 / v10.2.56 para lo de hoy, pero todo salió junto en la **v10.2.50** (borrador compilado del commit 86d157c); (2) textos visibles que aún nombraban el LISTADO (aviso de la tarifa «sin DESCRIPCION/UNIDAD SAP», ventana de duplicados, auditoría de la Acción 3 y mensajes de RINFO).
- **Para que llegue a los compañeros:** compilar otra vez (saldrá la v10.2.52, con el manual nuevo dentro) y publicar esa en lugar del borrador v10.2.50.

---

## 57. Acción 8: copiar los datos del artículo para crear el material en SAP (13 nov 2026) — PR en GitHub

Petición de Víctor (con una captura de la ventana real, 560 pendientes): «en esta ventana se deberá poder copiar la información para pegarla en la web de SAP al crear el nuevo material, ya lo hacemos en la ventana de códigos DALI sin SAP en la Acción 4».
- La tabla (Treeview) no deja seleccionar texto. Ahora el artículo elegido sale abajo en casillas de **solo lectura** (código DALI con sus ceros, descripción y unidad), seleccionables como en la ventana de faltantes de la Acción 4, cada una con **📋 Copiar**. Debajo, proveedor y familia; al copiar se confirma «✔ Copiado (…)».
- Clic derecho en la tabla: copiar código DALI, descripción, unidad, proveedor o la fila entera (separada por tabuladores). Ctrl+C con la tabla activa copia la descripción.
- «Código SAP», «Asignar» y «Quitar» siguen juntos en su propia fila.
- Prueba nueva en `tests/test_accion_asignar_sap.py` (portapapeles real en pantalla virtual). 186 en total.
- Manual: captura y leyenda de la Acción 8 al día (marca 6) y paso «copia su descripción y su unidad para pegarlas en SAP»; PDF e índice copiados a `assets/`.
- **Por probar en Windows:** copiar y pegar en la web de SAP.

---

## 58. Compilación sin el aviso de Node.js 20 y pendiente del «Precio €» cerrado (13 nov 2026) — PR en GitHub

Víctor dio el visto bueno a dos cosas que ofrecí al repasar los pendientes:
- **Workflow** (`.github/workflows/compilar.yml`): GitHub avisaba «Node.js 20 is deprecated». Se suben las acciones a la primera versión que ya usa Node 24, comprobado en su `action.yml`: `actions/checkout` v4 → v5, `actions/setup-python` v5 → v6 y `actions/upload-artifact` v4 → v6 (la v5 todavía usaba Node 20). Las opciones que usa el workflow (`python-version`, `name`, `path`, `retention-days`) no cambian. Lo mismo en el Organizador y en la app del móvil (con `actions/setup-java` v4 → v5).
- **Pendiente de la sección 37** («¿guardará la web el "Precio €"?»): resuelto con la etapa 6 (secciones 52 y 54): la web guarda el precio y el código de proveedor de cada tarifa (Acción 4) y una descarga del catálogo ya no pierde los códigos SAP locales.
- **Por probar:** la próxima compilación desde Actions (debería salir sin el aviso).

---

## 59. La actualización automática falla si el `.exe` está en una unidad de red (13 nov 2026) — PR en GitHub

Captura de Víctor al actualizar de la 10.2.50 a la 10.2.54: «Actualización no completada: No se pudo renombrar el programa actual: [WinError 32] El proceso no tiene acceso al archivo porque está siendo utilizado por otro proceso: 'G:\\…\\CODIGO\\TARIFA_Finder.exe' -> '…TARIFA_Finder.anterior.exe'».
- **Causa:** la actualización (sección 48) renombra el `.exe` abierto a `.anterior.exe`. En un disco local Windows lo deja; en una carpeta compartida de red (G:), no. Ya estaba así desde la sección 48: las pruebas en Windows (sección 50) se hicieron con el `.exe` en disco local.
- **Arreglo** (`app/comun/actualizaciones.py`): si ese renombrado falla, `sustituir_exe` lanza `ExeEnUso` (hija de `RuntimeError`) sin haber tocado nada, y `sustituir_al_cerrar` deja en `%TEMP%` un `actualizar_consola_<pid>.cmd` y lo lanza oculto. El script espera a que termine la Consola (hasta 90 s), mueve `.nuevo.exe` sobre el `.exe` (hasta 60 reintentos, uno por segundo: el proceso de arranque de PyInstaller lo suelta un instante después), abre el `.exe` (el nuevo o, si no se pudo mover, el de siempre) y se borra solo. Espera con `ping` y no con `timeout`, que sin consola falla al momento. La ventana (`app/ui/ventana_actualizacion.py`) lo explica y cierra la Consola, que se vuelve a abrir sola. En disco local todo sigue igual.
- **Pruebas** (`tests/test_actualizaciones.py`, 3 nuevas, 189 en total): renombrado con WinError 32 → `ExeEnUso` y el `.exe` intacto; texto del `.cmd` (rutas con espacios, tilde y `%`, espera al PID, sin `timeout`, sin bucles sin fin, se borra solo); y que se lanza oculto con el entorno de PyInstaller limpio.
- **Para la actualización que ya ha fallado:** quien actualiza es la versión instalada (10.2.50), que no lleva el arreglo, así que esta vez hay que terminar a mano (cerrar la Consola; en `CODIGO`, renombrar `TARIFA_Finder.exe` a `TARIFA_Finder.anterior.exe` y `TARIFA_Finder.nuevo.exe` a `TARIFA_Finder.exe`; abrirla). A partir de la versión que lleve este arreglo, las siguientes se instalan solas también en G:.
- **Por probar en Windows:** actualizar con el `.exe` en G: (de la versión con el arreglo a la siguiente).

---

## 60. Acción 8 con tabla editable, guía de los listados de SAP y sin preguntas de catálogo (13 nov 2026) — PR en GitHub

Peticiones de Víctor del 13 nov 2026:
- **«Me gusta más este sistema para la Acción 8, pero mantener los filtros»** (con una captura de «Códigos SAP faltantes» de la Acción 4). `app/ui/ventana_asignar_sap.py` se rehízo con esa tabla: una fila por artículo con el código DALI, la descripción, el formato, el proveedor y la familia en celdas de solo lectura seleccionables (Ctrl+C copia la celda; clic derecho → copiar cualquier dato o la fila entera, para pegarlo en SAP al crear el material) y la columna «CÓDIGO SAP (introducir)»; Intro (o flecha abajo) pasa a la fila siguiente. Al lado, «EN PRODUCTOS.XLSX»: verde si está, naranja si no está o si el código está repetido en otra fila, rojo si no es válido. Se mantienen el buscador y los filtros por proveedor y familia, y lo escrito se conserva al filtrar (una `StringVar` por DALI). Como mucho 250 filas a la vez (con miles, Tk se vuelve lento): para el resto, filtrar. El guardado (hilo, duplicados, cruce de la Acción 3) no cambia.
- **Avisar de que faltan los listados de SAP actualizados.** Tras guardar códigos SAP en la Acción 8 o en «Códigos SAP faltantes» de la Acción 4, si alguno no está en `Productos.xlsx`, `App._avisar_listados_sap` abre `app/ui/ventana_listados_sap.py`: explica que los códigos ya van a la web pero sus datos SAP no, y guía con imágenes la descarga de `Productos.xlsx` (aplicación de SAP «Gestionar datos maestros de producto») y `Listas de productos.xlsx` («Lista de productos»): «Ir», botón ⌄ de exportar (el último de la barra, «Abrir menú») → «Exportar como…» → nombre y formato Excel → «Exportar» → guardar en RECURSOS. La ventana enseña si cada archivo ya se ha descargado de nuevo (fecha de modificación). «Ya están en RECURSOS» lanza sola la Acción 3 (si alguno no se ha renovado, pregunta antes); «Más tarde» avisa de que la web queda parcialmente actualizada (y lo deja en la consola). Las imágenes son esquemas dibujados a partir de las capturas de Víctor (`compilacion/generar_guia_sap.py` → `assets/guia_sap_*.png`, en `ASSETS_NECESARIOS`); las capturas originales no llegaron como archivo a la sesión: si se prefieren, basta con dejarlas en `assets/` con el mismo nombre. Lógica sin tkinter en `app/comun/listados_sap.py`. El mensaje de la tarifa «DALI sin DESCRIPCION/UNIDAD SAP» ya no habla de la transacción ME3N, sino de esas dos aplicaciones, y la ventana de faltantes ya no lleva el «Recuerda: actualiza Productos…».
- **«Sigue saliendo "Catálogo DALI completo — puede estar desactualizado"; ya no debería porque la conexión es directa con la web»** (con dos registros). Se quitaron esa pregunta (Acción 4, `_catalogo_reciente_o_confirmar`, que ahora devuelve siempre True) y la equivalente de las Acciones 2 y 3 («comprobar actualización», `_confirmar_catalogo_actualizado`). Con la etapa 6 el envío a la web solo manda lo cambiado y deja protegido lo editado allí, así que no hace falta descargar el catálogo antes. En el registro se veía además que la descarga tardaba más de 60 s y fallaba («The read operation timed out»). Las funciones de descarga (`_descargar_catalogo_dali_web*`) quedan sin uso, por si se quiere un botón.
- Esta rama incluye también el arreglo de la actualización en carpetas de red (sección 59, PR propia), porque los dos tocan el historial, CLAUDE.md y el manual.
- **Manual:** capturas nuevas de la Acción 8 y de la guía, apartado «Descargar los listados de SAP», tabla de archivos con la aplicación de SAP de cada listado, nota de la carpeta de red en las actualizaciones y filas nuevas en «Consulta rápida». PDF e índice copiados a `assets/`.
- **Pruebas:** 196 (las de la ventana de la Acción 8 rehechas para la tabla, y `tests/test_listados_sap.py` nuevo: lógica, ventana y enganche con la Acción 3).
- **Por probar en Windows:** la Acción 8 con muchos pendientes (rapidez al filtrar) y el clic derecho; la guía con los listados reales (que «Ya están en RECURSOS» lance la Acción 3 y que esta complete los datos).

---

## 61. Acción 6: «Abrir en Excel» a la primera (13 nov 2026) — PR en GitHub

Captura de Víctor: «desde las últimas actualizaciones, debo pulsar 2 veces en abrir para que se abra». La consola registraba las dos pulsaciones («Acción 6 — Abriendo en Excel» dos veces), así que el clic llegaba y el archivo se mandaba abrir las dos veces.
- **Causa probable:** la ventana de la Acción 6 es modal (`grab_set`) y Windows no deja que un programa recién abierto le quite el primer plano. Excel se abría **detrás** de la Consola y la segunda pulsación solo lo traía delante (con el archivo ya abierto, Excel se activa). No se ha podido reproducir sin Windows.
- **Arreglo:** `abrir_con_su_programa(ruta)` (`app/comun/tarifa_core.py`) llama antes a `AllowSetForegroundWindow(ASFW_ANY)` para que Excel pueda ponerse delante; fuera de Windows, `xdg-open`. En la Acción 6, tras abrir el archivo, la ventana suelta el modo modal y se cierra (lo siguiente se hace en Excel), y la consola dice «Edítalo en Excel, guárdalo y ciérralo; después, Acción 4». «Abrir resultado» (Acción 5) usa la misma función.
- **Pruebas:** `tests/test_abrir_con_su_programa.py` (3): el permiso va antes de abrir, fuera de Windows no falla, y en la ventana de la Acción 6 un solo clic abre el archivo una vez y cierra la ventana. 199 en total.
- **Por probar en Windows:** que Excel salga delante a la primera, en la Acción 6 y en la Acción 5.

---

## 62. ⚠️ Listas de productos.xlsx con otras columnas vació la Categoría valoración (13 nov 2026) — PR en GitHub

Registro de Víctor del 13 nov 2026 (12:09–12:34, v10.2.56): tras asignar 4 códigos SAP en «Códigos SAP faltantes», descargó los listados de SAP y pulsó «Ya están en RECURSOS». La Acción 3 que se lanzó sola dijo «7466 código(s) con Categoría valoración distinta según el centro» (con nombres de centro como «GUAYARMINA PRINCESS (0110)»), «0 materiales con Categoría valoración desde Listas de productos.xlsx» y «7159 código(s) SAP sin coincidencia», y envió a Catálogo Asignaciones «Datos SAP: 7159 cambiado(s)».
- **Causa:** `_leer_categoria_valoracion` leía por posición: A = código SAP y F = Categoría valoración. La exportación nueva traía en la A «QUESO BRIE (10100050)» (descripción y código, como SAP exporta los campos con clave) y en la F el centro. Ningún código casó, así que la Acción 3 limpió la columna K del catálogo (como hace siempre antes de rellenar) y la dejó vacía, y el envío a la web mandó esos 7.159 cambios. Ya estaba así antes; salió ahora porque la exportación tenía otras columnas.
- **Arreglo** (`app/comun/sap_helpers.py`): `leer_listas_productos` busca las columnas por su cabecera («Producto» y «Categoría valoración», sin importar acentos) y saca el código de «DESCRIPCIÓN (código)» (`clave_entre_parentesis`). Sin esas cabeceras usa A y F como siempre, **sin** sacar nada de paréntesis, para no colar el código del centro como categoría. `comprobar_listas_productos` para la Acción 3 (y el cruce de la Acción 8) **antes de escribir** si el listado no casa con Productos.xlsx (menos de la mitad de sus códigos) o no trae ninguna categoría, con un mensaje que dice cómo volver a descargarlo. Los conflictos por centro se resumen en 20 líneas (el registro tenía 7.500).
- ⚠️ **Datos en producción:** el catálogo local y la web tienen ahora vacía la Categoría valoración de esos 7.159 materiales. **Se recupera** pasando la Acción 3 con la versión que lleva este arreglo y un Listas de productos.xlsx que tenga las columnas «Producto» y «Categoría valoración»: rellena la columna K y la Consola envía a la web solo esas diferencias. Es idempotente (repetirla no cambia nada más). Hasta entonces, no pasar la Acción 3.
- **Pruebas:** `tests/test_listas_productos.py` (6): formato de siempre, la exportación con «DESCRIPCIÓN (código)» y otras columnas, el archivo sin cabeceras conocidas (se para), vacío (se para), los paréntesis, y que la Acción 3 lanza el error y lo dice en la consola. 205 en total (incluye la sección 61, que va en la misma rama).
- **Por probar con datos reales:** el Listas de productos.xlsx que se descargó ese día (si sus cabeceras no son «Producto» y «Categoría valoración», la Acción 3 se parará y habrá que ver sus nombres).

---

## 63. Barra de progreso hasta el final, tarifa abierta en Excel y categoría de valoración recuperada (13 nov 2026) — PR en GitHub

Registro de Víctor de las 12:59–13:03 (v10.2.58) y sus archivos (catálogo, Productos.xlsx y Listas de productos.xlsx):
- **Recuperada la Categoría valoración** (sección 62): la Acción 3 con la v10.2.58 leyó «7159 materiales con Categoría valoración desde Listas de productos.xlsx» y envió a la web los 7.159 cambios. El Listas de productos.xlsx nuevo trae «Producto» en la columna A («QUESO BRIE (10100050)») y «Categoría valoración» en la **D**, con «Centro» en la F: confirmado que la lectura por cabecera era necesaria.
- **«No hay sincronización entre el log y la barra de tareas, termina en verde siempre sin haber terminado».** La barra se completaba al acabar la parte local, pero el envío a Catálogo Asignaciones seguía en segundo plano (en el registro, de 13:01:09 a 13:02:06). `CanvasProgressBar.ocupar()/liberar()` (`tarifa_core.py`): `_publicar_catalogo_web` la ocupa con «Enviando cambios a Catálogo Asignaciones…» y la libera al acabar el último envío; mientras tanto, `completado()` y `reset()` quedan pendientes y se aplican al terminar. Pruebas en `tests/test_barra_progreso.py` (4).
- **El «[INCOMPLETO]» reaparecía.** A las 12:43 y a las 13:00 la Acción 4 renombró la tarifa de PRO A PRO (sin [INCOMPLETO]) y poco después volvía a encontrarla con [INCOMPLETO]. Lo más probable: seguía abierta en Excel desde la Acción 6, y al guardar en Excel se creaba otra vez con el nombre antiguo. Antes de renombrar se comprueba el archivo «~$…» que deja Excel (`sap_helpers.abierto_en_excel` / `comprobar_cerrado_en_excel`, en los tres sitios de `accion_tarifa.py`); si está abierta, no se renombra y se pide guardarla y cerrarla. El mensaje final ya no dice «TARIFA PREPARADA» si no se pudo quitar [INCOMPLETO]. Pruebas en `tests/test_abierto_en_excel.py`. **Conviene** revisar en TARIFAS si quedan las dos copias (con y sin [INCOMPLETO]) y quedarse con la buena.
- 210 pruebas.
- **Por probar en Windows:** que la barra siga en movimiento hasta el final del envío, y que con la tarifa abierta en Excel la Acción 4 avise y no la renombre.

---

## 64. Calendario en «Fechas de validez del Registro Info» (13 nov 2026) — PR en GitHub

Petición de Víctor (con captura): «establecer calendario para no tener que escribir las fechas manualmente con su desplegable; la norma de pegado de las fechas en formato no debe cambiar para el RINFO».
- Botón 📅 junto a «Inicio» y «Fin» en `VentanaFechasRINFO` (`app/rinfo/ventanas_rinfo.py`). Abre `app/comun/selector_fecha.py`: calendario propio (sin dependencias nuevas, solo tkinter y `calendar`), en el mes de la fecha que haya en la casilla, con desplegables de mes y año, ◀ ▶, «Hoy» y semanas de lunes a domingo.
- Al pulsar un día se escribe en la casilla como **dd.mm.aaaa**, el formato de siempre: la validación (`_parsear_fecha`) y lo que se pega en la hoja 3 del RINFO no cambian. La casilla se sigue pudiendo escribir a mano.
- **Pruebas:** `tests/test_selector_fecha.py` (3): formato y lectura, semanas que empiezan en lunes, y en la ventana real, elegir en el calendario y confirmar devuelve `("01.10.2026", "31.03.2027")`. 213 en total.
- **Por probar en Windows:** el aspecto del calendario y el icono 📅.

---

## 65. Fechas de validez del Registro Info según el periodo de la tarifa (13 nov 2026) — PR en GitHub

Registro de Víctor de las 13:53–13:58 (v10.2.60): la tarifa de PRO A PRO dice «4º TRIMESTRE 2026», pero el Registro Info se creó con `inicio=01.01.2026 fin=31.12.2026`, que es justo lo que la ventana proponía por defecto (año en curso). Resultado en el RINFO: «absorción TOTAL» de periodos anteriores, 430 periodos cerrados y 530 vigencias recortadas (las que llegaban al 31.03.2027). Propuesta aceptada por Víctor («sí, perfecto»):
- **Fechas propuestas** (`app/comun/fechas_tarifa.py`, sin tkinter): del periodo de la tarifa (celda C3, «Periodo:», la escribe la Acción 4): trimestres («4º TRIMESTRE 2026», «T4», «4T», «IV TRIMESTRE»), semestres, meses o rangos de meses («OCT-DIC 2026», «Octubre 2026 - Marzo 2027», también cruzando de año), dos fechas («01/10/2026 - 31/03/2027») o el año suelto. Si no se entiende, las últimas fechas usadas en este PC (`%LOCALAPPDATA%\ConsolaRegistroInfo\ultimas_fechas_rinfo.json`); si no hay, el año en curso, como antes. La ventana dice de dónde salen.
- **Aviso al confirmar:** si las fechas no coinciden con el periodo de la tarifa, o si el inicio es anterior a hoy y la tarifa no indica periodo, se pide confirmación con el motivo; «No» deja corregirlas. Si coinciden con la tarifa no pregunta nada (aunque el inicio sea anterior a hoy: es la retroactividad de la propia tarifa).
- El formato que se pega en el RINFO (dd.mm.aaaa) no cambia. `VentanaFechasRINFO(parent, on_confirm, periodo="")`: los dos sitios que la abren (`crear_registro_info.py`) le pasan el periodo de la tarifa elegida.
- **Pruebas:** `tests/test_fechas_tarifa.py` (6): periodos de ejemplo, propuesta, avisos del caso del registro, últimas fechas, lectura de C3 y la ventana real (propone 01.10.2026 – 31.12.2026, pregunta si se cambia a 01.01.2026 y no pregunta con las del periodo). 219 en total.
- ⚠️ **El RINFO de PRO A PRO del 13 nov (13:58)** se generó con 01.01.2026 – 31.12.2026: no importarlo en SAP si esas no eran las fechas buenas; volver a crearlo.

---

## 66. La Acción 1 termina en la web y desaparece la Acción 2 (13 nov 2026) — PR en GitHub

Petición de Víctor (primer paso de «Próximos pasos»): auditar qué pasos actualizan la web y que la Acción 1, después de crear `ARTICULOS_DALI.xlsx`, lo vuelque directamente en el catálogo y en Catálogo Asignaciones, preguntando antes si se quiere revisar el Excel (Sí / No) y con el botón para actualizar oculto hasta contestar; con eso, quitar la Acción 2 («la idea es reducir pasos y que todo sea fluido y actualizado en la web lo antes posible»).
- **Auditoría** (qué escribe en `catalogo-dali-completo.xlsx` y si después envía a la web): Acción 3 (cruce + `_regenerar_catalogo_dali_completo(tabla_sap=…)`, que publica; incluye la resolución de SAP repetidos), Acción 4 (`_actualizar_codigo_proveedor_catalogo`, publica precio y código de proveedor; su ventana de SAP faltantes publica con `_tras_cambiar_sap_en_catalogo`), Acción 6 (la misma ventana de SAP faltantes, publica), Acción 8 (guarda y completa con el cruce de la Acción 3, o publica solo los códigos si faltan listados), paso del LISTADO antiguo (publica si había diferencias) y la antigua Acción 2 (regenera y publica). **El único paso que no llegaba a la web era la Acción 1**, que solo creaba `ARTICULOS_DALI.xlsx`. `_descargar_catalogo_dali_web*` escribe el Excel desde la web, pero no se usa.
- **Final de la Acción 1** (`app/ui/ventana_volcado_dali.py`, lógica en `app/comun/volcado_dali.py`): en lugar del mensaje de resultado, una ventana con ese mismo resumen (en colores: faltantes en rojo) y «¿Desea revisar ARTICULOS_DALI.xlsx en Excel antes de actualizar Catálogo Asignaciones?» **Sí / No**. El botón **«Actualizar Catálogo Asignaciones»** no se coloca hasta contestar. «Sí» abre el Excel (`abrir_con_su_programa`, que lo pone delante). Al pulsar el botón: si el Excel sigue abierto (el `~$` que deja Excel) avisa y espera; si se abrió y no se ha guardado nada, pregunta si seguir igualmente; si no, lanza `_volcar_articulos_dali_al_catalogo`. «Cerrar sin actualizar» avisa de que no se ha cambiado nada y de que la Acción 1 ofrecerá usar ese archivo la próxima vez. La Consola no puede saber cuándo se cierra Excel, por eso el botón sale al contestar y la comprobación se hace al pulsarlo.
- **La antigua Acción 2** (`accion_listado_dali.py`) se queda como `_volcar_articulos_dali_al_catalogo`: el mismo código, sin su pregunta de confirmación (la hace la ventana) y con el recuento y la fecha en `volcado_dali.contar_articulos` / `fecha_encabezado`. Regenera el catálogo (relee `ARTICULOS_DALI.xlsx` con lo corregido a mano) y lo envía a la web con la ventana de resumen de siempre.
- Si faltan ARTICULOS1/2.xls pero hay un `ARTICULOS_DALI.xlsx`, la pregunta de la Acción 1 ahora es «¿Desea usar este archivo para actualizar el catálogo y Catálogo Asignaciones?» y lleva a la misma ventana (antes lanzaba la Acción 2). Si la validación de diccionarios falla (archivo mal descargado de DALI), sale el mensaje de siempre y **no** se ofrece actualizar.
- **Sin botón 2:** el botón 1 se llama «Organizar artículos DALI y actualizar Catálogo Asignaciones» y los demás conservan su número (decisión tomada para no cambiar los mensajes, el manual ni la costumbre de «Acción 3/4»; si Víctor prefiere renumerar, es un cambio aparte). Los mensajes que decían «Ejecute la Acción 2» dicen ahora «Acción 1».
- **Error que ya estaba, en su propio commit:** en la Acción 1, `from tkinter import messagebox` estaba solo dentro de los `except` de `proceso()`, así que `messagebox` era variable local de esa función y los mensajes lanzados antes con `self.after` daban `NameError` en silencio: **nunca salían** el de «faltan ARTICULOS1/2 y no hay ARTICULOS_DALI previo» (con las instrucciones de descarga), el de incidencias de duplicados ni el de validación fallida. Ahora se importa arriba del módulo; lo vigila `tests/test_accion1_mensajes.py`.
- **Manual** regenerado (v 10.2.64, 28 páginas): tabla de acciones, capítulo 5 con la captura nueva `c_volcado_dali` y el recuadro «Ya no hay Acción 2», capítulo 8 y la ventana principal sin botón 2; copiado a `docs/` y, con su índice, a `assets/`.
- **Pruebas:** `tests/test_volcado_dali.py` (15: estado del Excel, recuento y fecha, colores del resumen, que no queda el botón 2, la ventana en pantalla virtual —botón oculto hasta contestar, «Sí» abre el Excel, con el Excel abierto no sigue, sin guardar pregunta— y de punta a punta: lo corregido en el Excel llega al catálogo conservando SAP, código de proveedor y precio, y se lanza el envío a la web) y `tests/test_accion1_mensajes.py` (1). 235 en total.
- **Por probar en Windows con datos reales:** una Acción 1 completa con «Sí» (que Excel se abra delante, corregir algo, guardar, cerrar y actualizar) y con «No»; pulsar «Actualizar» con el Excel aún abierto; la ventana de cambios para Catálogo Asignaciones con altas y datos DALI; y que ahora sí salgan los avisos de la Acción 1 que antes no se veían.

---

## 67. Lo cambiado en la web baja al catálogo Excel; gana la última modificación (13 nov 2026) — PR en GitHub

Petición de Víctor: «la sincronización de las modificaciones realizadas en la web, valores SAP y código proveedor, debería ser automática con el catálogo completo Excel que está en RECURSOS; hay que evitar que cualquier cambio que realice desde la Consola nunca pise la información. Esto sería únicamente posible después del paso 1». Decisiones: en un dato cambiado en los dos sitios **gana la última modificación**; el precio también; la casilla «sustituir lo de la web» sobra (lo decide la fecha).
- **Antes:** nada bajaba de la web al Excel. Lo editado en la web quedaba fuera de los envíos (por artículo, con `Cache.protegidos`), pero el Excel se quedaba con el valor antiguo y la Acción 4 y el RINFO lo usaban: un código SAP corregido en la web no llegaba a las tarifas. Con la casilla marcada, la Consola sí lo pisaba.
- **Base por campo** (`Cache.base`, en `catalogo_web.json`): el último valor en que coincidían Excel y web en cada artículo y campo compartido (`CAMPOS_COMPARTIDOS`: los de datos SAP, precio y código de proveedor). `acordar` la pone al día tras bajar y tras cada envío. `Cache.aplicar_pagina` apunta cuándo se vio cambiar cada campo en la web (`web_cambiado_en`: la hora de modificación del artículo; para el código de proveedor, que la web guarda en otra tabla y no cambia esa hora, la de la consulta, que es igual o posterior).
- **`fusionar`** (sin tkinter): solo cambió la web → baja al Excel; solo el Excel → sube; los dos → gana el más reciente (hora de la web frente a `local_cambiado_en`, cuándo vio la Consola el cambio en el Excel) y se dice en la consola. Sin base (primera vez en el PC): un vacío en el Excel baja; si no, la hora del artículo en la web frente a la del archivo. Un precio o un código de proveedor vacío en el Excel nunca borra el de la web (baja). Los datos DALI no entran: siempre manda la Consola.
- **Cuándo baja:** antes de cada envío (así, al final de la Acción 1 —«después del paso 1»— y de las Acciones 3, 4 y 8) y, con `_traer_cambios_web`, **al empezar** las Acciones 3, 4 (también la reinscripción desde un INC) y 8, para que trabajen ya con lo de la web (un SAP puesto en la web deja de salir en la Acción 8 y la Acción 3 lo completa con `Productos.xlsx`). Sin conexión o sin credenciales, la acción sigue igual.
- **Escritura:** `catalogo_local.escribir_campos` cambia solo esas celdas, por código DALI y bajo `_catalogo_lock`. Si el Excel está abierto, no baja (se avisa) y `quitar_campos` saca esos datos del envío: **tampoco se suben**, para no pisar la web. La copia de la web la usan el envío y la bajada bajo `_cache_web_lock` (en `tarifa_app.py`).
- **Ventana de envío:** sin la casilla; el aviso ✎ explica que lo de la web ya se copió y que lo que queda es lo que la Consola cambió después. Manual: capítulo 8 con el apartado «Lo cambiado en la web llega a tu catálogo» y la captura nueva; regenerado y copiado a `docs/` y `assets/`.
- **Pruebas:** `tests/test_fusion_web.py` (17: las reglas de `fusionar`, `acordar`, las horas de la web, la base guardada, `escribir_campos` y de punta a punta con una web falsa: SAP y código de proveedor de la web bajan mientras el precio de la Consola sube, la bajada antes de una acción, sin conexión, y con el Excel abierto no baja ni se pisa la web). 252 en total.
- **Por probar en Windows con datos reales:** cambiar en la web el código SAP y el código de proveedor de un artículo de pruebas y comprobar que llegan al Excel al lanzar la Acción 3 o 4 y que se usan en la tarifa; cambiar el mismo dato en los dos sitios; y el primer arranque en un PC sin `catalogo_web.json` (descarga completa y base).
- **Límites:** la hora de la Consola es la del PC (si su reloj va muy desviado, la comparación con la de la web puede fallar) y la de un cambio a mano en el Excel es la primera vez que la Consola lo ve.

---

## 68. RINFO de CASA DELFIN: periodo posterior solapado retrasado y aviso agrupado (18 nov 2026) — PR en GitHub

Revisión de los logs del 13 al 18 nov 2026 pedida por Víctor. `RINFO CASA DELFIN,SA [16-11-2026]` tardó 68 min: de ellos, ~64 en el paso 6c, que escribió **9.540** líneas «H3 fila N [...]: cierre inválido evitado en paso 6c … Fila omitida», una por fila y centro. Como ya se vio en el paso de propagación (comentario de `generador_existente.py`, «llamar a _log() una vez por fila fuerza una repintada de la consola»), escribir en la consola fila a fila es lo que se come el tiempo.
- **Cambio:** ese aviso pasa por `_LogAgrupado` (`_agr_inicio_retrasado_6c`, con su `flush()` junto a los otros del paso 6c): una línea por material y periodo con la lista de centros y filas. Lo que se hace con las filas no cambia.
- **Además, la causa (decisión de Víctor, 18 nov 2026: «retrasar el heredado para que no se solapen, el nuevo queda íntegro»):** el aviso salía en la rama del solapamiento parcial con I_nueva ≤ I_per y J_per > J_nueva (periodo heredado **posterior** que empieza dentro del nuevo y acaba después). Calculaba el cierre como I_per − 1, siempre anterior a I_per, así que la fila se omitía siempre: el RINFO quedaba con dos precios para los mismos días y, si no había otro solape, la rama «sin solape» sobrescribía con el periodo y el precio nuevos la fila más reciente, que es justo la posterior. Ahora es el **CASO C**: el heredado pasa a empezar en J_nueva + 1 (col I), se marca como modificado (Z=X) y el periodo nuevo se crea aparte en los pasos 9b/10, como en el CASO B. El aviso dice «periodo posterior solapado — inicio retrasado …», una línea por material. En el CASO B (I_nueva > I_per) el cierre I_nueva − 1 siempre es válido y se quita la comprobación que ya no hacía falta.
- **Pruebas:** `TC21.test_periodo_posterior_solapado_se_retrasa_y_el_nuevo_queda_integro` (código real 6c → 9b → 10, el caso de CASA DELFIN con dos centros: nuevo 01.03.2026–28.02.2027 a 11 € y posterior 01.03.2027–31.05.2027 a 10 €; una sola línea con «2 centros (0110,0120)») y `test_periodo_posterior_que_empieza_el_mismo_dia_tambien_se_retrasa`. `_ejecutar_cadena` admite `mensajes=` para recoger el log. 254 pruebas.
- **Comprobar en SAP:** que al importar el RINFO se acepta el cambio de «Válido de» del periodo posterior (SAP, al crear una condición que solapa, ya recorta las existentes de la misma forma).
- **En Windows:** `test_casos_limite_pir` falla en una consola cp1252 al imprimir los emojis (también sin este cambio); con `PYTHONIOENCODING=utf-8` pasa. Ojo: las pruebas con tkinter abren ventanas de la Consola en el PC; lanzarlas cuando no moleste.
- **Por probar en Windows con datos reales:** volver a generar un RINFO grande (CASA DELFIN o PILSA), comparar el tiempo y revisar en Hoja 3 los materiales del aviso «inicio retrasado».

---

## 69. Al cambiar de proveedor no vuelve el precio del anterior (18 nov 2026) — PR en GitHub

Petición de Víctor, tras la revisión de los logs del 13 al 18 nov 2026: «cuando se cambia de proveedor el precio ya no corresponde, entonces el borrado o cambio de precio a su nuevo proveedor debe ser corregido».
- **Antes:** al regenerar el catálogo, `_regenerar_catalogo_dali_completo` vacía el precio y el código de proveedor de los artículos que cambian de Proveedor Asignado («CASO IRREGULAR … vaciados»). Pero en el mismo envío `_bajar_de_la_web` los volvía a traer de la web (un vacío en el Excel no borra lo de la web) y la web conservaba el precio. Caso real GARAU (18-11): 182 artículos vaciados, 182 traídos otra vez de la web y luego «Siguen distintos de la web: 180» (la web guarda el código de proveedor por proveedor, así que con el proveedor nuevo lo ve vacío). También CANDELAS, BORGES y EMICELA.
- **Cambio en la Consola:** `catalogo_web.fusionar` no baja el precio ni el código de proveedor de un artículo cuyo Proveedor Asignado en el Excel es distinto del de la web (cambio de proveedor aún no enviado). Los datos SAP siguen bajando igual, y con el mismo proveedor un precio vacío en el Excel sigue sin borrar el de la web.
- **Cambio en la web** (`dali-sap-articulos-app`, v1.20.69, su PR): al recibir el proveedor nuevo (`accion2`) vacía el precio del anterior. Sin ese cambio, en la pasada siguiente el precio antiguo volvería a bajar: **hay que fusionar los dos**, primero el de la web.
- **Prueba:** `test_fusion_web.test_cambio_de_proveedor_no_baja_el_precio_del_anterior` (caso GARAU: el código SAP baja, el precio y el código de proveedor no, y no se intenta borrar nada en la web). 254 pruebas.
- **Por probar en Windows con datos reales:** cambiar el proveedor asignado de un artículo de pruebas en DALI, pasar la Acción 1 y comprobar que el precio queda vacío en el Excel y en la web, sin «Siguen distintos», y que la tarifa del proveedor nuevo lo rellena en la Acción 4.

## 70. Aviso cuando no se puede acceder a Catálogo Asignaciones (18 nov 2026) — PR en GitHub

Petición de Víctor: «¿se puede lanzar un aviso en la consola cuando no se pueda acceder a Catálogo Asignaciones?». Antes solo salía una línea WARN en el log y la acción seguía con el Excel sin que se notara.
- **Indicador en la cabecera**, debajo de la versión: «● Catálogo Asignaciones: sin comprobar / conectado (verde) / sin conexión desde las HH:MM (rojo)». Se pone en verde al iniciar sesión y se actualiza en cada conexión (`_pintar_indicador_web`, desde cualquier hilo con `after`).
- **Ventana de aviso** (`app/ui/ventana_sin_conexion.py`) la primera vez que falla al traer lo cambiado en la web (`_traer_cambios_web`) o al enviar (`_publicar_catalogo_web_una_vez`): qué no se ha podido hacer, la causa y que la Consola sigue con el catálogo Excel. «Reintentar» vuelve a intentarlo en el momento (también el envío); «Seguir sin la web» sigue. Mientras siga sin conexión no se repite en cada acción (solo el indicador y el log); al volver a conectar, se reinicia. Credenciales rechazadas o sin permiso: solo «Entendido».
- **Causa en palabras claras** (`app/comun/estado_web.py`, sin tkinter): sin red, la web arrancando (Render en plan gratuito tarda hasta un minuto tras un rato sin uso: «espera y pulsa Reintentar»), error de la web (HTTP 5xx), credenciales, permiso u otro.
- **Pruebas:** `tests/test_estado_web.py` (tipos de fallo, cuándo avisa, indicador y la ventana con sus botones) y, en `test_publicar_catalogo_web.py`, de punta a punta con la web falsa (`WebFalsa.fallos_login`): un aviso aunque falle dos veces, indicador en rojo y en verde al volver, «Reintentar» que conecta y envía, y sin permiso sin reintentar. 266 pruebas.
- **No cubre** que la web responda con una versión antigua (lo del 18 nov: la publicación en Render falló y la web seguía en v1.20.68). Para eso la web tendría que decir su versión.
- **Por probar en Windows:** desconectar la red (o con la web dormida) y lanzar la Acción 4: aviso, «Reintentar» y «Seguir sin la web». Conviene regenerar el manual (capítulo de la ventana principal y Catálogo Asignaciones).

## 71. Material nuevo sin unidad en el RINFO: la ventana «Códigos SAP faltantes» completa el catálogo (18 nov 2026) — PR en GitHub

Caso real: `RINFO PRO A PRO HOSTELERIA ORGANIZADA SAU [18-11-2026]` cargado en SAP. Los 260 registros heredados, bien; el material nuevo **10104121** (DALI 30245, PULLED COCHINITA PIBIL) dio «Introduzca UM de pedido» y «adecúe la UM-base y el factor de conversión» y no se creó: el RINFO lo llevaba sin unidad (cols N/P), descripción ni grupo.
- **Causa:** el código SAP se puso a las 12:08 en la ventana «Códigos SAP faltantes» de la Acción 4, después de la última Acción 3 (11:43). Esa ventana guardaba solo el código y enviaba a la web (`_tras_cambiar_sap_en_catalogo`), sin completar sus datos SAP; la Acción 8 sí lo hace. El RINFO tomó del catálogo una fila con el SAP pero sin unidad.
- **Cambio:** la ventana «Códigos SAP faltantes» (los dos sitios de `accion_tarifa.py`) usa `_completar_datos_sap_tras_asignar`, el mismo cruce de la Acción 3 que la Acción 8 (Productos, Listas de productos y ARTICULOS_DALI; si falta alguno, solo envía los códigos como antes). Decisión de Víctor: el catálogo es la fuente de los datos SAP de la tarifa; no se busca en otros archivos (el respaldo de `Productos.xlsx` para materiales del Purchasing sin código DALI sigue como estaba).
- **Aviso antes de cargar en SAP:** al crear el Registro Info (desde cero y desde un Purchasing), si un material queda sin unidad en el catálogo, sale «⚠ N material(es) sin unidad de medida… SAP rechazará su registro info» con los códigos, y en el RESUMEN VALIDACIÓN SAP como categoría de aviso «SIN UNIDAD DE MEDIDA» (`comun_rinfo._materiales_sin_unidad` / `AVISO_SIN_UNIDAD`).
- **Pruebas:** `tests/test_rinfo_sin_unidad.py` (la comprobación y «Crear desde cero» con el caso real). 269 pruebas.
- **En SAP, aparte:** el 10102164 (registro 5300002788) sigue marcado para borrar aunque está en la tarifa: hay que quitar la marca a mano (limpiarla en el archivo no basta).
- **Por probar en Windows:** poner un SAP en «Códigos SAP faltantes» y comprobar en el log «Completando los datos SAP…» y que el RINFO sale con su unidad.

---

## 72. Auditoría del 18 nov 2026: versiones fijas para compilar y documentación al día — PR en GitHub

Petición de Víctor: auditar el estado de la Consola.
- **Estado:** `main` limpio, sin PR ni incidencias abiertas; v10.2.70 publicada con su `.exe` y `.sha256`; las cinco últimas compilaciones, bien. Repositorio público, sin credenciales, correos ni datos reales. 269 pruebas en verde (1 saltada a propósito).
- **Cambiado:**
  - `compilacion/requisitos.txt` con **versiones fijas**, las que instaló la compilación de la v10.2.70. Antes cada compilación cogía la última de cada dependencia, así que un cambio grande de PyInstaller o pandas podía romper el `.exe` sin tocar el código.
  - `CLAUDE.md`: 269 pruebas (decía 252) y la nota de las versiones fijas.
- **Visto y sin cambiar:**
  - Restos inofensivos que señalan pyflakes y vulture: 33 importaciones sin usar, ~10 variables sin usar (`_alguno_sin_solap`, `COL_AN_BORRADO`, `df1`…) y 9 `f""` sin nada dentro. Revisados los que podían esconder un error de lógica: no lo esconden. Se pueden quitar en una limpieza aparte.
  - Tres borradores antiguos en Releases (v10.2.38, .46 y .52): no los ve nadie; se pueden borrar a mano si ya no sirven.
  - El aviso «Node.js 20 is deprecated» ya no aparece en el registro de la última compilación.
- **Manual:** se regenera en la PR siguiente (sección 73) con lo del 18 nov (secciones 68–71).
## 73. Manual al día con lo del 18 nov 2026 (secciones 68–71) — PR en GitHub

Petición de Víctor, tras la auditoría (sección 72).
- **Texto nuevo:**
  - capítulo 3: marca 12, el indicador «Catálogo Asignaciones» de la cabecera;
  - capítulo 6: «Códigos SAP faltantes» completa los datos SAP como la Acción 8;
  - capítulo 7: aviso «sin unidad de medida» antes de cargar en SAP, y periodo posterior solapado con inicio retrasado;
  - capítulo 8: recuadro «Si cambias el proveedor asignado» y apartado «Si no se puede acceder a Catálogo Asignaciones», con la captura nueva `c_sin_conexion`;
  - capítulo 10: dos filas nuevas.
- **Capturas:** todas rehechas con la versión v 10.2.72 (la de la próxima compilación) y el indicador en verde. Antes de cada captura el ratón se lleva a una esquina, porque un botón con el ratón encima salía en negro sobre fondo oscuro.
- **Regenerados:** `docs/Manual_Usuario_ConsolaRegistroInfo.docx` / `.pdf` (33 páginas) y, en `assets/`, el PDF y `manual_indice.json` (30 apartados, con «Si no se puede acceder a Catálogo Asignaciones»).
- **Pruebas:** las 269 en verde.

## 74. Acción 3 guiada: la Consola sabe sola si hay que descargar los listados de SAP (19 nov 2026, v10.2.74) — PR en GitHub

Petición de Víctor (13 nov 2026, «Próximos pasos»): que al pulsar la Acción 3 salga la guía de descarga de los listados con Sí / No, y el botón para actualizar Catálogo Asignaciones oculto hasta contestar, como al final de la Acción 1; y su idea: «¿la aplicación podría saber si necesitas actualizar los dos Excel del paso 3?».
- **Comprobación** (`app/comun/listados_sap.py`, sin tkinter): artículos del catálogo con código SAP y sin descripción, unidad, grupo de productos (los trae `Productos.xlsx`) o categoría de valoración (`Listas de productos.xlsx`); si esos códigos están en el listado que les toca; y si algún listado no está o tiene más de **7 días** (decisión de Víctor del 19 nov: no se puede saber si en SAP cambió algo de un material que ya tiene datos). Tres resultados: nada que completar, los listados de RECURSOS ya lo tienen, o faltan códigos.
- **Ventana** `VentanaAntesAccion3` (en `app/ui/ventana_listados_sap.py`, con la misma guía de imágenes, que se ha separado en `_construir_guia` sin cambiarla): fechas de los listados y resultado. Si falta algo o un listado es antiguo: guía y «¿Necesita descargar de nuevo Productos.xlsx y Listas de productos.xlsx?» Sí / No. «Sí» abre RECURSOS y la línea de estado (cada 2 s) solo marca ✔ cuando el archivo nuevo **trae los códigos que faltaban**, no basta con que cambie su fecha (se lee en un hilo). El botón «Actualizar Catálogo Asignaciones» está oculto hasta contestar; sin nada que preguntar, sale directamente.
- **Enganche:** el botón 3 llama a `_accion_3_guiada`, que trae lo cambiado en la web y comprueba en un hilo (con los datos reales del 18 nov: unos 11 s en la unidad de red). El botón de la ventana lanza la Acción 3 de siempre sin su pregunta «Confirmar actualización SAP» (la sustituye la ventana) y sin volver a traer la web. Si la comprobación falla, sigue la Acción 3 de siempre. El aviso de listados de las Acciones 4 y 8 no cambia.
- **Comprobado con los datos reales de RECURSOS (solo lectura):** de 30.245 artículos, 7.219 tienen código SAP y ninguno está sin sus datos SAP (la Acción 3 del 18 nov los completó): hoy la ventana saldría con «no falta nada» y el botón directamente.
- **«Descargado de nuevo» sin depender del reloj:** se compara la fecha de cada listado con la que tenía al contestar «Sí», no con la hora del PC. Una prueba fallaba de vez en cuando por eso, y en la unidad G: la fecha la pone el reloj del servidor, que puede no coincidir con el del PC. La ventana antigua «Faltan los listados de SAP actualizados» (Acciones 4 y 8) seguía comparando con la hora del PC: ~~se puede cambiar igual~~ cambiada en la sección 76.
- **Pruebas:** 15 nuevas en `tests/test_listados_sap.py` (lógica, ventana y enganche de punta a punta con Excel de ejemplo). En total, 284 en verde (varias pasadas seguidas).
- **No probado:** en Windows con la app abierta, la ventana de verdad, la descarga real desde SAP y el envío a la web. **Manual:** hay que regenerar el capítulo 5 con la ventana nueva (el generador usa Xvfb, en Linux).

---

## 75. La Acción 1 también con ARTICULOS.htm (19 nov 2026, v10.2.74) — PR en GitHub

Petición de Víctor: «cuando se pulsa la Acción 1, actualmente la aplicación busca los Excel ARTICULOS1 y 2 para trabajar; necesito que también se pueda realizar la misma operación con ARTICULOS.htm».
- **Qué es ARTICULOS.htm:** el listado de artículos de DALI exportado como informe ActiveReports (53 MB, 1.214 páginas). Cada celda es un `<span>` colocado por posición: una fila por `top` dentro de su página y una columna por `left`. Trae en un solo archivo las 9 columnas de ARTICULOS1 + ARTICULOS2, en el mismo orden, y al final «Total Líneas: N».
- **Lector** `app/acciones/articulos_htm.py` (sin tkinter): saca las filas, comprueba que haya 9 columnas (si no, explica cómo descargarlo) y el «Total Líneas», y las pasa con la forma que tenían los `.xls` al leerlos. `procesar_datos_dali` acepta `ruta_htm` y el resto de la Acción 1 (duplicados, cruce, saneamiento, Excel, validación, códigos faltantes, final en la web) no cambia.
- **Hallazgo al probarlo con la descarga real:** no todas las páginas llevan la marca «page-break-after». Separando por ella, dos páginas se juntaban y la primera fila de una pisaba la de la otra (se perdían 2 artículos). Las páginas se separan por su recuadro (`<div style="position:relative`), que llevan todas.
- **Qué descarga usar** (decisión de Víctor): con `ARTICULOS1/2.xls` y `ARTICULOS.htm` a la vez, la más reciente (a igual fecha, los `.xls`); la consola dice cuál. **Después se borran las tres** (decisión de Víctor: igual que los `.xls`), también si la validación falla, para no usar por error una descarga vieja.
- **Comprobado con los datos reales del 19 nov (solo lectura):** con el `.htm` y con los `.xls` sale lo mismo en los 30.246 artículos (mismos códigos y orden, unidad, familia, subfamilia, naturaleza, IGIC, proveedor y activo; validación de diccionarios igual). Solo cambian **146 descripciones**, que con el `.htm` salen sin el espacio que DALI mete al pasar a Excel donde partía la línea («PIÑA-PLATANO- MANZANA» → «PIÑA-PLATANO-MANZANA»). La primera vez que se use el `.htm`, esas 146 descripciones se corregirán en el catálogo y en Catálogo Asignaciones.
- **Pruebas:** 8 nuevas en `tests/test_articulos_htm.py` (informe inventado con cortes de línea, celdas vacías, página sin «page-break-after» y «Total Líneas»). En total, 292 en verde.
- **No probado:** la Acción 1 completa con la app abierta en Windows (generar `ARTICULOS_DALI.xlsx`, borrar las descargas y el final en la web). **Manual:** conviene añadir `ARTICULOS.htm` en el capítulo de la Acción 1 al regenerarlo.

---

## 76. «Faltan los listados de SAP»: la misma regla de fechas que antes de la Acción 3 (19 nov 2026, v10.2.76) — PR en GitHub

Petición de Víctor: «arreglar para que todo funcione de la misma manera y evitar problemas futuros» (lo que quedó anotado en la sección 74).
- La ventana «Faltan los listados de SAP actualizados» (tras guardar códigos SAP en las Acciones 4 y 8) decía «descargado de nuevo» si la fecha del listado era posterior a la **hora del PC** al salir el aviso. En la unidad G: esa fecha la pone el **reloj del servidor**: si va unos segundos atrasado, un listado recién descargado no se marcaba ✔ (y la Consola preguntaba «¿Actualizar igualmente?»); si va adelantado, al revés.
- Ahora, como en la ventana de antes de la Acción 3: se guardan las fechas de los listados al salir el aviso y cuenta como «descargado de nuevo» si la fecha **ha cambiado** (o antes no estaba). `listados_sap.estado_archivos` usa `descargado_de_nuevo` y `estado_descarga` usa `estado_archivos`: una sola regla para las dos ventanas. `VentanaListadosSap` deja el argumento `ahora` (nadie lo pasaba) y `_avisar_listados_sap` el de `desde`.
- **Revisado el resto de la app** (todo lo que mira la fecha de un archivo): ningún otro sitio la compara con la hora del PC para decidir algo, salvo la antigüedad de 7 días de los listados (sección 74), donde unos segundos no cuentan. La regla «gana la última modificación» con la web (sección 67) usa la fecha del Excel en G:; ahí la diferencia solo importaría si se cambiara el mismo dato en la web y en la Consola en el mismo instante: se deja como está.
- **Pruebas:** la de `estado_archivos` comprueba ahora que un listado con fecha «anterior» a la hora del PC cuenta como descargado de nuevo. 292 en verde.
- **No probado:** en Windows con la unidad G:, descargando de verdad los listados después del aviso.

---

## 77. Números de versión corregidos en la documentación (19 nov 2026) — PR en GitHub

Petición de Víctor. Las secciones 75 y 76 se escribieron suponiendo una compilación por cambio, pero la compilación del 19 nov a las 09:22 (publicada como **v10.2.74**) ya llevaba la Acción 3 guiada (sección 74) **y** la Acción 1 con ARTICULOS.htm (sección 75). Corregido en README, CLAUDE.md, este historial, comentarios del código y pruebas: ARTICULOS.htm, **v10.2.74** (ponía v10.2.76); la regla de fechas de «Faltan los listados de SAP» (sección 76), **v10.2.76**, la próxima compilación (ponía v10.2.78). Lo mismo en las entradas del historial compartido. Sin cambios de funcionamiento.
- **Para no repetirlo:** la versión la pone la compilación (la mayor publicada + 2). Si hay varias PR sin compilar, todas salen en la misma versión: antes de escribirla, mirar las Releases y si queda alguna PR fusionada sin compilar.

---

## 78. Fuera las ventanas de resumen que repetían lo que enseña el envío a la web (19 nov 2026, v10.2.78) — PR en GitHub

Petición de Víctor (con capturas de la Acción 1): «eliminar los avisos obsoletos ya que en las nuevas actualizaciones ya tenemos las ventanas con la info a publicar en web… revisar todos los puntos parecidos en la Consola».
- **Revisadas todas las ventanas** que salen al terminar algo que acaba enviándose a Catálogo Asignaciones. Se quitan las que solo repetían lo que ya enseña «Cambios para Catálogo Asignaciones»; el resumen pasa al log.
- **Quitadas:**
  - Acción 1: «Actualización completada» (artículos, fecha y ruta del catálogo; la ruta pasa al log).
  - Al regenerar el catálogo: «Caso irregular — Proveedor Asignado cambió». Cada cambio ya sale en el envío («Proveedor asignado: … → …» y el aviso de la web de que vacía el precio), en el log y en el `.txt` de RECURSOS.
  - Acción 3: «SAP — Actualización completada» cuando no hay advertencias.
  - Códigos SAP faltantes (Acción 4): «Guardado correctamente» cuando no hay DALI que no estén en el catálogo.
  - Acción 8: la ventana de códigos guardados cuando no hay nada que revisar.
- **Se quedan** (avisan de algo que hay que revisar y no sale en el envío): Acción 3 con códigos sin coincidencia o mapeos que faltan, «Categoría valoración ambigua», DALI no encontrados, códigos que no están en `Productos.xlsx` (antes de la guía de los listados), «Proveedor Asignado no coincide» y «Códigos proveedor completados» de la tarifa (Acción 4), el resumen final de la tarifa, el paso del LISTADO antiguo y todos los errores.
- **Pruebas:** la de la Acción 8 comprueba ahora que, con todo guardado y sin avisos, no sale ventana. 292 en verde (con el Python 3.12 del sistema, que tiene tkinter, y `xvfb-run`).
- **No probado:** en Windows con la app abierta. **Manual:** no enseña ninguna de las ventanas quitadas; no hace falta regenerarlo.

---

## 79. Cambio de nombre del proveedor en DALI y el aviso del DALI 21905 (19 nov 2026, v10.2.78) — PR en GitHub

Con los logs de la Acción 1 del 19 nov. Víctor elige la opción A («reconocer el cambio de nombre») y arregla él esta vez los precios de B Refreshing.
- **Lo que pasó:** DALI cambió «B REFRESHING COMPANY S.L. ( BEBIDAS REFRESCANTES CANARIAS SL )» a «B REFRESHING COMPANY S.L.». Al regenerar el catálogo se comparaba solo el nombre: se vaciaron el código de proveedor y el precio de sus 12 artículos y la web dio de alta un proveedor nuevo (y vació también el precio).
- **Ahora:** `app/comun/renombres_proveedor.py` lo reconoce como cambio de nombre cuando todos los artículos de un proveedor pasan a un mismo nombre nuevo y no queda ninguno con el antiguo. Al regenerar se conservan código y precio («↻ Proveedor renombrado en DALI…» en la consola); al enviar, el lote de la Acción 2 lleva `renombres_proveedor` y la web (v1.20.72) renombra el proveedor (mismo id). Después se pone el nombre nuevo en la copia local de la web (`aplicar_a`), porque sus artículos no cambian y no volverían en «cambios»: sin esto se reenviarían siempre. La ventana de envío enseña el aviso de la web.
- Un cambio de proveedor de verdad (DALI 1943, AHUMADOS → OASISFISH: AHUMADOS sigue con otros artículos) se trata como siempre.
- **DALI 21905 («COMODIN»), en su propio commit:** la web tenía 243528 y no cambia un código ya guardado; el Excel tenía «COMODIN» y se reenviaba en cada envío, así que el aviso no se iba aunque estuviera corregido en la web. Ahora el código de la web baja al Excel (`_quedarse_codigo_de_la_web`) y se avisa una vez.
- **Pruebas:** `tests/test_renombres_proveedor.py` (6), regeneración (cambio de nombre frente a cambio real), envío con `renombres_proveedor` sin repetirse y el caso del 21905. 301 en verde.
- **No probado:** en Windows con datos reales y la web v1.20.72 desplegada. **Antes de la próxima Acción 1:** fusionar en Catálogo Asignaciones los dos proveedores de B Refreshing que se crearon el 19 nov.

---

## 80. Sin la ventana «Reinscripción completada» y el log de la Acción 1 con ARTICULOS.htm (19 nov 2026, v10.2.80) — PR en GitHub

Petición de Víctor (con captura de la Acción 4 de B Refreshing): «la ventana blanca informativa pienso sobra», y la PR que quedó pendiente de la sección 79 para el texto del log.
- **Acción 4, al completar la tarifa** (`accion_tarifa.py`): «Reinscripción completada ✔» y «Tarifa completada» salían encima de «Cambios para Catálogo Asignaciones». Si todo va bien, ahora no sale ventana: los códigos aplicados, el nombre del archivo y «TARIFA PREPARADA…» van al log. Si hay SAP o DALI duplicados, SAP sin descripción o un error al quitar [INCOMPLETO], sigue el aviso («Completado con advertencias»).
- **Acción 1 con `ARTICULOS.htm`:** el log decía «ARTICULOS1/ARTICULOS2: sin códigos duplicados» y «0 sin coincidencia en ARTICULOS2». Ahora dice «ARTICULOS.htm…» y «sin IGIC, proveedor ni activo». Con los `.xls`, igual que antes.
- **Pruebas:** la de `procesar_datos_dali` con el `.htm` comprueba que el log no habla de ARTICULOS1/2. 301 en verde.
- **No probado:** en Windows.

---

## 81. Crear Registro Info: borrado de filas en una pasada y menos log amarillo (19 nov 2026, v10.2.82) — PR en GitHub

Petición de Víctor (log del RINFO de PRO A PRO, 12:52–12:56): «¿por qué tarda este proceso RINFO tanto? Mucho log amarillo».
- **Causa de la espera:** el paso 6c borraba 690 filas absorbidas de la Hoja 3, una de cada tres. `_eliminar_filas_agrupadas` agrupaba filas seguidas, pero salteadas seguían siendo 690 `delete_rows()`, y cada uno recorre y mueve todas las celdas de la hoja (~5.400 filas × 27 columnas). Medido en local con su Purchasing: **94 s**. Ahora recoloca todas las celdas de una vez (cada fila sube tantas posiciones como filas borradas tenga encima): **0,2 s**. Resultado idéntico celda por celda, comprobado en local con su Purchasing (690 salteadas y un borrado al azar) y en `tests/test_eliminar_filas.py` con datos inventados. Error en su propio commit.
- **Log:** «actualización J omitida (mismo precio)» y «absorción TOTAL» salían como aviso, una línea por material (65 en PRO A PRO), sin que hubiera que hacer nada. Ahora `_LogPorMaterial` (`comun_rinfo.py`) escribe una línea informativa al final con el número de materiales y filas y los 15 primeros. La línea «690 fila(s) absorbidas totalmente ELIMINADAS» ya no lista los 690 números de fila. Siguen en amarillo: periodos solapados con precio distinto, inicio retrasado, casos irregulares y categoría de valoración distinta según el centro.
- **Pruebas:** 308 en verde.
- **No probado:** generar el RINFO completo con sus archivos (necesita el catálogo y `Productos.xlsx` de RECURSOS y las ventanas de fechas, centros y materiales sin tarifa). Queda por ver en Windows que el RINFO de PRO A PRO sale igual y en segundos.

---

## 82. Manual al día con lo del 19 nov (19 nov 2026, manual de la v10.2.84) — PR en GitHub

Petición de Víctor: «revisar los manuales del Organizador, chat y consola». El manual se había regenerado por última vez con lo del 18 nov (sección 73); le faltaba lo de las secciones 74 a 81.
- **Acción 1:** también con `ARTICULOS.htm`. Recuadro con el «Total Líneas» del informe y qué pasa si están las dos descargas: se usa la más reciente y se borran las tres.
- **Acción 3:** la ventana «Acción 3 — Listados de SAP», con captura nueva `c_antes_accion3` (datos inventados: Productos.xlsx de hace 9 días y dos códigos que no están) y su leyenda.
- **Capítulo 8:**
  - el código de proveedor que la web no acepta se queda el de la web, también en el catálogo;
  - si el proveedor lo puso un presupuesto de Activo Operacional, manda el presupuesto;
  - recuadro «Si DALI solo cambia el nombre del proveedor» (proveedor inventado);
  - recuadro «Sin ventanas de "completado"».
- **Capítulo 7:** los avisos del RINFO que no piden hacer nada salen en una línea normal.
- **Capturas:** todas rehechas con la versión v 10.2.84 (`capturas.py`, valor por defecto). Manual, `manual_indice.json` y PDF copiados a `docs/` y `assets/`.
- **Pruebas:** 308 en verde. Revisado el PDF página a página (35 páginas).

---

## 83. RINFO: con varios Purchasing del mismo proveedor, el más reciente (19 nov 2026, v10.2.84) — PR en GitHub

Víctor mandó el log de SAP de la importación del RINFO de GRUPO DISTRIBUIDOR GARAU, con el RINFO, la tarifa y el Purchasing.
- **El log:**
  - 4 errores «Ya existe el registro Info de compras 5300008094» a 8097;
  - 3.909 avisos «compruebe las unidades de medida y el factor de conversión» (SAP lo dice en cada registro que modifica: no es un problema);
  - 100 avisos de 5300002268 «marcado para borrar» (material sin tarifa, dado de baja: lo esperado);
  - «se solapa con el registro de condición…» en cada condición.
- **Causa:** el RINFO es una copia del Purchasing con el que se generó y guarda su fecha: el del **18/11 a las 07:51**, de antes de importar el RINFO de ese día. El Purchasing adjunto (19/11, 13:15) ya tiene los cuatro registros creados el 18/11, que el RINFO volvió a dar como nuevos. `_buscar_purchasing_compatible` se quedaba con el **primero que devolvía la carpeta** cuando varios Purchasing tenían el mismo parecido.
- **Arreglo** (commit propio): a igual parecido, gana el más reciente (fecha de exportación de SAP o, si no, la del archivo), y la consola dice «descargado el …». Prueba nueva `tests/test_purchasing_reciente.py` (falla sin el arreglo).
- **Comprobado con los archivos de Víctor** (en local, no van al repositorio): las 2.450 condiciones que creó la importación ya existían en SAP con el mismo periodo y precio. No ha cambiado ningún precio.
- **Manual:** recuadro «Descarga el Purchasing después de cada importación» en el capítulo 7; regenerado.
- **Pruebas:** 311 en verde.
- **No probado:** en Windows con varios Purchasing en G:.

---

## 84. Acciones numeradas del 1 al 6 (20 nov 2026, v10.2.86) — PR en GitHub

Petición de Víctor (con captura del panel de acciones): «Opción 3 pasa a la 2, 4 a 3, 5 desaparece (no se usa), 6 a 4 (sombreado y solo se puede utilizar si existen tarifas [INCOMPLETO] en la carpeta TARIFAS), 8 a 5, 7 a 6».
- **Panel** (`interfaz.py`): botones 1 a 6. Fuera el 5 y `_abrir_resultado`; `_habilitar_btn_resultado`, que se llamaba al empezar y al terminar una TARIFA, ahora refresca la Acción 4.
- **Acción 4 sombreada sin tarifas [INCOMPLETO]:** `app/comun/incompletos.py` (sin tkinter) con el criterio que tenía la antigua Acción 6 (`listar`, `hay`), que ahora usa también la ventana de la Acción 4. Se comprueba al cambiar de proyecto o de TARIFA, al terminar una y cada 10 s.
- **Textos visibles renumerados** (consola, títulos de ventanas, avisos), solo en los literales que no son comentarios ni docstrings, con un script que recorre el código con `ast`. Revisados a mano los escritos con escapes (`Acci\xf3n`) y el que remitía a la Acción 5 para abrir la tarifa (ahora, a la Acción 4). No cambian los métodos ni los nombres internos `accion2/3/4` del envío a la web.
- **Corregido** (commit propio): «genérelo con la Acción 8» y «Ejecuta la Acción 2» mandaban a acciones equivocadas; el catálogo lo genera la Acción 1.
- **Manual** renumerado (tabla de acciones, títulos de los capítulos 5 y 6, nota de la renumeración, botón 4 sombreado), con todas las capturas rehechas (v 10.2.86); docs/ y assets/. README y CLAUDE.md (con la equivalencia antigua → nueva).
- **Pruebas:** 318 en verde (nueva `tests/test_renumeracion_acciones.py`; actualizadas las que citaban el número antiguo).
- **No probado:** en Windows, sobre todo el paso del botón 4 de sombreado a activo al aparecer una tarifa [INCOMPLETO] en G:.

---

## 85. Fuera las ventanas que solo informan (20 nov 2026, v10.2.88) — PR en GitHub

Petición de Víctor (con captura de «Categoría valoración ambigua — revisar origen»): «revisar todos los mensajes ya obsoletos y eliminarlos».
- **Inventario:** las ~55 ventanas `messagebox` de la app. Criterio: se quedan las que piden decidir, las de errores que impiden seguir y las de lo que hay que corregir antes de seguir; las que solo informan pasan a la consola.
- **Quitadas** (su contenido ya estaba en la consola o se ha añadido):
  - «Actualización SAP completada con advertencias» (Acción 2): una línea `WARN` con el resumen;
  - «Categoría valoración ambigua — revisar origen» (Acción 2);
  - «Incidencias detectadas en datos de origen» (Acción 1): línea `WARN` con la ruta del detalle;
  - «Procesado correctamente» al generar la TARIFA (con advertencias sigue el aviso);
  - «Tarifa completada» tras los SAP faltantes;
  - «Caso irregular — Proveedor Asignado no coincide» y «Códigos proveedor completados desde el catálogo» (al completar la tarifa);
  - «Catálogo único» (paso del LISTADO, de una sola vez);
  - «Sin cambios» (SAP faltantes sin códigos);
  - «Catálogo Asignaciones sin actualizar» (cerrar el final de la Acción 1 sin actualizar);
  - «Web parcialmente actualizada» («Más tarde» en la guía de los listados de SAP);
  - el aviso de «Asignar SAP pendientes» por códigos que no están en `Productos.xlsx`, que repetía lo que explica la guía de descarga, abierta justo después (sigue el aviso de DALI que ya no están en el catálogo).
- **Se quedan:** «Sin proyecto», «Sin selección», archivo abierto en Excel, errores al guardar, duplicados SAP/DALI que resolver, tarifa con advertencias, proveedor no localizado en Proveedores.xlsx (afecta al RINFO), «Todos los códigos DALI activos tienen código SAP» (respuesta al pulsar el botón), «En construcción», «Carpetas creadas» y «Log guardado» (respuestas a una acción del usuario).
- **Manual:** recuadro «Sin ventanas que solo informan», regenerado (docs/ y assets/). README y CLAUDE.md (regla general).
- **Pruebas:** 316 en verde; tres pruebas que esperaban esas ventanas comprueban ahora que no salen.
- **No probado:** en Windows.

---

## 86. Aviso de reactivar en SAP con solo centros borrados y búsqueda doble (20 nov 2026, v10.2.90) — PR en GitHub

Revisando el log que mandó Víctor (tarifa OASISFISH, 20 nov 2026) salieron dos errores, cada uno en su commit:
- **Materiales a reactivar a mano en SAP sin aviso.** El Purchasing traía 50 filas de Hoja 2 con «Organización de compras marcada para borrado» (AN = X) y ninguna cabecera marcada (Hoja 1, AJ). La Consola limpiaba la marca y el log decía «ver aviso siguiente sobre gestión manual», pero el aviso y la ventana «Materiales a reactivar manualmente en SAP» solo miraban la cabecera, así que no salía nada. Lo borrado en SAP es justo ese segmento por centro (caso MELOCOTÓN, sección de septiembre), así que esos precios no quedan vigentes al cargar el RINFO. Ahora el material entra en la lista (con su registro y descripción de Hoja 1 y sus centros) y salen el aviso en la consola y la ventana (`_limpiar_marca_aj_heredados`, `generador_existente.py`).
- **Búsqueda de TARIFA.xls dos veces.** Al elegir un `.xls` en la lista, la buscaban a la vez la propia ventana (`VentanaSeleccionXLS._confirmar`) y quien la abrió (`interfaz._abrir_seleccion`): dos hilos y el log duplicado. Ahora solo la lanza `_abrir_seleccion`.
- **Pruebas:** `tests/test_reactivar_solo_centros.py` (3, con el código real; falla sin el arreglo). 319 en verde.
- **No probado:** en Windows ni con el Purchasing real de OASISFISH. Los 5 materiales de hoy hay que reactivarlos a mano en SAP («Marcar reg.info de compra para borrar», desmarcando las dos casillas en cada centro).

---

## 87. La Consola conserva la columna «Conversión DALI - SAP» (20 nov 2026, próxima compilación: v10.2.90 si aún no se ha compilado la 86, si no v10.2.92) — PR en GitHub

Petición de Víctor: después de añadir en Catálogo Asignaciones (v1.20.74) la columna de equivalencias al final del catálogo, que la Consola también trabaje con ella. Dijo «sí» a la propuesta.
- **Antes:** la Consola leía el catálogo por títulos de columna (la nueva no le estorbaba), pero al **regenerar** `catalogo-dali-completo.xlsx` (final de la Acción 1 y Acción 2) lo escribía de nuevo con sus 22 columnas y la columna desaparecía de ese Excel.
- **Ahora:** `CATALOGO_COLUMNAS` (`sap_helpers.py`) termina con «Conversión DALI - SAP» y `_regenerar_catalogo_dali_completo_impl` la copia del catálogo anterior **por código DALI**, también cuando cambia el proveedor (no depende de él, a diferencia del precio y del código de proveedor). Se reconoce también con el título de su Excel («COVERSION DALI - SAP»), sin tildes o como «Equivalencias» (`es_cabecera_conversion`). El log de la regeneración dice cuántas hay.
- **No se envía a la web** (no está en `catalogo_web.CLAVE_WEB`): las equivalencias se cargan solo en Catálogo Asignaciones con «Importar Excel» (decisión de Víctor). Las demás escrituras del catálogo (bajar cambios de la web, precios de la tarifa) ya tocaban solo sus celdas.
- **Pruebas:** `test_conserva_la_equivalencia_por_codigo_dali` (`tests/test_catalogo_unico.py`, falla sin el arreglo) y la definición de columnas en `test_crear_registro_info.py`. 320 en verde.
- **No probado:** en Windows ni con el catálogo real.

---

## 88. Manual al día con la v10.2.90 (20 nov 2026) — PR en GitHub

Petición de Víctor: «actualizar los manuales de consola y catálogo asignaciones con todo lo actualizado hoy».
- **Texto** (`docs/manuales_fuente/manual_usuario.js`): recuadro «Columna "Conversión DALI - SAP" (equivalencias)» en el apartado del catálogo (qué es, que se carga en Catálogo Asignaciones con «Solo EQUIVALENCIAS» y que la consola la conserva al regenerar sin enviarla); el aviso de reactivar a mano en SAP, también cuando solo están borrados algunos centros. Lo demás de hoy (numeración 1–6, sin ventanas que solo informan) ya estaba en el de la v10.2.88.
- **Capturas** rehechas con datos inventados y la versión v 10.2.90 (`capturas.py`, `VERSION` por defecto). 27 capturas.
- **Regenerados** `docs/Manual_Usuario_ConsolaRegistroInfo.docx` / `.pdf` y, dentro del `.exe`, `assets/` (PDF y `manual_indice.json`, 32 apartados): hace falta compilar para que «Manual de usuario» y «Consultar el manual» los lleven.

---

## 89. Teléfono del proveedor y hoteles en la TARIFA final (22 nov 2026, próxima compilación: v10.2.94) — PR en GitHub

Petición de Víctor (22 nov 2026), a raíz de su idea del paso «Generar plantilla Tarifa desde RINFO»: «añadir en el Excel de tarifa un espacio para el teléfono del proveedor, otro con las iniciales de los 10 centros [hoteles] que marcaremos con un tick los que proceda la tarifa. De esta manera la generación de RINFO será más directa sin paradas pidiendo datos y la generación a la inversa de RINFO a TARIFA podrá también indicar la información. Dejaríamos igualmente las preguntas en la generación de RINFO para cuando la tarifa no indique algún dato».

Decisiones de Víctor: recuadro a la derecha de la cabecera (no en otra hoja); siglas **GY IT LP TA ST MG GC MT JN FV** (orden de los centros SAP 0110…0910); **las fechas se siguen preguntando**; en una tarifa nueva las casillas salen **sin marcar**.

- **`app/comun/datos_tarifa.py`** (nuevo, sin tkinter): `CENTROS_TARIFA` (sigla, centro SAP, nombre), `escribir_huecos(ws, telefono, codigos_marcados)` (B4 «Teléfono:» + C4 con formato texto; H1 «HOTELES», siglas en I1:I5 y K1:K5 con fondo gris, casillas en J/L con una lista desplegable «✔» que no rechaza otra cosa), `leer_datos_hoja` / `leer_datos_tarifa` (busca las siglas en H1:T6 por si se mueve el recuadro y lee la casilla de su derecha: ✔, X, «sí», 1… cuentan; vacío, «NO», 0, «-» no) y `limpiar_telefono` (quita espacios, guiones, puntos y barras; 8 a 10 dígitos, la regla de `VentanaTelefonoRINFO`).
- **`transformar_tarifa.py`** (Acción 3, TARIFA final): paso 14a, `escribir_huecos(ws)` tras los bordes de la cabecera. La fila 4 deja de ser un separador de 6 pt; el logo (anclado de la mitad de A1 a la mitad de A5) se recorta 8 px arriba y abajo para conservar su alto de 80 px. La tabla no se mueve (cabecera en la fila 7, datos desde la 8, paneles en A8).
- **`crear_registro_info.py`**: `_telefono_de_tarifa_o_preguntar` y `_centros_de_tarifa_o_preguntar` sustituyen a las 4 llamadas directas a `VentanaTelefonoRINFO` / `VentanaCentrosRINFO` (flujo «Purchasing encontrado» y «Crear desde cero»). Con dato válido, callback directo y línea OK en la consola («Teléfono del proveedor tomado de la tarifa…», «Hoteles marcados en la tarifa (n): GY, …»); teléfono mal escrito → WARN y ventana; sin hoteles marcados → ventana. Tarifas antiguas (sin huecos): igual que antes.
- La lista desplegable sobrevive a abrir y guardar con openpyxl (lo hace la Acción 3 con los archivos INC): probado.
- **Pruebas:** `tests/test_datos_tarifa.py`, 17 (teléfono, marcas, posiciones, mismos centros que `CENTROS_SAP_CANARIAS`, escribir/leer en blanco y relleno, lo que escribiría el usuario a mano, tarifa antigua, `transformar()` de punta a punta con un `.xls` inventado y los dos flujos del RINFO sin y con datos). Total: 337, todas bien con `xvfb-run` y Python 3.12 con tkinter.
- **Manual:** apartado nuevo «Teléfono del proveedor y hoteles de la TARIFA» (capítulo 6) con una captura de la cabecera real (la genera `capturas.py`: `transformar()` con datos inventados, renderizada con LibreOffice; las marcas se sitúan pintando antes las celdas de un color único) y una frase en «Teléfono, fechas y centros» (capítulo 7). Capturas y manual con la versión v 10.2.94; PDF e índice copiados a `assets/`.
- **No probado:** en Windows con Excel (que se vea bien la cabecera, la lista desplegable ✔ y el logo) y crear un RINFO real con la tarifa rellena.

---

## 90. Acción 6: Generar plantilla Tarifa desde RINFO (22 nov 2026, próxima compilación: v10.2.94 si aún no se ha compilado la de la sección 89; si no, v10.2.96) — PR en GitHub

Petición de Víctor (21 nov 2026): «Creamos un nuevo paso llamado "Generar plantilla Tarifa desde RINFO": aquí podremos arrastrar un RINFO o Purchasing y la aplicación generará una tarifa a razón del RINFO. Sería el mismo paso de Crear / Actualizar Registro Info SAP, pero a la inversa». Decisiones (22 nov 2026): (1) «para enviar a los proveedores y que cumplimenten para nueva revisión de precios»; (2) «una tarifa para cada proveedor, cada una con sus artículos, hoteles, etc.»; (3) «una tarifa para cada hotel según precio» → opción A: los hoteles con los mismos precios van juntos; (4) A: sustituye al botón 6 en construcción; (6) A: lo que devuelve el proveedor entra directo en «Crear / Actualizar Registro Info SAP».

- **`app/comun/plantilla_rinfo.py`** (nuevo, sin tkinter): `leer_purchasing` (hojas 1-4 de un RINFO de la Consola o de un Purchasing de SAP: proveedor, nombre, teléfono AD, material, texto, unidad, nº de material de proveedor AB, borrados AJ/AN/Y, precio O/Q, validez I/J, escalas de la hoja 4; los materiales nuevos de un RINFO sin nº de registro se unen por material); precio por material y centro = el vigente hoy (si hay varios, el que empezó más tarde), si no el próximo, si no caducado (no sale); `agrupar_por_precios` (hoteles con los mismos materiales y precios); `mapa_catalogo` y `filas_tarifa` (una fila por código DALI del catálogo; sin catálogo, datos de SAP); `nombre_archivo` (patrón de tarifa válida, «(GY-IT-…)» si hay varios grupos, «(2)» si ya existe, sin caracteres que Windows no admite); `preparar_plantillas`.
- **`app/tarifas/plantilla_tarifa.py`** (nuevo): escribe la plantilla con el aspecto de la TARIFA final (logo, cabecera, `escribir_huecos` con el teléfono y los hoteles de la sección 89, «DESCUENTOS YA APLICADOS…»), «Periodo:» vacío en amarillo con «← nuevo periodo», tabla de 9 columnas (las 7 de siempre + **PRECIO NUEVO** y **FECHA INICIO** en amarillo) y una nota al pie para el proveedor. Nunca pisa un archivo.
- **La vuelta** (`datos_tarifa.py`): `columnas_proveedor`, `precios_tarifa` (sustituye a los dos bucles que leían la columna F en `CreadorRINFO` y `GeneradorDesdeExistente._cargar_precios_tarifa`; manda el PRECIO NUEVO > 0, también escrito como texto «1,30 €»; la consola dice cuántos) y `periodo_propuesto` (en los dos flujos de `crear_registro_info.py`, en lugar de `FT.leer_periodo_tarifa`: con FECHA INICIO rellena, «primera fecha – fin del periodo de C3 o 31/12»; sin ella, C3 como siempre). Se quitó el import de `fechas_tarifa` que quedó sin uso.
- **Ventana** `app/ui/ventana_plantilla_rinfo.py` (zona para arrastrar + «Examinar…», varios archivos, solo `.xlsx` sin los `~$`) y **arrastrar y soltar** `app/ui/dnd_windows.py`, copiado tal cual del Organizador (v4.18.02, probado en su chat): solo Windows; fuera de Windows dice «pulse Examinar…».
- **Botón 6** «Generar plantilla Tarifa desde RINFO» → `AccionesTarifa._generar_plantilla_desde_rinfo` / `_generar_plantillas_rinfo` (en un hilo; todo al log, en WARN escalados y centros que no son de Canarias; ventana de error solo si no sale ninguna plantilla). Se quitó `_wip`, que ya no usaba nadie.
- **Pruebas:** `tests/test_plantilla_rinfo.py`, 18 (lectura, vigente/próximo/caducado, borrados, RINFO sin nº de registro, precio por 10 unidades, escalas, una por proveedor y por grupo de precios, varios DALI por SAP, nombres, aspecto del Excel, no pisar, la vuelta con PRECIO NUEVO y FECHA INICIO, tarifa normal sin esas columnas, filtro de archivos, arrastre fuera de Windows y el método del botón de punta a punta con la clase real). `test_renumeracion_acciones` al día. Total: 355.
- **Manual:** apartado «Acción 6 — Generar plantilla Tarifa desde RINFO» al final del capítulo 7 con dos capturas nuevas (la ventana y la plantilla generada de verdad, renderizada con LibreOffice), la tabla de acciones y la captura principal con el botón nuevo. `capturas.py`: `_foto_excel` común para las capturas de Excel.
- **No probado:** en Windows, arrastrar desde el Explorador (el mismo código que el Organizador), la plantilla en Excel y la vuelta con un Purchasing y un RINFO reales (sobre todo cómo vienen las fechas y la columna Q de la hoja 3 en la descarga de SAP).

---

## 91. Columna REGISTRO INFO y recuadro de HOTELES encima de la tabla (22 nov 2026, próxima compilación: v10.2.94) — PR en GitHub

Petición de Víctor (22 nov 2026): «¿Podríamos añadir una nueva columna donde se ponga el Registro Info de cada material? En el purchasing, todo código SAP (material) tiene asociado un registro info, normalmente en la primera columna de cada hoja. En el caso del Excel tarifa creado desde cero, creamos igualmente la columna». Decisión (1B): en la TARIFA final de la Acción 3, rellenarla con el Purchasing del proveedor que haya en TARIFAS, «los registros info no varían».

- **Dónde:** columna **H**, detrás de DESCUENTO. Así no se mueve ninguna de las columnas A..G, que la Acción 3, los [INCOMPLETO], el paso al catálogo y el RINFO leen por posición. Las tarifas de antes, sin esta columna, funcionan igual.
- **Plantilla (Acción 6):** `leer_purchasing` guarda `registros` (material → nº de la columna A de la hoja 1, también si está marcado para borrar); `agrupar_por_precios` y `filas_tarifa` lo llevan a cada fila; `plantilla_tarifa.py` lo escribe en H. PRECIO NUEVO y FECHA INICIO pasan a I y J; la vuelta no cambia porque `datos_tarifa.columnas_proveedor` los busca por su título.
- **TARIFA final (Acción 3):** `transformar` tiene el parámetro `registros_info` y un paso 27c (`_rellenar_registros_info`) tras poner los códigos SAP. La Acción 3 le pasa `_registros_info_para_tarifa(carpeta_tarifas)`: busca el Purchasing por el nombre de C2 con `_buscar_purchasing_compatible` (el mismo criterio que el RINFO: el más parecido y, a igual parecido, el más reciente) y saca sus números con `plantilla_rinfo.registros_info_de` (por código o nombre de proveedor; si el Purchasing solo tiene uno, ese). La consola dice cuántos ha puesto y de qué archivo; si no hay Purchasing, la columna queda vacía. Un fallo nunca para la tarifa.
- **[INCOMPLETO]:** al reprocesar (paso 4b de `_reaplicar_sap_y_guardar_inc`) se completan los Registros Info de los códigos SAP recién puestos, sin tocar lo escrito y solo si la tarifa tiene la columna.
- **Pruebas:** 4 nuevas en `tests/test_plantilla_rinfo.py` (`TestRegistroInfo`: números del Purchasing también de los borrados, por código de proveedor, un solo proveedor, no pisar, y `transformar()` con y sin la búsqueda) y las de la plantilla al día. Total: 359.
- **Manual:** frase en «Teléfono del proveedor y hoteles de la TARIFA» y una marca más en la captura de la plantilla; las dos capturas de Excel rehechas con Registros Info inventados.
- **Recuadro de HOTELES encima de la tabla** (petición de Víctor, mismo día, con la captura del manual: «¿Podríamos integrar el bloque de hoteles sobre el resto de la información, para que no se amplíe 3 columnas más la plantilla? Rodar hacia la izquierda»). Pasa de H1:L5 a **E1:H6**: título «HOTELES» combinado en E1:H1, siglas en E y G y casillas en F y H, filas 2-6, encima de FORMATO, PRECIO, DESCUENTO y REGISTRO INFO. La frase roja «DESCUENTOS YA APLICADOS EN PRECIO FINAL» pasa de E5:G5 a **B6:D6**, debajo de «Dto.(%)» (la escribe `escribir_huecos`), y la fila 6 deja de ser un separador (en `_finalizar_y_guardar` no cuenta para el ancho de A..D). `leer_datos_tarifa` busca ahora las siglas en E1:T6. No hace falta compatibilidad con H1:L5: nunca se publicó.
- **No probado:** en Windows con un Purchasing real (que los números de la columna A de la hoja 1 salgan como en SAP) y una tarifa nueva de un proveedor con y sin Purchasing en TARIFAS.

---

## 92. Revisión con datos reales de COMERCIAL YU FONG SL y corrección en la Acción 6 (23 nov 2026, próxima compilación: v10.2.94) — PR en GitHub

Víctor mandó el log de la mañana y los archivos reales (tarifa, Purchasing y RINFO de COMERCIAL YU FONG SL), probados con el código de las secciones 89-91 sin compilar aún.

- **Revisado y correcto:** la TARIFA final salió con el recuadro de HOTELES encima de la tabla y la columna REGISTRO INFO (44 de 46 del Purchasing; al terminar el [INCOMPLETO], 27 de 29: los 2 que faltan, 10104146 y 10104147, son materiales nuevos sin Registro Info en SAP). Los hoteles marcados a mano (uno con ✔ y nueve con X) se leyeron bien y el RINFO no preguntó los centros. El teléfono estaba vacío en la tarifa y se preguntó, como debe. El RINFO: 27 materiales sin cambios (los precios de la tarifa son los mismos que en SAP para el 2º semestre de 2026), 2 nuevos con sus 20 filas de la hoja 3, «Sin incidencias detectadas». Comparado material a material y centro a centro con el Purchasing.
- **Acción 6 con esos archivos (en local):** desde el Purchasing, una sola plantilla (los 10 hoteles con los mismos precios), 27 artículos, con teléfono, hoteles y Registros Info. El Purchasing real de SAP no se puede abrir con openpyxl en modo normal (`ColumnDimension … 's'`, el motivo de `_parchear_column_dimension`), pero `leer_purchasing` lo abre en solo lectura y funciona.
- **Error corregido** (commit propio): desde el RINFO, los 2 materiales nuevos habrían salido con REGISTRO INFO «1» y «2», que son los correlativos provisionales que pone el Generador en la columna A, no números de SAP. `leer_purchasing` ya no guarda el Registro Info de las filas con «Nueva» (AK) = X. Prueba nueva con ese caso. Total: 360.

---

## 93. Aviso de Purchasing desactualizado al crear el RINFO (23 nov 2026, próxima compilación: v10.2.98; la v10.2.96 se publicó antes con la sección 92) — PR en GitHub

Pregunta de Víctor: «cuando una tarifa tenga todos los registros info, ¿ya no sería necesario explícitamente el Purchasing, verdad?». Respuesta (del código): sí hace falta. El número solo identifica el registro; del Purchasing salen los periodos de precio de la hoja 3 (el RINFO del 23 nov 2026 ajustó el fin de 270 líneas existentes), los datos de cada centro de la hoja 2, las bajas (materiales que ya no vienen en la tarifa) y la estructura del archivo que SAP acepta (`_postprocesar_para_sap`). Y tiene que estar descargado después de la última importación. Propuesta aceptada («ok, me parece bien, prepáralo»): que la Consola avise cuando el Purchasing no lo parece.

- **`app/comun/comprobar_purchasing.py`** (nuevo, sin tkinter): `registros_de_tarifa` (columna REGISTRO INFO, solo si la tarifa la tiene), `registros_de_purchasing` (columna A de la hoja 1, en solo lectura porque el de SAP no se abre en modo normal), `rinfo_posteriores` (RINFO de TARIFAS del mismo proveedor, por código o nombre dentro del archivo, guardados después del Purchasing; sin temporales `~$`) y `textos_aviso`.
- **Ventana «Purchasing encontrado»**: recuadro naranja «Este Purchasing puede estar desactualizado» con lo encontrado y el botón «Cómo descargar el Purchasing de SAP» (los 7 pasos de siempre). En la consola, en WARN. No para nada: si el RINFO que avisa no se llegó a importar, se continúa (decisión ya en esa misma ventana). Un fallo en la comprobación solo deja una línea en la consola.
- **Con los archivos reales de COMERCIAL YU FONG SL** (sección 92): sin avisos, como debe (los 27 Registros Info de la tarifa están en el Purchasing).
- **Pruebas:** `tests/test_comprobar_purchasing.py`, 9 (al día, faltan registros, tarifa antigua sin columna, resumen de muchos códigos, RINFO posterior, anteriores / de otro proveedor / temporales no cuentan, por nombre sin código, y la ventana con y sin aviso). Total: 369.
- **Manual:** párrafos y captura nueva «Purchasing que puede estar desactualizado» en el capítulo 7; capturas y portada con la v 10.2.98.
- **No probado:** en Windows, con un Purchasing descargado antes de importar un RINFO (debe salir el aviso) y en la unidad G: (fechas de modificación de los archivos).

---

## 94. La web espera a la guía de los listados de SAP: un solo envío completo (23 nov 2026, próxima compilación: v10.2.98) — PR en GitHub

Petición de Víctor, con una captura (la ventana «Cambios para Catálogo Asignaciones» encima de la guía «Faltan los listados de SAP actualizados») y el log de AHUMADOS CANARIOS SA: «¿no debería esperar a "actualizar ahora" antes de solicitar actualizar la web? De esta manera realizaría un único proceso de actualización con todo completo y no solo parte (código SAP sin más info que llega en el paso pendiente)». En el log: a las 09:21 se guardan 2 códigos SAP desde «Códigos SAP faltantes», el cruce corre con el Productos.xlsx antiguo y a las 09:22 se envían a la web 2 cambios (solo los códigos); a las 09:24 «Ya están en RECURSOS» lanza la Acción 2 y, tras la pregunta «Confirmar actualización SAP» (39 s), a las 09:26 se envían 3 cambios más. Segunda petición, con otra captura: «y esto ¿no sobra ya?» (esa pregunta).

- **Un solo envío:** `_completar_datos_sap_tras_asignar` recibe los códigos guardados (`codigos_sap`); si alguno no está en Productos.xlsx, no lanza el cruce ni el envío y deja los DALI en `_sap_esperando_listados`. Lo llaman así la Acción 5 (`_guardar_sap_asignados`) y la ventana «Códigos SAP faltantes» (`VentanaSAPFaltantes`, solo si la función acepta `codigos_sap`). `_avisar_listados_sap`: «Ya están en RECURSOS» → la Acción 2, que lo completa y lo envía todo; «Más tarde» o cerrar → `_enviar_sap_en_espera()`, que envía ya lo que hay (como antes) con el aviso de web parcial. Si todos están en Productos.xlsx, se envía al momento, como siempre.
- **Sin «Confirmar actualización SAP»** después de «Ya están en RECURSOS»: `_actualizar_listado_sap(confirmar=False)`. Se mantiene la ventana «Completado con advertencias» de los duplicados, porque hay que corregirlos antes de crear el RINFO.
- **Texto de la guía:** ya no dice que los códigos «ya se envían»; dice que la Acción 2 lo envía todo de una vez y que con «Más tarde» se envían solo los códigos.
- **Pruebas:** 2 nuevas en `tests/test_listados_sap.py` (la espera con las tres respuestas y el envío inmediato cuando todos están en Productos) y al día las de `test_listados_sap` (sin confirmar) y `test_accion_asignar_sap` (espera y «Más tarde»). Total: 371.
- **Manual:** capítulo 5, «Descargar los listados de SAP», y la captura de la guía; portada v 10.2.98. Esta rama va encima de la de la sección 93 (las dos tocan el manual).
- **No probado:** en Windows, guardar un código que no está en Productos.xlsx y contestar «Ya están en RECURSOS» (un solo envío) y «Más tarde».

---

## 95. Bajas solo en los hoteles de la tarifa y sigla SU (23 nov 2026, próxima compilación: v10.2.100) — PR en GitHub

Víctor mandó el log de las 10:02 (v10.2.98): RINFO de AHUMADOS CANARIOS SA LP con el Purchasing de las 09:53 y la tarifa de La Palma (solo LP marcado). AHUMADOS tiene tres tarifas por isla (FV, GC-TF, LP) y el Purchasing, 142 materiales en todos los hoteles; la tarifa de LP trae 108.

- **Error grave corregido** (commit propio): los 34 materiales que no trae la tarifa de LP (21 «vencidos» automáticamente y 13 por «DAR BAJA») se marcaron con **H1 AJ = X** (Registro Info entero marcado para borrar) y la marca se propagó a 340 filas de H2 y 440 de H3. Las filas de los otros hoteles se quitan del archivo, pero la marca de la hoja 1 afecta en SAP a **todos** los centros: si se importa, se borran también en GC, TF y FV materiales que son de las otras tarifas. Ahora (`_limpiar_marca_aj_heredados` y `_propagar_borrado_h1_a_h2_h3`):
  - material que solo está en hoteles de fuera de la tarifa → no se toca y no sale en la ventana «sin tarifa»;
  - material también en hoteles de fuera → baja **solo en los hoteles de la tarifa** (H2 AN y H3 Y de esos centros, cierre de J), H1 AJ sin marcar (`_bajas_por_centro`);
  - todos sus hoteles en la tarifa → como siempre.
  La fecha de fin que decide «vencido / preguntar» se toma de los centros de la tarifa en los parciales. El resumen de la consola lo dice («N de baja SOLO en los hoteles de esta tarifa (0210), no en los demás», «N solo en hoteles fuera de esta tarifa (no se tocan)»).
- **Sigla de Suite Princess: SU** (petición de Víctor con captura, «ST --> SU»). Las tarifas ya generadas con ST se siguen leyendo (`SIGLAS_ANTIGUAS`). En la misma captura el título REGISTRO INFO se cortaba con el botón del filtro: la columna H pasa de 21 a 24.
- **Pruebas:** `tests/test_bajas_por_hotel.py`, 4 (tarifa de un hotel no borra el registro entero, material solo en otros hoteles no se toca ni se pregunta, tarifa de todos los hoteles como siempre, los que siguen en la tarifa no se tocan) y 1 de la sigla antigua. Total: 376.
- **Manual:** recuadro «Tarifas de solo algunos hoteles» en «Avisos durante la generación» (capítulo 7), sigla SU y capturas con la v 10.2.100.
- **Pendiente para Víctor:** no importar en SAP el RINFO de AHUMADOS LP generado a las 10:02 con la v10.2.98; si ya se importó, revisar en SAP los 34 materiales (que no hayan quedado marcados para borrar en GC, TF y FV). Volver a generarlo con la v10.2.100. Lo mismo con cualquier RINFO de una tarifa de solo algunos hoteles generado antes.
- **No probado:** con la v10.2.100 en Windows y los archivos reales de AHUMADOS (habría que regenerar el RINFO de LP y comprobar en el resumen las bajas «solo en los hoteles de esta tarifa»).

---

## 96. Teléfono desde el Purchasing y plantilla de la Acción 6 completa (23 nov 2026, próxima compilación: v10.4.00, ver sección 97) — PR en GitHub

Petición de Víctor, con una captura de la TARIFA de AHUMADOS CANARIOS SA (teléfono vacío): «si existe un Purchasing del proveedor, asignar el teléfono que tenga asociado al Excel de la tarifa que se crea e indicar al usuario que deba revisar y modificar si lo cree conveniente; cuando se crea a la inversa también rellenar todos los campos correctamente».

- **TARIFA final (Acción 3):** con el mismo Purchasing que ya rellena REGISTRO INFO (`_registros_info_para_tarifa` → `plantilla_rinfo.datos_proveedor_de`), `poner_telefono_del_purchasing` pone en C4 el teléfono de la hoja 1 (columna AD) si la celda está vacía y avisa en WARN: «Teléfono del proveedor tomado del Purchasing …: revísalo en la celda C4 y cámbialo si no es el bueno». También al reprocesar un [INCOMPLETO]. Los hoteles **no** se toman del Purchasing: tiene todos los centros y la tarifa puede ser de solo algunos (sección 95).
- **Plantilla (Acción 6):** «Código:» con el código DALI del proveedor (C1 de su TARIFA final más reciente en TARIFAS, `codigo_dali_de_tarifas`; con los archivos reales de COMERCIAL YU FONG SL, 43), y si no tiene ninguna, el de SAP con una línea en la consola; «Dto.(%)» con «0 línea» y «0 general», como la TARIFA final. Lo demás ya lo rellenaba (teléfono, hoteles, Registro Info, precios); el «Periodo:» sigue vacío a propósito, para que lo ponga el proveedor.
- **Pruebas:** 3 nuevas en `tests/test_plantilla_rinfo.py` (teléfono del proveedor, no pisar el escrito y avisar, código DALI de la última tarifa sin contar RINFO ni otros proveedores) y `transformar()` comprueba C4. Total: 379.
- **Manual:** párrafo del teléfono en «Teléfono del proveedor y hoteles de la TARIFA» y el «Código:» en la Acción 6; v 10.4.00.
- **Versión:** saldrá en la **v10.4.00** (sección 97), que incluye también lo de la v10.2.100 (en borrador).
- **No probado:** en Windows, una TARIFA de AHUMADOS con su Purchasing en TARIFAS (C4 con el teléfono y el aviso) y una plantilla de la Acción 6 (código 322).

---

## 97. Salto a la v 10.4.00 (23 nov 2026) — PR en GitHub

Petición de Víctor, con una captura de la cabecera en «v 10.2.100»: «la siguiente versión sumamos dos al del centro y 0 al final, v 10.4.00 … revisar documentación y manuales».

- **`compilacion/version.py`:** si `APP_VERSION` de `tarifa_app.py` es mayor que todas las Releases (también los borradores), la compilación la usa tal cual; si no, la última +2 como siempre. El último número va con **dos cifras** como mínimo (10.4.00, 10.4.02 … 10.4.98, 10.4.100), como el Organizador (4.18.00…). `APP_VERSION = "v 10.4.00"`: la próxima compilación, aunque la v10.2.100 siga en borrador, será la **v10.4.00**, y las siguientes 10.4.02, 10.4.04…
- **`actualizaciones.notas_de_version`:** pedía la etiqueta con los números convertidos (`v10.4.0`); ahora con las cifras tal cual (`v10.4.00`), si no, al pulsar la versión no saldrían sus novedades. Las actualizaciones automáticas comparan como números: 10.4.00 es mayor que 10.2.100.
- **Pruebas:** salto a 10.4.00 con la v10.2.100 en borrador, siguiente 10.4.02, 10.4.98 → 10.4.100, dos cifras, código por debajo de las Releases, forzar, etiqueta `v10.4.00` y 10.4.00 > 10.2.100. Total: 383.
- **Documentación:** las entregas que iban a salir en la v10.2.102 (sección 96) salen en la v10.4.00; README, CLAUDE.md, comentarios del workflow y manual regenerado con «v 10.4.00».
- **Para el próximo salto:** poner la nueva versión en `APP_VERSION` (p. ej. `"v 10.6.00"`) o escribirla en el campo «version» del workflow.
- **No probado:** la compilación real en GitHub (debe salir «v10.4.00» en el paso «Calcular la versión»).

---

## 98. La sesión caduca cada día y Categoría valoración distinta solo de los códigos en uso (23 nov 2026, sale en la v10.4.00) — PR en GitHub

**Sesión diaria.** Petición de Víctor: «la verificación de usuario que realiza la consola al inicio queda grabada en mi PC, ¿no sería conveniente que caduque diariamente?». Decisiones: caduca cada día; si la Consola sigue abierta al cambiar el día, se pide antes de la siguiente acción.
- `credenciales.py`: `anotar_sesion_de_hoy` (día y email cifrados con DPAPI), `sesion_de_hoy` y `caducar_si_no_es_de_hoy` (borra la contraseña y deja el email). Las credenciales guardadas antes de este cambio no tienen día: se piden una vez.
- `_iniciar_sesion_consola`: caduca al abrir y apunta el día al entrar. `_sesion_vigente_o_pedir` / `_con_sesion`: los seis botones y «Crear / Actualizar Registro Info SAP» comprueban el día antes de lanzar; si cambió, la ventana de inicio de sesión sale encima de la Consola, con el email puesto y «Cancelar» (no la cierra; la acción no se hace).
- La fecha es la del PC: no protege contra quien la cambie a mano, pero sí contra usar la Consola otro día sin escribir la contraseña.

**Categoría valoración.** Petición de Víctor, con una captura del log de la Acción 2 («3 código(s) con Categoría valoración distinta según el centro»): «solo se tendrán en cuenta si están en uso en la web y catalogo-dali-completo; si no, no se tendrá en cuenta la incoherencia». El aviso pasa de la lectura de Listas de productos al cruce con el catálogo (`_avisar_conflictos_categoria` + `sap_helpers.conflictos_en_uso`, con los códigos de la columna D, que es lo mismo que hay en la web tras traer sus cambios). El valor que se escribe sigue siendo el más frecuente.

- **Pruebas:** 10 nuevas (caducidad, marca de otro email, guardadas sin día, renovación con la Consola abierta, ventana con «Cancelar», filtro de códigos en uso). Total: 393.
- **Manual:** inicio de sesión (vale solo ese día) y Acción 2; regenerado.
- **No probado:** en Windows, abrir al día siguiente (pide la contraseña) y dejarla abierta pasada la medianoche; la Acción 2 con los listados reales (no deben salir 10103148, 10300003 ni 10800950 si no están en el catálogo).

---

## 99. Acción 3: la barra se pone en marcha al pulsar (23 nov 2026, próxima compilación: v10.4.04) — PR en GitHub

Petición de Víctor, con una captura (barra verde «TARIFA.xls localizada correctamente» y el log en «trayendo lo cambiado en la web antes de generar la TARIFA (Acción 3)…»): «cuando pulso la Acción 3 tarda mucho en cambiar la barra de progreso y parece que se ha quedado bloqueado. Debería pasar a amarillo/naranja desde que comienza la lectura del catálogo».

- Causa: la Acción 3 (y la reinscripción de un [INCOMPLETO]) lanzaba el hilo, que primero trae lo cambiado en la web (10-20 s) y lee el catálogo, sin tocar la barra hasta «Procesando…». Las Acciones 2 y 5 ya la ponían en marcha antes.
- Ahora, al pulsar, la barra pasa a amarilla en movimiento con «Trayendo lo cambiado en Catálogo Asignaciones…», luego «Preparando la TARIFA…» y después los pasos de siempre. `indeterminate` quita el verde del texto si venía de «completado».
- Pruebas: `tests/test_barra_accion3.py` (la barra se pone antes de lanzar el hilo, en los dos casos). Total: 395.
- No probado: en Windows con la unidad G: (ver que cambia en el acto).

---

## 100. Sin la ventana «Completado con advertencias» (1 dic 2026, próxima compilación: v10.4.06) — PR en GitHub

Petición de Víctor, con una captura de la ventana tras generar LIBRERIA Y PAPELERIA ANDROMEDA SL [INCOMPLETO] (6 SAP y 6 DALI duplicados, 1 artículo sin descripción): «pienso que este aviso ya no es necesario, las nuevas versiones tienen info y ventanas mucho más informativas».

- `_ejecutar_transformacion` (TARIFA nueva) y la reinscripción de un [INCOMPLETO] ya no abren la ventana: el resumen va a la consola (lo que hay que revisar, en amarillo), con una línea de dónde están los duplicados (ROJO) y los artículos sin descripción (AMARILLO). La ventana tenía además pasos antiguos (la dirección de SAP, «Acción 3 (Procesar y generar TARIFA)») que ya cuenta la guía de los listados de SAP.
- Siguen las ventanas que piden decidir algo: SAP faltantes, SAP duplicados, Purchasing…
- Pruebas: `tests/test_sin_aviso_completado.py`. Total: 396.
- Manual: «Sin ventanas que solo informan» la nombra; regenerado.

---

## 101. Acción 7: RINFO exprés (1 dic 2026, próxima compilación: v10.4.06) — PR en GitHub

Petición de Víctor: «un nuevo punto: crear RINFO pero de solo uno o varios materiales de un mismo proveedor; se solicita un código SAP, la app busca la información en los Purchasing existentes y pregunta las fechas y el precio a aplicar en el periodo. Serviría para cargar ofertas puntuales y/o corregir precios mal cargados en un RINFO previo sin cargar todo el RINFO. ¿Cómo lo diseñarías? Algo curioso, visual y práctico». Propuesta aceptada con: 1A botón 7, 2A al acabar la oferta vuelve el precio anterior, 3A un precio para todos con opción por hotel, 4 solo código SAP, 5 sin Purchasing, el aviso de la creación del RINFO con descargarlo o crearlo desde cero.

- **Lógica** (`app/comun/rinfo_expres.py`, sin tkinter): `calcular_tramos` decide qué pasa con cada periodo de SAP (igual, recortado, retrasado, sustituido o reanudado tras la oferta) y da también «cómo quedará»; los tres modos son el mismo cálculo con fechas distintas.
- **Archivo** (`app/rinfo/generador_expres.py`): copia del Purchasing con solo esos materiales; H4 vacía y los materiales con escalado fuera (sus escalas cuelgan de la K de la H3); Z = X en lo que cambia; K 1..N; estructura de SAP como el RINFO de siempre. Con el Purchasing real de AHUMADOS (fuera del repositorio): 1 material, 2 hoteles, en menos de un segundo; oferta de diciembre, julio-noviembre cerrado y el precio de siempre de vuelta de enero a marzo.
- **Ventana** (`app/ui/ventana_rinfo_expres.py`): etiquetas por código, aviso de Purchasing posterior, modos, fechas con atajos, precio con % de cambio (rojo si pasa del 30 %), hoteles, línea de tiempo «Ahora en SAP» / «Quedará en SAP» (hoteles iguales en una fila; en «Corregir» se pulsa la barra), resumen y «Generar». Se agranda al aparecer el paso 2.
- **Sin Purchasing**: datos del catálogo y de Proveedores.xlsx, TARIFA mínima temporal y `CreadorRINFO` (probado de punta a punta con datos inventados).
- «OC ISLAS CANANARIAS» (descripción de la organización de compras en la hoja 2) **se queda así**: se cambió por error a «OC ISLAS CANARIAS» y se devolvió el mismo día (Víctor: «esto estaba correcto así como estaba»). No volver a «corregirlo».
- **Pruebas:** `tests/test_rinfo_expres.py` (25). Total: 421.
- **Manual:** apartado «Acción 7 — RINFO exprés» con captura, tabla de acciones y ventana principal; v 10.4.06.
- **No probado:** en Windows; **importar en SAP un exprés de un solo material** antes de usarlo de verdad (que SAP acepte un archivo con solo algunos materiales y deje los periodos como en «Quedará en SAP»).

---

## 102. RINFO exprés: el aviso «sin Purchasing» no se veía (1 dic 2026, próxima compilación: v10.4.10) — PR en GitHub

Víctor, con una captura de la v10.4.08 (código 10104161, «sin Registro Info en ningún Purchasing»): «no me deja avanzar cuando no encuentra Purchasing; la idea es que si no existe Purchasing se cree nuevo desde cero el RINFO del o de los materiales indicados usando los mismos archivos y base de datos que ya se utiliza en la aplicación para esta acción».

- Causa: el aviso con «Descargar el Purchasing de SAP» y «Crear desde cero» sí se creaba, pero la ventana conservaba el alto del principio y el aviso quedaba escondido debajo del pie (el botón ni se llegaba a dibujar).
- Arreglo: `mostrar()` termina con `_ajustar_alto()`, que agranda la ventana a lo que necesita (sin pasar del alto de la pantalla). «Crear desde cero» usa lo de siempre: el catálogo, Proveedores.xlsx y el Purchasing original de RECURSOS, con `CreadorRINFO`.
- Prueba: `VentanaSinPurchasing` (el botón se ve, no queda bajo el pie y lleva al paso 2 con la petición «desde cero»); comprobado que falla sin el arreglo. Total: 422.
- No probado: en Windows.

---

## 103. Copiar y pegar con el botón derecho en toda la Consola (1 dic 2026, próxima compilación: v10.4.10) — PR en GitHub

Petición de Víctor: «en la Consola se deberán copiar los códigos y el texto de los materiales simplemente pulsando el botón derecho del ratón, como ya ocurre en Catálogo Asignaciones; si es una celda vacía, entonces a la inversa». (En Catálogo Asignaciones, v1.20.82, el clic derecho sobre un código o un artículo lo copia.)

- **Antes:** el botón derecho solo hacía algo en la Acción 5 (un menú para copiar).
- **Ahora, en todas las ventanas:** en un campo o celda con contenido, copia lo seleccionado o todo; en un campo vacío donde se puede escribir, pega la primera línea del portapapeles; en la consola de mensajes, el código pulsado (4 cifras o más) o la línea sin la hora ni el nivel; en las listas, la celda pulsada. Aviso «✔ Copiado / Pegado» junto al ratón. Las contraseñas no se copian.
- **Acción 5:** el clic derecho copia la celda (y pega en el código SAP vacío); el menú con «Copiar la fila entera» sigue con Mayús + clic derecho.
- **Cómo:** enlaces por clase de widget (`app/ui/clic_derecho.py`, activado en `App.__init__`), con la regla en `app/comun/clic_derecho.py`.
- **Pruebas:** `tests/test_clic_derecho.py` (8: la regla y el clic de verdad en un campo lleno, uno vacío, uno de solo lectura, una contraseña, la consola y una lista). Total: 430.
- **Manual:** recuadro «Copiar y pegar con el botón derecho», la consola y la Acción 5; v 10.4.10.
- **No probado:** en Windows.

---

## 104. RINFO exprés desde cero: proveedor, teléfono y hoteles (1 dic 2026, próxima compilación: v10.4.10) — PR en GitHub

Víctor: «cuando se crea desde cero, como solo he indicado los códigos de material SAP, imagino que la aplicación recaba toda la información necesaria de todos los archivos, pregunta por los periodos, el teléfono, el proveedor, el precio a aplicar y el resto de datos si los puede recabar correctamente». Revisado: el proveedor no se preguntaba (cogía el primero parecido de Proveedores.xlsx, o ninguno sin avisar), el teléfono salía vacío y los hoteles sin marcar. Decisión de Víctor: «sí, con los 10 marcados pero con posibilidad de desmarcado».

- **Proveedor SAP** a la vista en la ventana, con una lista de los más parecidos de Proveedores.xlsx al «Proveedor Asignado» del catálogo: si solo uno llega al 90 % (como en el RINFO de siempre) se propone; si hay varios o ninguno, se elige y sin elegir no se genera.
- **Teléfono** de la última TARIFA del proveedor en TARIFAS (se dice de cuál), editable.
- **Hoteles**: los 10 marcados, se pueden desmarcar.
- Lo demás, como ya hacía: del catálogo (código DALI, descripción y unidad SAP, código de proveedor del material, precio actual de referencia) y del RINFO de siempre con el Purchasing original de RECURSOS (grupo, IGIC, grupo de compras…); periodo y precio, en la ventana.
- Arreglado de paso: tras «Crear desde cero» quedaba un hueco vacío donde estaba el aviso (un marco de Tk sin hijos conserva su alto).
- **Pruebas:** proveedor (uno claro, varios, ninguno), última TARIFA, búsqueda «desde cero» de punta a punta y la ventana (10 hoteles, desmarcar, elegir proveedor, teléfono). Probado también el RINFO generado con el proveedor elegido (H1 C/D y teléfono). Total: 433.
- **No probado:** en Windows.

---

## 105. RINFO exprés: botones legibles y aviso de código fuera del catálogo (2 dic 2026, próxima compilación: v10.4.12) — PR en GitHub

Víctor, con una captura de la v10.4.10 (código 10104161 sin Purchasing, «Crear desde cero» desactivado): «los botones verdes no se leen».

- En Windows, un botón desactivado pinta el texto en gris sobre su color: sobre el verde no se leía. `estado_boton` (en `ventana_rinfo_expres.py`): activo, con su color y texto blanco; desactivado, gris claro (#C9D1DB) con el texto oscuro. Para «Generar RINFO exprés» y «Crear desde cero».
- «Crear desde cero» estaba desactivado porque el 10104161 no está en el catálogo (ningún artículo DALI tiene ese código SAP). Es a propósito: el IGIC y el grupo de compras que pide SAP salen del artículo DALI (Productos.xlsx solo trae descripción, unidad y grupo). El aviso ahora lo explica y dice cómo resolverlo: asignar el código a su artículo con la Acción 5 (o en Catálogo Asignaciones) y volver a buscar.
- Prueba: `BotonesLegibles`. Total: 434.
- No probado: en Windows.

---

## 106. Acción 2 sombreada hasta que los dos listados de SAP sean nuevos (2 dic 2026, próxima compilación: v10.4.12) — PR en GitHub

Víctor: «¿sería posible que los botones de la acción 2 estén sombreados y solo se activen cuando la app detecte que los archivos de materiales son nuevos?», «más actualizados que los actualmente cargados». Decisiones: hacen falta **los dos** (Productos.xlsx y Listas de productos.xlsx) y **solo** cuentan los archivos nuevos (no se activa por códigos SAP pendientes).

- `listados_sap.anotar_cargados` guarda en `RECURSOS/consola_listados_cargados.json` la fecha de modificación de los dos listados al terminar bien la Acción 2 (`_cruzar_y_escribir_listado_sap`, tras regenerar el catálogo; también cuando la lanza la guía de los listados o el cruce de la Acción 5). Va en RECURSOS, no en el PC, para que todos los compañeros vean lo mismo; las fechas las pone la misma unidad, nunca la hora del PC.
- `listados_sap.hay_listados_nuevos`: apagado si falta alguno; encendido si nunca se cargaron (o el registro está roto); si no, los dos más recientes que lo cargado (1 s de margen).
- Botón 2 sombreado al abrir; `interfaz._refrescar_btn_accion2` lo comprueba al cambiar de proyecto y cada 10 s (`_vigilar_incompletos`). La guía de los listados (Acciones 4 y 5) sigue lanzando la Acción 2 directamente.
- Manual: capítulo de la Acción 2, tabla de acciones y leyenda.
- **Pruebas:** `tests/test_accion2_listados_nuevos.py` (sin listados, primera vez, los dos o solo uno nuevos, uno más antiguo, registro roto, botón sombreado y que se anota al cargar). Total: 440.
- **No probado:** en Windows, con la carpeta en G: (fechas del servidor).

---

## 107. RINFO exprés: «Corregir» y «Precio nuevo» actualizan el catálogo y Catálogo Asignaciones (2 dic 2026, próxima compilación: v10.4.12) — PR en GitHub

Víctor: «cuando se crea RINFO exprés (Acción 7), ¿no se actualiza la info en Catálogo Asignaciones?». No: solo creaba el Excel para SAP. Decisión de Víctor (opción recomendada): «Corregir un precio» y «Precio nuevo desde» pasan el precio al catálogo y a la web; la «Oferta puntual» no, porque es temporal y al acabar vuelve el precio anterior.

- `rinfo_expres.precios_para_catalogo` (sin tkinter): el precio general del material (`precio_general`: el escrito para todos los hoteles o, si no, el más repetido) en cada artículo DALI con ese código SAP cuyo **Proveedor Asignado** sea el del exprés (el catálogo guarda el precio del proveedor asignado, igual que la tarifa de la Acción 3). Si ya lo tiene, no se toca. Los demás, al log en WARN (otro proveedor, fuera del catálogo).
- `AccionRinfoExpres._rx_precio_al_catalogo`: con el Purchasing, el proveedor se compara por parecido del nombre SAP (`_similitud` ≥ 90, como el RINFO); desde cero, con el proveedor DALI del catálogo. Escribe con `catalogo_local.escribir_campos` bajo `_catalogo_lock` (si el Excel está abierto, WARN y no se envía) y lanza `_publicar_catalogo_web("RINFO exprés (Acción 7)")`.
- Desde cero, solo si el RINFO llega a guardarse: `CreadorRINFO(…, al_terminar=)` nuevo, llamado tras «RINFO guardado correctamente».
- La ventana pasa en la petición el modo (`tipo`) y el precio general.
- Manual: capítulo de la Acción 7.
- **Pruebas:** `PrecioAlCatalogo` en `tests/test_rinfo_expres.py` (oferta, corregir con otro proveedor y fuera del catálogo, precio general, de punta a punta con un catálogo inventado, desde cero con el proveedor DALI y la petición de la ventana). Total: 446.
- **No probado:** en Windows ni el envío real a la web.

---

## 108. RINFO exprés: el precio 0 vale (marcar para borrado o precio 0) (2 dic 2026, próxima compilación: v10.4.12) — PR en GitHub

Víctor, con una captura (MANDARINAS, «Corregir un precio», precio nuevo 0 y «Falta el precio (o no es un número mayor que 0)»): «el precio a 0 debería ser correcto ya que puede que lo que se necesite sea marcar el artículo para borrado o desactivar». Decisiones: **preguntar cada vez** qué se quiere y, con un 0, **poner el precio a 0** en el catálogo y en la web.

- `rinfo_expres.leer_precio` acepta el 0 (no los negativos); `CERO_BORRAR` / `CERO_PRECIO`; `es_cambio_grande` no avisa del 0; `calcular_baja` (vista de «Quedará en SAP»: lo anterior igual, el periodo en marcha cerrado la víspera); `resumen_cambios` cuenta las `bajas`.
- Ventana: al escribir un 0 sale «Precio 0: 🗑 Marcar para borrado en SAP / Precio 0,00 €» (`_frm_cero`, `_cero` por material); sin elegir no se genera; en la línea de tiempo, «🗑 marcado para borrado». Desde cero no vale el 0 (no hay nada que borrar).
- `generador_expres._marcar_bajas`: como el RINFO completo (`_propagar_borrado_h1_a_h2_h3`): H2 AN y H3 Y = X en esos hoteles, la J del periodo más reciente cerrada la víspera del «Desde» si seguía después, y H1 AJ solo si son todos los hoteles activos del material. «Precio 0» tal cual es un periodo más con importe 0.
- Catálogo: un borrado pone el 0 siempre (también con «Oferta», porque no es temporal); un precio 0, solo con «Corregir» o «Precio nuevo», como los demás precios.
- Manual: capítulo de la Acción 7.
- **Pruebas:** borrado en un hotel y en todos (hoja 1), precio 0 tal cual, catálogo, `calcular_baja` y la ventana (`VentanaPrecioCero`). Total: 452.
- **No probado:** en Windows, ni importar en SAP un exprés con borrado; ni si Catálogo Asignaciones acepta un precio 0.

---

## 109. RINFO exprés desde cero: el proveedor SAP también por su código (2 dic 2026, próxima compilación: v10.4.14) — PR en GitHub

Víctor, con una captura (MANDARINAS KILO desde cero, FRAN Y CHEMI, SL propuesto al 100 %): «es importante que se ofrezca un proveedor, pero debería dejar asignar uno por código proveedor SAP. El código se revisaría en el Excel de Proveedores de la carpeta RECURSOS».

- Ventana: junto a «Proveedor SAP», el campo «o código SAP». Si el código está en Proveedores.xlsx, se elige ese proveedor (se añade a la lista si no estaba entre los parecidos) con «✔ código encontrado en Proveedores.xlsx»; si no, no queda ninguno elegido («✘ El código … no está en Proveedores.xlsx») y no se genera.
- `rinfo_expres.proveedor_por_codigo` (sin tkinter; 1001411, «1001411» y 1001411.0 son el mismo código) y `_rx_datos_desde_cero` pasa la lista entera de Proveedores.xlsx (`proveedores_sap`).
- Manual: capítulo de la Acción 7.
- **Pruebas:** `ProveedorPorCodigo` (la búsqueda y la ventana) y la lista en la búsqueda desde cero. Total: 454.
- **No probado:** en Windows.

---

## 110. RINFO exprés desde cero: el archivo salía con el nombre del proveedor propuesto (2 dic 2026, próxima compilación: v10.4.16) — PR en GitHub

Víctor, con el log y el archivo de la v10.4.14 (MANDARINAS KILO, propuesto FRAN Y CHEMI, SL y elegido AMD MAYORISTAS EN FRUTAS Y VERDURAS [1003740]): «se cambia el proveedor pero el RINFO se crea con el nombre propuesto anteriormente».

- Causa: `_rx_generar_desde_cero` daba nombre al archivo y a la TARIFA mínima con el proveedor de DALI del catálogo (`proveedor_dali`), no con el SAP elegido. Dentro del archivo, H1 C/D sí llevaban el elegido (el log lo dice: «D2 ← AMD… | C2 ← 1003740»).
- Ahora el nombre es el del proveedor SAP elegido («RINFO EXPRES AMD MAYORISTAS… [fecha].xlsx»).
- De paso: el precio del catálogo es el del proveedor asignado en DALI, así que si el elegido no se parece a él (≥ 90 %, como el RINFO) el precio no se cambia y la consola lo dice en WARN («tiene asignado otro proveedor»). Antes se habría cambiado.
- **Teléfono del proveedor elegido** (petición de Víctor: «que busque el teléfono del proveedor elegido»): al cambiar de proveedor, la ventana lo busca en un hilo (`telefono=` → `AccionRinfoExpres._rx_telefono_de`): si es el de DALI, el de su última TARIFA, como antes; si no, la hoja 1 (AD) del Purchasing más reciente de TARIFAS con ese código de proveedor (`rinfo_expres.telefono_en_purchasing`) o su última TARIFA por nombre. Si no aparece, el campo queda vacío con «no encontrado: escríbelo». El resultado lo recoge el hilo principal sondeando (sin llamar a Tk desde el hilo).
- **Pruebas:** `DesdeCeroProveedorElegido` (falla sin el arreglo) y `TelefonoDelElegido` (búsqueda y ventana). Total: 458.
- **No probado:** en Windows.

---

## 111. «Materiales a reactivar manualmente en SAP»: guía paso a paso con imágenes y campos copiables (2 dic 2026, próxima compilación: v10.4.18) — PR en GitHub

Víctor, con tres capturas (el icono «Borrar registro info de compras», su primera pantalla con proveedor y material, y la ventana de la Consola): «necesito mejorar la info para saber cómo buscar la transacción del punto 1… indicar que se debe buscar "Borrar registro info de compras", que en la primera pantalla se indica proveedor y material y se pulsa Intro; luego aparece la pantalla que se indica y se continúa el proceso… utilizar las imágenes si se precisa y también en los manuales». Y después: «que los códigos así como los registros info del comunicado se puedan copiar con el botón derecho».

- `VentanaMaterialesParaReactivar` (`ventanas_rinfo.py`), con la corrección de Víctor (capturas de las dos pantallas: «hay que rellenar proveedor o registro info obligatoriamente (una de las dos) y luego material y org. compras, ambas también obligatoriamente, repitiendo 10 veces el proceso, una por cada centro… se deben desmarcar las que estén activas y pulsar en Grabar, parte baja derecha»): 1) buscar con la lupa «Borrar registro info de compras» (`assets/guia_borrar_registro_app.png`); 2) primera pantalla: Proveedor o Registro info, Material, Org.compras (IC00) y un Centro, e Intro (`guia_borrar_registro_acceso.png`); 3) «Peticiones de borrado»: desmarcar las marcadas y Grabar (`guia_borrar_registro_peticiones.png`); 4) repetir 2 y 3 por cada centro.
- Las tres imágenes se dibujan con datos inventados en `compilacion/generar_guia_sap.py` (`borrar_app`, `borrar_acceso`, `borrar_peticiones`), como las de los listados de SAP, y van en `ASSETS_NECESARIOS`. La antigua captura real `marcar_borrado_sap.png` (sin el botón Grabar) se quita.
- La ventana enseña el **proveedor SAP** (nuevo parámetro `proveedor=(código, nombre)`, desde `GeneradorDesdeExistente`), que es lo que se escribe en la primera pantalla.
- El código del material, su descripción, el registro info y el proveedor van en campos de solo lectura (`_copiable`): el botón derecho los copia, como en el resto de la Consola.
- Manual: el apartado del aviso, con los cuatro pasos y las tres imágenes.
- **Pruebas:** `tests/test_reactivar_guia.py` (imágenes en assets y en el `.exe`, los pasos, las imágenes en la ventana y la copia con el botón derecho). Total: 460.
- **No probado:** en Windows.

---

## 112. Varias Consolas a la vez: marca de catálogo en uso, y número de tarifas [INCOMPLETO] en el botón 4 (2 dic 2026, próxima compilación: v10.4.20) — PR en GitHub

Víctor: «cuando somos dos usuarios que estamos trabajando a la vez, cada uno con su aplicación en la misma versión, ¿deberíamos trabajar todos con la misma carpeta del proyecto?». Respuesta: sí, y se propuso una marca para que dos Consolas no escriban a la vez el catálogo. Víctor: «sí, prepáralo; también necesito junto a la Acción 4 que se indique el número de tarifas pendientes de revisar, por ejemplo con el número dentro de un círculo rojo».

- `app/comun/bloqueo_catalogo.py` (sin tkinter): `BloqueoCatalogo` sustituye al `threading.Lock` de `App._catalogo_lock` y se usa igual (`acquire`/`release`/`with`, también `blocking=False`), así que vale para todos los que ya escribían el catálogo. Además deja `RECURSOS/consola_catalogo_en_uso.json` (usuario de la sesión, equipo, desde, latido, token), creado con O_CREAT|O_EXCL; mientras se tiene, un hilo renueva el latido cada minuto; otra Consola espera (avisa una vez en la consola en WARN y mira cada 3 s) y, si la marca lleva `CADUCA_MIN` = 15 min sin latido, la toma con un WARN. Solo se borra la marca propia. Sin carpeta de proyecto o sin permiso para escribirla, solo el bloqueo local (la marca nunca impide trabajar).
- `App._carpeta_proyecto_txt` (copia de la carpeta para leerla desde los hilos, sin tocar Tk) y `App._usuario_nombre` (al iniciar o renovar la sesión).
- Botón 4: `incompletos.contar` y `interfaz._poner_contador_incompletos`: el número en un recuadro rojo a la derecha (oculto si no hay; pulsarlo abre la acción). Se refresca con el botón (al cambiar de proyecto, al terminar una TARIFA y cada 10 s).
- Manual: recuadro «Varias personas a la vez» (capítulo 2) y el número rojo del botón 4.
- **Pruebas:** `tests/test_bloqueo_catalogo.py` (marca y su borrado, otro PC espera y sigue, marca abandonada, no borrar la de otro, sin carpeta, contador y número del botón). Total: 468.
- **No probado:** en Windows con dos PCs y la carpeta en G: (la hora del latido es la de cada PC: si dos PCs tuvieran la hora muy desajustada, más de 15 min, una marca viva podría parecer abandonada).

---

## 113. El aviso de versión nueva, siempre por delante (2 dic 2026, próxima compilación: v10.4.22) — PR en GitHub

Víctor, con una captura (el aviso de la v10.4.18 y, a la vez, «TARIFA.xls no encontrada»): «cuando exista una actualización, que la ventana prevalezca sobre cualquier otra para que el usuario pueda actualizar sin problemas; es más, que la ventana de tarifas no salga mientras exista una actualización».

- `VentanaActualizacion`: siempre delante (`-topmost`, también al mostrarse y a los 300 ms, porque algunos gestores de ventanas lo pierden) y modal (`grab_set`). Al cerrarla con «Más tarde» (o la X) devuelve el control a la ventana que era modal antes (p. ej., el inicio de sesión) y llama a `al_cerrar`. Si la actualización falla, deja de estar siempre delante para poder leer el error.
- `interfaz._abrir_seleccion_si_procede`: con `_estado_actualizacion` «hay», la ventana de elegir tarifa no sale y se aplaza (`_seleccion_aplazada`) hasta «Más tarde» (`_tras_aviso_actualizacion`); mientras se comprueba («pendiente»), espera hasta ~15 s. Si ya estaba abierta cuando llega el aviso, se cierra y se aplaza.
- Manual: capítulo de las actualizaciones.
- **Pruebas:** `tests/test_actualizacion_por_delante.py`. Total: 473.
- **No probado:** en Windows (en Linux sin gestor de ventanas no se puede comprobar que quede delante; la prueba comprueba que lo pide).

---

## 114. Los códigos del proveedor, como texto (sin «E+12») (2 dic 2026, próxima compilación: v10.4.24) — PR en GitHub

Víctor, con la tarifa de UNILEVER y su `UNILEVER.xls`: «necesito que los códigos del proveedor se traspasen a la nueva tarifa correctamente y no E+ etc.».

- Causa: el `.xls` de DALI trae el «Código Prov.» de UNILEVER como número (EAN de 13 cifras, 8710522737132.0). La TARIFA final lo escribía como número con formato General, y Excel enseña en notación científica («8,71052E+12») los números de más de 11 cifras.
- `sap_helpers.codigo_como_texto`: el código como texto con todas sus cifras (un número entero, sin «.0»; un texto, tal cual).
- `transformar_tarifa` (paso 22, columna C): se escribe como texto y con formato «@». El catálogo también: al completar una tarifa (`_actualizar_codigo_proveedor_catalogo`, y la columna C de la tarifa cuando se completa desde el catálogo) y al regenerarlo (los que ya estaban como número pasan a texto). El RINFO ya lo escribía como texto (H1 AB). En la web no cambia nada: ya se comparaba como texto.
- Probado con el `UNILEVER.xls` real en una carpeta temporal (no se ha guardado en el repositorio): la columna C sale «8710522737132» con formato texto.
- **Pruebas:** `tests/test_codigo_proveedor_texto.py`. Total: 475.
- **No probado:** en Windows.

---

## 115. La barra se pone en marcha al empezar la Acción 2 (2 dic 2026, próxima compilación: v10.4.26) — PR en GitHub

Víctor, con una captura (FUNGIBLES 7 ISLAS SL): «cuando se crean materiales nuevos desde la Acción 3, luego invita a descargar y poner en RECURSOS los nuevos Excel y luego comienza la carga; la barra se queda en verde mientras inicia la actualización SAP, tarda un poco y parece que se queda trabado. ¿Se puede poner en amarillo antes de comenzar la actualización SAP?».

- Causa: `_actualizar_listado_sap` ponía la barra en marcha dentro del hilo, **después** de `_traer_cambios_web`, que tarda. Mientras, seguía el verde de «Transformación completada».
- Ahora pone `self._barra.indeterminate(…)` (y `update_idletasks`) en el hilo principal **antes** de lanzar el hilo, como la Acción 3 desde la v10.4.04. Vale para todos los caminos: botón 2, guía de los listados de SAP (Acciones 3, 4 y 5) y «Ya están en RECURSOS».
- **Pruebas:** `tests/test_barra_accion3.py` (`BarraEnMarchaAccion2`: falla sin el cambio). Total: 476.
- **No probado:** en Windows.

---

## 116. La Consola no se oculta al terminar un RINFO (3 dic 2026, próxima compilación: v10.4.28) — PR en GitHub

Víctor, con la v10.4.26 publicada: «cuando termina de crear RINFO por cualquiera de los cauces existentes, la ventana de la Consola se minimiza; necesito que esta ventana continúe en su estado y no cambie, la ventana de finalización encima de la ventana de la Consola».

- Causa: desde «Purchasing encontrado» (generar desde el Purchasing o comenzar desde cero), `CreadorRINFO` y `GeneradorDesdeExistente` reciben **la ventana principal** como padre (`self._app_root`), y al acabar —y también al cancelar o al fallar— hacían `self._parent.withdraw()`: la Consola desaparecía hasta cerrar la confirmación (su `_cerrar` la volvía a enseñar con `deiconify`). En los demás caminos se ocultaba una ventana del flujo y Windows podía pasar el primer plano a otro programa.
- `comun_rinfo._ocultar_sin_tocar_la_consola` sustituye esos `withdraw` (nunca oculta la `tk.Tk`). La confirmación se crea siempre sobre la Consola (`self._parent._root()`).
- `comun_rinfo._encima_de_la_consola` en `VentanaConfirmacionRINFO`, `VentanaConfirmacionGenerado` y `VentanaMaterialesParaReactivar`: si la Consola estaba minimizada u oculta, vuelve a verse; la ventana queda `transient` de la Consola, delante y con el foco.
- RINFO exprés: al pulsar «Generar», la Consola se queda delante al cerrarse la ventana del exprés.
- **Pruebas:** `tests/test_rinfo_consola_visible.py` (fallan sin el cambio). Total: 480.
- **No probado:** en Windows (el foco y el primer plano solo se ven allí).

---

## 117. Las líneas con precio 0 en la tarifa del proveedor no pasan a la TARIFA final (3 dic 2026, próxima compilación: v10.4.30) — PR en GitHub

Víctor: «prefiero que si de origen llega a precio 0 la línea se elimina y no se aplica a la nueva tarifa, pero cuando se genera por descuento sí».

- Antes, en `transformar_tarifa` solo se quitaban las filas sin descripción o de subcabecera (paso 23): una línea con precio 0 pasaba a la TARIFA final (y después al RINFO con precio 0).
- Paso 23b nuevo, `_quitar_precio_cero_de_origen(ws, log_fn)`: después de copiar las filas y **antes** de los descuentos (paso 29b), quita las líneas con precio 0 (también «0,00») y las lista en la consola en WARN («DALI … — descripción»). Un precio que queda a 0 por un descuento sigue (en rojo, como siempre). Un precio **vacío** no se toca: solo el 0.
- Manual regenerado (texto de la Acción 3; las capturas no cambian) y copiado a `docs/` y `assets/`.
- **Pruebas:** `tests/test_precio_cero_origen.py` (de punta a punta con un `.xls` inventado; fallan sin el cambio). Total: 483.
- **No probado:** en Windows con una tarifa real.

---

## 118. Calendario para las fechas del RINFO exprés (3 dic 2026, próxima compilación: v10.4.32) — PR en GitHub

Víctor, con una captura del RINFO exprés: «necesito que en las fechas salga el tipo calendario para seleccionar las mismas».

- `selector_fecha` (el calendario de «Fechas de validez del Registro Info», 13 nov 2026): `abrir_calendario(anclaje, var, formato)`, `boton_calendario(…, formato=)` y `campo_con_calendario(entry, var, formato)` (al pulsar en la casilla se abre el calendario; con «Cancelar» o Esc se cierra y se puede escribir a mano). `formato` por defecto «dd.mm.aaaa», como antes.
- `ventana_rinfo_expres`: botón 📅 junto a «Desde» y «hasta» y calendario al pulsar en las casillas, con el formato de esa ventana («dd/mm/aaaa», `RX.fmt_fecha`). Los atajos siguen.
- Manual regenerado (captura y texto del RINFO exprés) y copiado a `docs/` y `assets/`. En Linux el 📅 sale como un recuadro (no hay fuente de emoticonos); en Windows se ve como en la ventana de fechas del RINFO.
- **Pruebas:** `tests/test_expres_calendario.py` (fallan sin el cambio). Total: 485.
- **No probado:** en Windows.

---

## 119. «Códigos SAP faltantes» con DALI repetidos: cada fila con su casilla y su formato (3 dic 2026, próxima compilación: v10.4.36) — PR en GitHub

Víctor, con una captura de «Códigos SAP faltantes» (pulseras, cada DALI dos veces): «¿por qué se duplican los códigos?… en caso de dejar los duplicados y poder poner a cada uno su formato correspondiente, yo pondría el código SAP en la línea que me interese y el código repetido que no ponga código SAP se eliminaría de la tarifa final, solo los duplicados; y si no pongo código en ninguno de los dos no se borra ninguno».

- Causa: la tabla sale de las filas de la tarifa (un DALI que el proveedor trae dos veces sale dos veces), pero las filas del mismo DALI **compartían la casilla** (lo escrito salía en todas) y la descripción y el formato eran los de la última fila leída (diccionario por DALI).
- `app/comun/sap_faltantes.py` (sin tkinter): `resolver` (un SAP por DALI; en qué filas se escribe; qué filas de un DALI repetido se quitan: las que quedan sin código si otra lo tiene; sin código en ninguna, nada; dos SAP distintos en el mismo DALI no se acepta), `quitar_filas` (de abajo arriba) y `duplicados` (se vuelven a contar en la tarifa tras quitar filas).
- `VentanaSAPFaltantes`: una casilla por fila, `descripciones_fila` (descripción y formato de cada fila; lo pasan la Acción 3 y la reinscripción de la Acción 4), texto de ayuda para los DALI repetidos, `filas_quitadas` y `quedan_duplicados`. `escritos_en_tarifa` cuenta también las filas quitadas, así que la tarifa pierde [INCOMPLETO] si queda completa y sin duplicados.
- Manual regenerado (captura con un DALI repetido y texto) y copiado a `docs/` y `assets/`.
- **Pruebas:** `tests/test_sap_faltantes_duplicados.py` (regla y guardado de punta a punta con una tarifa y un catálogo inventados; la de punta a punta falla sin el cambio). Total: 493.
- **No probado:** en Windows con la tarifa real.

---

## 120. La columna «Conversión DALI - SAP» se junta con la de la web (3 dic 2026, próxima compilación: v10.4.38) — PR en GitHub

Víctor: «como regenera el Excel catálogo completo en cualquier PC cuando se instala la Consola, esta última columna también la debería actualizar, complementando la info existente en la web con la del Excel y al contrario». Decisión de Víctor: si un artículo tiene un valor distinto en cada lado, **manda la web**.

- Antes: al regenerar, la Consola conservaba la columna del archivo anterior y nunca la mandaba a la web ni la traía de ella (la del Excel y la de la web podían ser distintas).
- Ahora, en cada envío a la web (después de bajar lo que gana la web), `_sincronizar_equivalencias`: lee las de la web (`GET /admin/catalogo/equivalencias`, Catálogo Asignaciones v1.20.89), escribe en el Excel las que tiene la web y son distintas o faltan (`catalogo_local.escribir_campos`, bajo `_catalogo_lock`; con el Excel abierto, la próxima vez) y sube las que solo tiene el Excel (`POST /admin/catalogo/equivalencias/completar`, que solo rellena las vacías). Un vacío no borra nada.
- Lógica sin tkinter en `app/comun/equivalencias_web.py` (`normalizar` como la web, `para_excel`, `leer_locales`, `fusionar`).
- Nunca para el envío de lo demás: con la web anterior (404) no hace nada; sin conexión o con un fallo, lo dice en la consola y sigue.
- Texto del manual actualizado en `docs/manuales_fuente/manual_usuario.js` («Columna Conversión DALI - SAP»). ~~El PDF no se ha regenerado~~: regenerado en la sección 121.
- **Pruebas:** `tests/test_equivalencias_web.py` (8, con una web falsa y un catálogo inventado). Total: 501, con Python 3.12 y tkinter en Xvfb.
- **No probado:** en Windows ni con la web real (hace falta Catálogo Asignaciones v1.20.89 desplegado).

---

## 121. Manual regenerado con las capturas al día (3 dic 2026, próxima compilación: v10.4.40) — PR en GitHub

Víctor: «regenerar» (el pendiente de la sección 120: el texto de «Columna Conversión DALI - SAP» estaba corregido, pero el PDF no se había podido regenerar porque en aquel entorno las capturas no salían).

- Entorno: faltaba tkinter en el Python 3.12 del contenedor; con `python3-tk` (Tk 8.6) la Consola arranca en Xvfb sin colgarse y salen **las 32 capturas** (`capturas.sh` con `PYTHON=/usr/bin/python3.12`), todas con los datos inventados del generador (DEMO / EJEMPLO / MODELO).
- Revisión del manual frente al código de `main`: acciones 1 a 7 con la numeración nueva, sesión que caduca cada día, varias Consolas a la vez, aviso de actualización por delante, Purchasing al día, calendario del RINFO exprés, DALI repetidos en «Códigos SAP faltantes», precio 0 de origen y la columna de equivalencias ya estaban. Añadido: en «Resultado» del capítulo 7, que la ventana principal se queda como estaba y la ventana final sale encima (v10.4.28).
- `capturas.py` y `manual_usuario.js`: versión del manual **v 10.4.40** (la última Release creada es el borrador v10.4.38); el aviso de versión nueva de ejemplo pasa de «10.4.02» a «10.4.42» (salía más antigua que la instalada).
- PDF (43 páginas) revisado página a página: sin capturas vacías ni cortadas; el índice de la consulta (33 apartados con página) coincide con las páginas reales. Copiados el `.docx` y el `.pdf` a `docs/` y el `.pdf` y `manual_indice.json` a `assets/`. La consulta encuentra lo nuevo («conversión DALI SAP equivalencias» → capítulo 5, página 11).
- **Pruebas:** `tests/test_manual.py` y la batería completa con Python 3.12 y tkinter en Xvfb (501).
- **No probado:** abrir el manual desde el `.exe` en Windows (llega con la próxima compilación).

---

## 122. «Siguen distintos de la web»: ahora dice cuáles (4 dic 2026, próxima compilación: v10.4.42) — PR en GitHub

Víctor, con el log del 4 dic 2026: «Siguen distintos de la web: Datos DALI: 2 (irregulares que la web no aplica: revísalos). ¿CUÁLES?».

- Causa: al final de cada envío, `_publicar_catalogo_web_una_vez_impl` recalcula lo que sigue distinto (`restantes`) pero solo escribía cuántos por grupo. Ese día la web contestó «0 sin aplicar» y aun así quedaban 12 (después 2) con datos DALI distintos: la web los aceptó sin cambiarlos, así que no había ningún aviso por artículo.
- Ahora, debajo del aviso, una línea en WARN por artículo: «DALI 1234 (Datos DALI): proveedor web «X» · Excel «Y»» (`catalogo_web.lineas_distintos`, sin tkinter; como mucho 20 y «… y N más»). Los artículos que no están en la web lo dicen.
- Sospecha (sin poder comprobarla sin los datos): los 12 coinciden con los 12 artículos de «BTV SL (PERSEO)» → «BTV SL», cambio de nombre que se vio al regenerar el catálogo pero que no salió como renombre al enviar (solo salió el de DIHOVA). Con el próximo envío se verá.
- Manual: recuadro «Al terminar» del capítulo 8; regenerado (versión v 10.4.42) y copiado a `docs/` y `assets/`.
- **Pruebas:** `tests/test_catalogo_web.py` (`TestLineasDistintos`, 2) y `tests/test_publicar_catalogo_web.py` (de punta a punta con la web falsa, falla sin el cambio). Total: 504.
- **No probado:** en Windows con la web real.

---

## 123. Los 2 «distintos de la web» que no lo eran: la copia de la web de este PC se pone al día (4 dic 2026, próxima compilación: v10.4.44) — PR en GitHub

Víctor, con el log de la v10.4.42: «· DALI 12588 (Datos DALI): proveedor web «INNOVACION DE PROD. Y SERVICIOS SL ( IPS )» · Excel «INNOVACION DE PRODUCTOS Y SERVICIOS SL»» y lo mismo con DALI 13362.

- Causa (con el código de Catálogo Asignaciones, `backend/src/controllers/catalogo/lote.js`): la Consola enviaba esas dos filas, la web veía que ya tenía el nombre nuevo y las contaba como «sin cambios» (por eso «0 cambiado(s), 0 sin aplicar»). Pero la Consola compara con su copia de la web (`%LOCALAPPDATA%\ConsolaRegistroInfo\catalogo_web.json`), que solo trae lo **modificado** en la web; esos artículos no se modifican y la copia se quedaba con el nombre antiguo para siempre (probablemente de cuando el proveedor se renombró en la web sin tocar sus artículos). Resultado: el aviso salía en cada envío sin que hubiera nada que corregir.
- Arreglo: `catalogo_web.anotar_sin_cambios` (sin tkinter). Tras cada envío aplicado, las filas que la web recibió y no cambió ni marcó como irregulares se apuntan en la copia con los valores enviados, y la consola lo dice («N artículo(s) ya estaban así en la web»). Si la lista de cambios de la web viniera recortada (más de 2.000 en un lote), apuntar lo enviado sigue siendo correcto, porque la web lo ha aplicado.
- No hay que hacer nada en la web ni en DALI: en el próximo envío desaparecen esos dos avisos.
- **Pruebas:** `TestAnotarSinCambios` (2) y una de punta a punta en `tests/test_publicar_catalogo_web.py` con la web falsa contestando «sin cambios» (falla sin el arreglo). Total: 507.
- **No probado:** en Windows con la web real.

---

## 124. RINFO exprés: «Sustituir materiales» en un solo RINFO (4 dic 2026, próxima compilación: v10.4.46) — PR en GitHub

Víctor, con una captura del RINFO exprés de AHUMADOS CANARIOS SA (10101092 y 10101636 con ✔; 10104164 y 10104166 «sin Registro Info»): «la idea son 4 materiales, 2 nuevos y 2 a retirar, se sustituyen entre sí». Propuesta: un modo «Sustituir materiales» con un solo archivo. Respuesta: «adelante».

- Antes no se podía en un solo archivo: el exprés con Purchasing solo cambia precios de Registros Info que existen, y «Crear desde cero» solo salía si ninguno estaba en el Purchasing. Había que hacer dos exprés.
- Ahora, si la búsqueda trae unos con Registro Info y otros sin él, sale «🔁 ¿Se sustituyen entre sí?» con «Sustituir materiales» (`ventana_sustituir.py`): los que salen, los que entran con su precio (propuesto el del catálogo), el día del cambio y hasta cuándo, los hoteles y el teléfono.
- El archivo lo hace el **RINFO completo** (`GeneradorDesdeExistente`, el de cada día) en vez de reescribir las altas: copia del Purchasing con solo los que salen (`materiales_purchasing`), baja ya decidida sin la ventana «sin tarifa» (`bajas_decididas`; cierra la víspera, H2 AN / H3 Y y H1 AJ si son todos sus hoteles, o solo en los hoteles marcados), y los que entran desde una TARIFA mínima como materiales nuevos (AK = X, H2 por hotel, H3 con su precio desde el día del cambio). Sale «RINFO SUSTITUCION <PROVEEDOR> [hoy].xlsx». Precio al catálogo y a la web por `al_terminar`: los que salen a 0, los que entran con el suyo.
- Condiciones: los que entran con el código SAP asignado a su DALI en el catálogo y del mismo proveedor que el Purchasing; si no, el botón sale apagado con el motivo.
- Manual: apartado nuevo «Acción 7 — Sustituir materiales», con captura (datos inventados), regenerado y copiado a `docs/` y `assets/`.
- **Pruebas:** `tests/test_sustituir_materiales.py` (10): la lógica, la búsqueda, las dos ventanas y **de punta a punta con el generador real**: Purchasing inventado de 3 materiales (salen 2; el tercero no entra en el archivo), bajas cerradas el 14.12.2026 y marcadas, altas con AK = X y precio desde el 15.12.2026 en los dos hoteles, H4 vacía y el Purchasing sin tocar. Total: 517.
- **No probado:** en Windows ni importado en SAP. Antes de usarlo de verdad, importar uno y comprobarlo en SAP (como el exprés: SAP con un Purchasing de solo algunos materiales sigue pendiente de confirmar).
- Incluye la PR #85 (v10.4.44), que va antes.

---

## 125. La Acción 3 sombreada sin tarifas que tratar y con dos números (4 dic 2026, próxima compilación: v10.4.46) — PR en GitHub

Víctor, con una captura de la ventana principal: «la Acción 3 debería estar sombreada mientras no existan tarifas a tratar; junto a la misma línea, marcar en dos colores la cantidad de tarifas a generar y el total de tarifas incompletas, similar a la Acción 4 (este número debería coincidir con el de la Acción 3 y mismo color, así se sabe cuál es incompleta y cuál por generar)».

- `interfaz._refrescar_btn_procesar`: la Acción 3 se enciende si hay tarifas del proveedor por generar (los `.xls` de TARIFAS, `incompletos.contar_por_generar`) o [INCOMPLETO] (`incompletos.contar`), y se apaga mientras se genera una. Va con la Acción 4 (`_refrescar_btn_incompletos`): al cambiar de proyecto o de TARIFA, al terminar una TARIFA y cada 10 s.
- A la derecha del botón 3, en **azul** las por generar y en **rojo** las [INCOMPLETO]; el rojo y el número son los mismos que en el botón 4 (`C_N_POR_GENERAR`, `C_N_INCOMPLETAS` en `tarifa_constants`). Pulsar en un número es como pulsar el botón.
- Como ahora la 3 se enciende con cualquier `.xls`, al pulsarla sin TARIFA.xls pero con otros `.xls` se abre la ventana para elegir cuál (como «Buscar»); si se cierra, sigue con las [INCOMPLETO] como antes.
- Manual: leyenda de la ventana principal y Acción 3; captura de la ventana principal con los números (datos inventados: 2 por generar, 2 incompletas). Regenerado y copiado a `docs/` y `assets/`.
- **Pruebas:** `tests/test_accion3_contadores.py` (5: el recuento, la 3 apagada sin nada, los dos números y el rojo igual que el 4, solo incompletas, apagada mientras se genera). Total: 522.
- **No probado:** en Windows (los colores y el refresco cada 10 s con la unidad G:).

---

## 126. RINFO exprés: los dados de baja con su Registro Info y la guía para quitar la marca en SAP (4 dic 2026, próxima compilación: v10.4.48) — PR en GitHub

Víctor, con una captura del exprés (10103365 de MILO CANARIAS ALIMENTACION SL: «dado de baja en SAP en todos los hoteles: reactívalo antes en SAP»): «¿podría indicar también el reg. info para poder trabajar sobre él en SAP y quitar el bloqueo (baja)?».

- `RX.leer_bajas`: de los materiales dados de baja en todos sus hoteles (H1 AJ = X o todos sus centros con H2 AN = X), el número de Registro Info (H1 A), el texto, los hoteles bloqueados y si es el registro entero.
- La línea del exprés dice ahora «✘ 10103365 QUESO… — dado de baja en todos los hoteles · Registro Info [5300…] hoteles GY (0110), …»; el número va en un campo de solo lectura que se copia con el botón derecho. Debajo, «🔧 Cómo quitar la marca de borrado en SAP» abre la guía de siempre (`VentanaMaterialesParaReactivar`, la del RINFO completo) con esos materiales, sus Registros Info, hoteles y el proveedor.
- **Error que ya estaba (commit propio):** un material con el Registro Info entero marcado para borrar (H1 AJ) no se leía del Purchasing, así que el exprés decía «sin Registro Info en ningún Purchasing» y dejaba crearlo desde cero (o sustituirlo), que SAP rechaza con «Ya existe el registro Info de compras». `materiales_de_purchasing` ya los incluye (`borrado`), y salen como dados de baja con su número.
- Manual: texto en el apartado del RINFO exprés; regenerado y copiado a `docs/` y `assets/`.
- **Pruebas:** `tests/test_expres_baja_registro.py` (3: lectura, búsqueda de punta a punta con los dos tipos de baja —la de H1 AJ falla sin el arreglo— y la ventana con el campo copiable y el botón). Total: 525.
- **No probado:** en Windows con el Purchasing real de MILO.
- Va encima de la PR de la sección 125 (#87).
- **Compilación de Windows (mismo día):** la primera compilación tras fusionar se paró en las pruebas: `test_accion3_contadores` deducía el orden de los números por su posición en pantalla (sin ventana visible, en Windows es 0) y, a mitad de la batería, «Tcl_AsyncDelete: async handler deleted by the wrong thread» por restos de Tk de las pruebas nuevas liberados desde otro hilo. Arreglado solo en las pruebas (orden por colocación; `gc.collect()` en `tearDown`) y comprobado con una compilación «solo-descarga» de la rama en Windows antes de fusionar. Regla: una prueba con Tk no deja widgets vivos al acabar.

---

## 127. RINFO exprés: aviso claro cuando el antiguo ya está de baja y el nuevo no tiene Registro Info (4 dic 2026, próxima compilación: v10.4.50) — PR en GitHub

Víctor, con una captura (10100154 «dado de baja en todos los hoteles», 10104167 «sin Registro Info») y su Purchasing y su catálogo: «¿por qué en este caso no me da la opción de sustitución?».

- Diagnóstico con sus archivos (solo leídos en el entorno de trabajo, nunca al repositorio): 10100154 tiene el Registro Info con los 10 centros marcados para borrado (H2 AN = X); 10104167 no está en el Purchasing y en el catálogo es el DALI 6865 del mismo proveedor (6,60 €/KG). «Sustituir» solo sale si hay algo que **retirar** (un material con Registro Info activo en algún hotel); el antiguo ya está retirado en SAP, así que lo que toca es solo dar de alta el nuevo con «Crear desde cero», que es lo que ofrecía. Respuesta: correcto, pero el aviso confundía.
- El aviso decía «No se encontró Purchasing Info Records con estos materiales» aunque sí había Purchasing. Ahora, con Purchasing: «Sin Registro Info en el Purchasing: 10104167» y «10100154 ya está dado de baja en SAP en todos sus hoteles: no hace falta retirarlo en este RINFO. «Crear desde cero» da de alta un Registro Info nuevo…».
- La lista de hoteles bloqueados no cabía con los 10 y se cortaba por la izquierda: ahora solo siglas, o «en sus 10 hoteles» si son todos.
- **Pruebas:** `tests/test_expres_baja_registro.py` (`AvisoConPurchasing`, y la de la ventana con las siglas). Comprobado también con sus archivos reales en una carpeta temporal: 10100154 de baja (10 hoteles, con su Registro Info) y 10104167 sin Registro Info. Total: 526.
- **No probado:** en Windows.

---

## 128. Los .xls por renombrar, en «Estado de TARIFA.xls»; en el botón 3, solo las incompletas (4 dic 2026, próxima compilación: v10.4.52) — PR en GitHub

Víctor, con una captura (4 .xls en TARIFAS y un «4» azul en el botón 3): «el 4 se corresponde a las pendientes de pasar a nombre TARIFA.xls; donde ahora dice 4 deberían ser los que aparecen INC delante del nombre del archivo». Decisión de Víctor (entre tres opciones): mover el azul al recuadro «Estado de TARIFA.xls» y dejar en el botón 3 solo el rojo de las INC / [INCOMPLETO].

- Botón 3: solo el número rojo de las [INCOMPLETO] (el mismo que el botón 4). Se sigue encendiendo si hay `.xls` o [INCOMPLETO].
- Recuadro «Estado de TARIFA.xls»: «N por renombrar» en azul (`incompletos.contar_por_renombrar`: los `.xls` que no son TARIFA.xls); pulsarlo es como «Buscar». Oculto si no hay ninguno.
- Manual: leyenda de la ventana principal (4 y 6), Acción 3 y captura (datos inventados: 2 por renombrar, 2 incompletas). Regenerado y copiado a `docs/` y `assets/`.
- **Pruebas:** `tests/test_accion3_contadores.py` al día (y una nueva del recuento). Total: 527.
- **No probado:** en Windows.

---

## 129. «Seleccionar proveedor SAP»: no respondía (error de geometría) y el 100 % se elige solo (4 dic 2026, próxima compilación: v10.4.54) — PR en GitHub

Víctor, con una captura de «Seleccione el proveedor SAP correcto» (BIMBO DONUTS CANARIAS SLU al 100 % y tres DEL - BIMBO al 95 %) y «Crear Registro Info» abierto dos veces: «¿no debería coger directamente el 100 % y omitir el resto? En caso de tener que ser así, ¿por qué no funciona cuando pulso el primero? Se queda parado».

- **Error que ya estaba (commit propio):** `_dialogo_seleccion_proveedor` colocaba la ventana con `geometry("560+360+204")`, que no es válida (falta el alto). Tk lanzaba un error justo después de pintar los botones y antes de esperar la respuesta: la ventana se quedaba a la vista, pero lo que se pulsara ya no lo esperaba nadie. Ahora «560x<alto>+x+y». Probado pulsando de verdad el primer proveedor en Xvfb (la prueba fallaba con el error de geometría).
- **Una sola coincidencia al 100 %:** se elige sin preguntar y la consola lo dice («coincidencia exacta (100 %), sin preguntar»). Con dos al 100 % o ninguna, se pregunta como siempre.
- **Sin dos «Crear Registro Info» a la vez:** si la ventana de elegir tarifa (o su diálogo del proveedor) se ve, volver a pulsar el acceso rápido la trae delante en vez de abrir otra, que se quedaba con el control. El diálogo pide el control cuando ya se ve.
- Manual: texto de «Continuar» en el capítulo 7; regenerado y copiado a `docs/` y `assets/`.
- **Pruebas:** `tests/test_proveedor_exacto.py` (5). Total: 532.
- **No probado:** en Windows.

---

## 130. Botón 3: solo el «1» verde de TARIFA.xls, sin abrir la ventana de renombrar (4 dic 2026, próxima compilación: v10.4.56) — PR en GitHub

Víctor, con una captura (5 por renombrar, «1» rojo en los botones 3 y 4): «no me expliqué bien: en la Acción 3 solo se debe indicar cuando exista una tarifa inicial para generar, no el Excel variado .xls, el Excel TARIFA.xls; en otro color, no en rojo». Y después: «tampoco quiero que la Acción 3 abra los Excel pendientes de renombrar, esto solo desde este apartado (Estado de TARIFA.xls); cuando no existen archivos que tratar en la Acción 3, los contadores a 0 y sombreada».

- Botón 3: un «1» en **verde** cuando está TARIFA.xls en TARIFAS (`incompletos.contar_tarifa_xls`, `C_N_TARIFA_XLS`); nada más. El rojo de las [INCOMPLETO] queda solo en el botón 4; el azul «N por renombrar», en «Estado de TARIFA.xls».
- Se enciende solo con lo que trata: TARIFA.xls o [INCOMPLETO]. Con solo `.xls` por renombrar, sombreada y sin número.
- `_procesar` ya no abre la ventana para renombrar `.xls` (se quitó lo añadido en la v10.4.46): se renombran solo desde «Estado de TARIFA.xls» (Buscar o «N por renombrar»).
- Manual: leyenda de la ventana principal, Acción 3 y captura (datos inventados, sin TARIFA.xls: la 3 sin número). Regenerado y copiado a `docs/` y `assets/`.
- **Pruebas:** `tests/test_accion3_contadores.py` al día (verde solo con TARIFA.xls; solo `.xls` → sombreada; solo incompletas → encendida sin número; la Acción 3 no abre la ventana de renombrar). Total: 534.
- **No probado:** en Windows.

## 131. Ventana «Equivalencias DALI → SAP» al terminar cada tarifa (4 dic 2026, próxima compilación: v10.4.56) — PR en GitHub

Víctor, con capturas de «Importar Excel» de Catálogo Asignaciones: «en el proceso de creación de nueva tarifa en la Consola, una vez limpiada por completo la nueva tarifa y eliminado [INCOMPLETO] del nombre, antes de darla por buena para crear RINFO, que aparezca una ventana muy curiosa, funcional y profesional en la cual nos indique código DALI - nombre DALI - código SAP - nombre SAP y por último la equivalencia… siempre la posibilidad de cambiarla… en Catálogo Asignaciones eliminaríamos toda anotación al respecto, el pegado de equivalencias directo y la actualización automática del catálogo completo… solo mantendríamos subir a mano». Después: «también la unidad de medida de ambos, para saber exactamente la equivalencia correcta». Decisiones de Víctor: la ventana sale **siempre**, y en la web el agente se quita **del todo**.

- `app/comun/equivalencias_tarifa.py` (sin tkinter): `codigos_de_tarifa` (A/B/D/E desde la fila 8, sin repetir DALI), `filas_ventana` (datos del catálogo por código DALI; lo que no está en el catálogo, con lo de la tarifa y sin poder guardarse), `validar` (vacío, número mayor que 0 o «NO»), `cambios`, `misma_unidad`, `resumen`, `para_web` y las **pendientes** (`RECURSOS/consola_equivalencias_pendientes.json`).
- `app/ui/ventana_equivalencias.py`: cabecera con contadores (artículos, con, sin, cambiadas), buscador, «Solo las que no tienen equivalencia», «Poner 1 donde la unidad es la misma», tabla CÓD./NOMBRE/UD. DALI ⇄ CÓD./NOMBRE/UD. SAP y EQUIVALENCIA editable (amarillo vacía, azul cambiada, rojo no vale; Intro pasa a la siguiente), «Guardar y continuar (N)» y «Continuar sin cambios» (pregunta si hay cambios sin guardar).
- `AccionesTarifa._revisar_equivalencias_tarifa(ruta)` en los cuatro sitios donde la tarifa queda lista: Acción 3 a la primera (sin [INCOMPLETO]), tras «Códigos SAP faltantes», y en la reinscripción de un [INCOMPLETO] con y sin ventana. Lee en un hilo y abre la ventana en el principal; nunca para la tarifa.
- `_guardar_equivalencias_tarifa` (en un hilo, bajo `_lock_cache_web` y `_catalogo_lock`): escribe la columna «Conversión DALI - SAP» del catálogo (catálogo abierto en Excel → «Reintentar») y las fija en la web con `ClienteCatalogo.fijar_equivalencias` (`POST /admin/catalogo/equivalencias/fijar`, web v1.20.94: sobrescribe y un vacío borra).
- `PublicarCatalogoWeb._enviar_equivalencias_pendientes`: si la web no se alcanza o es anterior (404), quedan pendientes; `_sincronizar_equivalencias` las envía primero y, mientras sigan pendientes, no las pisa con lo de la web (en esa sincronización manda la web) ni las «completa».
- Web (`dali-sap-articulos-app` v1.20.94, su PR): ruta `/fijar` y fuera el agente local (actualización y guardado automáticos, equivalencias automáticas) y «Pegar equivalencias».
- Versión: la v10.4.54 publicada ya llevaba lo de la sección 130 (que decía v10.4.56), así que esta es la **v10.4.56**.
- Manual: capítulo 6, «Equivalencias DALI → SAP» con captura (datos inventados), y el recuadro de la columna del capítulo 5. Regenerado y copiado a `docs/` y `assets/`.
- **Pruebas:** `tests/test_equivalencias_tarifa.py` (lógica, ventana, guardado en el Excel y en una web falsa, pendientes con la web antigua y la sincronización que no las pisa, catálogo abierto, y las cuatro llamadas). Total: 547.
- **No probado:** en Windows ni contra la web real (hasta fusionar la v1.20.94 la Consola deja las equivalencias pendientes).

## 132. Las equivalencias esperan a los datos SAP y la barra cubre todo el proceso (4 dic 2026, próxima compilación: v10.4.58) — PR en GitHub

Víctor, con la ventana de CAVAS CATALANAS SL (MEPROLIM) a medio rellenar y su log: «debería salir después de actualizar los datos para que salgan completos y, una vez se cierre esta ventana, actualizar entonces la equivalencia en web y Excel como corresponda», y «controlar mejor la barra de tareas para que cubra todo el proceso nuevo». En el log, la ventana salió a las 18:23:35, mientras la Acción 2 lanzada por la guía de los listados de SAP (18:23:09) seguía completando los datos (hasta las 18:24:45): 7 códigos recién asignados salían sin nombre ni unidad SAP.

- `app/principal/datos_sap_en_marcha.py`: cuenta los trabajos que completan datos SAP en un hilo (el cruce tras «Códigos SAP faltantes», la Acción 2 y la reserva de los 300 ms que tarda en empezar desde la guía). `_revisar_equivalencias_tarifa` espera si hay alguno y la ventana sale al terminar el último, ya con los datos completos. `_actualizar_listado_sap` envuelve ahora a `_actualizar_listado_sap_cuerpo` para saber si lanzó el hilo.
- Al cerrar la ventana se guardan las equivalencias en el Excel y en la web, como antes (ya esperaba al envío a la web en marcha).
- Barra: sigue en marcha (`CanvasProgressBar.ocupar` / `rotular` / `liberar`) mientras se completan los datos SAP, mientras espera la ventana y mientras se guardan las equivalencias, con su texto en cada paso; se pone en verde «TARIFA preparada para crear el Registro Info» al terminar todo.
- Ventana: un código SAP sin sus datos dice «(sin datos SAP: descarga los listados de SAP y pulsa la Acción 2)».
- Manual: texto del apartado «Equivalencias DALI → SAP». Regenerado.
- **Pruebas:** `tests/test_equivalencias_tarifa.py` (espera al último trabajo, sale enseguida sin trabajos, barra ocupada hasta el final) y `tests/test_barra_progreso.py` (`rotular`). Total: 551.
- **No probado:** en Windows con datos reales.

## 133. Rueda del ratón y cursor en la ventana de equivalencias; fecha del Purchasing en «Materiales a reactivar» (4 dic 2026, próxima compilación: v10.4.60) — PR en GitHub

Víctor: «cuando va a salir la ventana para revisar las equivalencias sale primero una mini ventanita arriba a la izquierda, tarda varios segundos, se amplía un poco al centro y después se abre completamente… tampoco funciona el scroll… cuando muevo con el cursor las celdas hacia abajo no se mueven las líneas al llegar al final y el cursor se pierde». Y, con capturas de SAP de ALCRUZ CANARIAS SL y dos Purchasing: «no detecta correctamente qué centros están marcados para borrado».

- **Rueda del ratón** (error, commit propio): se enlazaba al entrar en el Canvas y se quitaba al «salir», y pasar por encima de una fila cuenta como salir, así que no funcionaba sobre la tabla. `app/ui/rueda_raton.activar` la enlaza en la ventana. Mismo error, corregido igual, en Asignar SAP y en la guía de los listados de SAP (que además solo bajaba).
- **Ventana de equivalencias** (error, commit propio): se construye oculta y sale ya con su tamaño, centrada; al bajar con Intro, flechas o Tab, la tabla acompaña a la casilla (`rueda_raton.mantener_visible`).
- **Centros marcados para borrado**: la Consola los leía bien. El Purchasing de las 20:04 traía la X en los 10 centros; el de las 21:21, solo en 0110, 0120, 0210, 0810 y 0910: Víctor había desmarcado los demás en SAP después de descargarlo. Ahora «Materiales a reactivar» dice de qué fecha es el Purchasing (`texto_fecha_purchasing`; RINFO completo y RINFO exprés).
- **Pruebas:** rueda sobre una fila, la tabla acompaña al cursor hasta la última fila, sale ya con su tamaño, la fecha del Purchasing. Total: 557.
- **No probado:** en Windows.

## 134. Fórmulas como en Excel en la ventana de equivalencias (5 dic 2026, próxima compilación: v10.4.62) — PR en GitHub

Víctor: «en la ventana de las equivalencias, ¿se puede hacer que la celda donde se coloca la equivalencia acepte fórmula como si fuera una celda de Excel? La idea es usar una fórmula simple =a/b y que arroje el resultado».

- `equivalencias_tarifa.calcular_formula`: «=1000/12», «=0,5*2», «=(1+1)/4»… Solo números (coma o punto), + - * / y paréntesis; se analiza con `ast` y se calcula a mano (nunca `eval`), así que cualquier otra cosa da error. Resultado redondeado a 6 decimales; tiene que ser mayor que 0; dividir entre 0 da error.
- `validar` acepta la fórmula, así que los contadores y el color (azul, rojo) ya la tienen en cuenta mientras se escribe. Al pulsar Intro, las flechas o salir de la casilla, la fórmula se sustituye por su resultado (como Excel, con coma decimal). Si no vale, se queda escrita en rojo y abajo dice por qué. Se guarda el resultado (en el catálogo y en la web), no la fórmula.
- Texto de la ventana y del manual (leyenda 5), con captura regenerada.
- **Pruebas:** cálculo, lo que no vale (también intentos de código como `__import__`), cambios con fórmula y, en la ventana, Intro sustituye por el resultado y una fórmula mala no deja guardar. Total: 562.
- **No probado:** en Windows.

## 135. La ventana de equivalencias sale al momento: lectura rápida del catálogo y filas por tandas (5 dic 2026, próxima compilación: v10.4.64) — PR en GitHub

Víctor: «para que la carga de la ventana de las equivalencias sea más rápida, ¿qué podemos hacer? ¿Paginación? ¿Qué me recomiendas?». Medido con su catálogo real (30.259 artículos): leerlo con openpyxl ~7 s; pintar 10 filas 0,2 s, 100 filas 0,6 s, 300 filas 2 s. En CAVAS CATALANAS (10 artículos) pasaron ~9 s: casi todo era leer el catálogo, así que la paginación no ayudaba. Recomendación aceptada («sí, por favor»), en tres partes:

1. `equivalencias_tarifa.leer_catalogo_rapido`: lee directamente el XML de la hoja (`zipfile` + `ElementTree.iterparse`, sin dependencias nuevas), solo las columnas de la ventana y solo los DALI de la tarifa. Con el catálogo real, el mismo resultado celda a celda que openpyxl y unas 2-5 veces más rápido (1,4-1,6 s). Si falla, `leer_catalogo_para_ventana` lee como siempre.
2. La ventana sale al momento con lo que trae la tarifa (código DALI, descripción, formato, código SAP) y las casillas bloqueadas con «cargando…»; al terminar la lectura se completa (`completar`) o dice que no ha podido (`error_de_carga`).
3. Las filas se pintan 40 de golpe y el resto por tandas sin congelar la ventana: con 300 filas, lista para usar en ~0,3 s en vez de 2 s.

- **Pruebas:** lectura rápida igual que openpyxl, solo los DALI pedidos, vuelta a openpyxl si falla; ventana cargando → completar; error de carga; 200 filas por tandas. Total: 568.
- **No probado:** en Windows con el catálogo en la unidad de red.

---

## 136. Lectura de los Excel grandes unas 6-7 veces más rápida, con python-calamine (5 dic 2026, próxima compilación: v10.4.66) — PR en GitHub

Revisión de si Rust podía mejorar alguna aplicación: reescribir no compensa en ninguna (lo que iba lento eran algoritmos, red o base de datos, ya resueltos sin cambiar de lenguaje), pero en la Consola sí ayuda una librería de Python hecha en Rust, python-calamine, para leer los Excel grandes. Se ha probado y medido antes de adoptarla.

- **Medido** con datos inventados del tamaño real (catálogo de 30.000 artículos, Productos de 45.000 materiales, Listas de productos de 120.000 filas), con las funciones reales de la Consola:

  | Lectura | Antes (openpyxl) | Ahora (calamine) |
  |---|---|---|
  | Catálogo (`catalogo_local.leer_catalogo`) | 4,3 s | 0,7 s |
  | Catálogo para la web (`catalogo_web.leer_catalogo_local`) | 4,7 s | 0,7 s |
  | Equivalencias del catálogo (`equivalencias_web.leer_locales`) | 4,4 s | 0,6 s |
  | `Productos.xlsx` | 2,9 s | 0,4 s |
  | `Listas de productos.xlsx` | 4,6 s | 0,8 s |
  | **Total** | **20,8 s** | **3,2 s** |

  Cada envío a la web lee el catálogo dos veces (lo de la web y las equivalencias) y la Acción 2 lee además Productos y Listas: son los segundos de espera con la barra en marcha.
- **Nuevo `app/comun/lector_excel.py`** (sin tkinter): `Libro(ruta)` con `sheetnames`, `filas(hoja=None, min_row, max_row)` y `close()`, y el atajo `filas(ruta, …)`. Da lo mismo que `iter_rows(values_only=True)` de openpyxl en solo lectura: vacíos como None, enteros como int (calamine da 5.0, y `str()` daría «10100001.0» en los códigos SAP), fechas como datetime, la hoja activa de `activeTab` y filas del mismo largo. Si python-calamine no está o falla con un archivo, lee con openpyxl, como siempre. Solo lee: para escribir se sigue usando openpyxl.
- **Diferencias conocidas** (no afectan a cómo se usan estos datos): una celda con error (#N/A…) sale vacía en vez del texto del error, y una celda con solo espacios puede salir vacía si el archivo no lleva `xml:space="preserve"`.
- **Lecturas que lo usan:** catálogo (`leer_catalogo`, y con él `filas_formato_listado`, `libro_formato_listado` y `leer_tabla_sap`), catálogo para la web, equivalencias del catálogo, `Productos.xlsx` (`leer_productos_xlsx` y el respaldo de UM del RINFO), `Listas de productos.xlsx`, `ARTICULOS_DALI.xlsx` (Acción 2 y al regenerar el catálogo y completar una tarifa), el catálogo anterior al regenerarlo y los Purchasing (RINFO exprés: buscar, detalle, bajas y teléfono; plantilla de la Acción 6; «¿Purchasing al día?»). No se tocan las lecturas de tarifas (pequeñas), la del Purchasing en `_buscar_purchasing_compatible` (solo lee 500 filas y usa la fecha de creación del archivo) ni la lectura propia de la ventana de equivalencias (v10.4.64), que ya era rápida.
- **Compilación:** `python-calamine==0.10.0` en `compilacion/requisitos.txt` (hay versión para Windows y Python 3.12) y `--hidden-import python_calamine` en `build_exe.py`. Compilado en Linux con PyInstaller 6.22.3: entra en el ejecutable (~1 MB).
- **Pruebas:** `tests/test_lector_excel.py` (9): tipos de celda, hoja activa, ocultas y por nombre, vuelta a openpyxl sin calamine y si falla, y que cada función de la Consola que lo usa (catálogo, Productos, Listas, Purchasing) da lo mismo con los dos motores. Total: 577, también sin python-calamine instalado (camino de siempre).
- **No probado:** en Windows con los archivos reales y el catálogo en la unidad de red (medir la Acción 2 y un envío a la web antes y después), y que el `.exe` compilado en GitHub lee con calamine (en la consola no se dice qué motor se usa).

---

## 137. El catálogo Excel cambia solo lo necesario (5 dic 2026, próxima compilación: v10.4.68) — PR en GitHub

Punto de «Próximos pasos»: `catalogo-dali-completo.xlsx` al día en todos los pasos, cambiando solo lo necesario, como en la web.

- **Auditoría:** las escrituras del catálogo que no son la regeneración ya escribían solo sus celdas: código de proveedor y precio al completar una tarifa (Acción 3/4), códigos SAP de la Acción 5 y de «Códigos SAP faltantes», lo que baja de la web (`catalogo_local.escribir_campos`), las equivalencias y el precio del RINFO exprés. La única que reescribía el archivo entero era `_regenerar_catalogo_dali_completo` (final de la Acción 1 y Acción 2), cada vez, aunque no cambiara nada.
- **Nuevo `app/comun/catalogo_cambios.py`** (sin tkinter): `leer_filas` (lee el archivo con `lector_excel`; None si la cabecera no es exactamente la de `CATALOGO_COLUMNAS` o hay filas sin código DALI entre los datos), `comparar` (por código DALI: nuevas, quitadas, cambiadas, iguales), `aplicar` (escribe por posición solo las celdas cuyo valor cambia; las filas nuevas al final copian el formato de la primera fila de datos y las que sobran se quitan; código de proveedor con formato texto), `escribir_solo_cambios` y `texto_resumen`. `igual` compara vacío = None = "", números como números y un texto distinto de un número aunque tenga las mismas cifras (el código de proveedor tiene que quedar como texto).
- **`_regenerar_catalogo_dali_completo_impl`** calcula primero todas las filas (la misma lógica de siempre: código de proveedor y precio solo si no cambia el proveedor asignado, renombres, equivalencias por código DALI) y después: si el archivo existe y tiene la cabecera actual, `escribir_solo_cambios`; si no (no existe, columnas antiguas o error), lo escribe entero como antes. Un error al guardar (archivo abierto en Excel) sigue saliendo con el aviso de siempre. La consola dice «ya estaba al día: no se ha vuelto a escribir» o «N fila(s) cambiada(s), M nueva(s), K quitada(s); solo se han escrito las X celda(s) que cambian». El recuento final de filas del log sale ahora del número de filas calculadas.
- **Medido** en Linux con un catálogo inventado de 30.000 artículos: escribirlo entero, 5,8 s; sin cambios, 1,3 s (antes, siempre entero); con cambios, 12,4 s, porque hay que abrir el archivo con openpyxl para no perder su formato. Si en Windows se nota demasiado lento con cambios, se puede volver a escribir entero en ese caso y dejar solo el «sin cambios no se escribe».
- **Pruebas:** `tests/test_catalogo_cambios.py` (10, nuevas): comparación de valores, resumen, sin cambios no toca el archivo (mismos bytes), solo la celda cambiada y conserva el formato de las demás, filas intercaladas y quitadas, filas nuevas con formato y código como texto, cabecera antigua o filas sin código → entero. En `tests/test_catalogo_unico.py`, de punta a punta con la clase real: segunda regeneración sin cambios no reescribe y un cambio de descripción escribe 1 celda.
- **No probado:** en Windows con el catálogo real en la unidad de red (tiempo con y sin cambios, y que Excel abre el archivo retocado sin avisos).

---

## 138. El PRECIO NUEVO de la plantilla de la Acción 6 pasa al catálogo y a Catálogo Asignaciones (5 dic 2026, próxima compilación: v10.4.68) — PR en GitHub

Punto de «Próximos pasos» (sección 90): que el PRECIO NUEVO devuelto por el proveedor pase también al catálogo y a la web al crear el RINFO (hasta ahora solo entraba en el RINFO; el catálogo lo cambiaba la Acción 3 con la tarifa de DALI).

- **Cuándo:** al guardar el RINFO hecho con la tarifa devuelta (los tres arranques de «Crear / Actualizar Registro Info SAP»: desde el Purchasing, desde cero tras «Purchasing encontrado» y desde cero sin Purchasing). `crear_registro_info._precio_nuevo_al_terminar` prepara el `al_terminar` del Creador y del Generador (que ya existía, lo usaban el RINFO exprés y la sustitución) y lo llama con el nombre SAP, el nombre DALI y el nombre de la tarifa (sin la fecha ni la extensión; también sin lo que va entre paréntesis, por los grupos de hoteles). Si el RINFO falla, no se llama.
- **Qué:** `AccionesTarifa._precio_nuevo_al_catalogo` (en su propio hilo, bajo el bloqueo del catálogo) → `datos_tarifa.precios_nuevos(ruta)` (filas con PRECIO NUEVO mayor que 0: DALI de la columna B, SAP de la A; [] si la tarifa no tiene la columna, así que con una tarifa normal no hace nada) → `datos_tarifa.precio_nuevo_para_catalogo` (cada fila a su DALI o, si no trae DALI, a los artículos de ese SAP; solo si su Proveedor Asignado es el de la tarifa —igual o parecido al 90 %, como el RINFO exprés—; lo que ya tiene ese precio no se toca) → `catalogo_local.escribir_campos` (solo esas celdas) → `_publicar_catalogo_web`. En la consola, cada precio «DALI x (SAP y) antes → después» y en WARN los que no cambian (otro proveedor, no están en el catálogo). Con el catálogo abierto en Excel, avisa y no envía nada.
- **Criterios** (los mismos de la tarifa de la Acción 3 y del RINFO exprés): el catálogo guarda un solo precio, el del proveedor asignado; si hay varias plantillas por grupos de hoteles con precios distintos, queda el del último RINFO creado. El precio pasa al guardar el RINFO aunque la FECHA INICIO sea posterior (como «Precio nuevo desde» del exprés).
- **Manual** regenerado (v10.4.68): el recuadro «Cuando el proveedor la devuelva» de la Acción 6 lo explica. No cambia ninguna pantalla.
- **Pruebas:** `tests/test_precio_nuevo_catalogo.py` (12, nuevas): lectura de la plantilla real de la Acción 6 (sin rellenar, rellena con número y con «1,30 €», tarifa sin la columna), reglas por DALI, por SAP, otro proveedor, mismo precio y fuera del catálogo; con la clase real, que escribe en el catálogo y llama al envío a la web, que sin PRECIO NUEVO no toca nada, otro proveedor, catálogo abierto en Excel (y que suelta el bloqueo), nombres limpios para comparar y que los tres arranques lo reciben. Total: 600.
- **No probado:** en Windows con una plantilla real devuelta por un proveedor y el envío real a Catálogo Asignaciones.

---

## 139. Auditoría de seguridad, código y mantenimiento: primeras mejoras (9 dic 2026, próxima compilación: v10.4.70) — PR en GitHub

Auditoría de todo el repositorio (seguridad, dependencias, código sin uso, archivos grandes, pruebas y tamaño). Resultado general bueno: pruebas en verde, dependencias fijas sin fallos conocidos (`pip-audit`), credenciales cifradas con DPAPI, sin datos reales en el historial de git y actualizador con HTTPS verificado y SHA-256 obligatorio. En esta versión, cada punto en su commit:

- **Contraseña en este historial** (sección 11, línea del antiguo LISTADO): se quita del documento. El código ya no la usaba desde la v10.2.50, pero el repositorio es público. Sigue en el historial de git (reescribirlo no compensa): si esa contraseña se usa en otro sitio, conviene cambiarla.
- **Errores que se perdían** (error de diseño que ya estaba): la Consola tiene 29 hilos y ningún gancho para sus errores sin capturar; en el `.exe` (sin consola) no quedaba rastro y la barra seguía girando. Nuevo `app/comun/errores.py` (sin tkinter): `threading.excepthook` y `report_callback_exception` de Tk llaman a `InterfazApp._registrar_error_inesperado`, que escribe en la consola el error (ERROR) con las tres últimas posiciones (`archivo.py, line N, in función`), lo guarda completo en `RECURSOS/consola_errores.txt` (fecha, usuario, equipo y versión; al pasar de 1 MB se queda la mitad más reciente) y, si venía de un hilo, pone la barra en «Error inesperado: ver la consola» (`reset` respeta los trabajos que la siguen ocupando). Se instala en `App.__init__` justo después de construir la ventana.
- **`shell=True` al abrir el Excel** (error que ya estaba): si `os.startfile` fallaba, `accion_tarifa.py` abría la tarifa con `start` por la shell, y una ruta con «&» (proveedor «A & B») rompía el comando. Ahora `abrir_con_su_programa` y, si falla, WARN en la consola.
- **Una sola versión de `eliminar_filas_agrupadas`:** había una copia antigua en `sap_helpers.py` (delete_rows por rangos) y la aplicación usaba la rápida de `comun_rinfo.py` (sección 81), así que las 11 pruebas de `test_crear_registro_info.py` comprobaban la copia y no la real. La rápida pasa a `sap_helpers.py` y `comun_rinfo` la importa como `_eliminar_filas_agrupadas`. Usa partes internas de openpyxl (`ws._cells`): al subir openpyxl, pasar `tests/test_eliminar_filas.py`.
- **Código sin uso quitado:** la descarga antigua del catálogo (`_descargar_catalogo_dali_web`, `_impl` y `_bloqueante`, ~250 líneas, sin uso desde el 13 nov 2026; se presentaba a Cloudflare como Chrome), `fechas_tarifa.leer_periodo_tarifa`, `incompletos.contar_por_generar`, `catalogo_web.ahora_texto`, `catalogo_local.escribir_codigos_sap` (y sus 3 pruebas) y variables sobrantes (`df1`, `_WIP_BG/_FG`, `COL_AN_BORRADO` ×2, `_mat_de_clave`, `COL_I_H3`, `val_col5`). Se dejan a propósito los parámetros sin uso (cambiarían firmas), `_alguno_sin_solap` (quitarlo toca la estructura del paso 6c), las constantes que documentan columnas y los nombres que reexporta `crear_registro_info.py`.
- **Manual: una sola copia.** `.git` pesaba 125 MB, casi todo por 38 versiones del `.docx` (11 MB) y del PDF, que además estaba idéntico en `docs/` y `assets/` (~17 MB por cada «Regenerar»). Queda solo `assets/Manual_Usuario_ConsolaRegistroInfo.pdf` (el del `.exe`); el `.docx` y el PDF de `docs/` van a `.gitignore` y el Word se genera cuando haga falta con `docs/manuales_fuente/generar.sh`. Lo ya subido sigue en el historial de git.
- **Pruebas en cada PR:** `.github/workflows/pruebas.yml` (Windows, Python 3.12, `compilacion/requisitos.txt`), en cada PR contra `main`. Hasta ahora solo se pasaban al compilar.
- **Pruebas:** `tests/test_errores.py` (11, nuevas): texto y posiciones del error, archivo (añadir, sin carpeta, recorte), gancho de hilos (también `SystemExit` y un registro que falla), `_registrar_error_inesperado` con la clase real (consola, archivo y barra; error de ventana sin tocar la barra) y que no quede ningún `shell=True` en `app/`. Total: 608 (1 se salta), en verde en Linux con Xvfb. Prueba de humo con la ventana real en Xvfb: error en un hilo y en una llamada de Tk → consola, archivo y barra correctos.
- **No probado:** en Windows (el `.exe` real, el archivo de errores en G: con varios PC a la vez y abrir un Excel con «&» en la ruta). El workflow de pruebas se verá en la PR.

---

## 140. Repartir GeneradorDesdeExistente por temas sin cambiar el código (9 dic 2026, próxima compilación: v10.4.72) — PR en GitHub

Punto (1) de lo que quedaba de la auditoría (sección 139). `app/rinfo/generador_existente.py` tenía 4.441 líneas y una sola clase, `GeneradorDesdeExistente` (RINFO desde un Purchasing existente), con 6 de las 12 funciones más complejas de la Consola. Se reparte por hojas del Purchasing en clases *mixin*, como en la etapa 4, **sin cambiar el código de ningún método**:

- `generador_existente.py` (~1.000 líneas): constantes, `__init__`, el orquestador `_ejecutar`, la lectura del Purchasing, la tarifa y el listado, la preparación del archivo y el resumen final. La clase hereda de las cinco partes y sigue exportando `_EstadoIndicesH3` (lo importa `crear_registro_info.py`).
- `generador_hoja1.py` (`GeneradorHoja1`, ~360): filas nuevas de la Hoja 1, unidad de medida, teléfono, fechas y formato de la plantilla.
- `generador_hoja2.py` (`GeneradorHoja2`, ~490): bloques de la Hoja 2, columnas fijas y obligatorias e IGIC.
- `generador_hoja3.py` (`GeneradorHoja3`, ~1.010): periodos nuevos de la Hoja 3, unidad de medida, fechas de fin, filas absorbidas y columna K.
- `generador_heredados_h3.py` (`GeneradorHeredadosH3` y `_EstadoIndicesH3`, ~900): periodos heredados de la Hoja 3 (pasos 6a-6c).
- `generador_bajas.py` (`GeneradorBajas`, ~800): borrado lógico, su propagación entre hojas, bajas por hotel y materiales a reactivar.
- **Cómo se hizo:** con un script que copia cada método tal cual y pone a cada módulo solo las importaciones que usa. Comprobación: la «huella» (SHA-256 del código fuente) de los 46 métodos y atributos de la clase es la misma antes y después; `pyflakes` no encuentra nombres sin definir (solo los dos avisos que ya había: `COL_AO_H2` y `_alguno_sin_solap`, que se dejan como dice la sección 139).
- **Pruebas:** `tests/test_generador_partido.py` (4, nuevas): cada paso está en su módulo, ningún método se define en dos partes (ganaría la primera sin avisar), las constantes y la reexportación siguen valiendo, y ninguna parte pasa de 1.100 líneas. `tests/test_rinfo_consola_visible.py` mira también los módulos nuevos (ninguno oculta la Consola). Total: 612 (1 se salta), en verde en Linux con Xvfb.
- **No probado:** en Windows con un Purchasing real (el código de cada paso es el mismo, pero conviene generar un RINFO completo con la v10.4.72 antes de dar el cambio por cerrado). No cambia ninguna pantalla: no hace falta regenerar el manual.

---

## 141. Errores que la Consola ignoraba sin decir nada (9 dic 2026, próxima compilación: v10.4.74) — PR en GitHub

Punto (3) de lo que quedaba de la auditoría (sección 139). Se han revisado los 44 `except` que ignoraban cualquier error sin hacer nada. Siete escondían problemas reales y ahora avisan (cada uno en su commit, son errores que ya estaban):

- **Configuración dañada o que no se guarda** (`tarifa_core.cargar_config` / `guardar_config`): con `tarifa_config.json` dañado la Consola olvidaba la carpeta del proyecto sin decir por qué, y el siguiente guardado lo pisaba; si no se podía guardar (unidad de red, permisos), pedía la carpeta cada vez. Ahora el dañado se copia a `tarifa_config.dañado.json` (en `.gitignore`) y los dos casos salen en la consola en WARN (`AVISOS_CONFIG`, que `InterfazApp._avisos_de_configuracion` enseña al entrar y cada 10 s; el de guardar, una vez por motivo).
- **Códigos DALI que faltan** (`organizar_dali.detectar_codigos_faltantes`, Acción 1): un CODIGO que no era un número dejaba la comprobación sin hacer y parecía que no faltaba ninguno. Ahora WARN.
- **Descripciones de un [INCOMPLETO]** (`accion_tarifa.py`): si no se podían leer, la ventana de SAP faltantes salía sin ellas sin decir por qué. Ahora WARN.
- **RINFO a medias** (`_intentar_eliminar` del Creador y del Generador): si tras un error no se podía borrar el archivo a medias (abierto, permisos), quedaba en TARIFAS pareciendo bueno. Ahora WARN con el nombre y «bórrelo a mano».
- **Paso perdido en `_safe_after`** (`comun_rinfo.py`): si el paso fallaba en su último intento, se perdía sin rastro. Ahora pasa al registro de errores de la v10.4.70 (consola y `RECURSOS/consola_errores.txt`) sin cortar a quien llamó, como antes.
- **«Abrir» del RINFO terminado** (`VentanaConfirmacionGenerado` y `VentanaConfirmacionRINFO`): si no se podía abrir, el botón parecía no hacer nada. Ahora usa `abrir_con_su_programa` (Excel sale delante, como en el resto de la Consola) y, si falla, una ventana dice por qué y que se abra desde TARIFAS.
- **Los demás** (37) son de verdad sin importancia (color al pasar el ratón, icono, barra o ventana que ya se cerró, widgets sin estado) y llevan el motivo en la misma línea (`# noqa: BLE001 — motivo`). Los `except` de un error concreto (`tk.TclError`, `OSError`, `ValueError`…) no se han tocado: ya dicen qué esperan.
- **Pruebas:** `tests/test_errores_silenciosos.py` (14, nuevas): ningún `except Exception: pass` sin motivo, configuración (sin archivo, bien, dañada con copia, que no es un diccionario, no se puede guardar con un solo aviso, la consola lo enseña una vez), huecos DALI (código que no es número y caso normal), RINFO a medias en el Creador y el Generador, `_safe_after` y «Abrir» (falla y bien). Total: 626 (1 se salta), en verde en Linux con Xvfb.
- **No probado:** en Windows (configuración en G: sin permiso de escritura, un RINFO abierto en Excel al fallar la generación y «Abrir» sin Excel instalado).

---

## 142. Tareas de las ventanas que se cancelan solas, historial archivado, CLAUDE.md resumido y workflows más seguros (9 dic 2026, próxima compilación: v10.4.76) — PR en GitHub

Puntos (4), (2) y (5) de lo que quedaba de la auditoría (sección 139), cada uno en sus commits.

- **(4) Tareas pendientes al cerrar una ventana** (error de diseño que ya estaba). La Consola programa muchas tareas con `after` (refrescos del RINFO exprés, sondeos de las ventanas que esperan a un hilo, calendario, inicio de sesión…). Si la ventana se cerraba antes, Tk escribía «invalid command name "…_refrescar"» (12 avisos en las pruebas) o la tarea se ejecutaba sobre una ventana cerrada. Nuevo `app/comun/tareas_tk.py`: `instalar()` (al importar `tarifa_core`, que importan todas las ventanas) hace que cada widget apunte sus tareas y las cancele al destruirse él o su ventana; las ya hechas o canceladas a mano se olvidan, y la lista se toca bajo un cerrojo porque también se programan tareas desde los hilos. `after` devuelve el mismo identificador y `after_cancel` sigue valiendo, así que no se ha tocado ninguna ventana. Con eso, 0 avisos en las pruebas. Prueba de humo con la Consola real en Xvfb: abrir y cerrar una ventana con una tarea pendiente y cerrar la Consola con el vigilante de 10 s en marcha, sin avisos.
- **(2) Historial y CLAUDE.md.** Las secciones 1 a 41 de este historial (agosto a octubre de 2026, antes de GitHub, con la numeración antigua y `tarifa_app.py` / `crear_registro_info.py` sueltos) pasan sin cambiar el texto a `docs/archivo/HISTORIAL_RINFO_hasta_octubre_2026.md` (también la cabecera antigua); aquí quedan una cabecera al día con la autoría, «Patrón de trabajo», la técnica de prueba (con la importación de hoy) y desde la sección 42 (367 KB → 226 KB). `CLAUDE.md` pasa de 78 KB a 31 KB: el detalle de cada parte (43 apartados) va sin cambiar el texto a `docs/FUNCIONAMIENTO.md`, que empieza con la tabla de la numeración antigua y la nueva de los botones, y en `CLAUDE.md` quedan el resumen, un apartado «Reglas que no hay que romper» con lo que no se debe deshacer y la estructura con la numeración nueva. La sección común «Forma de trabajar con Víctor» no cambia (comprobado con `diff`). Comprobado con un script que ninguna línea se ha perdido.
- **(5) Workflows.** Las acciones de GitHub (`checkout`, `setup-python`, `upload-artifact`) van fijadas por su commit, el mismo de la versión que se usaba (v5.1.0, v6.3.0 y v6.0.0, en el comentario): una etiqueta se puede mover y así nadie puede cambiar lo que se ejecuta al compilar. **Firma del `.exe` preparada:** si el repositorio tiene los secretos `FIRMA_PFX_BASE64` y `FIRMA_PFX_CLAVE`, `compilar.yml` firma con `signtool` y sello de tiempo, comprueba la firma, borra el certificado del equipo y calcula el `.sha256` del `.exe` ya firmado; sin ellos compila como siempre y lo dice. Falta el certificado (decisión de Víctor: hay que comprarlo).
- **Pruebas:** `tests/test_tareas_tk.py` (7) y `tests/test_workflows.py` (4), nuevas. Total: 637 (1 se salta), en verde en Linux con Xvfb y sin ningún «invalid command name». Compilación «solo-descarga» en GitHub desde la rama (sin Release): acciones fijadas, paso de firma saltado sin certificado, `.exe` y `.sha256` correctos.
- **No probado:** en Windows las ventanas reales abriendo y cerrando con tareas pendientes (la lógica es la de Tk, igual en Windows) y la firma (sin certificado, el paso se salta).

---

## 143. Fecha de la cabecera en español (10 dic 2026, próxima compilación: v10.4.78) — PR en GitHub

- **Error que ya estaba:** la fecha de la cabecera, debajo de la hora, salía en inglés en Windows («THURSDAY, 10 DEC 2026»), porque se escribía con `strftime("%A, %d %b %Y")`, que depende del idioma del sistema. Visto en la v10.4.76 ya publicada.
- **Cambio:** `selector_fecha.fecha_cabecera` (junto a los meses en español que ya tenía el calendario) la escribe siempre en español, sin tocar el idioma del sistema: «JUEVES, 10 DIC 2026». `InterfazApp._tick_clock` la usa.
- **Pruebas:** 2 nuevas en `tests/test_selector_fecha.py` (días con tilde, ceros a la izquierda, y que la cabecera ya no use `%A` / `%b`). Total: 639 (1 se salta), en verde en Linux con Xvfb.
- **No probado:** en Windows (solo es texto; se verá en la cabecera al abrir la v10.4.78).

## 144. RINFO exprés: «Crear desde cero» con un artículo sin proveedor asignado en DALI (16 dic 2026, próxima compilación: v10.4.80) — PR en GitHub

Víctor, con captura del RINFO exprés de 10101644: «no me deja avanzar desde cero». El aviso decía «Para crearlo desde cero, todos los materiales tienen que ser del mismo proveedor en el catálogo (no tienen proveedor)» y el botón salía apagado: su artículo DALI no tiene Proveedor Asignado.

- Desde la v10.4.10 el proveedor SAP se elige en la ventana (y desde la v10.4.14, por su código), así que el de DALI solo servía para proponerlo. Ahora, sin proveedor en DALI, `_rx_datos_desde_cero` sigue: sin candidatos (comparar con un nombre vacío daba una lista sin sentido), sin buscar el teléfono en una TARIFA (con nombre vacío podría coger cualquiera) y la ventana dice «Sin proveedor asignado en DALI: escribe el código SAP del proveedor». Sin elegirlo no se genera, como siempre; al elegirlo se busca su teléfono.
- El precio no pasa al catálogo (no hay Proveedor Asignado con el que casarlo; se dice en la consola). Con materiales de **varios** proveedores en DALI sigue sin dejar.
- Manual: el párrafo del RINFO exprés desde cero.
- **Pruebas:** la búsqueda con un artículo sin proveedor (`cero` con lista vacía y sin teléfono) y la ventana (el botón se puede pulsar, pide el código y con él deja seguir). Total: 641.
- **No probado:** en Windows con el 10101644 real.

---

## 145. La ventana de equivalencias, siempre delante de la Consola (21 dic 2026, próxima compilación: v10.4.82) — PR en GitHub

Caso real (v10.4.80, CADELSA CIA. ALIM. DE EXCL. LOGISTICA SA): tras la Acción 3 con el [INCOMPLETO], la barra decía «Revisa las equivalencias en su ventana…», pero la ventana no se veía y la Consola «no avanzaba». Según el log, la ventana tenía ya todos los datos a los 2 s (279 artículos, 274 con equivalencia). Estaba detrás de la Consola maximizada y, como es modal (`grab`), bloqueaba la Consola. Salió al cambiar el tamaño de la Consola, unos minutos después.

- `VentanaEquivalencias`: `transient(parent)` antes de `deiconify` (antes, después), y `traer_delante()` (la saca si está minimizada u oculta, `lift` y `focus_force`) al salir y al completarse con los datos del catálogo.
- `AccionesTarifa._eq_enganchar_consola`: mientras la ventana esté abierta, al activar, restaurar o pulsar la Consola (`<FocusIn>`, `<Map>`, `<Button-1>`) la ventana vuelve delante (`_eq_traer_delante`). Se engancha una sola vez.
- No cambia ninguna pantalla: el manual no se regenera.
- **Pruebas:** `TestSiempreDelante` (hija de la Consola, delante al completarse, sale si estaba oculta, vuelve delante al activar la Consola y no hace nada cerrada, enganche una sola vez). Total: 646.
- **No probado:** en Windows con la Consola maximizada (el caso real). La causa exacta de que Windows la dejara detrás no se ha podido reproducir en Linux.

---

## 146. Precios con fechas de validez (24 dic 2026, próxima compilación: v10.4.84) — PR en GitHub

La Consola escribía el precio de una tarifa en el catálogo en cuanto se completaba, aunque empezara un mes después, y las fechas del Registro Info no se guardaban en ningún sitio. Las ofertas puntuales no llegaban a la web.

- `app/comun/precios_periodo.py` (sin tkinter): qué precio vale hoy, la fila para la web y los pendientes de enviar (`RECURSOS/consola_precios_pendientes.json`).
- **Acción 3:** los precios van a la web con el periodo de C3. Si no ha empezado, el catálogo sigue con el de hoy y se dice en la consola.
- **Al guardar el RINFO:** todos los precios de la tarifa, con las fechas confirmadas en la ventana.
- **RINFO exprés:** cada precio con sus fechas. La oferta puntual sale en la web y después vuelve el precio anterior (no, si es de solo algunos hoteles). «Sustituir materiales» pone los precios el día del cambio.
- `ClienteCatalogo.precios_periodo` y `PublicarCatalogoWeb._enviar_precios_periodo`, después de los lotes. Si la web cambia un precio ese día, baja al Excel en el mismo envío.
- Manual regenerado.
- **Dependencia:** la web v1.22.26 y su migración. Sin ellas, los precios con fechas quedan pendientes y lo demás funciona como antes.
- **Pruebas:** `tests/test_precios_periodo.py` (12). Total: 658, en Linux con Xvfb.
- **No probado:** en Windows, con tarifas reales y contra la web real.

---

## 147. Aviso de un código SAP que no es un número al traerlo de la web (29 dic 2026, próxima compilación: v10.4.86) — PR en GitHub

- Caso real (registro del 29 dic 2026): DALI 19579 bajó de Catálogo Asignaciones con el código SAP «GIN BROCKMANS 0,70 L» y la descripción «10200598», cambiados de sitio en la ficha de la web. Se escribió así en el catálogo y la Acción 2 lo dio como «sin coincidencia en Productos.xlsx / Listas de productos.xlsx», sin decir por qué.
- `catalogo_web.codigos_sap_raros` y `texto_codigo_sap_raro`: `_bajar_de_la_web` avisa en WARN de cada código SAP que baja y no es un número, y si la descripción sí lo es, dice que parecen cambiados y que se corrija en la ficha de Catálogo Asignaciones. No se bloquea nada (la web, desde la v1.22.33, ya no deja guardarlo).
- **Pruebas:** `tests/test_codigo_sap_raro.py`. Total: 660.
- **No probado:** en Windows.

---

## 148. Asignaciones locales desde el RINFO de una tarifa con algunos hoteles (30 dic 2026, próxima compilación: v10.4.88) — PR en GitHub

- Al guardar el RINFO de una TARIFA que marca solo algunos hoteles (no los 10), los artículos cuyo proveedor asignado no es el de la tarifa pasan a Catálogo Asignaciones como **asignación local** de esos hoteles (`app/comun/asignaciones_locales.py`, `AccionesTarifa._asignacion_local_de_tarifa`, `PublicarCatalogoWeb._enviar_asignaciones_locales`, `ClienteCatalogo.asignaciones_locales`). Ya no hace falta cargar la tarifa en «Importar asignación local» de la web, y no van al catálogo general (el resto de hoteles no ve ese proveedor ni ese precio).
- Los artículos que ya tienen el proveedor de la tarifa siguen al precio general como siempre: una tarifa de la Acción 6 marca solo los hoteles donde ese proveedor tiene Registro Info, también la del proveedor general.
- Valen con las fechas del RINFO; si aún no han empezado, la web (v1.22.37) las guarda y las aplica ese día, y hasta entonces esos hoteles ven el precio en gris con «desde …» en los artículos sin precio. Esperan en `RECURSOS/consola_asignaciones_pendientes.json` hasta que la web las tiene.
- Corregido aparte: `tests/test_bloqueo_catalogo.py` dejaba restos de Tk que Python podía liberar dentro del hilo de otra prueba, y el proceso de pruebas se caía («Tcl_AsyncDelete: async handler deleted by the wrong thread») según el orden de las pruebas.
- **Pruebas:** `tests/test_asignaciones_locales.py` (lectura de la tarifa, pendientes, final del RINFO con y sin fechas, con los 10 hoteles, con artículos del mismo proveedor, y el envío con una web falsa). Total: 674.
- **No probado:** en Windows, con datos reales ni contra la web real (necesita la web v1.22.37 y su migración).

---

## 149. Actualizar aunque la Consola no llegue directamente a GitHub (30 dic 2026, próxima compilación: v10.4.90) — PR en GitHub

- Caso real (30 dic 2026): en un PC de la oficina, recién publicada la v10.4.88, la Consola decía «No se pudo comprobar si hay versión nueva (URLError)». El navegador sí abría GitHub (y `releases/latest` con la v10.4.88), y la Consola sí llegaba a Catálogo Asignaciones: el problema era solo la conexión de la Consola con GitHub, y el aviso no decía por qué.
- `app/comun/actualizaciones.py`: `_pedir` reintenta esperando más (15 y 40 s; antes, una vez y 10 s) y, en Windows, prueba por último a través de la conexión de Windows (`_por_windows`, PowerShell `Invoke-WebRequest`: mismo proxy que el navegador, también con script automático, y credenciales del usuario). Lo usan la consulta de la versión, las notas de una versión y la descarga del `.exe` y su `.sha256`, que se sigue comprobando igual.
- El aviso dice el motivo en castellano (`motivo_red`) y el enlace para descargarla a mano; `RECURSOS/consola_errores.txt` guarda el error y el proxy de Windows (`proxy_de_windows`), para saber qué pasa en ese PC.
- Este cambio se nota a partir de la v10.4.90: el PC que no llega a GitHub tiene que instalarla a mano una vez (descargando `TARIFA_Finder.exe` de la página de versiones).
- **Pruebas:** `tests/test_actualizar_sin_conexion_directa.py` (motivos, reintento, error HTTP sin reintento, vía de Windows simulada, temporal que se borra, direcciones no válidas). Total: 684.
- **No probado:** en Windows (PowerShell real) ni en el PC de la oficina que fallaba.

## 150. Aviso de la Acción 3 con tarifas de algunos hoteles (30 dic 2026, próxima compilación: v10.4.92) — PR en GitHub

- Caso real (30 dic 2026, tarifa de AMD para GY e IT): en la Acción 3 salía «CASO IRREGULAR: 132 código(s) DALI de la tarifa NO tienen … como Proveedor Asignado — fila(s) NO modificada(s)», aunque al crear el Registro Info esos 132 artículos sí iban, como debían, a Catálogo Asignaciones como asignación local de GY e IT (sección 148). El aviso hacía pensar que algo había ido mal.
- `app/comun/asignaciones_locales.py`: `aviso_otro_proveedor(n, proveedor, siglas)` da el nivel y el texto según los hoteles marcados en la tarifa. **Algunos hoteles:** INFO, sin «CASO IRREGULAR»: esos artículos no cambian en el catálogo general y se mandarán como asignación local de esos hoteles al crear el Registro Info. **Ningún hotel marcado:** el aviso de siempre (WARN) y se recuerda marcar los hoteles si la tarifa es solo para algunos. **Los 10:** el aviso de siempre.
- `app/principal/catalogo_dali.py` (`_actualizar_codigo_proveedor_catalogo_impl`) lee los hoteles de la tarifa (`datos_tarifa.leer_datos_tarifa`) y lo usa; la lista de códigos sale con el mismo nivel. No cambia qué se escribe en el catálogo ni en la web.
- Manual: el recuadro «Catálogo DALI completo» (capítulo de la Acción 3) y la fila «CASO IRREGULAR» de los problemas frecuentes lo explican; regenerado con datos inventados (34 capturas) y copiado a `assets/`.
- **Error encontrado al regenerar el manual (commit propio):** las capturas se cerraban con «Segmentation fault». El hilo de «Buscar» (`_buscar`, `app/principal/interfaz.py`) escribía el separador «INICIO DE BÚSQUEDA» y movía la barra de progreso tocando Tk desde el hilo, saltándose la protección de `log_consola`. Ahora `ConsolaLog.separador` / `limpiar` y los métodos públicos de `CanvasProgressBar` (`set`, `indeterminate`, `ocupar`, `liberar`, `rotular`, `reset`, `completado`) se programan en el hilo principal cuando los llama un hilo (`_en_hilo_principal`, `app/comun/tarifa_core.py`), en el mismo orden que la consola. En Windows no se había visto, pero el riesgo de que la Consola se cerrara sin avisar estaba ahí.
- **Pruebas:** `test_aviso_de_otro_proveedor_segun_los_hoteles` en `tests/test_asignaciones_locales.py` y `tests/test_consola_desde_hilo.py` (separador, borrado y barra desde un hilo). Total: 689.
- **No probado:** en Windows con una tarifa real (la Acción 3 de una tarifa con algunos hoteles marcados y otra sin ninguno).

## 151. La plantilla de la Acción 6 solo con datos de SAP (30 dic 2026, próxima compilación: v10.4.94) — PR en GitHub

- La plantilla de revisión de precios que se envía al proveedor («Generar plantilla Tarifa desde RINFO») llevaba el código DALI y la descripción y el formato de DALI, sacados del catálogo. Ahora solo lleva datos de SAP: **CODIGO SAP, CODIGO PROVEEDOR, DESCRIPCION SAP, UNIDAD SAP, PRECIO, DESCUENTO, REGISTRO INFO, PRECIO NUEVO y FECHA INICIO** (A..I), una fila por material (antes, una por artículo DALI). La descripción y la unidad son las del Purchasing (H1 F y N). En «Código:» va el código SAP del proveedor. Ya no se lee el catálogo (`mapa_catalogo` y `codigo_dali_de_tarifas` se quitan).
- **La vuelta**: al cambiar las columnas de sitio, todo lo que lee una tarifa al crear el RINFO va ahora por los **títulos de la fila 7** (`datos_tarifa.columnas_tabla` / `columnas_de_cabecera`). Sin el título «CODIGO SAP», se leen las columnas de siempre (A..H), así que la TARIFA de la Acción 3 se lee igual. Cambian: el Creador y el Generador (`materiales_tarifa`, antes las columnas A y C a mano), `precios_tarifa`, `precios_nuevos` (sin DALI, el PRECIO NUEVO va a los artículos del catálogo con ese SAP, como ya hacía `precio_nuevo_para_catalogo`), `comprobar_purchasing.registros_de_tarifa` («¿Purchasing al día?») y `asignaciones_locales.leer_filas` (sin DALI, `con_dali_del_catalogo` busca los artículos de cada SAP; los SAP sin artículo se dicen en la consola).
- **Error encontrado (commit propio):** la nota que la plantilla pone debajo de la tabla, en la columna A («Indique el PRECIO NUEVO…»), la leían el Creador y el Generador como un código SAP, y el RINFO intentaba añadirla como material nuevo. Ahora solo cuentan los valores con forma de código (`es_codigo_material`).
- Manual regenerado con datos inventados (la captura de la plantilla y su texto).
- **Pruebas:** `TestSoloSap` en `tests/test_plantilla_rinfo.py` (columnas por los títulos, la vuelta de la plantilla y la TARIFA de siempre), `test_plantilla_solo_sap_toma_el_dali_del_catalogo` en `tests/test_asignaciones_locales.py`, y las de la plantilla y del PRECIO NUEVO adaptadas. Total: 692.
- **No probado:** en Windows con un Purchasing real: generar la plantilla, rellenarla como el proveedor, crear el RINFO con ella (el PRECIO NUEVO y la FECHA INICIO) y ver los precios en Catálogo Asignaciones.

## 152. Cabecera «SAP en producción» y ventana nueva de la Acción 1 sin listado de DALI (2 ene 2027, próxima compilación: v10.4.96) — PR en GitHub

- **Error encontrado (commit propio):** `assets/logo_sap.png` no era una imagen válida desde que se añadió (ya el base64 de antes de noviembre estaba dañado): la cabecera y el botón de SAP de los accesos rápidos siempre enseñaban el texto de reserva. Se quitan el archivo, `SAP_LOGO_PNG` y su entrada en `build_exe.py`.
- **Cabecera:** a la derecha, el sello **«SAP EN PRODUCCIÓN»** (`app/ui/sello_sap.py`): recuadro con borde dorado, el distintivo «SAP» en el azul de SAP, un punto verde y «Nuevo sistema de almacén · desde el 01/01/2027» y «S/4HANA Cloud · Princess Hotels Canarias». Dibujado con Tk, sin imágenes. Antes del 1 de enero diría «SAP LLEGA EL 1 DE ENERO» con el punto ámbar (`textos_sello`). El subtítulo pasa a «Módulo: Gestión de Tarifas — SAP S/4HANA Cloud · DALI». En los accesos rápidos, «SAP» como distintivo azul.
- **Acción 1 sin listado nuevo de DALI:** los dos `messagebox` antiguos (con ARTICULOS_DALI.xlsx anterior: «¿Desea usar este archivo…?»; sin él: cómo descargarlo) pasan a una ventana con el estilo de la Consola (`app/ui/ventana_articulos_faltan.py`, textos en `app/comun/articulos_faltan.py`): lo que falta, cómo descargarlo de DALI (un solo informe ARTICULOS.htm con 9 columnas en este orden: Código, Descripción, Unidad, Familia, Subfamilia, Naturaleza, Impuesto Compra, Proveedor por Defecto y No permitir compra, el orden que lee `articulos_htm`; y, como alternativa, ARTICULOS1.xls y ARTICULOS2.xls), el listado anterior con su fecha y los botones «Usar el existente y actualizar», «Abrir RECURSOS» y «Cancelar» (o solo «Abrir RECURSOS» y «Cerrar» si no hay anterior). Si la ventana no se pudiera abrir, el hilo no se queda esperando (lo dice en la consola).
- **Error corregido de paso:** el mensaje con el listado anterior decía «DALI → opción 331»; el resto de avisos de la Acción 1 dicen «opción 131», que es la buena.
- Manual: sello (marca 13 de la ventana principal) y la ventana nueva de la Acción 1; regenerado con datos inventados (35 capturas) y copiado a `assets/`. La marca 5 de la ventana principal usa la barra de progreso si no encuentra el texto.
- **Pruebas:** `tests/test_sello_sap.py` (textos antes y después del 1 de enero, sin imágenes, el logo dañado fuera) y `tests/test_articulos_faltan.py` (lo que falta, con y sin listado anterior, opción 131, botones de la ventana, las 9 columnas del informe en el orden que lee la Consola). Total: 701.
- **No probado:** en Windows (con Segoe UI; en Linux la letra es otra y los tamaños no se notan) ni la Acción 1 real sin listado.

## 153. Auditoría de limpieza: código sin uso, orden de los módulos y arranque (2 ene 2027, próxima compilación: v10.4.98) — PR en GitHub

Revisión completa de la Consola (`vulture --min-confidence 60`, `ruff` con las reglas de errores, importación de los 82 módulos, arranque real en Xvfb con avisos de Python activados, reglas de dependencias entre carpetas y métodos repetidos entre los mixins de `App`), comprobando cada resultado con `grep` y en el historial de git antes de quitar nada.

- **Error encontrado (commit propio):** en el RINFO nuevo, «Hoja2 rellenada: N filas» contaba también las filas que se omiten por duplicado funcional (`saltadas_dup_h2_cr` se contaba y no se decía). Ahora añade «(N omitida(s) por duplicado funcional)», como ya hacían la Hoja 3 y el generador desde un Purchasing.
- **Error encontrado (commit propio):** el archivo `logo.ico` al poner el icono (`poner_icono_aplicacion`) y las imágenes de las guías de SAP (`_cargar_imagen` de `ventanas_rinfo.py`) quedaban abiertos después de leerlos (aviso `ResourceWarning` al arrancar). Se abren con `with`.
- **Código sin uso quitado:** `catalogo_local.conservar_sap_local` (de la descarga completa del catálogo, quitada en la v10.4.70), `datos_tarifa.es_tarifa_solo_sap`, `plantilla_rinfo.registros_info_de`, `incompletos.hay` (sustituida por `contar`) y `rinfo_expres.huecos`: solo los usaban las pruebas, que ahora comprueban lo que usa la app (`columnas_tabla`, `datos_proveedor_de`, `contar`); `huecos` pasa a `tests/test_rinfo_expres.py` como comprobación. También `FONT_SECTION`, `volcado_dali.AVISO_MAS_TARDE`, `_catalogo_verificado_sesion`, `_periodo_elegido`, `_guia`, `_abajo`, `_wip_w`, `COL_AO_H2` de `generador_bajas`, el parámetro `fg` de `_boton_accion` y `reset_resultado` de `_set_estado`, importaciones y variables de bucle sin uso y f-strings sin nada que sustituir. Quedan a propósito los que sirven a las pruebas o a las capturas del manual (`pintando`, `_filas_visibles`, `ocupada`, `filas_quitadas`), la firma de Windows de `dnd_windows.py` (copia literal del Organizador) y los parámetros documentados de `_rellenar_h2_nuevas_filas`.
- **Orden comprobado, sin cambios:** todos los módulos de `app/` se importan y se usan; todas las imágenes de `assets/` se usan; ningún método repetido entre los mixins; `app.comun` no importa de otras carpetas, `app.ui`/`app.tarifas`/`app.acciones` no importan de `app.principal` ni de `app.rinfo`, nada importa `tarifa_app.py` y `__file__` solo en `RAIZ_PROYECTO`; sin `TODO`, `breakpoint` ni `print` sueltos (los dos de `comun_rinfo._log` son la salida sin consola); ningún archivo de datos ni `__pycache__` en el repositorio.
- **Documentación:** `docs/FUNCIONAMIENTO.md` citaba funciones ya quitadas (`contar_por_generar` → `contar_tarifa_xls` con el número verde, `registros_info_de` → `datos_proveedor_de`, el «Código:» de la Acción 6 y la descarga antigua). `CLAUDE.md`: 700 pruebas. El aviso «Node.js 20 is deprecated» de «Próximos pasos» ya no sale.
- Sin cambios en pantallas: no hace falta regenerar el manual.
- **Pruebas:** 700 (una menos: la de `conservar_sap_local`), todas bien con `xvfb-run`; la Consola arranca sin avisos con `python -X dev`.
- **No probado:** en Windows (compilar y abrir el `.exe`, un RINFO nuevo con duplicados para ver el aviso de la Hoja 2).

## 154. Salto de versión a la v10.5.00 (2 ene 2027) — PR en GitHub

- `APP_VERSION` de `tarifa_app.py` pasa a «v 10.5.00». Como es mayor que todas las Releases, la compilación siguiente a la v10.4.98 será la **v10.5.00** (no la 10.4.100), y después 10.5.02, 10.5.04… (`compilacion/version.py`, sin cambios).
- **Pruebas:** `test_salto_a_10_5_00` (`tests/test_version.py`) y el aviso de actualización de la v10.4.98 a la v10.5.00 (`tests/test_actualizaciones.py`). Total: 701.
- **No probado:** la compilación de la v10.5.00 (se verá en la próxima).

---

## Próximos pasos, en orden de prioridad
- **Probar en Windows la plantilla «solo SAP» de la Acción 6 (sección 151)** con un Purchasing real, de ida y vuelta: generar, rellenar PRECIO NUEVO y FECHA INICIO, crear el RINFO y ver los precios en Catálogo Asignaciones.
- **Probar en el PC de la oficina que no llegaba a GitHub (sección 149):** instalar a mano la v10.4.90 y, en la siguiente versión, ver si se actualiza sola; si no, mirar el motivo en la consola y en `RECURSOS/consola_errores.txt`.
- **Probar en Windows las asignaciones locales desde el RINFO (sección 148):** una tarifa con algunos hoteles marcados de un proveedor local (como Fran y Chemi para JN y FV), con fechas que ya han empezado y con otras que empiezan más adelante, y ver en Catálogo Asignaciones → Asignaciones locales que salen esos hoteles y nada en el catálogo general.
- **Probar en Windows los precios con fechas (sección 146):** una tarifa que empiece más adelante, una oferta puntual y un RINFO completo, y ver las fechas en la ficha del artículo de Catálogo Asignaciones.
- **Auditoría del 9 dic 2026 (sección 139):** hecha. (1) v10.4.72 (sección 140); (3) v10.4.74 (sección 141); (2), (4) y (5) v10.4.76 (sección 142). Queda: comprar un certificado de firma de código y ponerlo en los secretos `FIRMA_PFX_BASE64` / `FIRMA_PFX_CLAVE` (decisión de Víctor); con el `.exe` firmado, se podría además comprobar la firma en la actualización automática. Si se quiere, repartir `accion_tarifa.py` (~1.900 líneas) como el generador.
- ~~Paso «Generar plantilla Tarifa desde RINFO»~~ hecho (sección 90, Acción 6). Pendiente: probarlo en Windows con un RINFO y un Purchasing reales (arrastrar, la plantilla en Excel y la vuelta al RINFO con PRECIO NUEVO). ~~Si se quiere, que el PRECIO NUEVO pase también al catálogo y a Catálogo Asignaciones al crear el RINFO~~ hecho (sección 138, v10.4.68).
- ~~La rama CASO B del paso 6c no resuelve nunca nada~~ hecho (sección 68): el periodo posterior solapado se retrasa a J_nueva + 1 y el nuevo queda íntegro (decisión de Víctor).
- ~~Al cambiar el Proveedor Asignado, el precio del proveedor anterior no debe quedarse~~ hecho (sección 69, con la web v1.20.69).
- ~~Lo cambiado en la web baja solo al Excel y la Consola nunca lo pisa~~ hecho (sección 67): gana la última modificación.
- ~~**La Acción 1 también con `ARTICULOS.htm`**~~ hecho (sección 75, v10.2.74). Pendiente: probarla en Windows con la app y añadirla al manual.
- **PENDIENTE (petición de Víctor, 13 nov 2026): auditar la sincronización con la web, unir las Acciones 1 y 2 y guiar la Acción 3.** ~~Auditoría, nuevo final de la Acción 1 y quitar la Acción 2~~ hechos (sección 66); ~~guiar la Acción 3~~ hecho (sección 74); ~~queda el Excel cambiando solo lo necesario~~ hecho (sección 137).
  - Petición: «auditar que todos los pasos se están sincronizando directamente con la web. Me gustaría que al terminar la acción 1, después de limpiar los Excel 1 y 2 y crear el limpio que se guarda en recursos, esta información ya se vuelque directamente en la web, ya que todas las columnas se integran luego en la acción dos al Excel "catálogo completo" y a la web; de esta manera podríamos eliminar creo el paso 2. Antes de subirlo a la web, se le pregunta al usuario si desea revisar el Excel limpio antes del volcado final en la web, dos botones sí - no; si dice que sí, se abre el Excel para revisión del usuario; una vez que el usuario cierre y guarde los cambios en Excel, en la misma ventana anterior se debe abrir un nuevo botón que indique subir datos a la web o actualizar catálogo asignaciones; este botón deberá estar oculto hasta que el usuario no indique sí o no a la primera pregunta».
  - ~~**Auditoría:**~~ hecho (sección 66).
  - ~~**Nuevo final de la Acción 1:**~~ hecho (sección 66).
  - ~~**Acción 2: se elimina**~~ hecho (sección 66).
  - ~~**Acción 3 guiada y que la Consola sepa sola si hace falta descargar los listados**~~ hecho (sección 74, v10.2.74; umbral de antigüedad: 7 días). Pendiente: probarla en Windows con datos reales, regenerar el capítulo 5 del manual y, si se quiere, usar la misma comprobación tras las Acciones 1, 4 y 8 (punto 5 de abajo). Texto original:
  - **Acción 3 (petición de Víctor, 13 nov 2026):** «debería salir el mensaje que ya hemos instaurado con las instrucciones de descarga de estos archivos para indicar al usuario que actualice ambos antes de continuar, también con opción sí o no; en caso de sí, abrir la carpeta RECURSOS para pegarlos, y en caso de no, que aparezca el botón igual que en el paso anterior para actualizar Catálogo Asignaciones en la web».
    - Al pulsar la Acción 3, antes de nada, la guía de `app/ui/ventana_listados_sap.py` (la de «Faltan los listados de SAP actualizados», con un modo «antes de la Acción 3»: otro título y sin la lista de códigos) con la pregunta «¿Necesita descargar de nuevo `Productos.xlsx` y `Listas de productos.xlsx`?» **Sí / No**.
    - **Sí:** abre RECURSOS y aparece el botón «Actualizar Catálogo Asignaciones»; mientras, la línea de estado que ya existe (cada 2 s) dice si cada archivo está descargado de nuevo. **No:** aparece el botón directamente. El botón está oculto hasta responder, igual que en la Acción 1.
    - Al pulsar el botón: la Acción 3 de siempre (con la protección de «Listas de productos» que no casa, que se mantiene) y el envío a la web.
    - **Que la Consola sepa sola si hace falta descargar los listados** (idea de Víctor, 13 nov 2026: «la aplicación podría saber si necesitas actualizar los dos Excel del paso 3? Normalmente se necesita porque se han insertado los códigos SAP pero no tiene el resto de información: descripción, unidad de medida, grupo, etc.»). Antes de preguntar Sí/No:
      1. Buscar en el catálogo los artículos **con código SAP y sin sus datos SAP** (descripción SAP, unidad, grupos, categoría de valoración vacíos).
      2. Mirar si esos códigos están en `Productos.xlsx` y en `Listas de productos.xlsx` de RECURSOS (ya existe `listados_sap.codigos_sin_datos`; falta lo mismo para Listas/categoría).
      3. Resultado: **nada que completar** → sin pregunta, directo al botón (la Acción 3 sirve igual para refrescar cambios hechos en SAP); **lo que falta ya está en los Excel de RECURSOS** → «Los listados de RECURSOS ya tienen los datos de N artículos que faltan» y directo al botón; **faltan códigos en los listados** → la guía de descarga con la lista de esos códigos y el estado que se actualiza solo (✔ cuando el archivo nuevo ya los contiene, no solo cuando cambia su fecha).
      4. Límite: no puede saber si en SAP cambió algo de un material que ya tiene datos (por ejemplo una descripción corregida). Para eso, mostrar la fecha de los listados y avisar si son antiguos (umbral a decidir con Víctor, p. ej. 30 días).
      5. La misma comprobación se puede usar tras las Acciones 1, 4 y 8 para avisar solo cuando de verdad falta algo.
  - ~~**El Excel `catalogo-dali-completo.xlsx` al día en todos los pasos, cambiando solo lo necesario (como en la web):**~~ hecho (sección 137, v10.4.68). Texto original: hoy `_regenerar_catalogo_dali_completo` lo vuelve a escribir entero. Auditar si cada acción lo deja al día y valorar escribir solo las celdas/filas que cambian (comparando con lo que ya tiene, como hace `catalogo_web.py` con la web), sin tocar formato ni lo demás, y decir en la consola cuántas filas cambiaron. Ojo: con el Excel abierto por otra persona en la red no se puede guardar; mantener el aviso actual.
  - Lógica sin tkinter en `app/comun/` con pruebas; reutilizar el código de la Acción 2 tal cual (moverlo, no reescribirlo). Regenerar el manual (capítulo 5) al terminar. Probar en Windows con datos reales: abrir/editar/guardar en Excel y el envío a la web.
- ~~Acción «Asignar SAP pendientes»~~ hecha (sección 55). ~~Regenerar el manual~~ hecho (sección 56).
0. **Reorganización en GitHub** (sección 42), siguientes etapas, cada una en su PR:
   - ~~etapa 2: carpetas por capas~~ hecha (sección 43);
   - ~~etapa 3: limpieza~~ hecha (sección 44); ~~trocear `crear_registro_info.py`~~ hecho (sección 45); ~~trocear `tarifa_app.py`~~ hecho (sección 46);
   - ~~compilación automática en GitHub~~ hecha y probada (sección 47); ~~actualizaciones automáticas~~ hechas (sección 48), probadas en Windows (10.2.40 → 10.2.42, sección 50);
   - ~~manual de usuario con capturas~~ hecho (sección 49), con botón y consulta en la app; ~~aviso «Node.js 20 is deprecated» del workflow~~ ya no sale (comprobado en la compilación de la v10.4.96, sección 153); ~~trocear `generador_existente.py`~~ hecho (sección 140); si se quiere, `accion_tarifa.py` (~1.600), con el mismo método (sin cambiar código y comparando por AST).
1. Roadmap de limpieza — puntos **1, 2, 3, 4 y 5 CERRADOS**. Punto 6 con su **primera pasada hecha** (sección 32): boilerplate 100% idéntico consolidado; quedan 6 geometrías con fórmulas propias, sin tocar deliberadamente — no hay más trabajo pendiente salvo que en algún momento vuelvan a coincidir entre sí.
2. Recomendación pendiente para el usuario: revisar en SAP los ~50 materiales que aparecieron con el mismo hueco de Hoja3 que 10101839, por si llevan tiempo sin condición de precio activa sin que nadie lo notara.
3. Recomendación pendiente (sección 22): siguen existiendo ~1.594 materiales SAP más (además del 10102980, ya resuelto) sin cruce DALI en el LISTADO — el fallback a `Productos.xlsx` los cubre para la sincronización de UM, pero conviene revisar y completar el cruce DALI real cuando haya ocasión, ya que el fallback no puede aportar IGIC ni grupo de compras.

**URGENTE (sección 35):** revisar los RINFO ya generados con solapamiento parcial y sin filas nuevas en Hoja 3 (FRIT RAVICH SL 25-09, EMICELA 13-08; comprobar MILO, AHUMADOS y EMICELA 10-08): comparar precio del RINFO vs. tarifa y confirmar si se cargaron en SAP; regenerar y recargar los afectados.

**Pendiente (sección 36):** regenerar MAHOU con el código nuevo (140 filas nuevas en Hoja 3, no 130; el RINFO de la pasada anterior sigue incompleto en 10800192 y 10800193) y revisar los RINFO ya cargados con posibles huecos por centro (AHUMADOS TF-GC y de 27/28-07, EMICELA 13-08): hace falta la tarifa de cada uno para separar huecos reales de legítimos.

~~**Pendiente (sección 37):**~~ **Resuelto (sección 58):** con la etapa 6 la web guarda el precio y el código de proveedor (Acción 4) y una descarga ya no pierde los códigos SAP locales. Texto original: confirmar si la web Catálogo Asignaciones va a guardar también "Precio €" (y "Texto UM") antes de que una descarga sobrescriba precios que solo existan en local; decidir si aplicar formato de moneda a la columna "Precio €".

**Pendiente (sección 39):** ninguno de código — la solución es 100% manual en SAP (transacción "Marcar reg.info de compra para borrar"). Si vuelve a aparecer el aviso de `VentanaMaterialesParaReactivar`, seguir esos mismos pasos, centro por centro.

**Confirmado (sección 40):** la ventana ya se vio en real por primera vez el mismo día — funcionó correctamente y se mejoró tamaño y detalle de centros a partir de ese uso real.

**Pendiente (sección 41):** (1) decidir si se implementa la solución de fondo para filas con cambio de precio/fecha + cambio de UM (fila nueva aparte, hipótesis sin verificar en SAP); (2) valorar las dos observaciones sobre las bajas (productos de temporada marcados para borrado; decisión de vigencia por la primera fila de Hoja 3); (3) no volver a subir el mismo RINFO a SAP varias veces — si una carga se repite, regenerar desde un Purchasing recién descargado.

Sin bugs abiertos de código ni troceos pendientes a fecha de la sección 41 salvo lo indicado arriba; queda la revisión de impacto en SAP de las secciones 35/36 y la decisión de la sección 37.
