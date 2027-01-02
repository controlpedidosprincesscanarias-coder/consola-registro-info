// Manual de usuario de la Consola Registro Info SAP (TARIFA Finder).
// La idea y el desarrollo de la aplicación, incluidas sus pruebas, son de Víctor Alejandro Martín Andrade,
// para el Departamento de Central de Compras de Princess Hotels en Canarias.
const V = process.env.VERSION || "v 10.4.84";
const L = require("./lib.js");
const fs = require("fs"), path = require("path");
// (2 dic 2026) Las imágenes de la guía «Borrar registro info de compras» son las mismas que enseña la Consola
// (assets/, compilacion/generar_guia_sap.py): se copian junto a las capturas.
for (const n of ["guia_borrar_registro_app", "guia_borrar_registro_acceso", "guia_borrar_registro_peticiones"]) {
  fs.copyFileSync(path.join(__dirname, "..", "..", "assets", n + ".png"),
                  path.join(process.env.CAPTURAS || path.join(__dirname, "cap"), n + ".png"));
}
const { p, vineta, pasos, h1, h2, imagen, leyenda, recuadro, tabla, flujo, portada, indice, generar } = L;
const fecha = new Date().toLocaleDateString("es-ES", { day: "numeric", month: "long", year: "numeric" });
const s = [];

s.push(...portada({ rol: "Compradores", subtitulo: "Tarifas de proveedor, catálogo DALI / SAP y Registros Info", version: V, fecha,
  publico: "Para el personal de la Central de Compras que prepara las tarifas y los Registros Info de SAP" }));
s.push(...indice([
  ["1. Qué es la Consola Registro Info SAP", "Para qué sirve y cómo es el trabajo de principio a fin"],
  ["2. Ponerla en marcha", "Dónde se guarda, inicio de sesión y actualizaciones"],
  ["3. La ventana principal", "Panel de acciones, consola, consulta del manual y accesos rápidos"],
  ["4. Preparar el proyecto", "Carpetas TARIFAS y RECURSOS y qué archivos van en cada una"],
  ["5. El catálogo DALI / SAP (Acciones 1, 2 y 5)", "ARTICULOS_DALI, catálogo completo, códigos SAP pendientes y listados de SAP"],
  ["6. Generar la TARIFA (Acciones 3 y 4)", "De la tarifa del proveedor a la TARIFA final; códigos SAP faltantes y duplicados"],
  ["7. Crear el Registro Info (RINFO)", "Con un Purchasing Info Records existente o desde cero, y cargarlo en SAP; la plantilla de revisión de precios (Acción 6) y el RINFO exprés (Acción 7)"],
  ["8. Cambios en Catálogo Asignaciones", "Qué se envía a la web y cómo revisarlo antes"],
  ["9. Consultar el manual y actualizaciones", "La ayuda dentro de la app y las versiones nuevas"],
  ["10. Consulta rápida y problemas frecuentes", "Tablas de referencia"],
]));

// ── 1 ──────────────────────────────────────────────────────────────────────
s.push(h1("1. Qué es la Consola Registro Info SAP"));
s.push(p("La **Consola Registro Info SAP** (el programa **TARIFA_Finder.exe**) prepara las tarifas que envían los proveedores y genera con ellas los **Registros de Información de compras de SAP (RINFO)**, listos para importarlos en SAP. También mantiene al día el **catálogo de artículos**, que relaciona cada artículo de **DALI** con su material de **SAP**, y envía sus cambios a la web **Catálogo Asignaciones**."));
s.push(p("Todo se hace dentro de una **carpeta de proyecto** (en la unidad de red), con dos subcarpetas: **TARIFAS** (tarifas y Registros Info) y **RECURSOS** (el catálogo y los listados exportados de DALI y de SAP). La consola de la derecha va contando cada paso, con su hora y un color según el resultado."));
s.push(h2("El trabajo de principio a fin"));
s.push(...flujo([["Catálogo al día", "Acciones 1, 2 y 5"], ["Tarifa del proveedor (.xls)", "a TARIFAS/"],
  ["TARIFA final", "Acción 3"], ["Registro Info", "Crear / Actualizar"], ["Importar en SAP", "en SAP S/4HANA"]]));
s.push(...tabla(["Acción", "Para qué sirve", "Cuándo usarla"], [
  ["1. Organizar artículos DALI y actualizar Catálogo Asignaciones", "Junta lo exportado de DALI (ARTICULOS.htm, o ARTICULOS1.xls y ARTICULOS2.xls) en ARTICULOS_DALI.xlsx y, al final, lo pasa al catálogo completo y a la web", "Cuando hay artículos nuevos o cambios en DALI"],
  ["2. Actualizar listado materiales SAP", "Completa los datos SAP del catálogo con Productos.xlsx y Listas de productos.xlsx", "Cuando hay materiales nuevos en SAP (sombreada hasta que descargues los dos listados de nuevo)"],
  ["3. Generar TARIFA final", "Convierte la tarifa del proveedor en la TARIFA final con los códigos SAP", "Con cada tarifa nueva"],
  ["4. Archivos [INCOMPLETOS]", "Abre en Excel una tarifa incompleta para corregirla a mano", "Si una tarifa queda [INCOMPLETO] (sin ninguna, sale sombreada)"],
  ["5. Asignar SAP pendientes", "Lista todos los artículos DALI activos sin código SAP para escribir sus códigos", "Cuando haya artículos sin código SAP"],
  ["6. Generar plantilla Tarifa desde RINFO", "Del RINFO o Purchasing de SAP saca la tarifa que se envía al proveedor para que rellene los precios nuevos", "En cada revisión de precios con un proveedor"],
  ["7. RINFO exprés", "Un RINFO con solo uno o varios materiales: una oferta puntual o un precio mal cargado", "Para cambiar el precio de unos pocos materiales sin rehacer el RINFO entero"],
  ["Crear / Actualizar Registro Info", "Genera el RINFO de una TARIFA final (acceso rápido)", "Con la TARIFA ya completa"],
], [3000, 4300, 2338]));

// ── 2 ──────────────────────────────────────────────────────────────────────
s.push(h1("2. Ponerla en marcha"));
s.push(p("La consola **no se instala**: es un único archivo, **TARIFA_Finder.exe**, que funciona sin instalar Python ni nada más. Cada persona tiene su propia copia en su PC."));
s.push(...pasos(["Copia **TARIFA_Finder.exe** en una carpeta de tu PC (por ejemplo, el Escritorio o «Documentos\\Consola»). Mejor siempre la misma: ahí se guarda también tu configuración.",
  "Ábrelo con doble clic. La primera vez, Windows puede mostrar «Windows protegió su PC» porque el programa no está firmado: pulsa **Más información** → **Ejecutar de todas formas**.",
  "**Inicia sesión** con tu usuario de Catálogo Asignaciones (ver abajo).",
  "Elige la **carpeta del proyecto** (o créala, capítulo 4). La consola la recuerda para las próximas veces.",
  "Para tenerlo a mano, crea un acceso directo: clic derecho sobre el .exe → **Mostrar más opciones** → **Enviar a** → **Escritorio (crear acceso directo)**."]));
s.push(h2("Inicio de sesión"));
s.push(p("Al abrirse, la consola pide tu **usuario y contraseña de Catálogo Asignaciones** (los mismos de la web). Hasta que no entras, la ventana principal no aparece."));
s.push(...imagen("c_login", 8, "Inicio de sesión (datos de ejemplo)."));
s.push(...leyenda([[1, "Tu **email** de Catálogo Asignaciones."], [2, "Tu **contraseña**."], [3, "**Entrar**. Si todo está bien, se abre la ventana principal."], [4, "**Salir** cierra la consola."]]));
s.push(...recuadro("importante", "Quién puede entrar", ["Solo entra una cuenta de Catálogo Asignaciones **activa**, de **administrador** y con el permiso **«Escribir desde la Consola Registro Info»** (el administrador principal de la web también). Con cualquier otra cuenta sale **«Usuario no autorizado.»**: pide el permiso al administrador principal de Catálogo Asignaciones.",
  "Si el email o la contraseña no son correctos, sale «Email o contraseña incorrectos.». Si la web pide un código de verificación (pasa tras mucho tiempo sin entrar), inicia sesión una vez desde el navegador y vuelve a intentarlo."]));
s.push(p("La contraseña se guarda **cifrada** en tu PC y **vale solo ese día**: si abres la consola otra vez el mismo día, entra sola; al día siguiente te pide la contraseña (el email ya va puesto). Si la dejas abierta y cambia el día, te la pide antes de la siguiente acción (con «Cancelar», la acción no se hace). Si deja de valer (o tu cuenta pierde el permiso), se borra y te la vuelve a pedir. Una vez dentro, la descarga del catálogo y el envío de cambios a la web usan esta misma sesión."));
s.push(...recuadro("importante", "Varias personas a la vez", ["Todos los compañeros trabajan con la **misma carpeta del proyecto** (la de la unidad de red), aunque cada uno tenga su propia Consola en su PC: así RECURSOS (listados de SAP, Proveedores, catálogo) y TARIFAS son los mismos para todos.",
  "Mientras una Consola escribe el catálogo (catalogo-dali-completo.xlsx), deja una marca en RECURSOS. Si a la vez otra lo necesita, espera y lo dice en su consola: «Esperando: Ana (PC-COMPRAS2) desde las 10:42 está actualizando el catálogo…», y sigue sola en cuanto termina. Si una Consola se cierra de golpe, su marca caduca a los 15 minutos.",
  "No dejes catalogo-dali-completo.xlsx abierto en Excel: las Consolas no pueden escribir en él mientras tanto."]));
s.push(...recuadro("nota", "Qué se guarda junto al programa", ["Junto a TARIFA_Finder.exe se crea **tarifa_config.json** con la carpeta del proyecto y tu contraseña de Catálogo Asignaciones **cifrada** (solo tu usuario de Windows, en ese PC, puede leerla). No lo borres ni lo compartas: si lo borras, la consola vuelve a preguntar la carpeta y la contraseña.",
  "Si mueves el .exe a otra carpeta, mueve también tarifa_config.json."]));
s.push(...recuadro("consejo", "Accesos directos que no hay que cambiar", ["Deja el .exe **siempre en la misma carpeta y con su nombre, TARIFA_Finder.exe**. Las actualizaciones ponen la versión nueva en ese mismo sitio y con ese mismo nombre, así que el acceso directo del Escritorio, el de la barra de tareas o el del **Organizador Princess** siguen valiendo sin tocarlos.",
  "Solo habría que cambiarlos si descargas una copia nueva a mano en otra carpeta o le cambias el nombre."]));
s.push(h2("Actualizaciones"));
s.push(p("Al abrirse, la consola comprueba si hay una **versión nueva** publicada. Si la hay, te enseña las novedades y te ofrece **Actualizar ahora**: descarga la versión nueva, comprueba que es la oficial, la pone en el sitio de la actual y se vuelve a abrir sola. El aviso sale aunque todavía no hayas iniciado sesión. Lo verás en el capítulo 9."));

// ── 3 ──────────────────────────────────────────────────────────────────────
s.push(h1("3. La ventana principal"));
s.push(...imagen("c_principal", 17, "Ventana principal de la consola (datos de ejemplo)."));
s.push(...leyenda([[1, "**Carpeta del proyecto**: la ruta y el botón 📁 para elegirla."],
  [2, "**TARIFAS ✓ / RECURSOS ✓**: indican si existen las dos subcarpetas. **RAÍZ** abre la carpeta del proyecto en el Explorador."],
  [3, "**Crear estructura PROYECTO**: crea las carpetas si empiezas de cero (capítulo 4)."],
  [4, "**Estado de TARIFA.xls**: si hay una tarifa de proveedor esperando en TARIFAS. **Buscar** la localiza. En **azul**, cuántos .xls del proveedor faltan **por renombrar** a TARIFA.xls (pulsarlo es como Buscar)."],
  [5, "**Progreso** de la acción en curso."],
  [6, "**Acciones 1 a 7** (capítulos 5, 6 y 7). La **2** sale sombreada hasta que los dos listados de SAP de RECURSOS sean más recientes que los cargados la última vez; la **3**, mientras no estén ni TARIFA.xls ni tarifas [INCOMPLETO], y la **4**, mientras no haya tarifas [INCOMPLETO] en TARIFAS. A la derecha de la **3**, en **verde**, un **1** cuando está **TARIFA.xls** lista para generar; a la derecha de la **4**, en **rojo**, las tarifas **[INCOMPLETO]**."],
  [7, "**Consultar el manual**: escribe tu duda y pulsa Intro (capítulo 9)."],
  [8, "**Consola**: cada paso con su hora. Colores: SISTEMA (dorado), INFO (azul), OK (verde), WARN (amarillo, revisar) y ERROR (rojo). Con el **clic derecho** sobre un código se copia ese código; sobre el texto, la línea."],
  [9, "**guardar log** guarda la consola en un .txt; **limpiar** la vacía."],
  [10, "**Accesos rápidos**: portal de **SAP S/4HANA**, **Crear / Actualizar Registro Info SAP** (capítulo 7) y **Manual de usuario** (abre este PDF)."],
  [11, "**Versión** instalada. Púlsala para ver las **novedades** de esa versión."],
  [12, "**Catálogo Asignaciones**: ● en verde, conectado; en rojo, «sin conexión desde las HH:MM» (capítulo 8, «Si no se puede acceder a Catálogo Asignaciones»)."],
  [13, "**SAP en producción**: desde el **1 de enero de 2027** el almacén trabaja con **SAP** (S/4HANA Cloud), el nuevo sistema de almacén. Los Registros Info que prepara la consola se cargan en él."]]));
s.push(...recuadro("consejo", "Copiar y pegar con el botón derecho", ["En toda la consola, como en Catálogo Asignaciones: con el **clic derecho** sobre un código, una descripción o cualquier celda con contenido, se **copia**; sobre un campo **vacío** donde se puede escribir (por ejemplo, el código SAP de la Acción 5 o los códigos del RINFO exprés), se **pega** lo copiado. Junto al ratón sale «✔ Copiado» o «✔ Pegado». Las contraseñas nunca se copian."]));
s.push(...recuadro("consejo", "Lee la consola", ["Las líneas **WARN** (amarillas) no son errores, pero piden que revises algo: códigos SAP que faltan, duplicados, proveedores distintos… Si algo «se queda parado», mira la última línea de la consola antes de volver a pulsar."]));

// ── 4 ──────────────────────────────────────────────────────────────────────
s.push(h1("4. Preparar el proyecto"));
s.push(p("Si es la primera vez, pulsa **Crear estructura PROYECTO**: crea la carpeta PROYECTO con TARIFAS y RECURSOS. Si ya existe, no se toca nada de lo que haya dentro."));
s.push(...imagen("c_crear_proyecto", 10, "Crear la estructura de carpetas."));
s.push(...leyenda([[1, "**Crear carpetas**. Después, la consola la deja elegida como carpeta del proyecto."]]));
s.push(h2("Qué archivos van en cada carpeta"));
s.push(...tabla(["Archivo", "Carpeta", "De dónde sale"], [
  ["ARTICULOS.htm, o ARTICULOS1.xls y ARTICULOS2.xls", "RECURSOS", "Exportados de DALI (los usa la Acción 1 y luego se borran)"],
  ["ARTICULOS_DALI.xlsx", "RECURSOS", "Lo genera la Acción 1"],
  ["Productos.xlsx", "RECURSOS", "Exportado de SAP, aplicación «Gestionar datos maestros de producto» (capítulo 5, «Descargar los listados de SAP»)"],
  ["Listas de productos.xlsx", "RECURSOS", "Exportado de SAP, aplicación «Lista de productos» (categoría de valoración por centro)"],
  ["Proveedores.xlsx", "RECURSOS", "Proveedores de SAP con su código (para el Registro Info)"],
  ["catalogo-dali-completo.xlsx", "RECURSOS", "El catálogo de artículos DALI / SAP. Lo mantienen las Acciones 1, 2 y 5 y la ventana de códigos SAP faltantes (se puede descargar de Catálogo Asignaciones)"],
  ["Tarifa del proveedor (.xls)", "TARIFAS", "La que envía el proveedor"],
  ["TARIFA final «PROVEEDOR [dd-mm-aaaa].xlsx»", "TARIFAS", "La genera la Acción 3"],
  ["Purchasing Info Records.xlsx", "TARIFAS", "Descargado de SAP, si el proveedor ya tiene Registros Info"],
  ["RINFO «PROVEEDOR [dd-mm-aaaa].xlsx»", "TARIFAS", "El Registro Info que genera la consola"],
], [3600, 1700, 4338]));
s.push(...recuadro("importante", "Archivos abiertos en Excel", ["Cierra en Excel los archivos que vaya a escribir la consola (el catálogo, la tarifa…) antes de lanzar una acción. Si un archivo está abierto, Windows no deja guardarlo y la consola lo indicará en rojo."]));

// ── 5 ──────────────────────────────────────────────────────────────────────
s.push(h1("5. El catálogo DALI / SAP (Acciones 1, 2 y 5)"));
s.push(p("El **catálogo completo** (**RECURSOS/catalogo-dali-completo.xlsx**) relaciona cada código DALI con su material SAP (descripción, unidad, IGIC, grupo de compras…), su proveedor, su código de proveedor y su precio. Es la base de la TARIFA y del Registro Info, así que conviene tenerlo al día. Todo se empareja siempre **por código DALI**."));
s.push(...recuadro("nota", "Columna «Conversión DALI - SAP» (equivalencias)", ["La última columna del catálogo es la **equivalencia** entre la unidad de DALI y la de SAP (por ejemplo 1, 1000 o 0,7; algunos artículos llevan «NO»). Se revisa y se cambia en la ventana **Equivalencias DALI → SAP** que sale al terminar cada TARIFA (capítulo 6); también se puede cargar en **Catálogo Asignaciones** con «Importar Excel» → «Solo EQUIVALENCIAS».",
  "Cuando regenera el catálogo (final de la Acción 1 y Acción 2) la **conserva** de cada artículo, aunque cambie su proveedor.",
  "Desde la v10.4.32, al enviar los cambios a la web, la consola **junta la columna con la de Catálogo Asignaciones**: lo que tiene la web baja al Excel y lo que solo tiene el Excel sube a la web. Si un artículo tiene un valor distinto en cada lado, **manda la web** (decisión de la Central). Un vacío no borra nada en ningún lado. Lo que guardas en la ventana de equivalencias, en cambio, **sustituye** al de la web (v10.4.56).",
  "Si tu catálogo de RECURSOS no tiene la columna, pégala una vez al final (desde el catálogo exportado de la web); después se mantiene sola."]));
s.push(...recuadro("nota", "Adiós al LISTADO CODIGOS DALI - SAP", ["Hasta noviembre de 2026 había además un **LISTADO CODIGOS DALI - SAP.xlsx** con casi los mismos datos. Ya no se usa: todo está en el catálogo.",
  "La primera vez que se abre la versión nueva, la consola pasa al catálogo los datos SAP del LISTADO, deja un informe con las diferencias que hubiera (**RECURSOS/paso_listado_a_catalogo_….txt**) y le cambia el nombre a «LISTADO CODIGOS DALI - SAP (antiguo, ya no se usa).xlsx». No se borra: puedes guardarlo como copia."]));
s.push(h2("Acción 1 — Organizar artículos DALI"));
s.push(...pasos(["Exporta de DALI (opción 131) el listado de artículos como **ARTICULOS.htm**, un solo informe con **9 columnas en este orden**: Código, Descripción, Unidad, Familia, Subfamilia, Naturaleza, Impuesto Compra, Proveedor por Defecto y No permitir compra (o, como antes, en **ARTICULOS1.xls** y **ARTICULOS2.xls**), y déjalo en **RECURSOS**.",
  "Pulsa **1 · Organizar artículos DALI**. La consola lee los artículos, quita duplicados y genera **ARTICULOS_DALI.xlsx**.",
  "Si un código aparece repetido con datos distintos, te avisa y guarda el detalle en RECURSOS (INCIDENCIAS_DUPLICADOS_DALI…). Los archivos exportados de DALI se borran al terminar.",
  "Al terminar sale el resumen con la pregunta **¿Desea revisar ARTICULOS_DALI.xlsx en Excel antes de actualizar Catálogo Asignaciones?** (ver la imagen)."]));
s.push(...imagen("c_volcado_dali", 15, "Final de la Acción 1, después de contestar «Sí» (datos de ejemplo)."));
s.push(...leyenda([[1, "Resumen de la Acción 1: artículos transferidos, códigos que faltan (en rojo) y archivos borrados."],
  [2, "**Sí, abrir el Excel**: abre ARTICULOS_DALI.xlsx para revisarlo y corregir lo que haga falta. **No**: sigue sin abrirlo."],
  [3, "El botón **Actualizar Catálogo Asignaciones** no aparece hasta que contestas. Si has abierto el Excel, **guarda y ciérralo** antes de pulsarlo: si sigue abierto, la consola te lo recuerda y espera. Al pulsarlo, pasa al catálogo los datos de DALI (descripción, unidad, familia, proveedor asignado, activo…), código a código, y envía a la web lo que haya cambiado (capítulo 8)."],
  [4, "**Cerrar sin actualizar**: no cambia ni el catálogo ni la web. ARTICULOS_DALI.xlsx se queda en RECURSOS y, la próxima vez que pulses la Acción 1 sin una descarga nueva de DALI, te ofrecerá usarlo."]]));
s.push(p("Si pulsas la Acción 1 y en RECURSOS **no hay una descarga nueva** de DALI, sale esta ventana:"));
s.push(...imagen("c_articulos_faltan", 14, "Acción 1 sin listado nuevo, con un ARTICULOS_DALI.xlsx anterior (datos de ejemplo)."));
s.push(...leyenda([[1, "**Lo que falta** en RECURSOS: el informe **ARTICULOS.htm** o, como antes, ARTICULOS1.xls y ARTICULOS2.xls."],
  [2, "**Cómo descargarlo de DALI** (opción 131): un solo informe **ARTICULOS.htm** con **9 columnas en este orden**: Código, Descripción, Unidad, Familia, Subfamilia, Naturaleza, Impuesto Compra, Proveedor por Defecto y No permitir compra."],
  [3, "**El listado anterior**: el ARTICULOS_DALI.xlsx que ya está en RECURSOS, con la fecha en que se generó."],
  [4, "**Usar el existente y actualizar**: sigue con ese archivo (sale el resumen de siempre, para revisarlo y actualizar Catálogo Asignaciones)."],
  [5, "**Abrir RECURSOS** abre la carpeta para guardar ahí lo que descargues. **Cancelar** no hace nada."]]));
s.push(p("Si tampoco hay un ARTICULOS_DALI.xlsx anterior, la misma ventana solo explica cómo descargarlo, con **Abrir RECURSOS** y **Cerrar**."));
s.push(...recuadro("nota", "ARTICULOS.htm o ARTICULOS1/2.xls", ["Con **ARTICULOS.htm** basta un archivo: trae los mismos datos que los dos .xls. La consola comprueba que ha leído tantos artículos como dice el «Total Líneas» del informe y, si no cuadra, lo avisa en la consola.",
  "Si en RECURSOS están las dos descargas, usa **la más reciente** (y la consola dice cuál). Al terminar se borran las tres."]));
s.push(p("Los artículos nuevos de DALI se añaden. El **código SAP**, el **código de proveedor** y el **precio** de cada artículo se conservan; si un artículo cambia de proveedor asignado, su código de proveedor y su precio se vacían y la consola lo avisa como «CASO IRREGULAR»."));
s.push(...recuadro("nota", "Acciones con números nuevos (versión 10.2.86)", ["Hasta la versión 10.2.62, pasar ARTICULOS_DALI.xlsx al catálogo era un botón aparte (2 · Actualizar listado artículos DALI). Ahora lo hace el final de la Acción 1, para que la web quede al día en un solo paso.",
  "Desde la versión 10.2.86 los botones van del 1 al 6 sin huecos: la antigua 3 es la **2**, la 4 es la **3**, la 6 es la **4**, la 8 es la **5** y la 7 es la **6**. El antiguo botón 5 («Abrir archivo última TARIFA procesada») ya no está."]));
s.push(h2("Acción 2 — Actualizar listado materiales SAP"));
s.push(p("El botón **2** sale **sombreado** hasta que en RECURSOS hay un **Productos.xlsx** y un **Listas de productos.xlsx** más recientes que los que se cargaron la última vez (hacen falta **los dos**). Al terminar la acción vuelve a sombrearse hasta la próxima descarga. Si guardas códigos SAP nuevos en la Acción 5 o en «Códigos SAP faltantes», el aviso de los listados te guía para descargarlos y lanzar la acción desde allí."));
s.push(p("Al pulsar **2 · Actualizar listado materiales SAP**, la consola trae primero lo cambiado en la web y comprueba si los listados de SAP de RECURSOS sirven: si hay artículos con código SAP que esos listados no tienen, o si alguno falta o tiene **más de 7 días**, te lo enseña en esta ventana antes de seguir:"));
s.push(...imagen("c_antes_accion3", 15, "Antes de la Acción 2: comprobación de los listados de SAP (datos de ejemplo)."));
s.push(...leyenda([[1, "Cuándo se descargó cada listado. En **naranja**, el que tiene más de 7 días; en **rojo**, el que no está en RECURSOS."],
  [2, "Los **códigos SAP que los listados no tienen**: sin descargarlos de nuevo, esos artículos se quedarían sin descripción, unidad, grupos o categoría de valoración."],
  [3, "**Sí, abrir RECURSOS**: abre la carpeta para que guardes allí los listados nuevos. Debajo, la consola va diciendo si cada listado **se ha descargado de nuevo** y si ya trae los códigos que le faltaban (✔)."],
  [4, "**No**: sigue con los listados que hay."],
  [5, "La **guía para descargar** los dos listados en SAP (la misma del apartado «Descargar los listados de SAP»)."],
  [6, "**Cancelar**: no hace la Acción 2. Al contestar Sí o No aparece el botón **Actualizar Catálogo Asignaciones**, que lanza la Acción 2."]]));
s.push(p("Si todo está bien (los listados son recientes y tienen los datos de todos los artículos), la ventana solo dice que no falta nada y enseña directamente **Actualizar Catálogo Asignaciones**."));
s.push(p("Lee **Productos.xlsx** y **Listas de productos.xlsx** de RECURSOS y vuelve a rellenar los datos SAP del catálogo (descripción, unidad, grupo de productos, categoría de valoración, IGIC, grupo de compras…) de cada artículo que tenga código SAP. Si un material tiene categorías distintas según el centro, toma la más frecuente y lo dice en la consola, solo si ese material está en uso en el catálogo (los que no tiene ningún artículo no se tienen en cuenta). Si un mismo código SAP está en dos artículos, te pregunta cuál es el correcto."));
s.push(...recuadro("nota", "Ya no pregunta si descargar el catálogo", ["Hasta la versión 10.2.54, antes de las antiguas Acciones 2 y 3 y al cerrar una TARIFA la consola preguntaba si el catálogo «puede estar desactualizado» y ofrecía descargarlo de la web. Ya no hace falta: la consola trabaja directamente con Catálogo Asignaciones, envía solo lo cambiado y no pisa lo que otros compañeros hayan editado en la web (capítulo 8)."]));
s.push(h2("Acción 5 — Asignar SAP pendientes"));
s.push(p("Abre la tabla de **todos los artículos DALI activos que no tienen código SAP**, igual que la de «Códigos SAP faltantes» de la Acción 3: escribes el código SAP de cada uno en su fila, en el orden que quieras."));
s.push(...imagen("c_asignar_sap", 17, "Asignar SAP pendientes (datos de ejemplo)."));
s.push(...leyenda([[1, "**Buscar** (código, descripción, proveedor o familia, sin importar mayúsculas ni acentos) y filtros por **Proveedor** y **Familia**. **Quitar filtros** vuelve a la lista completa. Lo que hayas escrito no se pierde al filtrar."],
  [2, "**Código DALI**, **descripción**, **formato**, proveedor y familia de cada artículo. Se pueden **seleccionar y copiar** para pegarlos en SAP al crear el material: con el **clic derecho** (o Ctrl+C) copias la celda pulsada; con **Mayús + clic derecho**, el menú para copiar la fila entera."],
  [3, "**CÓDIGO SAP (introducir)**: escribe el código y pulsa **Intro** (o la flecha abajo) para pasar a la fila siguiente. Deja en blanco los que no quieras asignar ahora."],
  [4, "Lo que dice **Productos.xlsx** del código: en **verde** si está (con su descripción y unidad), en **naranja** si no está o si lo has escrito en dos artículos, y en **rojo** si no es un código válido."],
  [5, "**Guardar en el catálogo** lo escrito. Las filas guardadas desaparecen y puedes seguir con las demás."]]));
s.push(...pasos(["Pulsa **5 · Asignar SAP pendientes**.",
  "Si el material aún no existe en SAP, copia su descripción y su formato (clic derecho sobre la celda) para pegarlos en SAP al crearlo.",
  "Busca o filtra los artículos y escribe sus códigos SAP en la columna **CÓDIGO SAP (introducir)**.",
  "Pulsa **Guardar en el catálogo**. Si un código ya lo tiene otro artículo, te pregunta cuál es el correcto (la misma ventana que en el capítulo 6).",
  "La consola completa sola los datos SAP de los que están en Productos.xlsx (como la Acción 2) y envía los cambios a Catálogo Asignaciones (capítulo 8). Si alguno **no está en Productos.xlsx**, te guía para descargar los listados de SAP (apartado siguiente)."]));
s.push(...recuadro("consejo", "Sin prisa", ["No hace falta completarlos todos de una vez: guarda cuando quieras y cierra. La próxima vez solo saldrán los que sigan sin código. Si cierras con códigos sin guardar, la consola te pregunta."]));

s.push(h2("Descargar los listados de SAP (Productos y Listas de productos)"));
s.push(p("Cuando guardas códigos SAP (Acción 5 o «Códigos SAP faltantes» de la Acción 3) de materiales que **todavía no están en Productos.xlsx** —normalmente, materiales recién creados en SAP—, sus **datos SAP** (descripción, unidad, grupos y categoría de valoración) solo llegan con los listados descargados de SAP **después** de crearlos. Por eso la consola abre esta ventana y, mientras tanto, **no envía nada a Catálogo Asignaciones**: espera a tu respuesta para mandarlo todo completo de una vez:"));
s.push(...imagen("c_listados_sap", 16, "Faltan los listados de SAP actualizados (datos de ejemplo)."));
s.push(...leyenda([[1, "Los códigos que no están en Productos.xlsx."],
  [2, "La aplicación de SAP de cada listado: **Productos.xlsx** se descarga en **«Gestionar datos maestros de producto»** y **Listas de productos.xlsx** en **«Lista de productos»**."],
  [3, "Pulsa **Ir** para cargar la tabla y, a la derecha de su barra, el botón **⌄** de exportar (el último, «Abrir menú») → **Exportar como…**."],
  [4, "Deja el **nombre de fichero** que se indica («Productos» o «Listas de productos») y el formato **Microsoft Excel** (*.xlsx), y pulsa **Exportar**. Guarda los dos archivos en **RECURSOS**, sustituyendo a los anteriores (con **📂 Abrir RECURSOS** se abre la carpeta). Debajo se ve si cada archivo ya se ha descargado de nuevo."],
  [5, "**Ya están en RECURSOS: actualizar ahora**: la consola lanza sola la **Acción 2**, sin volver a preguntar, que completa los datos SAP en el catálogo y lo envía todo a la web de una vez."],
  [6, "**Más tarde** (o cerrar la ventana): la consola envía ya los códigos SAP y avisa de que la web queda **parcialmente actualizada** (sin sus datos SAP) hasta que descargues los listados y pulses la Acción 2."]]));
s.push(...recuadro("importante", "Exportar como Excel", ["Exporta siempre con «Exportar como…» y el formato **Microsoft Excel** (*.xlsx), y con el nombre exacto: **Productos** y **Listas de productos**. Con otro nombre o formato, la consola no los encuentra."]));

// ── 6 ──────────────────────────────────────────────────────────────────────
s.push(h1("6. Generar la TARIFA (Acciones 3 y 4)"));
s.push(h2("Acción 3 — Generar TARIFA final"));
s.push(p("El botón **3** solo se puede pulsar si está **TARIFA.xls** o hay tarifas **[INCOMPLETO]**; si no, sale sombreado. A su derecha sale un **1** en **verde** cuando **TARIFA.xls** está en TARIFAS, lista para generar. Las tarifas [INCOMPLETO] salen en **rojo** junto al botón 4, y las del proveedor que faltan **por renombrar** a TARIFA.xls, en **azul** en el recuadro «Estado de TARIFA.xls». Los .xls que aún no se llaman TARIFA.xls se renombran desde el recuadro «Estado de TARIFA.xls» (Buscar o «N por renombrar»), no con la 3."));
s.push(...pasos(["Deja la tarifa del proveedor (el **.xls** que envía) en **TARIFAS** y pulsa **Buscar** (o la Acción 3).",
  "Si no se llama TARIFA.xls, la consola te deja elegirla de la lista y la renombra.",
  "Pulsa **3 · Generar TARIFA final**. La consola copia los artículos, cruza cada código DALI con el catálogo para poner su código SAP, calcula los precios con los descuentos y marca duplicados. Las líneas que el proveedor trae con **precio 0** no pasan a la TARIFA final (la consola las lista en naranja); las que quedan a 0 por un descuento sí, con el precio en rojo.",
  "Resultado en TARIFAS: «**PROVEEDOR [dd-mm-aaaa].xlsx**» si está completa, o «**PROVEEDOR [INCOMPLETO] [dd-mm-aaaa].xlsx**» si faltan códigos SAP o hay duplicados. El .xls de origen se borra."]));
s.push(...imagen("c_seleccion_xls", 11, "Elegir la tarifa del proveedor."));
s.push(...leyenda([[1, "Los **.xls** que hay en TARIFAS."], [2, "**Usar este archivo**: lo renombra a TARIFA.xls y sigue."]]));
s.push(h2("Teléfono del proveedor y hoteles de la TARIFA"));
s.push(p("La TARIFA final lleva en la cabecera dos huecos para que, al crear el Registro Info, la consola **no tenga que preguntarte** el teléfono del proveedor ni los hoteles. Salen **en blanco**: rellénalos en Excel antes de crear el RINFO (capítulo 7)."));
s.push(...imagen("c_tarifa_cabecera", 17, "Cabecera de la TARIFA final con el teléfono y los hoteles (datos de ejemplo)."));
s.push(...leyenda([[1, "**Teléfono:** del proveedor, de 8 a 10 cifras (los espacios no importan)."],
  [2, "**HOTELES**, encima de la tabla: marca con **✔** (lista desplegable de cada casilla) o con una **X** los hoteles a los que se aplica la tarifa: GY Guayarmina, IT Inspire Tenerife, LP La Palma & Teneguía, TA Taurito, SU Suite, MG Mogán, GC Gran Canaria, MT Maspalomas & Tabaiba, JN Club Jandía y FV Fuerteventura."]]));
s.push(p("Si en TARIFAS hay un **Purchasing Info Records** de ese proveedor, la consola pone ya en **Teléfono:** el que tiene SAP y te avisa en la consola (en amarillo) para que lo **revises** y lo cambies si no es el bueno. Los hoteles siempre los marcas tú, porque una tarifa puede ser de solo algunos."));
s.push(p("La última columna de la tabla, **REGISTRO INFO**, lleva el número del Registro Info de SAP de cada material. La consola lo copia del **Purchasing Info Records** de ese proveedor que haya en TARIFAS (el mismo que usará al crear el RINFO; vale aunque sea antiguo, porque esos números no cambian). Si no hay ninguno, la columna queda vacía, y los materiales que aún no tienen Registro Info en SAP también quedan en blanco."));
s.push(...recuadro("nota", "Si los dejas en blanco", ["No pasa nada: al crear el RINFO la consola te pregunta el teléfono y los centros como siempre. Lo mismo con las tarifas generadas antes de esta versión, que no tienen estos huecos."]));
s.push(h2("Códigos SAP faltantes"));
s.push(p("Si algún código DALI de la tarifa no tiene SAP en el catálogo, se abre esta ventana para escribirlo. Lo que guardes se escribe a la vez en el catálogo y en la tarifa, se **completan sus datos SAP** (descripción, unidad de medida, grupos y categoría de valoración, con Productos.xlsx y Listas de productos.xlsx, igual que en la Acción 5) y se envía a Catálogo Asignaciones. Si algún código no está todavía en Productos.xlsx, después te guía para descargar los listados de SAP (capítulo 5). Para los artículos sin SAP que no son de esta tarifa, usa la **Acción 5** (capítulo 5)."));
s.push(...imagen("c_sap_faltantes", 16, "Códigos DALI sin SAP asignado (datos de ejemplo)."));
s.push(...leyenda([[1, "Código DALI, descripción y formato de cada artículo sin SAP."], [2, "Escribe aquí su **código SAP**. Deja en blanco los que no quieras completar ahora. Si un DALI sale **repetido** (la tarifa del proveedor lo trae dos veces, cada una con su formato), pon el código en la fila que quieras conservar: las filas de ese DALI que queden sin código **se quitan de la tarifa**; si no lo pones en ninguna, no se quita ninguna."], [3, "**Guardar en el catálogo**."]]));
s.push(h2("Equivalencias DALI → SAP"));
s.push(p("Cuando la TARIFA queda **lista** (sin [INCOMPLETO]: a la primera, tras «Códigos SAP faltantes» o al terminar una [INCOMPLETO]), y antes de crear el Registro Info, se abre **siempre** esta ventana con cada artículo de la tarifa: su código, nombre y unidad en DALI y en SAP y la **equivalencia** («Conversión DALI - SAP»), para comprobar que es la correcta comparando las dos unidades. Si en ese momento la consola está **completando los datos SAP** (por ejemplo, la Acción 2 que se lanza después de descargar los listados de SAP), la ventana **espera** a que termine para salir con el nombre y la unidad SAP ya rellenos; la ventana sale enseguida con los artículos de la tarifa y, en uno o dos segundos, rellena el nombre y la unidad SAP y la equivalencia (mientras, las casillas dicen «cargando…»); mientras tanto, la barra de progreso sigue en marcha y no se pone en verde («TARIFA preparada para crear el Registro Info») hasta que cierras la ventana y se guardan las equivalencias."));
s.push(...imagen("c_equivalencias", 17, "Equivalencias DALI → SAP de una tarifa (datos de ejemplo)."));
s.push(...leyenda([[1, "Cuántos artículos tiene la tarifa, cuántos tienen equivalencia, cuántos no y cuántas has cambiado."],
  [2, "**Buscar** por código o nombre, o ver **solo las que no tienen equivalencia**."],
  [3, "**Poner 1 donde la unidad es la misma**: rellena con 1 las vacías en las que DALI y SAP usan la misma unidad (KG y KG, UN y UN…). Revísalas antes de guardar."],
  [4, "La **unidad DALI** y, más a la derecha, la **unidad SAP** de cada artículo, para saber qué equivalencia le corresponde."],
  [5, "La **equivalencia**: un número (1, 1000, 0,7…), **NO** o una **fórmula como en Excel** (por ejemplo **=1000/12**: al pulsar Intro o salir de la casilla queda su resultado, 83,333333); vacía = sin equivalencia. En amarillo las vacías, en azul las que has cambiado y en rojo lo que no vale. Intro pasa a la siguiente. Los artículos que no están en el catálogo salen en gris y no se pueden cambiar. Si un código SAP sale «sin datos SAP», descarga los listados de SAP y pulsa la Acción 2."],
  [6, "**Guardar y continuar**: se guardan en el catálogo (RECURSOS/catalogo-dali-completo.xlsx) y en **Catálogo Asignaciones**, sustituyendo lo que hubiera. **Continuar sin cambios** si todas son correctas."]]));
s.push(...recuadro("nota", "Si no hay conexión con la web", ["Lo guardado queda en el catálogo y apuntado como pendiente: la consola lo envía a Catálogo Asignaciones en el próximo envío, antes de juntar las equivalencias (así la web no lo devuelve al valor antiguo). Si el catálogo está abierto en Excel, la consola te pide que lo cierres y reintentes."]));
s.push(h2("Códigos SAP duplicados"));
s.push(p("Si el código SAP que escribes ya está asignado a otro DALI (o lo has escrito dos veces), la consola te pide cuál es el correcto."));
s.push(...imagen("c_sap_duplicados", 15, "Resolver un código SAP duplicado."));
s.push(...leyenda([[1, "Marca el **DALI incorrecto**: se le borrará ese SAP. El que quede sin marcar lo conserva. En cada grupo debe quedar al menos uno sin marcar."], [2, "**Confirmar y continuar guardado**."], [3, "**Cancelar todo el guardado** si prefieres revisarlo antes."]]));
s.push(h2("Terminar una tarifa [INCOMPLETO]"));
s.push(p("Cuando ya estén los códigos (por ejemplo, después de dar de alta los materiales en SAP y repetir la **Acción 2**), pulsa otra vez la **Acción 3**: si no hay TARIFA.xls, te ofrece las tarifas [INCOMPLETO] para volver a cruzarlas con el catálogo."));
s.push(...imagen("c_incompletos_a4", 12, "Acción 3 con tarifas [INCOMPLETO]."));
s.push(...leyenda([[1, "Tarifas [INCOMPLETO] de TARIFAS."], [2, "**Seleccionar**: aplica los SAP y las descripciones del catálogo. Si queda completa, se quita [INCOMPLETO] del nombre."]]));
s.push(h2("Acción 4 — Corregir a mano un archivo [INCOMPLETO]"));
s.push(...imagen("c_incompletos_a6", 12, "Acción 4: tarifas incompletas para edición manual."));
s.push(...leyenda([[1, "Los pasos a seguir."], [2, "Tarifas [INCOMPLETO]."], [3, "**Abrir en Excel**: corrige (líneas duplicadas, códigos pendientes), guarda, cierra Excel y vuelve a pasar la **Acción 3**."]]));
s.push(p("El botón **4** sale **sombreado** mientras no haya ninguna tarifa [INCOMPLETO] en TARIFAS, y se activa solo en cuanto aparece una (la consola lo comprueba cada pocos segundos). A su derecha, un **número en rojo** dice cuántas tarifas quedan por revisar."));
s.push(...recuadro("nota", "Catálogo DALI completo", ["Al completar una TARIFA, la consola pasa al catálogo DALI completo los códigos y precios del proveedor. Si un código DALI de la tarifa tiene asignado **otro proveedor** en DALI, no lo toca y lo avisa como «CASO IRREGULAR»: revísalo en DALI. Si la tarifa es solo para **algunos hoteles** (marcados en la cabecera), no es un caso irregular: la consola dice que esos artículos irán como **asignación local** de esos hoteles al crear el Registro Info. Después, los precios y códigos de proveedor cambiados se envían a Catálogo Asignaciones (capítulo 8)."]));

// ── 7 ──────────────────────────────────────────────────────────────────────
s.push(h1("7. Crear el Registro Info (RINFO)"));
s.push(p("Con la TARIFA ya completa (sin [INCOMPLETO]), pulsa el acceso rápido **Crear / Actualizar Registro Info SAP**."));
s.push(...imagen("c_rinfo_tarifa", 12, "Elegir la TARIFA."));
s.push(...leyenda([[1, "TARIFAS finales disponibles (no salen las [INCOMPLETO] ni los RINFO)."], [2, "**Continuar**: la consola busca el proveedor en Proveedores.xlsx y un Purchasing compatible en TARIFAS. Si hay varios proveedores parecidos y **solo uno coincide al 100 %**, lo elige sin preguntar; si no, te deja elegir el bueno. Si ya tienes abierta esta ventana y vuelves a pulsar el acceso rápido, la consola te trae delante la que está abierta en vez de abrir otra."]]));
s.push(h2("Si el proveedor ya tiene Registros Info en SAP (Purchasing encontrado)"));
s.push(p("Si en TARIFAS hay un **Purchasing Info Records.xlsx** de ese proveedor (descargado de SAP), la consola lo usa como base: conserva los registros que ya existen, actualiza precios y fechas y añade los materiales nuevos de la tarifa."));
s.push(...recuadro("importante", "Descarga el Purchasing después de cada importación", ["El Purchasing tiene que estar **descargado después de importar en SAP el RINFO anterior** de ese proveedor. Con uno de antes, los materiales que ese RINFO ya creó salen otra vez como nuevos y SAP contesta **«Ya existe el registro Info de compras…»**.",
  "Si en TARIFAS hay varios Purchasing del mismo proveedor (por ejemplo, «Purchasing Info Records (2).xlsx»), la consola usa **el más reciente** y dice en la consola cuándo se descargó. Puedes borrar los antiguos."]));
s.push(...imagen("c_rinfo_purchasing", 12, "Purchasing Info Records encontrado."));
s.push(...leyenda([[1, "**Proveedor SAP** (nombre y código) encontrado en Proveedores.xlsx."], [2, "El **Purchasing** encontrado y su parecido con el proveedor."],
  [3, "**Continuar usando este Purchasing** (lo normal)."], [4, "**Comenzar desde cero**: un Registro Info nuevo sin tener en cuenta el Purchasing."]]));
s.push(p("Antes de seguir, la consola comprueba si ese Purchasing **está al día**. Si la TARIFA lleva Registros Info que el Purchasing no tiene, o si en TARIFAS hay un RINFO de ese proveedor guardado **después** del Purchasing (por ejemplo, el de la última vez), la ventana lo avisa en naranja y la consola también:"));
s.push(...imagen("c_rinfo_purchasing_aviso", 12, "Purchasing que puede estar desactualizado (datos de ejemplo)."));
s.push(...leyenda([[1, "Qué ha encontrado: los Registros Info de la tarifa que faltan en el Purchasing y el RINFO guardado después."],
  [2, "**Cómo descargar el Purchasing de SAP**: los pasos de siempre. Guárdalo en TARIFAS y vuelve a empezar."]]));
s.push(p("Si el RINFO que avisa **no** se llegó a importar en SAP (por ejemplo, lo acabas de generar y lo vas a repetir), puedes **continuar** con el mismo Purchasing. Si ya lo importaste, descarga el Purchasing de nuevo: si no, SAP contestará «Ya existe el registro Info de compras…»."));
s.push(h2("Si no hay Purchasing"));
s.push(...imagen("c_rinfo_sin_purchasing", 10, "Proveedor sin Purchasing en TARIFAS."));
s.push(...leyenda([[1, "**Descargar el Purchasing desde SAP primero**: muestra los 7 pasos en SAP. Guárdalo en TARIFAS y vuelve a empezar."], [2, "**Crear nuevo Registro Info desde cero**, si el proveedor no tiene ninguno en SAP."]]));
s.push(...imagen("c_rinfo_instrucciones", 11, "Cómo descargar el Purchasing Info Records desde SAP."));
s.push(...leyenda([[1, "Acceso directo a SAP S/4HANA. Sigue los pasos y guarda el archivo descargado en TARIFAS."]]));
s.push(h2("Teléfono, fechas y centros"));
s.push(p("Si la TARIFA trae el **teléfono** y algún **hotel marcado** (capítulo 6), la consola los usa sin preguntar y lo dice en la consola; solo te pide las **fechas**. Si falta alguno de los dos, o el teléfono no tiene de 8 a 10 cifras, te sale su ventana como siempre:"));
s.push(...imagen("c_rinfo_telefono", 9, "Teléfono del proveedor (opcional)."));
s.push(...leyenda([[1, "Teléfono (8 a 10 cifras; los espacios se quitan solos)."], [2, "**Asignar teléfono y continuar**."], [3, "**Sin teléfono**, si no lo tienes."]]));
s.push(...imagen("c_rinfo_fechas", 9, "Fechas de validez de la tarifa."));
s.push(...leyenda([[1, "**Inicio** de validez (dd.mm.aaaa)."], [2, "**Fin** de validez."], [3, "**Confirmar fechas y continuar**."]]));
s.push(...imagen("c_rinfo_centros", 9, "Centros SAP del Registro Info."));
s.push(...leyenda([[1, "**Todos / Ninguno** para marcar o desmarcar de golpe."], [2, "Centros (hoteles). Desmarca los que no vayan a comprar esta tarifa."], [3, "**Confirmar selección y continuar**."]]));
s.push(h2("Avisos durante la generación"));
s.push(p("Con un Purchasing existente, puede preguntarte qué hacer con materiales que ya están en SAP pero **no vienen en la tarifa nueva**:"));
s.push(...imagen("c_rinfo_sin_tarifa", 13, "Materiales sin tarifa activa."));
s.push(...leyenda([[1, "Materiales del Purchasing que no están en la tarifa, con su fin de validez. Marca los que quieras **dar de baja**."], [2, "**MANTENER**: no cambia nada."], [3, "**DAR BAJA**: los marca para borrar en SAP."]]));
s.push(...recuadro("importante", "Tarifas de solo algunos hoteles", ["Si la tarifa es solo de **algunos hoteles** (por ejemplo, la de La Palma de un proveedor que tiene otra para Gran Canaria y Tenerife), las bajas se hacen **solo en los hoteles de esa tarifa**: el Registro Info sigue vivo en los demás. Los materiales que solo están en hoteles de fuera de la tarifa **no se tocan** y ni siquiera salen en esta ventana. La consola lo dice en su resumen («de baja SOLO en los hoteles de esta tarifa»)."]));
s.push(p("Y si algún material sigue en la tarifa pero su Registro Info está **marcado para borrar** en SAP (el registro entero o solo algunos de sus centros), te avisa en la consola y en esta ventana de que hay que reactivarlo a mano en SAP, con los centros afectados. Hasta que lo hagas, sus precios no estarán disponibles en SAP aunque el RINFO se cargue sin errores:"));
s.push(...imagen("c_rinfo_reactivar", 13, "Materiales a reactivar manualmente en SAP."));
s.push(...leyenda([[1, "Material, Registro Info y centros afectados (con el **clic derecho** se copian el código, el Registro Info y el proveedor)."], [2, "Los pasos en SAP, cada uno con su imagen (los mismos que siguen aquí)."]]));
s.push(p("**Cómo reactivarlos en SAP**, paso a paso:"));
s.push(p("**1.** En SAP, busca con la lupa de la página de inicio la aplicación **«Borrar registro info de compras»** y ábrela:"));
s.push(...imagen("guia_borrar_registro_app", 9, "La aplicación «Borrar registro info de compras»."));
s.push(p("**2.** En la primera pantalla, «Marcar reg.info de compra para borrar: Acceso», rellena el **Proveedor** o el **Registro info** (uno de los dos es obligatorio), el **Material** y la **Org.compras** (IC00), los dos obligatorios, y el **Centro** (uno de los de la ventana). Pulsa **Intro**:"));
s.push(...imagen("guia_borrar_registro_acceso", 14, "Primera pantalla: proveedor, material, org. compras y centro, e Intro (datos de ejemplo)."));
s.push(p("**3.** Sale la pantalla con las **Peticiones de borrado** de ese material en ese centro. Desmarca las que estén marcadas («Regtro-Info completo» e «Ind.borr.dat.org.co.») y pulsa **Grabar**, abajo a la derecha:"));
s.push(...imagen("guia_borrar_registro_peticiones", 14, "Segunda pantalla: desmarcar y Grabar (datos de ejemplo)."));
s.push(p("**4.** Repite los pasos 2 y 3 con **cada centro** de la ventana (hasta 10 veces, uno por centro)."));
s.push(p("Antes de terminar, si algún material va a quedar **sin unidad de medida** en el catálogo, la consola avisa: «⚠ N material(es) sin unidad de medida… SAP rechazará su registro info», con sus códigos, y lo repite en el **RESUMEN VALIDACIÓN SAP** como «SIN UNIDAD DE MEDIDA». Suele ser un código SAP recién asignado cuyo material aún no está en Productos.xlsx: descarga de nuevo los dos listados de SAP a RECURSOS, pasa la Acción 2 y genera el RINFO otra vez."));
s.push(p("Si un periodo de precios que ya está en SAP **empieza dentro del periodo nuevo y termina después**, el periodo nuevo queda entero y el antiguo pasa a empezar al día siguiente de que termine el nuevo. En la consola sale una línea por material: «periodo posterior solapado — inicio retrasado»."));
s.push(p("Los casos que no piden hacer nada salen en **una sola línea normal** (no amarilla), con la lista de materiales: los que se quedan **sin cambios** porque su periodo ya lo cubre una tarifa posterior con el mismo precio, y los que tienen un periodo **igual o dentro del nuevo**, que se sustituye por el nuevo. En **amarillo** queda solo lo que conviene revisar."));
s.push(h2("Resultado"));
s.push(...imagen("c_rinfo_generado", 10, "Registro Info generado desde un Purchasing."));
s.push(...leyenda([[1, "Resumen: materiales que ya existían y nuevos añadidos."], [2, "**Sí, abrir ahora** para revisarlo en Excel."]]));
s.push(...imagen("c_rinfo_creado", 10, "Registro Info creado desde cero."));
s.push(...leyenda([[1, "Valores escritos: proveedor SAP, código y artículos copiados."], [2, "**Sí, abrir ahora**."]]));
s.push(p("La ventana principal de la consola **se queda como estaba**, con su registro a la vista: la ventana del resultado sale encima y, al cerrarla, sigues donde estabas."));
s.push(...recuadro("importante", "Antes de importarlo en SAP", ["Mira el **resumen de validación** de la consola: si dice «Sin incidencias detectadas», el archivo puede importarse.",
  "Importa cada RINFO **una sola vez**. Si necesitas repetir la carga, vuelve a descargar el Purchasing de SAP y genera el RINFO otra vez: un Purchasing antiguo ya no refleja lo que hay en SAP."]));

s.push(h2("Acción 6 — Generar plantilla Tarifa desde RINFO (revisión de precios)"));
s.push(p("Es el paso **al revés**: a partir de un **RINFO** o de un **Purchasing Info Records** descargado de SAP, la consola prepara la tarifa que se **envía al proveedor** para que rellene la nueva revisión de precios. Pulsa **6 · Generar plantilla Tarifa desde RINFO**:"));
s.push(...imagen("c_plantilla_rinfo", 10, "Elegir el RINFO o el Purchasing."));
s.push(...leyenda([[1, "**Arrastra** aquí uno o varios archivos desde el Explorador de Windows."], [2, "O pulsa **Examinar…** para elegirlos."]]));
s.push(p("La ventana se cierra y la consola genera las plantillas en **TARIFAS**, sin más preguntas. En la consola verás cada archivo generado, con cuántos artículos, qué hoteles y qué teléfono lleva:"));
s.push(...["**Una tarifa por proveedor**, con sus materiales, el precio **vigente hoy**, su código de proveedor, su **Registro Info**, el teléfono y los hoteles marcados. En **Código:** va el código del proveedor en SAP, y los descuentos a 0, porque el precio de SAP ya es el neto.",
  "Si un proveedor tiene **precios distintos según el hotel**, sale **una tarifa por cada grupo de hoteles con los mismos precios**; el grupo va en el nombre, por ejemplo «SUMINISTROS DEMO SL (JN-FV) [22-11-2026].xlsx». Si todos pagan lo mismo, sale una sola.",
  "**Solo lleva datos de SAP**: código SAP, código del proveedor, **descripción SAP** y **unidad SAP**, una fila por material. No lleva el código DALI ni la descripción o el formato de DALI. Al volver, la consola la lee por los títulos de las columnas: no cambies los títulos ni el orden de la fila 7.",
  "No salen los Registros Info o centros **marcados para borrar** ni los precios **caducados**. Los materiales con **escalado** de precio llevan el precio base y la consola los avisa en amarillo.",
  "Nunca se pisa un archivo: si ya existe uno con ese nombre, se añade «(2)»."].map(t => vineta(t)));
s.push(...imagen("c_plantilla_tarifa", 17, "La plantilla para el proveedor (datos de ejemplo)."));
s.push(...leyenda([[1, "**Periodo**: vacío y en amarillo, para que el proveedor indique el nuevo periodo."], [2, "**Teléfono** del proveedor, el que tiene SAP."], [3, "**Hoteles** a los que se aplica (capítulo 6)."],
  [4, "**PRECIO** que tiene SAP hoy."], [5, "**REGISTRO INFO** de SAP de cada material (vacío si el material aún no lo tiene, por ejemplo en un RINFO todavía sin importar)."],
  [6, "**PRECIO NUEVO** y **FECHA INICIO**, en amarillo, para el proveedor. Los artículos que no cambian se dejan en blanco."]]));
s.push(...recuadro("consejo", "Cuando el proveedor la devuelva", ["Guárdala en **TARIFAS** y úsala tal cual en **Crear / Actualizar Registro Info SAP**: la consola toma el **PRECIO NUEVO** donde esté relleno (y el precio de siempre donde no), lo dice en la consola, y propone en la ventana de fechas la **FECHA INICIO** que haya puesto el proveedor (hasta el final del periodo que indique o, si no, hasta el 31 de diciembre). Desde la v10.4.68, al guardar el Registro Info el **PRECIO NUEVO** pasa también a **catalogo-dali-completo.xlsx** y a **Catálogo Asignaciones**, en los artículos de la tarifa cuyo proveedor asignado es el de la tarifa (los de otro proveedor se dicen en la consola y no cambian). Como la plantilla no lleva el código DALI, la consola busca en el catálogo los artículos de cada código SAP."]));
s.push(...recuadro("importante", "Los precios van con sus fechas", ["Desde la v10.4.84, la consola manda a **Catálogo Asignaciones** cada precio con sus fechas: las del **Periodo** de la tarifa al completarla y, al guardar el Registro Info, las que confirmes en la ventana de fechas. La web enseña siempre el precio que vale hoy y lo cambia el día que empieza el siguiente.",
  "Si la tarifa **empieza más adelante**, el catálogo sigue con el precio de hoy: la consola lo dice y no hay que hacer nada más. Si el periodo de la tarifa no se entiende, el precio pasa al momento, como antes."]));

s.push(h2("Acción 7 — RINFO exprés (ofertas y correcciones de precio)"));
s.push(p("Para cambiar el precio de **uno o varios materiales** de un proveedor sin rehacer el RINFO entero: cargar una **oferta puntual** o **corregir un precio** mal cargado en un RINFO anterior. Pulsa **7 · RINFO exprés**, escribe o pega los **códigos SAP** y pulsa **Buscar**:"));
s.push(...imagen("c_rinfo_expres", 16, "RINFO exprés: una oferta de diciembre (datos de ejemplo)."));
s.push(...leyenda([[1, "**Códigos SAP**, separados por comas o en líneas distintas. Cada uno sale debajo: ✔ en verde si se puede usar; ✘ en rojo si es de **otro proveedor**, no tiene **Registro Info**, está **dado de baja** en SAP o tiene **escalado de precio** (esos, con el RINFO completo)."],
  [2, "**Qué quieres hacer**: **Oferta puntual** (de hoy a fin de mes; al acabar **vuelve el precio anterior**), **Corregir un precio** (pulsa en la línea de tiempo la barra del periodo mal cargado y se ponen sus fechas) o **Precio nuevo desde una fecha** (hasta el fin del periodo que hay ahora). Las fechas se cambian con el **calendario** (botón 📅 o pulsando en la casilla), con los atajos o escribiéndolas."],
  [3, "**Precio nuevo** para todos los hoteles marcados, con la diferencia sobre el precio actual (en rojo si pasa del 30 %, por si está mal escrito). Con **Precio distinto en algún hotel** se pone otro en el hotel que haga falta; desmarca los hoteles que no quieras cambiar."],
  [4, "**Línea de tiempo**: arriba, **Ahora en SAP**; abajo, **Quedará en SAP**, que cambia al momento. Naranja, el precio nuevo; azul claro, el precio anterior que vuelve. Los hoteles con lo mismo van en una sola fila."],
  [5, "**Generar RINFO exprés**: crea en TARIFAS «RINFO EXPRES <PROVEEDOR> [fecha].xlsx» con **solo esos materiales**."]]));
s.push(...["El archivo sale de una **copia** del Purchasing más reciente de TARIFAS que tenga esos materiales (el Purchasing no se toca). Lleva solo esos materiales, con todas las fechas escritas: el periodo que se pisa se cierra la víspera, la oferta va entera y, después, el precio anterior **hasta su fecha de fin**.",
  "Con **Corregir un precio** o **Precio nuevo desde una fecha**, el precio para todos los hoteles pasa también al **catálogo** (catalogo-dali-completo.xlsx) y a **Catálogo Asignaciones**, solo en los artículos DALI de ese código SAP que tienen asignado **ese proveedor**. Si empieza más adelante, cambia ese día. La **Oferta puntual** sale en Catálogo Asignaciones solo durante sus fechas y después vuelve el precio anterior (si es solo para algunos hoteles, no sale). La consola dice qué precios ha cambiado y cuáles no (otro proveedor asignado, código fuera del catálogo o el catálogo abierto en Excel).",
  "**Precio 0**: al escribir un 0 sale la pregunta **🗑 Marcar para borrado en SAP** o **Precio 0,00 €** (sin elegir no se genera). Con «Marcar para borrado», en los hoteles con 0 el material se marca para borrado en SAP como en el RINFO completo (hojas 2 y 3, y la hoja 1 si son todos sus hoteles) y su periodo en marcha se cierra la víspera de la fecha «Desde»; en la línea de tiempo sale «🗑 marcado para borrado». Con un 0 el precio del catálogo y de Catálogo Asignaciones queda a 0 (un borrado, siempre; un precio 0, con «Corregir» o «Precio nuevo»). Desde cero el precio tiene que ser mayor que 0.",
  "Si un material sale con ✘ **dado de baja en SAP** (o «Registro Info marcado para borrado»), la línea dice su **número de Registro Info** (se copia con el **clic derecho**) y los **hoteles** donde está bloqueado. Debajo, **🔧 Cómo quitar la marca de borrado en SAP** abre la guía paso a paso (la misma del capítulo 7, «Materiales a reactivar manualmente en SAP»). Cuando lo hayas quitado en SAP, descarga de nuevo el Purchasing y vuelve a buscar.",
  "En la consola queda, para cada material y hotel, cómo queda en SAP. Si hay un RINFO de ese proveedor guardado después que el Purchasing, sale el mismo aviso naranja que al crear un RINFO.",
  "Si **no hay Purchasing** con esos materiales, sale el aviso de siempre con **Descargar el Purchasing de SAP** o **Crear desde cero**. Desde cero, los datos salen del catálogo (código DALI, descripción, unidad, código de proveedor y precio actual) y del Purchasing original de RECURSOS, como un Registro Info nuevo. En la misma ventana eliges las fechas y el precio; el **proveedor SAP** sale de Proveedores.xlsx (si hay varios parecidos, eliges el bueno: sin elegirlo no se genera) y también se puede poner por su **código SAP** en «o código SAP», que se busca en Proveedores.xlsx de RECURSOS, el **teléfono** de su última TARIFA en TARIFAS (si eliges otro proveedor, se busca el suyo: en el Purchasing de TARIFAS con su código o en su última TARIFA; si no aparece, se deja vacío para escribirlo) y salen los **10 hoteles marcados**, para desmarcar los que no correspondan. Si el artículo **no tiene proveedor asignado en DALI**, también se puede: escribe el **código SAP del proveedor** en «o código SAP» (en ese caso el precio del catálogo no cambia)."].map(t => vineta(t)));
s.push(h2("Acción 7 — Sustituir materiales (unos salen y otros entran)"));
s.push(p("Cuando un proveedor **cambia unos materiales por otros** (por ejemplo, dos que se retiran y dos nuevos que ocupan su lugar), escribe los **cuatro** códigos y pulsa **Buscar**. Los que tienen Registro Info salen con ✔ y los nuevos con ✘ «sin Registro Info». Debajo aparece **🔁 ¿Se sustituyen entre sí?**: pulsa **Sustituir materiales**."));
s.push(...imagen("c_rinfo_sustituir", 13, "Sustituir materiales: salen dos y entran dos (datos de ejemplo)."));
s.push(...leyenda([[1, "**Salen**: se marcan para borrado en SAP. Su precio deja de valer la víspera del día del cambio."],
  [2, "**Entran**: escribe el **precio** de cada uno (sale propuesto el del catálogo, si lo tiene)."],
  [3, "**Día del cambio** y hasta cuándo valen los precios nuevos (con el calendario 📅). Por defecto, hoy y el final del periodo que tienen ahora los que salen."],
  [4, "**Hoteles** donde se hace el cambio (salen marcados los de los materiales que salen) y el **teléfono** del proveedor."],
  [5, "**Generar RINFO**: crea en TARIFAS **un solo archivo**, «RINFO SUSTITUCION <PROVEEDOR> [fecha].xlsx», con las bajas y las altas."]]));
s.push(...["El archivo lo hace el RINFO de siempre a partir de una copia del Purchasing con **solo los materiales que salen** (el Purchasing no se toca) y los nuevos como Registro Info nuevo. En la consola queda qué sale y qué entra, y el resumen de validación de siempre.",
  "Los que entran tienen que tener su **código SAP asignado a su artículo DALI** en el catálogo (con la Acción 5) y ser del **mismo proveedor**; si no, el botón sale apagado y la ventana dice por qué.",
  "En el catálogo y en Catálogo Asignaciones, los que salen quedan a precio 0 y los que entran con su precio."].map(t => vineta(t)));
s.push(...recuadro("importante", "La primera vez", ["Antes de usarlo de verdad, importa en SAP un RINFO exprés de **un solo material** y comprueba en SAP que el precio queda como enseñaba «Quedará en SAP»."]));

// ── 8 ──────────────────────────────────────────────────────────────────────
s.push(h1("8. Cambios en Catálogo Asignaciones"));
s.push(p("Al final de la **Acción 1**, después de la **Acción 2**, la **Acción 5**, al completar una **TARIFA** (Acción 3) o al resolver un código SAP duplicado, la consola envía a la web **Catálogo Asignaciones** **solo lo que ha cambiado**: altas y datos DALI, datos SAP, y precio y código de proveedor. Lo hace en segundo plano: puedes seguir trabajando mientras tanto."));
s.push(p("La primera vez en cada PC descarga una copia del catálogo de la web (tarda un poco); después solo pregunta lo que ha cambiado. Antes de tocar nada, la web comprueba el envío y la consola te enseña un resumen:"));
s.push(...imagen("c_publicar", 13, "Resumen de los cambios para Catálogo Asignaciones (datos de ejemplo)."));
s.push(...leyenda([[1, "Cuántos artículos cambian de cada tipo: **datos DALI** (con las altas), **datos SAP** y **precio y código de proveedor**."],
  [2, "Artículos que se **cambiaron también en la web** (o que envió otro compañero) desde tu último envío. Lo cambiado en la web **ya se ha copiado a tu catálogo** (ver «Lo cambiado en la web llega a tu catálogo», más abajo); aquí solo queda lo que la consola cambió después. La descripción DALI siempre se envía: solo se carga desde la consola."],
  [3, "Artículos que la web **no cambiará**: el proveedor asignado no es el de la tarifa, o la web tiene otro código de proveedor. En ese último caso **se queda el de la web**, también en tu catálogo (en la consola sale «⬇ … se queda el de la web»); si el bueno es el tuyo, cámbialo en la ficha del artículo en Catálogo Asignaciones."],
  [4, "**Detalle**: cada cambio, con el valor de la web y el nuevo."],
  [5, "**Actualizar la web**: aplica los cambios."], [6, "**Ahora no**: no envía nada; los cambios volverán a salir la próxima vez."]]));
s.push(h2("Lo cambiado en la web llega a tu catálogo"));
s.push(p("En la web se pueden cambiar el **código SAP**, su **descripción** y el **código de proveedor** (los datos DALI, no). Esos cambios bajan solos a **RECURSOS/catalogo-dali-completo.xlsx**, sin que tengas que hacer nada, en dos momentos: **antes de cada envío** (también al final de la Acción 1) y **al empezar las Acciones 2, 3 y 5**, para que trabajen ya con lo de la web. Por ejemplo, un código SAP corregido en la web se completa en la Acción 2 con Productos.xlsx y se usa en la siguiente TARIFA."));
s.push(...pasos(["Si un dato (datos SAP, precio o código de proveedor) solo ha cambiado en la web, se copia a tu catálogo.",
  "Si solo ha cambiado en la consola, se envía a la web.",
  "Si ha cambiado en los dos sitios, **gana la última modificación**. La consola lo dice en la ventana de la consola («gana la web» o «gana la Consola»)."]));
s.push(...recuadro("importante", "Con el catálogo abierto en Excel", ["Si tienes **catalogo-dali-completo.xlsx** abierto, la consola no puede copiar lo de la web y lo avisa. Mientras tanto, esos datos tampoco se envían, para no pisar los de la web; se copiarán la próxima vez, con el archivo cerrado."]));
s.push(...recuadro("nota", "Al terminar", ["La consola dice si la web y tu catálogo coinciden. Si quedan diferencias (artículos irregulares que la web no aplica), te dice cuántas y, debajo, **cuáles**: una línea por artículo con el código DALI, el dato y su valor en la web y en tu Excel (por ejemplo, «DALI 1234 (Datos DALI): proveedor web «BTV SL» · Excel «BTV SL (PERSEO)»»), hasta 20. Revísalos en DALI o en la web.",
  "En la web nunca se borra nada desde la consola, y un precio o un código de proveedor vacío en tu catálogo no borra el de la web."]));
s.push(...recuadro("nota", "Si cambias el proveedor asignado", ["Cuando un artículo pasa a otro **proveedor asignado** en DALI, su **precio** y su **código de proveedor** se vacían en tu catálogo y en la web, porque eran del proveedor anterior. Los rellena la próxima TARIFA del proveedor nuevo (Acción 3).",
  "Si el proveedor asignado lo puso un **presupuesto de Activo Operacional**, manda el presupuesto: la consola no lo vuelve al de DALI ni vacía su precio."]));
s.push(...recuadro("nota", "Si DALI solo cambia el nombre del proveedor", ["Cuando **todos** los artículos de un proveedor pasan en DALI a un nombre nuevo que no tenía ningún artículo (por ejemplo, «SUMINISTROS DEMO S.L. ( DEMO CANARIAS )» → «SUMINISTROS DEMO S.L.»), la consola entiende que es **el mismo proveedor con otro nombre**: conserva sus códigos de proveedor y sus precios, y en la web se cambia el nombre del proveedor sin perder nada.",
  "Si en la web ya existen los dos nombres, no toca esos artículos y te pide **fusionar los proveedores** en Catálogo Asignaciones."]));
s.push(...recuadro("consejo", "Sin ventanas que solo informan", ["Al terminar una acción ya no sale una ventana que solo repite lo que dice la consola: «Actualización completada», «Procesado correctamente», «Tarifa completada», «Reinscripción completada», «Completado con advertencias» (duplicados o artículos sin descripción en la TARIFA), «Categoría valoración ambigua», «Caso irregular», códigos duplicados en la descarga de DALI… Ese resumen queda en la ventana de la consola (en naranja lo que conviene revisar), y lo que va a cambiar en la web se ve en «Cambios para Catálogo Asignaciones».", "Solo sale una ventana cuando hay que decidir algo o algo impide seguir: un archivo abierto en Excel, códigos duplicados que resolver, códigos SAP que faltan…"]));
s.push(h2("Si no se puede acceder a Catálogo Asignaciones"));
s.push(p("Debajo de la versión, en la cabecera, un punto dice cómo está la conexión con la web: **verde**, conectado; **rojo**, «sin conexión desde las HH:MM». La primera vez que falla al traer o al enviar cambios, sale este aviso:"));
s.push(...imagen("c_sin_conexion", 12, "No se ha podido acceder a Catálogo Asignaciones."));
s.push(...leyenda([[1, "**Qué ha pasado**, en palabras claras: sin red, la web arrancando (si llevaba un rato sin usarse tarda hasta un minuto), un error de la web, el usuario o la contraseña rechazados o falta de permiso."],
  [2, "La consola **sigue trabajando con el catálogo Excel** de RECURSOS; lo que cambie se enviará a la web la próxima vez que conecte."],
  [3, "**Reintentar**: lo intenta otra vez en el momento (también el envío)."], [4, "**Seguir sin la web**: continúa la acción sin conectar."]]));
s.push(p("Mientras siga sin conexión no vuelve a salir en cada acción: lo dicen el punto rojo y la consola. Si el problema es el usuario, la contraseña o el permiso, solo hay un botón, **Entendido**."));
s.push(...recuadro("importante", "Permiso necesario", ["Para enviar cambios (y para abrir la consola) tu cuenta de Catálogo Asignaciones necesita el permiso **«Escribir desde la Consola Registro Info»**. Si falta, la consola lo dice en rojo."]));

// ── 9 ──────────────────────────────────────────────────────────────────────
s.push(h1("9. Consultar el manual y actualizaciones"));

s.push(h2("Consultar el manual"));
s.push(p("En la barra **🔎 Consultar el manual**, encima de la consola, escribe tu duda con tus palabras (por ejemplo, «códigos SAP faltantes» o «contraseña catálogo») y pulsa **Intro**. La consola busca en este manual y te enseña los apartados que mejor encajan, con un fragmento y la página. No necesita Internet."));
s.push(...imagen("c_consulta_manual", 13, "Resultados de una consulta."));
s.push(...leyenda([[1, "Tu consulta. Puedes cambiarla y pulsar **Buscar** otra vez."], [2, "Apartados del manual que mejor responden, con su capítulo, página y un fragmento."],
  [3, "**Abrir el manual** completo (también con el acceso rápido **Manual de usuario**)."], [4, "**Guardar una copia** del manual donde quieras."]]));
s.push(h2("Actualizaciones"));
s.push(...imagen("c_actualizacion", 11, "Aviso de versión nueva (ejemplo)."));
s.push(...leyenda([[1, "Las **novedades** de la versión nueva."], [2, "**Actualizar ahora**: descarga, comprueba que es la versión oficial (SHA-256), sustituye el programa y se vuelve a abrir solo."], [3, "**Más tarde**: te lo volverá a ofrecer la próxima vez que la abras."]]));
s.push(p("El aviso sale siempre **por delante de cualquier otra ventana** y no deja usar las demás hasta que eliges. Mientras está abierto, la ventana para elegir la tarifa («TARIFA.xls no encontrada») no sale: aparece al pulsar **Más tarde**."));
s.push(...recuadro("nota", "Qué pasa con la versión anterior", ["Al abrirse la versión nueva, borra sola la anterior (TARIFA_Finder.anterior.exe) y lo dice en la consola: «Versión anterior borrada». Tu carpeta del proyecto, tu contraseña guardada y tu copia del catálogo de la web no se tocan."]));
s.push(...recuadro("nota", "Si tienes la consola en una carpeta de red", ["En una carpeta compartida (por ejemplo, en G:) Windows no deja cambiar el programa mientras está abierto. Desde la versión 10.2.56, la consola se cierra, termina de actualizarse sola y **se vuelve a abrir en unos segundos**. Si la actualización desde una versión anterior se quedó a medias («No se pudo renombrar el programa actual… [WinError 32]»): cierra la consola, cambia el nombre de **TARIFA_Finder.exe** a TARIFA_Finder.anterior.exe y el de **TARIFA_Finder.nuevo.exe** a TARIFA_Finder.exe, y ábrela."]));

// ── 10 ─────────────────────────────────────────────────────────────────────
s.push(h1("10. Consulta rápida y problemas frecuentes"));
s.push(...tabla(["Si ves…", "Qué significa", "Qué hacer"], [
  ["«TARIFA.xls NO ENCONTRADA»", "No hay ninguna tarifa .xls en TARIFAS", "Copia el .xls del proveedor en TARIFAS y pulsa Buscar"],
  ["La tarifa sale como [INCOMPLETO]", "Faltan códigos SAP o hay duplicados", "Completa los SAP (ventana que se abre) o usa la Acción 4, y repite la Acción 3"],
  ["«DALI sin DESCRIPCION/UNIDAD SAP»", "El material tiene código SAP pero el catálogo no tiene sus datos de SAP", "Descarga de SAP Productos.xlsx y Listas de productos.xlsx a RECURSOS (capítulo 5) y pasa la Acción 2"],
  ["Ventana «Faltan los listados de SAP actualizados»", "Has guardado códigos SAP que aún no están en Productos.xlsx", "Descarga los dos listados de SAP a RECURSOS y pulsa «Ya están en RECURSOS» (capítulo 5)"],
  ["«La web queda PARCIALMENTE actualizada»", "Dejaste los listados de SAP para más tarde", "Cuando los descargues a RECURSOS, pulsa la Acción 2"],
  ["Artículos DALI activos sin código SAP", "Aún no tienen material SAP asignado", "Asígnalos con la Acción 5"],
  ["«CASO IRREGULAR»", "El DALI tiene asignado otro proveedor en DALI", "Revisa en DALI el proveedor asignado de esos códigos; si la tarifa es solo para algunos hoteles, márcalos en la tarifa y irán como asignación local"],
  ["«No se encontró Purchasing Info Records compatible»", "En TARIFAS no hay un Purchasing de ese proveedor", "Descárgalo de SAP (7 pasos) o crea el RINFO desde cero"],
  ["Error al guardar un archivo", "Seguramente está abierto en Excel", "Ciérralo en Excel y repite la acción"],
  ["«Usuario no autorizado.» al abrir", "Tu cuenta no es de administrador, no está activa o no tiene el permiso «Escribir desde la Consola Registro Info»", "Pide el permiso al administrador principal de Catálogo Asignaciones"],
  ["«Email o contraseña incorrectos.»", "Los datos no coinciden con los de la web", "Escríbelos de nuevo (son los de Catálogo Asignaciones)"],
  ["Ventana «Cambios para Catálogo Asignaciones»", "La consola va a enviar a la web lo que ha cambiado", "Revisa el resumen y pulsa Actualizar la web (capítulo 8)"],
  ["paso_listado_a_catalogo_….txt en RECURSOS", "Diferencias encontradas al pasar el antiguo LISTADO al catálogo (solo una vez)", "Revísalo por si alguna diferencia era un error"],
  ["«Listado no encontrado» en otro PC", "Ese PC tiene una consola antigua, que aún busca el LISTADO", "Actualízala (Actualizar ahora al abrirla)"],
  ["Ventana «No se ha podido acceder a Catálogo Asignaciones» o punto rojo en la cabecera", "La web no responde (sin red, arrancando o con un error)", "Espera un minuto y pulsa Reintentar; si sigue, la consola trabaja con el Excel y enviará después (capítulo 8)"],
  ["«⚠ material(es) sin unidad de medida» al crear el RINFO", "El catálogo no tiene la unidad de esos materiales SAP: SAP rechazaría su registro info", "Descarga los dos listados de SAP a RECURSOS, pasa la Acción 2 y genera el RINFO otra vez"],
  ["«No se pudo comprobar si hay versión nueva»", "Sin conexión con GitHub en ese momento", "Nada: se comprobará la próxima vez"],
  ["La app parece «colgada»", "Está trabajando o espera una ventana", "Mira la consola y si hay una ventana detrás; guarda el log si hay un error"],
], [3000, 3300, 3338]));
s.push(...recuadro("consejo", "Para pedir ayuda", ["Pulsa **guardar log** y envía el .txt junto con el nombre del archivo con el que estabas trabajando. Con eso se puede ver exactamente qué pasó."]));

generar(process.argv[2] || "salida/Manual_Usuario_ConsolaRegistroInfo.docx", "Consola Registro Info SAP — Manual de usuario", "de usuario", s);
