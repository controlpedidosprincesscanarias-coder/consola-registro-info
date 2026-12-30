# -*- coding: utf-8 -*-
"""
publicar_catalogo_web.py — después de las Acciones 2, 3 y 4 (y de resolver un SAP duplicado), envía a
Catálogo Asignaciones solo lo que ha cambiado (etapa 6, fase 1, v10.2.50).

Mixin de App (tarifa_app.py). Central Compras Princess Canarias · La idea y el desarrollo de la aplicación,
incluidas sus pruebas, son de Víctor Alejandro Martín Andrade (VAMA).

- Corre en su propio hilo: la acción que lo lanza termina como siempre y no espera a la web.
- Si ya hay un envío en marcha, no se lanza otro: se apunta y, al terminar, se repite una vez (así dos
  tarifas seguidas no abren dos ventanas).
- La lógica está en app/comun/catalogo_web.py (con pruebas); aquí solo van la ventana, los mensajes y el hilo.
- Fase 1 (doble escritura): el catálogo local (RECURSOS/catalogo-dali-completo.xlsx) se sigue escribiendo
  igual; lo que queda distinto tras el envío se cuenta en la consola, para ver que la web y el Excel cuadran.
- (13 nov 2026, petición de Víctor) Antes de cada envío, y al empezar las Acciones 3, 4 y 8
  (`_traer_cambios_web`), lo cambiado en la web (datos SAP, precio y código de proveedor) baja al Excel; en cada
  campo gana la última modificación (catalogo_web.fusionar). Ya no hay casilla para «sustituir lo editado en la
  web»: lo decide la fecha.
"""
import os
import threading
from contextlib import nullcontext

from app.comun import catalogo_local
from app.comun import catalogo_web as W
from app.comun import equivalencias_web
from app.comun import estado_web
from app.comun import precios_periodo as PP
from app.comun import asignaciones_locales as AL
from app.comun import renombres_proveedor
from app.comun.credenciales import borrar_credenciales_dali
from app.comun.tarifa_constants import C_ERROR, C_MUTED, C_SUCCESS
from app.comun.tarifa_core import FOLDER_RECURSOS, guardar_config
from app.ui import ventana_publicar_catalogo
from app.ui import ventana_sin_conexion

_COLOR_INDICADOR = {"pendiente": C_MUTED, "ok": C_SUCCESS, "fallo": C_ERROR}


class PublicarCatalogoWeb:
    def _publicar_catalogo_web(self, motivo, archivo=None):
        """Lanza el envío a la web en segundo plano (o lo deja apuntado si ya hay uno en marcha)."""
        with self._publicacion_web_estado:
            if self._publicacion_web_activa:
                self._publicacion_web_pendiente = (motivo, archivo)
                return
            self._publicacion_web_activa = True
        # (13 nov 2026) La barra no se pone en verde hasta que acaba el envío a la web
        self._barra_ocupar("Enviando cambios a Catálogo Asignaciones…")
        threading.Thread(target=self._publicar_catalogo_web_hilo, args=(motivo, archivo), daemon=True).start()

    def _barra_ocupar(self, texto):
        barra = getattr(self, "_barra", None)
        if barra is not None and hasattr(barra, "ocupar"):
            try:
                self.after(0, lambda: barra.ocupar(texto))
            except Exception:  # noqa: BLE001 — sin ventana (pruebas): nada que mover
                pass

    def _barra_liberar(self):
        barra = getattr(self, "_barra", None)
        if barra is not None and hasattr(barra, "liberar"):
            try:
                self.after(0, barra.liberar)
            except Exception:  # noqa: BLE001
                pass

    def _publicar_catalogo_web_hilo(self, motivo, archivo):
        try:
            while True:
                try:
                    self._publicar_catalogo_web_una_vez(motivo, archivo)
                except Exception as e:  # noqa: BLE001 — en un hilo: que nunca se pierda en silencio
                    self.log_consola(f"Catálogo Asignaciones: error inesperado al enviar los cambios ({e}). "
                                     "Volverán a salir la próxima vez.", "ERROR")
                with self._publicacion_web_estado:
                    siguiente = self._publicacion_web_pendiente
                    self._publicacion_web_pendiente = None
                    if siguiente is None:
                        self._publicacion_web_activa = False
                        self._barra_liberar()
                        return
                motivo, archivo = siguiente
        except BaseException:
            with self._publicacion_web_estado:
                self._publicacion_web_activa = False
            self._barra_liberar()
            raise

    def _lock_cache_web(self):
        lock = getattr(self, "_cache_web_lock", None)
        return lock if lock is not None else nullcontext()

    # ── (18 nov 2026, petición de Víctor) Aviso cuando no se puede acceder a Catálogo Asignaciones ──────────
    def _estado_conexion_web(self):
        estado = getattr(self, "_estado_web", None)
        if estado is None:                        # pruebas con object.__new__: se crea al primer uso
            estado = self._estado_web = estado_web.EstadoConexion()
        return estado

    def _pintar_indicador_web(self):
        """Pinta el indicador de la cabecera (desde cualquier hilo)."""
        lbl = getattr(self, "_lbl_web", None)
        if lbl is None:
            return
        texto, clave = self._estado_conexion_web().indicador()

        def _pintar():
            try:
                lbl.config(text=texto, fg=_COLOR_INDICADOR.get(clave, C_MUTED))
            except Exception:  # noqa: BLE001 — la ventana se está cerrando
                pass
        try:
            self.after(0, _pintar)
        except Exception:  # noqa: BLE001
            pass

    def _web_conectada(self):
        if self._estado_conexion_web().marcar_ok():
            self._pintar_indicador_web()

    def _web_no_disponible(self, error, que):
        """Apunta el fallo y, si es el primero desde que conectó (o tras «Reintentar»), saca el aviso.
        Devuelve True si el usuario ha pulsado «Reintentar». Se llama desde el hilo de la acción o del envío."""
        estado = self._estado_conexion_web()
        avisar = estado.marcar_fallo(error)
        self._pintar_indicador_web()
        if not avisar:
            return False
        info = estado_web.clasificar(error)
        try:
            r = self._ejecutar_en_hilo_principal_y_esperar(
                lambda: ventana_sin_conexion.preguntar(self, que, info, str(error)))
        except Exception as e:  # noqa: BLE001 — sin ventana (cerrándose): la acción sigue igual
            self.log_consola(f"Catálogo Asignaciones: no se pudo enseñar el aviso de conexión ({e}).", "WARN")
            return False
        if r == "reintentar":
            estado.permitir_nuevo_aviso()
            self.log_consola("Catálogo Asignaciones: reintentando la conexión...", "INFO")
            return True
        return False

    def _conectar_catalogo_web(self, que="conectar con Catálogo Asignaciones"):
        """Inicia sesión en Catálogo Asignaciones. Devuelve el cliente o None (ya explicado en la consola).
        `que`: lo que no se podrá hacer si falla, para el aviso («traer lo cambiado en la web…»)."""
        log = self.log_consola
        email, password = self._ejecutar_en_hilo_principal_y_esperar(self._obtener_credenciales_dali_app)
        if not email or not password:
            log("Catálogo Asignaciones: sin credenciales, no se han enviado los cambios a la web "
                "(saldrán la próxima vez).", "WARN")
            return None
        while True:
            cliente = W.ClienteCatalogo()
            try:
                cliente.login(email, password)
            except W.ErrorWeb as e:
                if e.codigo in (401, 403):
                    borrar_credenciales_dali(self.config_data)
                    guardar_config(self.config_data)
                    log(f"Catálogo Asignaciones: inicio de sesión rechazado ({e}). Se han borrado las credenciales "
                        "guardadas; se pedirán otra vez.", "ERROR")
                    self._web_no_disponible(e, que)
                    return None
                log(f"Catálogo Asignaciones: {e}. Los cambios saldrán la próxima vez.", "WARN")
                if self._web_no_disponible(e, que):
                    continue
                return None
            self._web_conectada()
            return cliente

    def _bajar_de_la_web(self, cache, ruta_local):
        """Baja al Excel lo que gana la web (catalogo_web.fusionar) y apunta como base lo que ya coincide.
        Devuelve (catálogo local tal como queda, fusión); en la fusión, "bajar" se queda solo con lo que NO se pudo
        escribir (Excel abierto). Hay que llamarlo con la copia de la web ya sincronizada."""
        log = self.log_consola
        with self._catalogo_lock:                 # que ninguna acción lo esté escribiendo a la vez
            local = W.leer_catalogo_local(ruta_local)
            hora_excel = W.hora_iso(os.path.getmtime(ruta_local))
            fus = W.fusionar(local, cache, hora_excel)
            if fus["bajar"]:
                n_campos = sum(len(c) for c in fus["bajar"].values())
                try:
                    catalogo_local.escribir_campos(ruta_local, W.bajar_para_excel(fus["bajar"]))
                    log(f"  ⬇ Traído de Catálogo Asignaciones al catálogo: {n_campos} dato(s) de "
                        f"{len(fus['bajar'])} artículo(s) cambiados en la web.", "OK")
                    for cod, campos in list(fus["bajar"].items())[:20]:
                        detalle = ", ".join(f"{W.CLAVE_LOCAL.get(c, c)}={v}" for c, v in campos.items())
                        log(f"     DALI {cod}: {detalle}", "INFO")
                    if len(fus["bajar"]) > 20:
                        log(f"     … y {len(fus['bajar']) - 20} artículo(s) más.", "INFO")
                    # (v10.4.86) Un código SAP que no es un número (p. ej. cambiado con la descripción en la web)
                    for dali, cod, desc in W.codigos_sap_raros(fus["bajar"]):
                        log("  ⚠ " + W.texto_codigo_sap_raro(dali, cod, desc), "WARN")
                    local = W.leer_catalogo_local(ruta_local)
                    fus["bajar"] = {}             # ya está en el Excel
                except PermissionError:
                    log("  ⚠ No se ha podido traer lo cambiado en la web: catalogo-dali-completo.xlsx está abierto "
                        "en Excel. Ciérralo; se traerá la próxima vez (mientras, no se envía a la web lo que "
                        "cambió allí).", "WARN")
            for cod, campo, vl, vw, gana in fus["conflictos"][:20]:
                log(f"     ⚖ DALI {cod} · {campo}: cambiado en la web («{vw}») y en la Consola («{vl}»); "
                    f"gana {'la web' if gana == 'web' else 'la Consola'} (cambio más reciente).", "WARN")
        W.acordar(cache, local)
        return local, fus

    def _sincronizar_equivalencias(self, cliente, ruta_local):
        """(v10.4.32, petición y decisión de Víctor, 3 dic 2026) Junta la columna «Conversión DALI - SAP» del catálogo
        con la de Catálogo Asignaciones: lo de la web baja al Excel (manda la web) y lo que solo tiene el Excel sube
        (la web solo rellena las vacías). Nunca para el envío: si algo falla, se dice en la consola y se sigue."""
        log = self.log_consola
        # (v10.4.56) Primero, las equivalencias revisadas en la ventana de la tarifa que no llegaron a la web.
        pendientes = self._enviar_equivalencias_pendientes(os.path.dirname(ruta_local), cliente)
        try:
            web = equivalencias_web.de_la_web(cliente.equivalencias())
        except W.ErrorWeb as e:
            if e.codigo == 404:
                return                                  # web anterior a la v1.20.89: todavía no lo tiene
            log(f"  ⚠ Equivalencias: no se han podido leer las de la web ({e}); se intentará la próxima vez.", "WARN")
            return
        except Exception as e:  # noqa: BLE001 — nunca para el envío de lo demás
            log(f"  ⚠ Equivalencias: fallo inesperado al leer las de la web ({e}).", "WARN")
            return
        with self._catalogo_lock:
            try:
                locales = equivalencias_web.leer_locales(ruta_local)
            except Exception as e:  # noqa: BLE001
                log(f"  ⚠ Equivalencias: no se ha podido leer el catálogo local ({e}).", "WARN")
                return
            if locales is None:
                log("  ℹ Equivalencias: el catálogo local no tiene la columna «Conversión DALI - SAP» "
                    "(se añadirá al regenerarlo).", "INFO")
                return
            bajar, subir = equivalencias_web.fusionar(locales, web)
            # (v10.4.56) Las revisadas al terminar una tarifa que aún no han llegado a la web no se pisan con lo de
            # la web ni se «completan»: van con /fijar en cuanto se pueda.
            for d in pendientes:
                bajar.pop(d, None)
            subir = [f for f in subir if f["codigo_dali"] not in pendientes]
            if bajar:
                try:
                    escritas, no_estan = catalogo_local.escribir_campos(
                        ruta_local, {d: {"conversion": equivalencias_web.para_excel(v)} for d, v in bajar.items()})
                    if escritas:
                        log(f"  ⬇ Equivalencias: {escritas} traída(s) de Catálogo Asignaciones al catálogo "
                            "(manda la web).", "OK")
                except PermissionError:
                    log("  ⚠ Equivalencias: catalogo-dali-completo.xlsx está abierto en Excel; las de la web se "
                        "traerán la próxima vez.", "WARN")
                except Exception as e:  # noqa: BLE001
                    log(f"  ⚠ Equivalencias: no se han podido escribir en el catálogo ({e}).", "WARN")
        if subir:
            try:
                r = cliente.completar_equivalencias(subir)
            except W.ErrorWeb as e:
                log(f"  ⚠ Equivalencias: no se han podido enviar las del Excel ({e}); se intentará la próxima vez.",
                    "WARN")
                return
            except Exception as e:  # noqa: BLE001
                log(f"  ⚠ Equivalencias: fallo inesperado al enviar las del Excel ({e}).", "WARN")
                return
            if r.get("completadas"):
                log(f"  ⬆ Equivalencias: {r['completadas']} del Excel completada(s) en Catálogo Asignaciones "
                    "(estaban vacías en la web).", "OK")

    def _enviar_asignaciones_locales(self, cliente, ruta_local):
        """(30 dic 2026) Envía las asignaciones locales que esperan (tarifas con solo algunos hoteles marcados, ver
        app/comun/asignaciones_locales.py). Devuelve cuántas tarifas se han enviado. Nunca para el envío de lo demás:
        si falla, se dice en la consola y se reintenta la próxima vez."""
        log = self.log_consola
        recursos = os.path.dirname(ruta_local)
        enviadas = 0
        try:
            for e in AL.leer_pendientes(recursos):
                hoteles = ", ".join(e["hoteles"])
                try:
                    r = cliente.asignaciones_locales(e)
                except W.ErrorWeb as err:
                    if err.codigo == 400:           # no la aceptará nunca: que no se quede atascada
                        AL.quitar(recursos, e)
                        log(f"  ⚠ Asignación local de {e['proveedor']} ({hoteles}): la web no la acepta ({err}). No se "
                            "volverá a enviar: revisa la tarifa y vuelve a hacer el Registro Info.", "WARN")
                        continue
                    motivo = "necesita la web v1.22.37" if err.codigo == 404 else err
                    log(f"  ⚠ Asignaciones locales: sin enviar a Catálogo Asignaciones ({motivo}); saldrán con el "
                        "próximo envío.", "WARN")
                    break
                AL.quitar(recursos, e)
                enviadas += 1
                cuando = (f"se aplicarán el {r.get('valida_desde') or e['valida_desde']}" if r.get("pendiente")
                          else "ya se ven")
                log(f"  ⬆ Asignación local de {e['proveedor']} para {hoteles}: {r.get('filas_aplicadas', '?')} "
                    f"artículo(s), hasta el {e['valida_hasta']} ({cuando}). El resto de hoteles no cambia.", "OK")
                no_encontrados = r.get("no_encontrados") or []
                if no_encontrados:
                    codigos = ", ".join(str(n.get("codigo_dali")) for n in no_encontrados[:15])
                    log(f"    ⚠ {len(no_encontrados)} código(s) DALI que no están en el catálogo: {codigos}"
                        f"{'…' if len(no_encontrados) > 15 else ''}.", "WARN")
                for a in (r.get("avisos") or [])[:10]:
                    log(f"    ⚠ {a}", "WARN")
        except Exception as err:  # noqa: BLE001
            log(f"  ⚠ Asignaciones locales: fallo al enviarlas ({err}); se intentará la próxima vez.", "WARN")
        return enviadas

    def _enviar_precios_periodo(self, cliente, cache, ruta_local):
        """(24 dic 2026) Envía los precios con fechas que esperan (app/comun/precios_periodo.py) y, si la web ha cambiado
        alguno hoy (una oferta que ya vale), lo baja al Excel. Devuelve cuántos se han enviado. Nunca para el envío de lo
        demás: si falla, se dice en la consola y se reintenta la próxima vez."""
        log = self.log_consola
        recursos = os.path.dirname(ruta_local)
        enviados = cambiados = 0
        try:
            for archivo, filas in PP.envios(PP.leer_pendientes(recursos)):
                try:
                    r = cliente.precios_periodo(filas, archivo)
                except W.ErrorWeb as e:
                    if e.codigo == 400:             # no lo aceptará nunca: que no se quede atascado
                        PP.quitar_pendientes(recursos, filas)
                        log(f"  ⚠ Precios con fechas de {archivo or 'la Consola'}: la web no los acepta ({e}). No se "
                            "volverán a enviar: revisa la tarifa y vuelve a hacerla.", "WARN")
                        continue
                    motivo = "necesita la web v1.22.26" if e.codigo == 404 else e
                    log(f"  ⚠ Precios con fechas: {len(filas)} sin enviar a Catálogo Asignaciones ({motivo}); saldrán "
                        "con el próximo envío.", "WARN")
                    break
                PP.quitar_pendientes(recursos, filas)
                enviados += len(filas)
                cambiados += int(r.get("cambiados") or 0)
                futuras = int(r.get("futuras") or 0)
                log(f"  ⬆ Precios con fechas: {len(filas)} enviado(s) a Catálogo Asignaciones"
                    + (f"; {futuras} empieza(n) más adelante y la web los pondrá ese día." if futuras else "."), "OK")
                for o in (r.get("omitidos") or [])[:20]:
                    log(f"    ⚠ DALI {o.get('codigo_dali')}: sin guardar, {o.get('motivo')}.", "WARN")
            if cambiados:
                cache.sincronizar(cliente)
                self._bajar_de_la_web(cache, ruta_local)
                cache.guardar()
        except Exception as e:  # noqa: BLE001
            log(f"  ⚠ Precios con fechas: fallo al enviarlos ({e}); se intentará la próxima vez.", "WARN")
        return enviados

    def _enviar_equivalencias_pendientes(self, carpeta_recursos, cliente=None):
        """(v10.4.56) Envía a Catálogo Asignaciones (POST /admin/catalogo/equivalencias/fijar) las equivalencias
        guardadas en el Excel desde la ventana «Equivalencias DALI → SAP» que aún no han llegado. Devuelve los códigos
        DALI que siguen pendientes. Nunca lanza: si falla, se dice en la consola y se reintenta la próxima vez."""
        from app.comun import equivalencias_tarifa as EQ
        log = self.log_consola
        pendientes = EQ.leer_pendientes(carpeta_recursos)
        if not pendientes:
            return set()
        if cliente is None:
            cliente = self._conectar_catalogo_web("guardar las equivalencias en Catálogo Asignaciones")
            if cliente is None:
                log(f"  ⚠ Equivalencias: {len(pendientes)} pendiente(s) de enviar a Catálogo Asignaciones; se "
                    "enviarán con el próximo envío.", "WARN")
                return set(pendientes)
        try:
            r = cliente.fijar_equivalencias(EQ.para_web(pendientes))
        except W.ErrorWeb as e:
            if e.codigo == 404:
                log("  ⚠ Equivalencias: Catálogo Asignaciones todavía no admite guardarlas desde la Consola (necesita "
                    "la web v1.20.94). Quedan en el Excel y se enviarán cuando se actualice.", "WARN")
            else:
                log(f"  ⚠ Equivalencias: no se han podido enviar a Catálogo Asignaciones ({e}); se enviarán con el "
                    "próximo envío.", "WARN")
            return set(pendientes)
        except Exception as e:  # noqa: BLE001
            log(f"  ⚠ Equivalencias: fallo inesperado al enviarlas a Catálogo Asignaciones ({e}).", "WARN")
            return set(pendientes)
        quedan = EQ.quitar_pendientes(carpeta_recursos, pendientes)
        n_no = int(r.get("no_encontrados_total") or 0)
        log(f"  ⬆ Equivalencias: {len(pendientes) - n_no} guardada(s) en Catálogo Asignaciones"
            + (f"; {n_no} código(s) DALI no están en la web." if n_no else "."), "OK")
        return set(quedan)

    def _quedarse_codigo_de_la_web(self, ruta_local, rechazados, local):
        """(19 nov 2026, petición de Víctor) La web no cambia un código de proveedor que ya tiene guardado y es
        distinto (irregular «codigo_proveedor_distinto»). Antes, el del Excel se volvía a enviar en cada envío y el
        aviso salía siempre, aunque ya se hubiera corregido en la web. Ahora se queda el de la web también en el
        catálogo local, y se dice una vez. Devuelve el catálogo local tal como queda."""
        log = self.log_consola
        try:
            with self._catalogo_lock:
                catalogo_local.escribir_campos(ruta_local, {cod: {"cod_prov": irr["antes"]}
                                                            for cod, irr in rechazados.items()})
        except PermissionError:
            for cod, irr in rechazados.items():
                log(f"    ⚠ DALI {cod}: {irr.get('detalle') or irr.get('tipo')} — catalogo-dali-completo.xlsx está "
                    "abierto en Excel: se corregirá la próxima vez.", "WARN")
            return local
        for cod, irr in rechazados.items():
            log(f"    ⬇ DALI {cod}: la web tiene el código de proveedor «{irr['antes']}» y no acepta «{irr.get('despues')}»: "
                f"se queda el de la web también en el catálogo local. Si el bueno es «{irr.get('despues')}», "
                "cámbialo en la ficha del artículo en Catálogo Asignaciones.", "WARN")
        return W.leer_catalogo_local(ruta_local)

    def _traer_cambios_web(self, motivo):
        """(13 nov 2026) Al empezar las acciones que escriben datos SAP, precio o código de proveedor (3, 4 y 8): baja
        al Excel lo cambiado en la web, para trabajar ya con ello. Síncrono (se llama desde el hilo de la acción).
        Sin conexión o sin credenciales, la acción sigue igual: el envío de después tampoco pisa lo de la web."""
        carpeta = self._carpeta_proyecto.get().strip()
        ruta_local = os.path.join(carpeta, FOLDER_RECURSOS, "catalogo-dali-completo.xlsx") if carpeta else ""
        if not ruta_local or not os.path.isfile(ruta_local):
            return
        que = f"traer lo cambiado en la web antes de {motivo}"
        while True:
            try:
                with self._lock_cache_web():
                    self.log_consola(f"Catálogo Asignaciones: trayendo lo cambiado en la web antes de {motivo}...",
                                     "INFO")
                    cliente = self._conectar_catalogo_web(que)
                    if cliente is None:
                        return
                    cache = W.Cache().cargar()
                    cache.sincronizar(cliente)
                    self._bajar_de_la_web(cache, ruta_local)
                    cache.guardar()
                return
            except W.ErrorWeb as e:
                self.log_consola(f"Catálogo Asignaciones: {e}. Se sigue sin traer lo de la web (se traerá la "
                                 "próxima vez).", "WARN")
                if self._web_no_disponible(e, que):
                    continue
                return
            except Exception as e:  # noqa: BLE001 — que la acción siga aunque falle esto
                self.log_consola(f"Catálogo Asignaciones: no se ha podido traer lo cambiado en la web ({e}).", "WARN")
                return

    def _publicar_catalogo_web_una_vez(self, motivo, archivo):
        with self._lock_cache_web():
            while self._publicar_catalogo_web_una_vez_impl(motivo, archivo) == "reintentar":
                pass

    def _publicar_catalogo_web_una_vez_impl(self, motivo, archivo):
        log = self.log_consola
        carpeta = self._carpeta_proyecto.get().strip()
        ruta_local = os.path.join(carpeta, FOLDER_RECURSOS, "catalogo-dali-completo.xlsx") if carpeta else ""
        if not ruta_local or not os.path.isfile(ruta_local):
            return

        que = "enviar a la web los cambios de la Consola"
        cliente = self._conectar_catalogo_web(que)
        if cliente is None:
            return
        log("Catálogo Asignaciones: comprobando qué ha cambiado...", "INFO")

        try:
            cache = W.Cache().cargar()
            primera_vez = cache.hasta is None
            if primera_vez:
                log("  Primera vez en este equipo: se descarga una copia del catálogo de la web "
                    "(solo esta vez; después, solo lo que cambie).", "INFO")
            n = cache.sincronizar(cliente)
            if not primera_vez and n:
                log(f"  {n} artículo(s) cambiado(s) en la web desde la última vez.", "INFO")

            # (13 nov 2026) Lo que gana la web baja antes al Excel: lo que queda distinto es lo que sube
            local, fus = self._bajar_de_la_web(cache, ruta_local)
            # (v10.4.32) La columna «Conversión DALI - SAP»: se junta con la de la web (manda la web).
            self._sincronizar_equivalencias(cliente, ruta_local)
            dif = W.calcular_diferencias(local, cache.articulos, cache.publicado_hasta, cache.protegidos)
            W.quitar_campos(dif, fus["bajar"])  # no bajó (Excel abierto): tampoco se sube, para no pisar la web
            if not any(dif.values()):
                cache.guardar()
                enviados = self._enviar_precios_periodo(cliente, cache, ruta_local)
                enviados += self._enviar_asignaciones_locales(cliente, ruta_local)
                if not enviados:
                    log("  └ La web ya coincide con el catálogo local: no hay nada que enviar.", "OK")
                return

            # (19 nov 2026, decisión de Víctor) Cambios de nombre del proveedor en DALI: la web lo renombra en vez de
            # dar de alta otro y vaciar sus precios.
            renombres = renombres_proveedor.detectar(
                {cod: art.get("proveedor") for cod, art in cache.articulos.items()},
                {cod: art.get("proveedor") for cod, art in local.items()})
            for r_ in renombres:
                log(f"  ↻ Proveedor renombrado en DALI: «{r_['antes']}» → «{r_['despues']}» ({r_['articulos']} artículo(s)): "
                    "se renombra en la web, sin crear otro ni vaciar precios.", "INFO")

            simulaciones = {}
            for grupo in W.GRUPOS:
                filas = W.filas_para_enviar(dif, grupo, incluir_editados=True)
                if filas:
                    simulaciones[grupo] = W.enviar_grupo(cliente, grupo, filas, simular=True, archivo=archivo,
                                                         sincronizado_desde=cache.publicado_hasta,
                                                         renombres=renombres)

            aplicar, _ = self._ejecutar_en_hilo_principal_y_esperar(
                lambda: ventana_publicar_catalogo.pedir_confirmacion(self, dif, simulaciones, motivo))
            incluir_editados = True       # lo que ganaba la web ya ha bajado al Excel: lo que queda es de la Consola
            if not aplicar:
                cache.guardar()
                log("  └ No se ha enviado nada a la web («Ahora no»): los cambios saldrán la próxima vez.", "WARN")
                return

            rechazados = {}                           # código de proveedor que la web no acepta: {dali: irregular}
            sin_renombrar = set()                     # cambios de nombre que la web no pudo hacer (nombre ya cogido)
            for grupo in W.GRUPOS:                    # en orden: altas (accion2), SAP (accion3), precios (accion4)
                filas = W.filas_para_enviar(dif, grupo, incluir_editados)
                if not filas:
                    continue
                r = W.enviar_grupo(cliente, grupo, filas, simular=False, archivo=archivo,
                                   sincronizado_desde=cache.publicado_hasta, renombres=renombres)
                res = r["resumen"]
                # (v10.4.44) Lo que la web ya tenía igual no vuelve en «cambios»: se apunta en la copia de la web
                corregidos = W.anotar_sin_cambios(cache, grupo, filas, r)
                if corregidos:
                    log(f"  {W.NOMBRE_GRUPO[grupo]}: {len(corregidos)} artículo(s) ya estaban así en la web "
                        "(se pone al día la copia de la web de este PC).", "INFO")
                log(f"  {W.NOMBRE_GRUPO[grupo]}: {res['nuevos']} alta(s), {res['cambiados']} cambiado(s), "
                    f"{res['irregulares']} sin aplicar.", "OK" if not res["irregulares"] else "WARN")
                for aviso in list(dict.fromkeys(r.get("avisos") or []))[:20]:   # (19 nov 2026) lo que dice la web
                    log(f"    · {aviso}", "INFO")
                nuevos = {d["codigo_dali"] for d in dif["accion2"] if d["nuevo"]}
                for irr in r["irregulares"]:
                    if irr.get("tipo") == "no_existe" and irr.get("codigo_dali") in nuevos:
                        continue
                    if irr.get("tipo") == "renombre_proveedor_duplicado":
                        sin_renombrar.add(renombres_proveedor.normal(irr.get("antes")))
                    if irr.get("tipo") == "codigo_proveedor_distinto" and irr.get("antes"):
                        rechazados[irr.get("codigo_dali")] = irr        # se arregla abajo, en el catálogo local
                        continue
                    log(f"    ⚠ DALI {irr.get('codigo_dali')}: {irr.get('detalle') or irr.get('tipo')} "
                        "— corrígelo para que la web y el catálogo local coincidan.", "WARN")
            if rechazados:
                local = self._quedarse_codigo_de_la_web(ruta_local, rechazados, local)
            renombrados = [x for x in renombres if renombres_proveedor.normal(x["antes"]) not in sin_renombrar]
            if renombrados:                           # la web los ha renombrado: la copia local de la web, igual
                renombres_proveedor.aplicar_a(cache.articulos, renombrados)

            W.actualizar_protegidos(cache, dif, incluir_editados)
            cache.sincronizar(cliente)                # trae lo recién aplicado
            cache.publicado_hasta = cache.hasta
            restantes = W.calcular_diferencias(local, cache.articulos, cache.publicado_hasta, cache.protegidos)
            W.actualizar_protegidos(cache, restantes, incluir_editados=True)
            W.acordar(cache, local)
            cache.guardar()
            self._enviar_precios_periodo(cliente, cache, ruta_local)   # después de los lotes: ya están las altas
            self._enviar_asignaciones_locales(cliente, ruta_local)     # (30 dic 2026) tarifas de algunos hoteles
            pendientes = {g: len(v) for g, v in restantes.items() if v}
            if pendientes:
                detalle = ", ".join(f"{W.NOMBRE_GRUPO[g]}: {n}" for g, n in pendientes.items())
                log(f"  └ Catálogo Asignaciones actualizado. Siguen distintos de la web: {detalle} "
                    "(irregulares que la web no aplica: revísalos).", "WARN")
                for linea in W.lineas_distintos(restantes):   # (v10.4.42) cuáles y en qué campo
                    log(f"    · {linea}", "WARN")
            else:
                log("  └ Catálogo Asignaciones actualizado: la web y el catálogo local coinciden.", "OK")
        except W.ErrorWeb as e:
            log(f"Catálogo Asignaciones: {e}. Los cambios que falten saldrán la próxima vez.",
                "ERROR" if e.codigo == 403 else "WARN")
            if self._web_no_disponible(e, que):
                return "reintentar"
