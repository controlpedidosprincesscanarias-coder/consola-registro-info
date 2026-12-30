# -*- coding: utf-8 -*-
"""
actualizaciones.py
Actualización automática de TARIFA_Finder.exe desde las Releases de GitHub (nov 2026), igual en
espíritu que el Organizador Princess. Sin tkinter: se puede probar con tests/test_actualizaciones.py.

Cómo funciona (cada compañero tiene su propia copia del .exe en su PC):
  1. Al arrancar se consulta, sin iniciar sesión, la última Release PUBLICADA del repositorio
     (los borradores no salen en /releases/latest, así que no llegan a nadie hasta «Publish release»).
  2. Si su versión es mayor que APP_VERSION, la interfaz avisa (app/ui/ventana_actualizacion.py).
  3. «Actualizar ahora»: se descarga TARIFA_Finder.exe a la MISMA carpeta que el .exe actual
     («<nombre>.nuevo.exe»), se comprueba su SHA-256 con el .sha256 publicado (si no coincide, se
     borra y no se toca nada) y se sustituye: el .exe en uso se renombra a «<nombre>.anterior.exe»
     (Windows deja renombrar un .exe abierto), el nuevo ocupa su sitio, se abre y se cierra el viejo.
     En una unidad de red Windows NO deja renombrarlo abierto ([WinError 32], visto el 13 nov 2026 al
     pasar de la 10.2.50 a la 10.2.54): entonces `sustituir_exe` lanza ExeEnUso sin haber tocado nada y
     `sustituir_al_cerrar` deja un pequeño .cmd en %TEMP% que espera a que se cierre la Consola, pone
     el nuevo en su sitio, la vuelve a abrir y se borra solo.
  4. En el arranque siguiente se borran los restos (.anterior.exe / .nuevo.exe).
tarifa_config.json (carpeta del proyecto y contraseña cifrada) está junto al .exe y no se toca.
Solo se actualiza el .exe compilado; ejecutando «python tarifa_app.py» nunca.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación son de
Víctor Alejandro Martín Andrade (VAMA).
"""
import hashlib
import json
import ntpath
import os
import re
import socket
import ssl
import subprocess
import sys
import tempfile
import urllib.error
import urllib.request

REPO = "controlpedidosprincesscanarias-coder/consola-registro-info"
API_ULTIMA = f"https://api.github.com/repos/{REPO}/releases/latest"
API_ETIQUETA = f"https://api.github.com/repos/{REPO}/releases/tags/{{}}"   # (nov 2026) notas de una versión
URL_VERSIONES = f"https://github.com/{REPO}/releases"
NOMBRE_ASSET = "TARIFA_Finder.exe"
USER_AGENT = "ConsolaRegistroInfo"
TAMANO_MAXIMO = 300 * 1024 * 1024          # un .exe de más de 300 MB no es nuestro


def numeros(version):
    """«v 10.2.38» / «v10.2.38» / «10.2.38» → (10, 2, 38)."""
    return tuple(int(n) for n in re.findall(r"\d+", str(version or "")))


def es_mas_nueva(remota, local):
    r, l = numeros(remota), numeros(local)
    return bool(r) and r > l


def ssl_ctx():
    """Verificación de certificados con el almacén del sistema (en Windows, también el de un proxy
    corporativo con inspección SSL). Nunca sin verificar: de ahí se baja un .exe que se ejecuta."""
    ctx = ssl.create_default_context()
    ctx.load_default_certs()
    return ctx


# ── (30 dic 2026) Conexión con GitHub ────────────────────────────────────────────────────────────────
# Caso real: en un PC de la oficina el navegador abría GitHub, pero la Consola decía «No se pudo comprobar si hay
# versión nueva (URLError)», sin el motivo. Ahora: se dice el motivo exacto (motivo_red), se reintenta esperando más
# (ESPERAS) y, en Windows, se prueba por último a través de la conexión de Windows (PowerShell), que usa el mismo
# proxy que el navegador, también si se configura con un script automático. Lo que se descarga se sigue comprobando
# con su SHA-256: la vía de Windows no cambia la seguridad.
ESPERAS = (15, 40)                      # segundos: primer intento y reintento
CREATE_NO_WINDOW = 0x08000000           # PowerShell sin ventana negra
_URL_SEGURA = re.compile(r"^https://[A-Za-z0-9.\-]+(/[A-Za-z0-9._~%/+=?&:\-]*)?$")


class ErrorRed(OSError):
    """No se ha podido llegar a GitHub ni directamente ni a través de Windows. `directo` y `windows` son los
    motivos de cada intento (texto para el usuario)."""

    def __init__(self, directo, windows):
        super().__init__(f"{directo}; a través de Windows: {windows}")
        self.directo, self.windows = directo, windows


def motivo_red(e):
    """El motivo de un fallo de red en castellano, para la consola."""
    if isinstance(e, ErrorRed):
        return f"directamente: {e.directo}; a través de Windows: {e.windows}"
    if isinstance(e, urllib.error.HTTPError):
        return "el proxy de la oficina pide usuario y contraseña" if e.code == 407 else f"GitHub responde {e.code}"
    r = getattr(e, "reason", None) or e
    texto = str(r)
    if isinstance(r, (TimeoutError, socket.timeout)) or "timed out" in texto.lower():
        return "GitHub ha tardado demasiado en responder (tiempo agotado)"
    if isinstance(r, ssl.SSLError):
        return ("certificado no reconocido: puede que el proxy o el antivirus de la oficina revisen las conexiones "
                f"({texto})")
    if isinstance(r, socket.gaierror):
        return "no se encuentra la dirección de GitHub (DNS)"
    if isinstance(r, (ConnectionRefusedError, ConnectionResetError, ConnectionAbortedError)):
        return f"la conexión se ha cortado: cortafuegos, antivirus o proxy ({texto})"
    if "407" in texto or "proxy authentication" in texto.lower():
        return "el proxy de la oficina pide usuario y contraseña"
    if "tunnel connection failed" in texto.lower():
        return f"el proxy de la oficina no deja pasar la conexión ({texto})"
    return f"{type(r).__name__}: {texto}" if texto else type(r).__name__


def proxy_de_windows():
    """Cómo tiene Windows el proxy de este usuario (para el registro de errores). '' fuera de Windows."""
    if os.name != "nt":
        return ""
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                            r"Software\Microsoft\Windows\CurrentVersion\Internet Settings") as k:
            def leer(nombre):
                try:
                    return winreg.QueryValueEx(k, nombre)[0]
                except OSError:
                    return None
            partes = []
            if leer("AutoConfigURL"):
                partes.append(f"script automático {leer('AutoConfigURL')}")
            if leer("ProxyEnable") and leer("ProxyServer"):
                partes.append(f"proxy {leer('ProxyServer')}")
            return "Proxy de Windows: " + (", ".join(partes) if partes else "ninguno")
    except Exception as e:  # noqa: BLE001 — solo es información para el registro
        return f"Proxy de Windows: no se ha podido leer ({e})"


class _Respuesta:
    """Lo que devuelve la vía de Windows: un archivo temporal que se lee como la respuesta de urllib y se borra
    al cerrarlo."""

    def __init__(self, ruta):
        self._ruta = ruta
        self._f = open(ruta, "rb")
        self.headers = {"Content-Length": str(os.path.getsize(ruta))}

    def read(self, n=-1):
        return self._f.read(n)

    def close(self):
        self._f.close()
        try:
            os.remove(self._ruta)
        except OSError:
            pass

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        self.close()


def _por_windows(url, accept=None, timeout=120):
    """Descarga `url` con PowerShell (la conexión de Windows: su proxy, también por script automático, y las
    credenciales del usuario). Devuelve una _Respuesta; lanza OSError con el motivo si falla."""
    if not _URL_SEGURA.match(url):
        raise OSError("dirección no válida")
    fd, ruta = tempfile.mkstemp(prefix="consola_descarga_", suffix=".tmp")
    os.close(fd)
    comillas = lambda t: "'" + str(t).replace("'", "''") + "'"  # noqa: E731
    cabeceras = f" -Headers @{{'Accept'={comillas(accept)}}}" if accept else ""
    orden = ("$ProgressPreference='SilentlyContinue'; $ErrorActionPreference='Stop'; "
             "[Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12; "
             "[Net.WebRequest]::DefaultWebProxy.Credentials=[Net.CredentialCache]::DefaultNetworkCredentials; "
             f"Invoke-WebRequest -UseBasicParsing -Uri {comillas(url)} -OutFile {comillas(ruta)} "
             f"-UserAgent {comillas(USER_AGENT)}{cabeceras}")
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
                            "-Command", orden], capture_output=True, text=True, timeout=timeout,
                           creationflags=CREATE_NO_WINDOW if os.name == "nt" else 0)
    except (OSError, subprocess.TimeoutExpired) as e:
        os.remove(ruta)
        raise OSError(f"PowerShell no ha podido descargarlo ({type(e).__name__})") from e
    if r.returncode != 0 or not os.path.getsize(ruta):
        os.remove(ruta)
        error = [l.strip() for l in (r.stderr or r.stdout or "").splitlines() if l.strip()]
        raise OSError(error[0][:300] if error else f"PowerShell terminó con el código {r.returncode}")
    return _Respuesta(ruta)


def _pedir(url, accept=None, esperas=ESPERAS, por_windows=None):
    """Abre `url` con urllib, reintentando con más espera; si no llega y estamos en Windows, a través de Windows.
    Un error HTTP (404, 403…) se lanza tal cual: GitHub ha respondido, así que la conexión funciona."""
    por_windows = (os.name == "nt") if por_windows is None else por_windows
    cabeceras = {"User-Agent": USER_AGENT}
    if accept:
        cabeceras["Accept"] = accept
    ultimo = None
    for espera in esperas:
        try:
            return urllib.request.urlopen(urllib.request.Request(url, headers=cabeceras), timeout=espera,
                                          context=ssl_ctx())
        except urllib.error.HTTPError:
            raise
        except OSError as e:            # URLError, tiempo agotado, conexión cortada…
            ultimo = e
    if not por_windows:
        raise ultimo
    try:
        return _por_windows(url, accept, timeout=max(esperas) * 3)
    except OSError as e:
        raise ErrorRed(motivo_red(ultimo), str(e)) from ultimo


def datos_release(release):
    """Del JSON de /releases/latest, lo que hace falta: versión, notas y URLs del .exe y su .sha256.
    Devuelve None si la Release no trae el .exe o es un borrador / prerelease."""
    if not isinstance(release, dict) or release.get("draft") or release.get("prerelease"):
        return None
    assets = {a.get("name"): a for a in release.get("assets") or [] if isinstance(a, dict)}
    exe = assets.get(NOMBRE_ASSET)
    if not exe or not exe.get("browser_download_url"):
        return None
    sha = assets.get(NOMBRE_ASSET + ".sha256")
    return {
        "version": ".".join(map(str, numeros(release.get("tag_name")))),
        "etiqueta": release.get("tag_name") or "",
        "titulo": release.get("name") or release.get("tag_name") or "",
        "notas": (release.get("body") or "").strip(),
        "url_exe": exe["browser_download_url"],
        "tamano": int(exe.get("size") or 0),
        "url_sha": sha.get("browser_download_url") if sha else None,
    }


def consultar_ultima(timeout=ESPERAS[0]):
    """La última Release publicada (datos_release) o None si aún no hay ninguna publicada (GitHub
    responde 404). Lanza la excepción de red en cualquier otro fallo."""
    try:
        with _pedir(API_ULTIMA, "application/vnd.github+json", esperas=(timeout, max(timeout, ESPERAS[-1]))) as resp:
            return datos_release(json.loads(resp.read().decode("utf-8")))
    except urllib.error.HTTPError as e:
        if e.code == 404:
            return None
        raise


def notas_de_version(version, timeout=10):
    """(nov 2026) Las notas de la Release de `version` («v 10.2.44» → etiqueta «v10.2.44»), para verlas al
    pulsar el número de versión. None si esa versión no tiene Release (404: p. ej. desde el código, o
    una versión que no se publicó). Lanza la excepción de red en cualquier otro fallo."""
    cifras = re.findall(r"\d+", str(version or ""))
    if not cifras:
        return None
    # Tal cual se escribió: «v 10.4.00» → «v10.4.00» (con «10.4.0» GitHub no la encuentra).
    etiqueta = "v" + ".".join(cifras)
    try:
        with _pedir(API_ETIQUETA.format(etiqueta), "application/vnd.github+json",
                    esperas=(timeout, max(timeout, ESPERAS[-1]))) as resp:
            release = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        if e.code == 404:
            return None
        raise
    return (release.get("body") or "").strip() if isinstance(release, dict) else None


def extraer_hash(texto, nombre=NOMBRE_ASSET):
    """SHA-256 (64 hex) para `nombre` en un .sha256: «<hash>», «<hash>  <fichero>» o «<hash> *<fichero>»."""
    lineas = [l.strip() for l in (texto or "").splitlines() if l.strip()]
    for l in lineas:
        m = re.match(r"^([0-9a-fA-F]{64})(?:\s+\*?(.+))?$", l)
        if m and (not m.group(2) or os.path.basename(m.group(2).strip()) == nombre):
            return m.group(1).lower()
    return None


def rutas(ruta_exe):
    """(nuevo, anterior) junto al .exe actual: «X.nuevo.exe» y «X.anterior.exe»."""
    base, ext = os.path.splitext(ruta_exe)
    return base + ".nuevo" + (ext or ".exe"), base + ".anterior" + (ext or ".exe")


def puede_actualizarse():
    """Solo el .exe compilado y si se puede escribir en su carpeta."""
    if not getattr(sys, "frozen", False):
        return False
    return os.access(os.path.dirname(os.path.abspath(sys.executable)), os.W_OK)


def limpiar_restos(ruta_exe):
    """Borra los restos de una actualización anterior («.anterior.exe» y «.nuevo.exe»). Nunca lanza.
    Devuelve (borrados, pendientes): nombres de archivo borrados y los que no se han podido borrar
    todavía (p. ej. la versión vieja aún se está cerrando; la interfaz lo reintenta)."""
    borrados, pendientes = [], []
    for r in rutas(ruta_exe):
        if not os.path.isfile(r):
            continue
        try:
            os.remove(r)
            borrados.append(os.path.basename(r))
        except OSError:
            pendientes.append(os.path.basename(r))
    return borrados, pendientes


def _abrir(url, timeout):
    """(30 dic 2026) Con reintento y, en Windows, a través de Windows si no llega directamente (_pedir)."""
    return _pedir(url, esperas=(timeout, timeout * 2))


def descargar_y_verificar(info, ruta_exe, progreso=None, abrir=_abrir):
    """Descarga el .exe de la Release junto al actual y comprueba su SHA-256. Devuelve la ruta del
    «.nuevo.exe». Si algo falla (sin .sha256, hash distinto, demasiado grande) lo borra y lanza
    RuntimeError con un mensaje para el usuario. `progreso(bytes, total)` se llama por trozos."""
    if not info.get("url_sha"):
        raise RuntimeError("La versión publicada no trae su .sha256: no se puede comprobar y no se instala.")
    with abrir(info["url_sha"], 20) as r:
        esperado = extraer_hash(r.read(65536).decode("utf-8", "ignore"))
    if not esperado:
        raise RuntimeError("No se ha podido leer el SHA-256 publicado.")
    nuevo, _ = rutas(ruta_exe)
    sha = hashlib.sha256()
    total = info.get("tamano") or 0
    hecho = 0
    try:
        with abrir(info["url_exe"], 120) as r, open(nuevo, "wb") as f:
            total = total or int(r.headers.get("Content-Length") or 0)
            while True:
                trozo = r.read(256 * 1024)
                if not trozo:
                    break
                hecho += len(trozo)
                if hecho > TAMANO_MAXIMO:
                    raise RuntimeError("El archivo descargado es demasiado grande.")
                f.write(trozo)
                sha.update(trozo)
                if progreso:
                    progreso(hecho, total)
        if sha.hexdigest() != esperado:
            raise RuntimeError("El archivo descargado no coincide con el SHA-256 publicado. Se ha borrado; "
                               "vuelve a intentarlo más tarde.")
    except BaseException:
        try:
            os.remove(nuevo)
        except OSError:
            pass
        raise
    return nuevo


class ExeEnUso(RuntimeError):
    """No se pudo renombrar el .exe en uso (pasa en las unidades de red). No se ha tocado nada:
    se puede terminar con sustituir_al_cerrar()."""


def sustituir_exe(ruta_nuevo, ruta_exe):
    """Pone el .exe nuevo en el sitio del actual (renombrando el actual a «.anterior.exe»).
    Si no se puede renombrar el actual, lanza ExeEnUso; si falla después, deja el actual como estaba
    y lanza RuntimeError."""
    _, anterior = rutas(ruta_exe)
    try:
        if os.path.exists(anterior):
            os.remove(anterior)
    except OSError:
        pass
    try:
        os.replace(ruta_exe, anterior)
    except OSError as e:
        raise ExeEnUso(f"No se pudo renombrar el programa actual: {e}")
    try:
        os.replace(ruta_nuevo, ruta_exe)
    except OSError as e:
        try:
            os.replace(anterior, ruta_exe)      # vuelta atrás: el actual sigue funcionando
        except OSError:
            pass
        raise RuntimeError(f"No se pudo colocar la versión nueva: {e}")


def _cmd(texto):
    """Ruta para un .cmd entre comillas: «%» se escribe «%%» (si no, cmd lo tomaría por una variable)."""
    return str(texto).replace("%", "%%")


def script_sustituir_al_cerrar(ruta_nuevo, ruta_exe, pid, espera_max=90, intentos=60):
    """Texto del .cmd que termina la actualización cuando el .exe no se puede renombrar abierto.

    1. Espera (hasta `espera_max` s) a que termine el proceso `pid` (la Consola actual).
    2. Mueve «.nuevo.exe» sobre el .exe, reintentando cada segundo hasta `intentos` veces (en el .exe de
       PyInstaller de un solo archivo, el proceso que lo arrancó lo suelta un instante después).
    3. Abre el .exe (el nuevo o, si no se pudo mover, el de siempre, para no dejar a nadie sin Consola).
    4. Se borra a sí mismo.
    Para esperar usa «ping» y no «timeout»: sin consola, «timeout» falla al momento y el bucle no esperaría."""
    carpeta = ntpath.dirname(ruta_exe)       # el .cmd solo se usa en Windows
    lineas = [
        "@echo off",
        "chcp 65001 >nul",
        "setlocal",
        f'set "NUEVO={_cmd(ruta_nuevo)}"',
        f'set "EXE={_cmd(ruta_exe)}"',
        "set /a N=0",
        ":esperar",
        f'tasklist /FI "PID eq {int(pid)}" /NH 2>nul | find " {int(pid)} " >nul',
        "if errorlevel 1 goto mover",
        "set /a N+=1",
        f"if %N% geq {int(espera_max)} goto mover",
        "ping -n 2 127.0.0.1 >nul",
        "goto esperar",
        ":mover",
        "set /a M=0",
        ":reintentar",
        'move /y "%NUEVO%" "%EXE%" >nul 2>&1',
        "if not errorlevel 1 goto abrir",
        "set /a M+=1",
        f"if %M% geq {int(intentos)} goto abrir",
        "ping -n 2 127.0.0.1 >nul",
        "goto reintentar",
        ":abrir",
        f'start "" /d "{_cmd(carpeta)}" "%EXE%"',
        '(goto) 2>nul & del "%~f0"',
        "",
    ]
    return "\r\n".join(lineas)


def sustituir_al_cerrar(ruta_nuevo, ruta_exe, pid=None, carpeta_temp=None, popen=None):
    """Deja el .cmd de script_sustituir_al_cerrar en %TEMP% y lo lanza oculto, sin esperar. Quien llama
    debe cerrar la Consola justo después. Devuelve la ruta del .cmd."""
    import tempfile
    pid = os.getpid() if pid is None else pid
    carpeta_temp = carpeta_temp or tempfile.gettempdir()
    script = os.path.join(carpeta_temp, f"actualizar_consola_{pid}.cmd")
    with open(script, "w", encoding="utf-8", newline="") as f:
        f.write(script_sustituir_al_cerrar(ruta_nuevo, ruta_exe, pid))
    flags = 0
    if sys.platform.startswith("win"):
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
    (popen or subprocess.Popen)(["cmd.exe", "/c", script], cwd=carpeta_temp, close_fds=True,
                                creationflags=flags, env=entorno_limpio())
    return script


def entorno_limpio(entorno=None):
    """Variables de entorno para abrir otro .exe de PyInstaller desde este: sin las internas del
    proceso actual (_PYI_*, _MEIPASS2), que harían que el nuevo usara la carpeta temporal del viejo,
    y con PYINSTALLER_RESET_ENVIRONMENT=1, que PyInstaller (6.9+) entiende como «arranque limpio»."""
    env = {k: v for k, v in (os.environ if entorno is None else entorno).items()
           if not k.startswith("_PYI") and k != "_MEIPASS2"}
    env["PYINSTALLER_RESET_ENVIRONMENT"] = "1"
    return env


def lanzar(ruta_exe):
    """Abre el .exe (ya sustituido) como proceso independiente."""
    flags = 0
    if sys.platform.startswith("win"):
        flags = getattr(subprocess, "DETACHED_PROCESS", 0) | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
    subprocess.Popen([ruta_exe], cwd=os.path.dirname(ruta_exe), close_fds=True, creationflags=flags,
                     env=entorno_limpio())
