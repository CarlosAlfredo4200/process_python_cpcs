
import errno
import json
import stat
import shlex
import hashlib

from pathlib import Path
from datetime import datetime
from getpass import getpass
from uuid import uuid4


# ==========================================
# CONFIGURACION
# ==========================================

BASE = Path(__file__).resolve().parent

RESPALDOS = BASE / "respaldos" / "aplicaciones"
LOGS = BASE / "logs"

RUTA_APLICACIONES = "/Applications"

CUARENTENA = "/Applications/.CPCS_Cuarentena"

PROTEGIDAS = {
    "Google Chrome.app",
    "Keynote.app",
    "Numbers.app",
    "Pages.app",
    "Safari.app"
}

AUTORIZADAS = {
    "WhatsApp.app",
    "iMovie.app"
}

REVISION = {
    "GarageBand.app"
}


# ==========================================
# FUNCIONES GENERALES
# ==========================================

def registrar(accion, datos):

    LOGS.mkdir(exist_ok=True)

    registro = {
        "fecha": datetime.now().isoformat(),
        "accion": accion,
        **datos
    }

    with open(
        LOGS / "aplicaciones.jsonl",
        "a",
        encoding="utf-8"
    ) as archivo:

        archivo.write(
            json.dumps(
                registro,
                ensure_ascii=False
            ) + "\n"
        )


def ejecutar(ssh, comando, password=None):

    if password is not None:

        comando = (
            "sudo -S -p '' /bin/sh -c "
            + shlex.quote(comando)
            + " 2>&1"
        )

    else:
        comando += " 2>&1"

    stdin, stdout, stderr = ssh.exec_command(
        comando,
        timeout=900
    )

    if password is not None:
        stdin.write(password + "\n")
        stdin.flush()

    stdin.channel.shutdown_write()

    resultado = stdout.read().decode(
        "utf-8", errors="replace"
    )

    codigo = stdout.channel.recv_exit_status()

    if codigo != 0:
        raise RuntimeError(
            resultado.strip()
            or f"Codigo de salida: {codigo}"
        )

    return resultado.strip()


def hash_local(ruta):

    resumen = hashlib.sha256()

    with open(ruta, "rb") as archivo:

        for bloque in iter(
            lambda: archivo.read(1024 * 1024),
            b""
        ):
            resumen.update(bloque)

    return resumen.hexdigest()


def existe(sftp, ruta):

    try:
        sftp.lstat(ruta)
        return True

    except OSError as error:

        if error.errno == errno.ENOENT:
            return False

        raise


def clasificar(nombre):

    if nombre in PROTEGIDAS:
        return "PROTEGIDA"

    if nombre in AUTORIZADAS:
        return "AUTORIZADA PARA RETIRAR"

    return "PENDIENTE DE REVISION"


# ==========================================
# INVENTARIO DE APLICACIONES
# ==========================================

def listar_aplicaciones(ssh):

    aplicaciones = []

    with ssh.open_sftp() as sftp:

        for elemento in sftp.listdir_attr(
            RUTA_APLICACIONES
        ):

            if not elemento.filename.endswith(".app"):
                continue

            if not stat.S_ISDIR(elemento.st_mode):
                continue

            aplicaciones.append(
                elemento.filename
            )

    return sorted(
        aplicaciones,
        key=str.lower
    )


def mostrar_aplicaciones(ssh):

    aplicaciones = listar_aplicaciones(ssh)

    print("\nAPLICACIONES INSTALADAS")
    print("=" * 65)

    for numero, nombre in enumerate(
        aplicaciones, start=1
    ):

        print(
            f"{numero}. {nombre} "
            f"| {clasificar(nombre)}"
        )

    print("=" * 65)
    print(f"Total: {len(aplicaciones)}")

    return aplicaciones


def detalles_aplicaciones(ssh):

    aplicaciones = listar_aplicaciones(ssh)

    for nombre in aplicaciones:

        ruta = f"/Applications/{nombre}"
        ruta_q = shlex.quote(ruta)

        plist = shlex.quote(
            ruta + "/Contents/Info.plist"
        )

        print("\n" + "-" * 60)
        print(nombre)
        print(f"Estado: {clasificar(nombre)}")

        try:

            tamano = ejecutar(
                ssh,
                f"du -sh {ruta_q}"
            )

            print(f"Tamano: {tamano}")

        except Exception as error:

            print(f"Tamano no disponible: {error}")

        try:

            version = ejecutar(
                ssh,
                "/usr/libexec/PlistBuddy "
                "-c 'Print CFBundleShortVersionString' "
                + plist
            )

            print(f"Version: {version}")

        except Exception:

            print("Version no disponible")


# ==========================================
# SELECCION DE APLICACIONES
# ==========================================

def seleccionar(aplicaciones):

    if not aplicaciones:

        print("No hay aplicaciones disponibles.")
        return []

    for i, nombre in enumerate(
        aplicaciones, start=1
    ):
        print(f"{i}. {nombre}")

    entrada = input(
        "\nNumeros separados por coma "
        "o 0 para cancelar: "
    ).strip()

    if entrada == "0":
        return []

    try:

        indices = sorted({
            int(x.strip()) - 1
            for x in entrada.split(",")
        })

        if any(
            i < 0 or i >= len(aplicaciones)
            for i in indices
        ):
            raise ValueError()

        return [
            aplicaciones[i]
            for i in indices
        ]

    except ValueError:

        print("Seleccion invalida.")
        return []


# ==========================================
# RESPALDAR APLICACION
# ==========================================

def respaldar_aplicacion(ssh, nombre, ip):

    if nombre not in AUTORIZADAS:
        raise ValueError(
            "Aplicacion no autorizada."
        )

    origen = f"/Applications/{nombre}"

    lote = (
        datetime.now().strftime(
            "%Y%m%d_%H%M%S"
        )
        + "_" + uuid4().hex[:8]
    )

    carpeta = (
        RESPALDOS
        / ip.replace(".", "_")
        / lote
    )

    carpeta.mkdir(
        parents=True,
        exist_ok=False
    )

    respaldo = carpeta / (
        nombre + ".zip"
    )

    temporal = ejecutar(
        ssh,
        "/usr/bin/mktemp -d "
        "/tmp/cpcs_app.XXXXXXXX"
    )

    if not temporal.startswith(
        "/tmp/cpcs_app."
    ):
        raise ValueError(
            "Ruta temporal inesperada."
        )

    archivo_remoto = temporal + "/app.zip"

    origen_q = shlex.quote(origen)
    remoto_q = shlex.quote(archivo_remoto)

    try:

        print(f"\nComprimiendo {nombre}...")

        ejecutar(
            ssh,
            f"test -d {origen_q} && "
            f"test ! -L {origen_q} && "
            "/usr/bin/ditto -c -k "
            "--sequesterRsrc --keepParent "
            f"{origen_q} {remoto_q}"
        )

        print("Descargando respaldo...")

        with ssh.open_sftp() as sftp:

            sftp.get(
                archivo_remoto,
                str(respaldo)
            )

        sha_remoto = ejecutar(
            ssh,
            f"/usr/bin/shasum -a 256 {remoto_q}"
        ).split()[0]

        sha_local = hash_local(respaldo)

        if sha_local != sha_remoto:

            raise ValueError(
                "Error de integridad del respaldo."
            )

        datos = {
            "equipo": ip,
            "aplicacion": nombre,
            "origen": origen,
            "respaldo": str(respaldo.resolve()),
            "sha256": sha_local
        }

        registrar(
            "respaldo_aplicacion_verificado",
            datos
        )

        print("Respaldo verificado.")
        print(respaldo)

        return datos

    finally:

        try:

            ejecutar(
                ssh,
                f"/bin/rm -f {remoto_q}; "
                f"/bin/rmdir "
                f"{shlex.quote(temporal)}"
            )

        except Exception as error:

            print(
                "No se pudo limpiar el temporal:",
                error
            )


# ==========================================
# PROTEGER CUARENTENA
# ==========================================

def preparar_cuarentena(ssh, password):

    ruta = shlex.quote(CUARENTENA)

    ejecutar(
        ssh,
        f"""
        set -e

        if [ ! -e {ruta} ] && [ ! -L {ruta} ]; then
            /bin/mkdir -m 700 {ruta}
        fi

        test -d {ruta}
        test ! -L {ruta}

        test "$(/usr/bin/stat -f %u {ruta})" = "0"

        /bin/chmod 700 {ruta}
        """,
        password
    )


# ==========================================
# RETIRAR APLICACIONES
# ==========================================

def retirar_aplicaciones(ssh, ip):

    instaladas = listar_aplicaciones(ssh)

    candidatas = [
        nombre for nombre in instaladas
        if nombre in AUTORIZADAS
    ]

    print("\nAPLICACIONES AUTORIZADAS")

    seleccion = seleccionar(candidatas)

    if not seleccion:
        return

    print("\nSIMULACION DE RETIRO")

    for nombre in seleccion:
        print(f"- {nombre}")

    print(
        "\nSe creara un respaldo en Windows "
        "y se trasladara la aplicacion "
        "a cuarentena."
    )

    print(
        "Las aplicaciones deben estar cerradas "
        "en todas las sesiones del Mac."
    )

    confirmar = input(
        "\nEscriba RETIRAR para continuar: "
    ).strip().upper()

    if confirmar != "RETIRAR":
        print("Operacion cancelada.")
        return

    password = getpass(
        "Contrasena administrativa sudo: "
    )

    preparar_cuarentena(
        ssh, password
    )

    for nombre in seleccion:

        try:

            origen = f"/Applications/{nombre}"

            destino = (
                f"{CUARENTENA}/{nombre}"
            )

            origen_q = shlex.quote(origen)
            destino_q = shlex.quote(destino)

            # Verificar antes de respaldar.

            ejecutar(
                ssh,
                f"test -d {origen_q} && "
                f"test ! -L {origen_q} && "
                f"test ! -e {destino_q} && "
                f"test ! -L {destino_q}",
                password
            )

            datos = respaldar_aplicacion(
                ssh, nombre, ip
            )

            datos["cuarentena"] = destino

            registrar(
                "retiro_aplicacion_preparado",
                datos
            )

            ejecutar(
                ssh,
                f"""
                set -e

                test -d {origen_q}
                test ! -L {origen_q}
                test ! -e {destino_q}
                test ! -L {destino_q}

                /bin/mv -n {origen_q} {destino_q}

                test ! -e {origen_q}
                test -d {destino_q}
                """,
                password
            )

            registrar(
                "aplicacion_en_cuarentena",
                datos
            )

            print(
                f"OK: {nombre} retirada "
                "de /Applications."
            )

        except Exception as error:

            print(f"ERROR: {error}")

            registrar(
                "error_aplicacion",
                {
                    "equipo": ip,
                    "aplicacion": nombre,
                    "error": str(error)
                }
            )


# ==========================================
# CONSULTAR CUARENTENA
# ==========================================

def listar_cuarentena(ssh, password):

    ruta_q = shlex.quote(CUARENTENA)

    resultado = ejecutar(
        ssh,
        f"""
        set -e

        if [ ! -e {ruta_q} ]; then
            exit 0
        fi

        test -d {ruta_q}
        test ! -L {ruta_q}
        test "$(/usr/bin/stat -f %u {ruta_q})" = "0"

        /bin/ls -1 {ruta_q}
        """,
        password
    )

    return [
        nombre
        for nombre in resultado.splitlines()
        if nombre in AUTORIZADAS
    ]


def consultar_cuarentena(ssh):

    password = getpass(
        "Contrasena administrativa sudo: "
    )

    aplicaciones = listar_cuarentena(
        ssh, password
    )

    print("\nAPLICACIONES EN CUARENTENA")

    if not aplicaciones:
        print("No hay aplicaciones autorizadas.")
        return

    for nombre in aplicaciones:
        print(f"- {nombre}")


# ==========================================
# RESTAURAR APLICACIONES
# ==========================================

def restaurar_aplicaciones(ssh, ip):

    password = getpass(
        "Contrasena administrativa sudo: "
    )

    aplicaciones = listar_cuarentena(
        ssh, password
    )

    seleccion = seleccionar(aplicaciones)

    if not seleccion:
        return

    confirmar = input(
        "\nEscriba RESTAURAR: "
    ).strip().upper()

    if confirmar != "RESTAURAR":
        return

    for nombre in seleccion:

        origen = shlex.quote(
            f"{CUARENTENA}/{nombre}"
        )

        destino = shlex.quote(
            f"/Applications/{nombre}"
        )

        try:

            ejecutar(
                ssh,
                f"""
                set -e

                test -d {origen}
                test ! -L {origen}
                test ! -e {destino}
                test ! -L {destino}

                /bin/mv -n {origen} {destino}

                test -d {destino}
                test ! -e {origen}
                """,
                password
            )

            registrar(
                "aplicacion_restaurada",
                {
                    "equipo": ip,
                    "aplicacion": nombre
                }
            )

            print(f"OK: {nombre} restaurada.")

        except Exception as error:

            print(f"ERROR: {error}")


# ==========================================
# CONSULTAR RESPALDOS
# ==========================================

def consultar_respaldos(ip):

    carpeta = (
        RESPALDOS / ip.replace(".", "_")
    )

    if not carpeta.exists():

        print("No hay respaldos.")
        return

    print("\nRESPALDOS DE APLICACIONES")

    for archivo in carpeta.rglob("*.zip"):

        print("\n" + str(archivo))

        print(
            f"Tamano: "
            f"{archivo.stat().st_size / 1024**2:.2f} MB"
        )

        print(
            f"SHA256 actual: {hash_local(archivo)}"
        )


# ==========================================
# MENU PRINCIPAL
# ==========================================

def menu_aplicaciones(ssh, ip):

    while True:

        print("\n" + "=" * 60)
        print("    CPCS - ADMINISTRACION DE APLICACIONES")
        print("=" * 60)

        print("1. Listar aplicaciones")
        print("2. Versiones y tamanos")
        print("3. Retirar aplicaciones autorizadas")
        print("4. Consultar cuarentena")
        print("5. Restaurar aplicaciones")
        print("6. Consultar respaldos en Windows")
        print("7. Consultar aplicaciones protegidas")
        print("0. Regresar")

        opcion = input(
            "\nSeleccione una opcion: "
        ).strip()

        try:

            if opcion == "0":
                break

            elif opcion == "1":
                mostrar_aplicaciones(ssh)

            elif opcion == "2":
                detalles_aplicaciones(ssh)

            elif opcion == "3":
                retirar_aplicaciones(ssh, ip)

            elif opcion == "4":
                consultar_cuarentena(ssh)

            elif opcion == "5":
                restaurar_aplicaciones(ssh, ip)

            elif opcion == "6":
                consultar_respaldos(ip)

            elif opcion == "7":

                print("\nAPLICACIONES PROTEGIDAS")

                for nombre in sorted(PROTEGIDAS):
                    print(f"- {nombre}")

            else:
                print("Opcion invalida.")

        except Exception as error:

            print(f"ERROR: {error}")
