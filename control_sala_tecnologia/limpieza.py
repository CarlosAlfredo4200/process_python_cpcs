
import errno
import stat
import json
import hashlib
import posixpath
import re

from pathlib import Path
from datetime import datetime
from uuid import uuid4


# ==========================================
# CONFIGURACION GENERAL
# ==========================================

BASE = Path(__file__).resolve().parent

RESPALDOS = BASE / "respaldos"
LOGS = BASE / "logs"

ARCHIVO_LOG = LOGS / "mantenimiento.jsonl"

CARPETAS = {
    "1": ("Descargas", "Downloads"),
    "2": ("Escritorio", "Desktop"),
    "3": ("Documentos", "Documents"),
    "4": ("Fotografias", "Pictures"),
    "5": ("Videos", "Movies"),
    "6": ("Musica", "Music")
}


# ==========================================
# FUNCIONES GENERALES
# ==========================================

def formato_tamano(tamano):

    for unidad in ["B", "KB", "MB", "GB", "TB"]:

        if tamano < 1024 or unidad == "TB":
            return f"{tamano:.2f} {unidad}"

        tamano /= 1024


def registrar(accion, datos):

    LOGS.mkdir(exist_ok=True)

    registro = {
        "fecha": datetime.now().isoformat(),
        "accion": accion,
        **datos
    }

    with ARCHIVO_LOG.open(
        "a", encoding="utf-8"
    ) as archivo:

        archivo.write(
            json.dumps(
                registro,
                ensure_ascii=False
            ) + "\n"
        )


def leer_registros():

    if not ARCHIVO_LOG.exists():
        return []

    registros = []

    with ARCHIVO_LOG.open(
        encoding="utf-8"
    ) as archivo:

        for linea in archivo:

            try:
                registros.append(
                    json.loads(linea)
                )

            except json.JSONDecodeError:
                print("Advertencia: registro invalido.")

    return registros


def nombre_windows(nombre):

    nombre = re.sub(
        r'[<>:"/\\|?*\x00-\x1f]',
        "_",
        nombre
    ).rstrip(" .")

    reservados = {
        "CON", "PRN", "AUX", "NUL",
        "COM1", "COM2", "COM3", "COM4",
        "COM5", "COM6", "COM7", "COM8",
        "COM9", "LPT1", "LPT2", "LPT3",
        "LPT4", "LPT5", "LPT6", "LPT7",
        "LPT8", "LPT9"
    }

    if nombre.split(".")[0].upper() in reservados:
        nombre = "_" + nombre

    return nombre or "archivo"


# ==========================================
# VERIFICACION DE INTEGRIDAD
# ==========================================

def hash_local(ruta):

    resumen = hashlib.sha256()

    with open(ruta, "rb") as archivo:

        for bloque in iter(
            lambda: archivo.read(1024 * 1024),
            b""
        ):
            resumen.update(bloque)

    return resumen.hexdigest()


def hash_remoto(sftp, ruta):

    resumen = hashlib.sha256()

    with sftp.open(ruta, "rb") as archivo:

        while True:

            bloque = archivo.read(1024 * 1024)

            if not bloque:
                break

            resumen.update(bloque)

    return resumen.hexdigest()


def existe_remoto(sftp, ruta):

    try:

        sftp.lstat(ruta)
        return True

    except OSError as error:

        if error.errno == errno.ENOENT:
            return False

        raise


def validar_carpeta(sftp, ruta):

    atributo = sftp.lstat(ruta)

    if not stat.S_ISDIR(atributo.st_mode):
        raise ValueError(
            "La carpeta no es valida."
        )

    if sftp.normalize(ruta) != ruta:
        raise ValueError(
            "La carpeta contiene una redireccion."
        )


# ==========================================
# INVENTARIO DE ARCHIVOS
# ==========================================

def listar_archivos(sftp, carpeta):

    validar_carpeta(sftp, carpeta)

    archivos = []

    for elemento in sftp.listdir_attr(carpeta):

        if elemento.filename.startswith("."):
            continue

        if not stat.S_ISREG(elemento.st_mode):
            continue

        archivos.append({
            "nombre": elemento.filename,
            "ruta": posixpath.join(
                carpeta,
                elemento.filename
            ),
            "tamano": elemento.st_size,
            "modificacion": elemento.st_mtime
        })

    return sorted(
        archivos,
        key=lambda x: x["tamano"],
        reverse=True
    )


def mostrar_archivos(archivos):

    print("\n" + "=" * 70)

    for numero, archivo in enumerate(
        archivos, start=1
    ):

        print(
            f"{numero}. "
            f"{archivo['nombre']!r} | "
            f"{formato_tamano(archivo['tamano'])}"
        )

    total = sum(
        archivo["tamano"]
        for archivo in archivos
    )

    print("-" * 70)
    print(f"Archivos: {len(archivos)}")
    print(f"Tamano: {formato_tamano(total)}")


def seleccionar(elementos):

    entrada = input(
        "\nNumeros separados por coma, "
        "TODOS o 0 para cancelar: "
    ).strip().upper()

    if entrada == "0":
        return []

    if entrada == "TODOS":
        return elementos.copy()

    try:

        indices = sorted({
            int(valor.strip()) - 1
            for valor in entrada.split(",")
        })

        if any(
            i < 0 or i >= len(elementos)
            for i in indices
        ):
            raise ValueError()

        return [
            elementos[i]
            for i in indices
        ]

    except ValueError:

        print("Seleccion invalida.")
        return []


# ==========================================
# RESPALDO Y CUARENTENA
# ==========================================

def respaldar_archivos(
    sftp, archivos, home, ip
):

    lote = (
        datetime.now().strftime(
            "%Y%m%d_%H%M%S"
        )
        + "_" + uuid4().hex[:8]
    )

    carpeta_lote = (
        RESPALDOS
        / ip.replace(".", "_")
        / lote
    )

    carpeta_lote.mkdir(
        parents=True,
        exist_ok=False
    )

    cuarentena = posixpath.join(
        home,
        ".cpcs_cuarentena_" + lote
    )

    sftp.mkdir(cuarentena, mode=0o700)
    sftp.chmod(cuarentena, 0o700)

    correctos = 0

    for archivo in archivos:

        origen = archivo["ruta"]
        nombre = archivo["nombre"]

        carpeta_original = posixpath.basename(
            posixpath.dirname(origen)
        )

        carpeta_local = (
            carpeta_lote / carpeta_original
        )

        carpeta_local.mkdir(exist_ok=True)

        respaldo = (
            carpeta_local / nombre_windows(nombre)
        )

        if respaldo.exists():

            respaldo = carpeta_local / (
                uuid4().hex[:8]
                + "_"
                + nombre_windows(nombre)
            )

        destino_remoto = posixpath.join(
            cuarentena,
            uuid4().hex
        )

        try:

            validar_carpeta(
                sftp,
                posixpath.dirname(origen)
            )

            atributo = sftp.lstat(origen)

            if not stat.S_ISREG(
                atributo.st_mode
            ):
                raise ValueError(
                    "No es un archivo regular."
                )

            if (
                atributo.st_size
                != archivo["tamano"]
                or atributo.st_mtime
                != archivo["modificacion"]
            ):
                raise ValueError(
                    "El archivo cambio."
                )

            print(f"\nRespaldando: {nombre!r}")

            sftp.get(origen, str(respaldo))

            sha_local = hash_local(respaldo)
            sha_remoto = hash_remoto(
                sftp, origen
            )

            if sha_local != sha_remoto:

                raise ValueError(
                    "Error de integridad."
                )

            datos = {
                "equipo": ip,
                "origen": origen,
                "respaldo": str(respaldo.resolve()),
                "cuarentena": destino_remoto,
                "sha256": sha_local,
                "tamano": archivo["tamano"]
            }

            registrar(
                "respaldo_verificado",
                datos
            )

            # Comprobar que el original no cambio.

            final = sftp.lstat(origen)

            if (
                not stat.S_ISREG(final.st_mode)
                or final.st_size
                != atributo.st_size
                or final.st_mtime
                != atributo.st_mtime
            ):
                raise ValueError(
                    "El original cambio."
                )

            sftp.rename(
                origen,
                destino_remoto
            )

            registrar(
                "archivo_en_cuarentena",
                datos
            )

            correctos += 1

            print(
                "OK: respaldo verificado "
                "y cuarentena."
            )

        except Exception as error:

            print(f"ERROR: {error}")

            registrar("error", {
                "equipo": ip,
                "origen": origen,
                "error": str(error)
            })

    print("\nProceso finalizado.")
    print(f"Archivos procesados: {correctos}")
    print(f"Respaldos: {carpeta_lote}")
    print("No se eliminaron archivos.")


# ==========================================
# RESTAURACION
# ==========================================

def obtener_respaldos(ip):

    registros = leer_registros()

    respaldos = {}

    for registro in registros:

        if registro.get("equipo") != ip:
            continue

        if (
            registro.get("accion")
            == "respaldo_verificado"
        ):

            clave = registro.get("respaldo")

            if clave:
                respaldos[clave] = registro

    return list(respaldos.values())


def restaurar_uno(
    sftp, registro, home, ip
):

    origen = registro["origen"]

    respaldo = Path(
        registro["respaldo"]
    ).resolve()

    sha = registro["sha256"]

    cuarentena = registro.get(
        "cuarentena", ""
    )

    carpetas_validas = {
        posixpath.join(home, nombre)
        for _, nombre in CARPETAS.values()
    }

    carpeta_destino = posixpath.dirname(
        origen
    )

    if carpeta_destino not in carpetas_validas:

        raise ValueError(
            "Destino no autorizado."
        )

    if posixpath.basename(origen) in (
        "", ".", ".."
    ):
        raise ValueError(
            "Nombre de archivo invalido."
        )

    validar_carpeta(
        sftp, carpeta_destino
    )

    if existe_remoto(sftp, origen):

        print(
            "El archivo original ya existe. "
            "No se sobrescribira."
        )

        return False

    # --------------------------------------
    # INTENTAR DESDE CUARENTENA
    # --------------------------------------

    carpeta_cuarentena = posixpath.dirname(
        cuarentena
    )

    cuarentena_valida = (
        posixpath.dirname(carpeta_cuarentena)
        == home
        and posixpath.basename(
            carpeta_cuarentena
        ).startswith(".cpcs_cuarentena_")
    )

    if cuarentena and cuarentena_valida:

        if existe_remoto(sftp, cuarentena):

            validar_carpeta(
                sftp, carpeta_cuarentena
            )

            atributo = sftp.lstat(cuarentena)

            if (
                stat.S_ISREG(atributo.st_mode)
                and hash_remoto(sftp, cuarentena)
                == sha
            ):

                sftp.rename(
                    cuarentena,
                    origen
                )

                registrar(
                    "archivo_restaurado",
                    {
                        **registro,
                        "metodo": "cuarentena"
                    }
                )

                print(
                    "Restaurado desde cuarentena."
                )

                return True

            print(
                "Cuarentena no valida. "
                "Intentando respaldo local."
            )

    # --------------------------------------
    # RESTAURAR DESDE WINDOWS
    # --------------------------------------

    if not respaldo.is_relative_to(
        RESPALDOS.resolve()
    ):
        raise ValueError(
            "Respaldo fuera de carpeta autorizada."
        )

    if not respaldo.is_file():

        raise FileNotFoundError(
            "No existe el respaldo en Windows."
        )

    if hash_local(respaldo) != sha:

        raise ValueError(
            "El respaldo no supera "
            "la verificacion SHA-256."
        )

    temporal = posixpath.join(
        carpeta_destino,
        ".cpcs_restore_" + uuid4().hex
    )

    # Crear archivo temporal sin sobrescribir.

    creado = False

    try:

        with sftp.open(temporal, "wx") as remoto:

            creado = True

            with respaldo.open("rb") as local:

                while True:

                    bloque = local.read(
                        1024 * 1024
                    )

                    if not bloque:
                        break

                    remoto.write(bloque)

        sftp.chmod(temporal, 0o600)

        if hash_remoto(sftp, temporal) != sha:

            raise ValueError(
                "Error de integridad "
                "durante la restauracion."
            )

        if existe_remoto(sftp, origen):

            raise FileExistsError(
                "El destino ya existe."
            )

        sftp.rename(temporal, origen)

    except Exception:

        if creado:

            try:
                sftp.remove(temporal)

            except OSError:
                pass

        raise

    registrar(
        "archivo_restaurado",
        {
            **registro,
            "metodo": "respaldo_windows"
        }
    )

    print("Restaurado desde Windows.")

    return True


def restaurar_archivos(sftp, ip, home):

    respaldos = obtener_respaldos(ip)

    disponibles = []

    for registro in respaldos:

        origen = registro.get("origen", "")

        try:

            if not existe_remoto(sftp, origen):
                disponibles.append(registro)

        except OSError as error:

            print(f"Advertencia: {error}")

    if not disponibles:

        print(
            "No hay archivos pendientes "
            "de restauracion."
        )

        return

    print("\nARCHIVOS PARA RESTAURAR")

    for numero, registro in enumerate(
        disponibles, start=1
    ):

        print(
            f"{numero}. "
            f"{registro['origen']!r}"
        )

    seleccion = seleccionar(disponibles)

    if not seleccion:
        return

    print("\nARCHIVOS SELECCIONADOS")

    for registro in seleccion:

        print(registro["origen"])

    confirmar = input(
        "\nEscriba RESTAURAR: "
    ).strip().upper()

    if confirmar != "RESTAURAR":

        print("Operacion cancelada.")
        return

    correctos = 0

    for registro in seleccion:

        try:

            print(
                f"\nRestaurando: "
                f"{registro['origen']!r}"
            )

            if restaurar_uno(
                sftp, registro, home, ip
            ):

                correctos += 1

        except Exception as error:

            print(f"ERROR: {error}")

            registrar(
                "error_restauracion",
                {
                    "equipo": ip,
                    "origen": registro["origen"],
                    "error": str(error)
                }
            )

    print(
        f"\nArchivos restaurados: "
        f"{correctos}/{len(seleccion)}"
    )


# ==========================================
# CONSULTAR RESPALDOS
# ==========================================

def consultar_respaldos(ip):

    respaldos = obtener_respaldos(ip)

    for numero, registro in enumerate(
        respaldos, start=1
    ):

        ruta = Path(registro["respaldo"])

        print("\n" + "-" * 60)

        print(
            f"{numero}. "
            f"{posixpath.basename(registro['origen'])}"
        )

        print(f"Origen: {registro['origen']}")
        print(f"Respaldo: {ruta}")

        if ruta.is_file():

            if hash_local(ruta) == registro["sha256"]:

                print("Estado: INTEGRIDAD OK")

            else:

                print("Estado: ERROR DE INTEGRIDAD")

        else:

            print("Estado: NO ENCONTRADO")


# ==========================================
# MENU DE MANTENIMIENTO
# ==========================================

def menu_limpieza(ssh, ip):

    sftp = ssh.open_sftp()

    try:

        home = sftp.normalize(".")

        print(f"\nPerfil conectado: {home}")

        while True:

            print("\n" + "=" * 60)
            print(" CPCS - MANTENIMIENTO REMOTO V4.1")
            print("=" * 60)

            for clave, datos in CARPETAS.items():

                print(
                    f"{clave}. Revisar {datos[0]}"
                )

            print("7. Restaurar archivos")
            print("8. Consultar respaldos")
            print("0. Regresar")

            opcion = input(
                "\nSeleccione una opcion: "
            ).strip()

            if opcion == "0":
                break

            try:

                if opcion == "7":

                    restaurar_archivos(
                        sftp, ip, home
                    )

                    continue

                if opcion == "8":

                    consultar_respaldos(ip)
                    continue

                if opcion not in CARPETAS:

                    print("Opcion invalida.")
                    continue

                carpeta = posixpath.join(
                    home,
                    CARPETAS[opcion][1]
                )

                archivos = listar_archivos(
                    sftp, carpeta
                )

                mostrar_archivos(archivos)

                if not archivos:
                    continue

                seleccion = seleccionar(
                    archivos
                )

                if not seleccion:
                    continue

                print("\nSIMULACION")

                mostrar_archivos(seleccion)

                confirmar = input(
                    "\nEscriba RESPALDAR "
                    "para continuar: "
                ).strip().upper()

                if confirmar == "RESPALDAR":

                    respaldar_archivos(
                        sftp,
                        seleccion,
                        home,
                        ip
                    )

                else:

                    print(
                        "Operacion cancelada."
                    )

            except Exception as error:

                print(f"ERROR: {error}")

    finally:

        sftp.close()
