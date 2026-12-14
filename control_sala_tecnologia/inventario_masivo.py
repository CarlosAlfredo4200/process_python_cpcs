
import json
import stat

from pathlib import Path
from datetime import datetime
from getpass import getpass
from concurrent.futures import ThreadPoolExecutor
from uuid import uuid4

from openpyxl import Workbook
from openpyxl.styles import (
    Font,
    PatternFill,
    Alignment
)
from openpyxl.utils import get_column_letter

from equipos import comprobar_todos
from conexion import conectar_equipo


BASE = Path(__file__).resolve().parent
REPORTES = BASE / "reportes"

MAX_CONEXIONES = 5


# ==========================================
# EJECUTAR COMANDOS DE CONSULTA
# ==========================================

def ejecutar(ssh, comando, timeout=120):

    _, stdout, stderr = ssh.exec_command(
        comando,
        timeout=timeout
    )

    resultado = stdout.read().decode(
        "utf-8",
        errors="replace"
    ).strip()

    error = stderr.read().decode(
        "utf-8",
        errors="replace"
    ).strip()

    codigo = stdout.channel.recv_exit_status()

    return resultado, error, codigo


def obtener_valor(
    ssh, comando, errores, campo
):

    try:

        resultado, error, codigo = ejecutar(
            ssh, comando
        )

        if codigo != 0:

            errores.append(
                f"{campo}: {error or codigo}"
            )

            return "No disponible"

        return resultado or "No disponible"

    except Exception as error:

        errores.append(
            f"{campo}: {error}"
        )

        return "No disponible"


# ==========================================
# INFORMACION DEL HARDWARE
# ==========================================

def consultar_hardware(ssh):

    resultado, error, codigo = ejecutar(
        ssh,
        "system_profiler SPHardwareDataType -json"
    )

    if codigo != 0:
        raise RuntimeError(error)

    datos = json.loads(resultado)

    hardware = datos[
        "SPHardwareDataType"
    ][0]

    return {
        "modelo": hardware.get(
            "machine_name", "No disponible"
        ),
        "identificador_modelo": hardware.get(
            "machine_model", "No disponible"
        ),
        "procesador": hardware.get(
            "chip_type",
            hardware.get(
                "cpu_type", "No disponible"
            )
        ),
        "memoria": hardware.get(
            "physical_memory", "No disponible"
        ),
        "serial": hardware.get(
            "serial_number", "No disponible"
        ),
        "uuid": hardware.get(
            "platform_UUID", "No disponible"
        )
    }


# ==========================================
# ALMACENAMIENTO
# ==========================================

def consultar_almacenamiento(ssh):

    comando = (
        "df -k /System/Volumes/Data "
        "2>/dev/null || df -k /"
    )

    resultado, error, codigo = ejecutar(
        ssh, comando
    )

    if codigo != 0:
        raise RuntimeError(error)

    columnas = (
        resultado.splitlines()[-1].split()
    )

    total = int(columnas[1])
    usado = int(columnas[2])
    disponible = int(columnas[3])

    return {
        "total_gib": round(
            total / 1024**2, 2
        ),
        "usado_gib": round(
            usado / 1024**2, 2
        ),
        "disponible_gib": round(
            disponible / 1024**2, 2
        ),
        "porcentaje": columnas[4]
    }


# ==========================================
# APLICACIONES
# ==========================================

def consultar_aplicaciones(ssh):

    aplicaciones = []

    rutas = [
        "/Applications",
        "/System/Applications",
        "/System/Applications/Utilities"
    ]

    with ssh.open_sftp() as sftp:

        for ruta in rutas:

            try:

                elementos = sftp.listdir_attr(
                    ruta
                )

            except FileNotFoundError:
                continue

            for elemento in elementos:

                if not elemento.filename.endswith(
                    ".app"
                ):
                    continue

                if not stat.S_ISDIR(
                    elemento.st_mode
                ):
                    continue

                aplicaciones.append({
                    "nombre": elemento.filename,
                    "ruta": (
                        ruta + "/" +
                        elemento.filename
                    ),
                    "tipo": (
                        "Instalada"
                        if ruta == "/Applications"
                        else "Sistema"
                    )
                })

    return sorted(
        aplicaciones,
        key=lambda x: x["nombre"].lower()
    )


# ==========================================
# AUDITORIA DE USUARIOS
# ==========================================

def consultar_usuarios(ssh, errores):

    usuarios = obtener_valor(
        ssh,
        "dscl . -list /Users UniqueID | "
        "awk '$2 >= 500 && $2 < 65534'",
        errores,
        "Usuarios locales"
    )

    administradores = obtener_valor(
        ssh,
        "dscl . -read /Groups/admin GroupMembership",
        errores,
        "Administradores"
    )

    filevault = obtener_valor(
        ssh,
        "fdesetup status",
        errores,
        "FileVault"
    )

    usuario_activo = obtener_valor(
        ssh,
        "stat -f '%Su' /dev/console",
        errores,
        "Usuario activo"
    )

    inicio, error, codigo = ejecutar(
        ssh,
        "defaults read "
        "/Library/Preferences/com.apple.loginwindow "
        "autoLoginUser"
    )

    if codigo != 0:

        if "does not exist" in error.lower():
            inicio = "No configurado"
        else:
            inicio = "No disponible"
            errores.append(
                f"Inicio automatico: {error}"
            )

    estudiante, error, codigo = ejecutar(
        ssh,
        "id estudiante"
    )

    existe_estudiante = (
        "Si" if codigo == 0
        else "No confirmado"
    )

    permisos_estudiante = "No aplica"
    ssh_estudiante = "No aplica"

    if existe_estudiante == "Si":

        grupos = obtener_valor(
            ssh,
            "groups estudiante",
            errores,
            "Grupos estudiante"
        )

        if grupos == "No disponible":

            permisos_estudiante = (
                "No disponible"
            )

        elif "admin" in grupos.split():

            permisos_estudiante = (
                "Administrador"
            )

        else:

            permisos_estudiante = "Estandar"

        resultado, error, codigo = ejecutar(
            ssh,
            "dseditgroup -o checkmember "
            "-m estudiante com.apple.access_ssh"
        )

        if "NOT a member" in resultado:

            ssh_estudiante = "Fuera del grupo SSH"

        elif resultado.lower().startswith("yes"):

            ssh_estudiante = "Miembro del grupo SSH"

        else:

            ssh_estudiante = "No confirmado"

    return {
        "usuarios": usuarios,
        "administradores": administradores,
        "filevault": filevault,
        "usuario_activo": usuario_activo,
        "inicio_automatico": inicio,
        "estudiante": existe_estudiante,
        "permisos_estudiante": permisos_estudiante,
        "ssh_estudiante": ssh_estudiante
    }


# ==========================================
# INVENTARIO DE UN EQUIPO
# ==========================================

def inventariar_equipo(equipo, password):

    datos = {
        "id": equipo["id"],
        "nombre": equipo["nombre"],
        "ip": equipo["ip"],
        "ubicacion": equipo.get(
            "ubicacion", ""
        ),
        "estado": "Pendiente",
        "errores": [],
        "aplicaciones": []
    }

    ssh = None

    try:

        ssh = conectar_equipo(
            equipo, password
        )

        datos["estado"] = "Consultado"

        datos["hostname"] = obtener_valor(
            ssh,
            "hostname",
            datos["errores"],
            "Hostname"
        )

        datos["macos"] = obtener_valor(
            ssh,
            "sw_vers -productVersion",
            datos["errores"],
            "macOS"
        )

        datos["arquitectura"] = obtener_valor(
            ssh,
            "uname -m",
            datos["errores"],
            "Arquitectura"
        )

        try:

            datos.update(
                consultar_hardware(ssh)
            )

        except Exception as error:

            datos["errores"].append(
                f"Hardware: {error}"
            )

        try:

            datos.update(
                consultar_almacenamiento(ssh)
            )

        except Exception as error:

            datos["errores"].append(
                f"Almacenamiento: {error}"
            )

        try:

            datos["aplicaciones"] = (
                consultar_aplicaciones(ssh)
            )

        except Exception as error:

            datos["errores"].append(
                f"Aplicaciones: {error}"
            )

        try:

            datos.update(
                consultar_usuarios(
                    ssh, datos["errores"]
                )
            )

        except Exception as error:

            datos["errores"].append(
                f"Usuarios: {error}"
            )

        if datos["errores"]:

            datos["estado"] = (
                "Consultado parcialmente"
            )

    except Exception as error:

        datos["estado"] = "Error de conexion"

        datos["errores"].append(
            str(error)
        )

    finally:

        if ssh is not None:
            ssh.close()

    return datos


# ==========================================
# FORMATO DE EXCEL
# ==========================================

def agregar_fila(hoja, valores):

    hoja.append(valores)

    # Evitar interpretar texto remoto
    # como formulas de Excel.
    for celda in hoja[hoja.max_row]:

        if isinstance(celda.value, str):
            celda.data_type = "s"


def formatear_hoja(hoja):

    hoja.freeze_panes = "A2"
    hoja.auto_filter.ref = hoja.dimensions

    for celda in hoja[1]:

        celda.font = Font(
            bold=True,
            color="FFFFFF"
        )

        celda.fill = PatternFill(
            "solid",
            fgColor="17365D"
        )

        celda.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

    hoja.row_dimensions[1].height = 28

    for columna in hoja.columns:

        longitud = max(
            len(str(celda.value or ""))
            for celda in columna
        )

        letra = get_column_letter(
            columna[0].column
        )

        hoja.column_dimensions[letra].width = (
            min(max(longitud + 3, 15), 55)
        )


# ==========================================
# REPORTE CONSOLIDADO
# ==========================================

def exportar_consolidado(resultados):

    libro = Workbook()

    resumen = libro.active
    resumen.title = "Equipos"

    agregar_fila(resumen, [
        "ID",
        "Nombre",
        "IP",
        "Ubicacion",
        "Hostname",
        "Modelo",
        "Identificador modelo",
        "Procesador",
        "Arquitectura",
        "Memoria RAM",
        "Serial",
        "UUID",
        "macOS",
        "Estado"
    ])

    almacenamiento = libro.create_sheet(
        "Almacenamiento"
    )

    agregar_fila(almacenamiento, [
        "ID",
        "Equipo",
        "Total GiB",
        "Usado GiB",
        "Disponible GiB",
        "Ocupacion reportada"
    ])

    aplicaciones = libro.create_sheet(
        "Aplicaciones"
    )

    agregar_fila(aplicaciones, [
        "ID",
        "Equipo",
        "Aplicacion",
        "Ruta",
        "Tipo"
    ])

    seguridad = libro.create_sheet(
        "Usuarios y seguridad"
    )

    agregar_fila(seguridad, [
        "ID",
        "Equipo",
        "Usuarios locales",
        "Administradores",
        "FileVault",
        "Usuario activo",
        "Inicio automatico",
        "Cuenta estudiante",
        "Permisos estudiante",
        "Grupo SSH estudiante"
    ])

    errores = libro.create_sheet(
        "Errores"
    )

    agregar_fila(errores, [
        "ID",
        "Equipo",
        "IP",
        "Detalle"
    ])

    for datos in resultados:

        agregar_fila(resumen, [
            datos["id"],
            datos["nombre"],
            datos["ip"],
            datos["ubicacion"],
            datos.get("hostname"),
            datos.get("modelo"),
            datos.get("identificador_modelo"),
            datos.get("procesador"),
            datos.get("arquitectura"),
            datos.get("memoria"),
            datos.get("serial"),
            datos.get("uuid"),
            datos.get("macos"),
            datos["estado"]
        ])

        agregar_fila(almacenamiento, [
            datos["id"],
            datos["nombre"],
            datos.get("total_gib"),
            datos.get("usado_gib"),
            datos.get("disponible_gib"),
            datos.get("porcentaje")
        ])

        for app in datos["aplicaciones"]:

            agregar_fila(aplicaciones, [
                datos["id"],
                datos["nombre"],
                app["nombre"],
                app["ruta"],
                app["tipo"]
            ])

        agregar_fila(seguridad, [
            datos["id"],
            datos["nombre"],
            datos.get("usuarios"),
            datos.get("administradores"),
            datos.get("filevault"),
            datos.get("usuario_activo"),
            datos.get("inicio_automatico"),
            datos.get("estudiante"),
            datos.get("permisos_estudiante"),
            datos.get("ssh_estudiante")
        ])

        for error in datos["errores"]:

            agregar_fila(errores, [
                datos["id"],
                datos["nombre"],
                datos["ip"],
                error
            ])

    for hoja in libro.worksheets:
        formatear_hoja(hoja)

    REPORTES.mkdir(
        parents=True,
        exist_ok=True
    )

    fecha = datetime.now().strftime(
        "%Y-%m-%d_%H-%M-%S"
    )

    ruta = REPORTES / (
        f"Inventario_Sala_CPCS_{fecha}_"
        f"{uuid4().hex[:6]}.xlsx"
    )

    libro.save(ruta)

    return ruta


# ==========================================
# INVENTARIO MASIVO
# ==========================================

def generar_inventario_masivo():

    equipos = comprobar_todos()

    if not equipos:

        print("No hay equipos registrados.")
        return

    resultados = []
    tareas = []

    print("\nINVENTARIO GENERAL DE LA SALA")

    for equipo in equipos:

        print(
            f"\n{equipo['id']} - "
            f"{equipo['nombre']}"
        )

        if equipo["estado"] != "SSH DISPONIBLE":

            resultados.append({
                "id": equipo["id"],
                "nombre": equipo["nombre"],
                "ip": equipo["ip"],
                "ubicacion": equipo.get(
                    "ubicacion", ""
                ),
                "estado": "SSH no disponible",
                "aplicaciones": [],
                "errores": [
                    "Puerto SSH no disponible"
                ]
            })

            continue

        password = getpass(
            "Contrasena administrativa "
            "(Enter para omitir): "
        )

        if not password:

            resultados.append({
                "id": equipo["id"],
                "nombre": equipo["nombre"],
                "ip": equipo["ip"],
                "ubicacion": equipo.get(
                    "ubicacion", ""
                ),
                "estado": "Omitido",
                "aplicaciones": [],
                "errores": [
                    "Consulta omitida por operador"
                ]
            })

            continue

        tareas.append(
            (equipo, password)
        )

    try:

        with ThreadPoolExecutor(
            max_workers=MAX_CONEXIONES
        ) as executor:

            futuros = [
                executor.submit(
                    inventariar_equipo,
                    equipo,
                    password
                )
                for equipo, password in tareas
            ]

            for futuro in futuros:

                datos = futuro.result()

                resultados.append(datos)

                print(
                    f"{datos['id']} | "
                    f"{datos['estado']}"
                )

    finally:

        tareas.clear()

        if "password" in locals():
            del password

    resultados.sort(
        key=lambda x: x["id"]
    )

    ruta = exportar_consolidado(
        resultados
    )

    completos = sum(
        d["estado"] == "Consultado"
        for d in resultados
    )

    parciales = sum(
        d["estado"] == "Consultado parcialmente"
        for d in resultados
    )

    print("\n" + "=" * 60)
    print("INVENTARIO GENERAL FINALIZADO")
    print("=" * 60)

    print(f"Equipos registrados activos: {len(equipos)}")
    print(f"Consultados completamente: {completos}")
    print(f"Consultados parcialmente: {parciales}")
    print(f"No consultados: {len(equipos) - completos - parciales}")

    print(f"\nReporte: {ruta}")


if __name__ == "__main__":

    generar_inventario_masivo()
