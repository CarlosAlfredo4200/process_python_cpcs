
import json

from pathlib import Path
from datetime import datetime
from getpass import getpass
from concurrent.futures import ThreadPoolExecutor
from uuid import uuid4

from equipos import comprobar_todos
from conexion import conectar_equipo


BASE = Path(__file__).resolve().parent
REPORTES = BASE / "reportes"

MAX_CONEXIONES = 5

USUARIO_ESTUDIANTE = "estudiante"


# ==========================================
# EJECUTAR CONSULTA REMOTA
# ==========================================

def ejecutar(ssh, comando):

    stdin, stdout, stderr = ssh.exec_command(
        comando,
        timeout=60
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


# ==========================================
# REGISTRO BASE
# ==========================================

def registro_base(equipo):

    return {
        "id": equipo["id"],
        "nombre": equipo["nombre"],
        "ip": equipo["ip"],
        "cuenta_estudiante": "No verificado",
        "uid": "",
        "administrador": "No verificado",
        "grupo_ssh": "No verificado",
        "filevault": "No verificado",
        "clave_estudiante": "No verificada",
        "usuario_activo": "No verificado",
        "estado": "Pendiente",
        "errores": []
    }


# ==========================================
# AUDITAR UN MAC
# ==========================================

def auditar_equipo(equipo, password):

    datos = registro_base(equipo)

    ssh = None

    try:

        ssh = conectar_equipo(
            equipo, password
        )

        resultado, error, codigo = ejecutar(
            ssh,
            "dscl . -list /Users UniqueID"
        )

        if codigo != 0:

            raise RuntimeError(
                error or "No se pudieron consultar usuarios"
            )

        usuarios = {}

        for linea in resultado.splitlines():

            partes = linea.split()

            if len(partes) == 2:
                usuarios[partes[0]] = partes[1]

        if USUARIO_ESTUDIANTE in usuarios:

            datos["cuenta_estudiante"] = "EXISTE"

            datos["uid"] = usuarios[
                USUARIO_ESTUDIANTE
            ]

            # Verificar pertenencia al grupo admin.

            salida, error, codigo = ejecutar(
                ssh,
                "id -Gn estudiante"
            )

            if codigo == 0:

                grupos = salida.split()

                datos["administrador"] = (
                    "SI"
                    if "admin" in grupos
                    else "NO"
                )

            else:

                datos["errores"].append(
                    f"Grupos: {error}"
                )

            # Verificar pertenencia al grupo SSH.

            salida, error, codigo = ejecutar(
                ssh,
                "dseditgroup -o checkmember "
                "-m estudiante com.apple.access_ssh"
            )

            salida = salida.lower()

            if "not a member" in salida:

                datos["grupo_ssh"] = "NO MIEMBRO"

            elif (
                codigo == 0
                and salida.startswith("yes")
            ):

                datos["grupo_ssh"] = "MIEMBRO"

            else:

                datos["errores"].append(
                    "No se pudo verificar el grupo SSH"
                )

        else:

            datos["cuenta_estudiante"] = "NO EXISTE"

            datos["administrador"] = "No aplica"

            datos["grupo_ssh"] = "No aplica"

        # FileVault.

        salida, error, codigo = ejecutar(
            ssh,
            "fdesetup status"
        )

        if codigo == 0:

            datos["filevault"] = salida

        else:

            datos["errores"].append(
                f"FileVault: {error}"
            )

        # Usuario activo.

        salida, error, codigo = ejecutar(
            ssh,
            "stat -f '%Su' /dev/console"
        )

        if codigo == 0:

            datos["usuario_activo"] = salida

        else:

            datos["errores"].append(
                f"Usuario activo: {error}"
            )

        # Clasificacion.

        if datos["cuenta_estudiante"] == "NO EXISTE":

            datos["estado"] = "REQUIERE CREACION"

        elif datos["administrador"] == "SI":

            datos["estado"] = "REQUIERE CORRECCION"

        elif datos["grupo_ssh"] == "MIEMBRO":

            datos["estado"] = "REVISAR ACCESO SSH"

        elif (
            datos["administrador"] == "NO"
            and datos["grupo_ssh"] == "NO MIEMBRO"
            and not datos["errores"]
        ):

            datos["estado"] = (
                "CUENTA ESTANDAR - CLAVE PENDIENTE"
            )

        else:

            datos["estado"] = "REQUIERE REVISION"

    except Exception as error:

        datos["estado"] = "ERROR DE CONSULTA"

        datos["errores"].append(
            str(error)
        )

    finally:

        if ssh is not None:
            ssh.close()

    return datos


# ==========================================
# GUARDAR AUDITORIA
# ==========================================

def guardar_auditoria(resultados):

    REPORTES.mkdir(
        parents=True,
        exist_ok=True
    )

    fecha = datetime.now().strftime(
        "%Y%m%d_%H%M%S"
    )

    ruta = REPORTES / (
        f"Auditoria_Estudiantes_{fecha}_"
        f"{uuid4().hex[:6]}.json"
    )

    with ruta.open(
        "w", encoding="utf-8"
    ) as archivo:

        json.dump(
            resultados,
            archivo,
            indent=4,
            ensure_ascii=False
        )

    print(f"\nReporte guardado en:\n{ruta}")


# ==========================================
# MOSTRAR RESULTADOS
# ==========================================

def mostrar_resultados(resultados):

    print("\n" + "=" * 90)
    print("AUDITORIA DE CUENTAS ESTUDIANTILES")
    print("=" * 90)

    for datos in resultados:

        print(
            f"\n{datos['id']} | "
            f"{datos['nombre']}"
        )

        print(f"IP: {datos['ip']}")

        print(
            f"Cuenta estudiante: "
            f"{datos['cuenta_estudiante']}"
        )

        print(
            f"Administrador: "
            f"{datos['administrador']}"
        )

        print(
            f"Grupo SSH: "
            f"{datos['grupo_ssh']}"
        )

        print(
            f"Clave: "
            f"{datos['clave_estudiante']}"
        )

        print(
            f"Estado: {datos['estado']}"
        )

        for error in datos["errores"]:

            print(f"Advertencia: {error}")

    print("\n" + "=" * 90)

    print(f"Total equipos: {len(resultados)}")

    existentes = sum(
        d["cuenta_estudiante"] == "EXISTE"
        for d in resultados
    )

    faltantes = sum(
        d["cuenta_estudiante"] == "NO EXISTE"
        for d in resultados
    )

    administradores = sum(
        d["administrador"] == "SI"
        for d in resultados
    )

    print(
        f"Cuentas estudiante existentes: "
        f"{existentes}"
    )

    print(
        f"Cuentas estudiante faltantes: "
        f"{faltantes}"
    )

    print(
        f"Estudiantes administradores: "
        f"{administradores}"
    )

    print(
        f"Cuentas no verificadas: "
        f"{len(resultados) - existentes - faltantes}"
    )

    print(
        "Contrasenas estudiantiles verificadas: 0"
    )


# ==========================================
# AUDITORIA MASIVA
# ==========================================

def auditar_estudiantes():

    equipos = comprobar_todos()

    if not equipos:

        print("No hay equipos registrados.")
        return

    resultados = []
    tareas = []

    print("\nAUDITORIA MASIVA")

    print("1. Misma clave administrativa")
    print("2. Claves administrativas independientes")
    print("0. Cancelar")

    modo = input(
        "\nSeleccione: "
    ).strip()

    if modo not in {"1", "2"}:
        return

    password_comun = None

    if modo == "1":

        password_comun = getpass(
            "Clave administrativa comun: "
        )

        if not password_comun:
            return

    try:

        for equipo in equipos:

            if equipo["estado"] != "SSH DISPONIBLE":

                datos = registro_base(equipo)

                datos["estado"] = (
                    "SSH NO DISPONIBLE"
                )

                resultados.append(datos)

                continue

            if modo == "1":

                password = password_comun

            else:

                password = getpass(
                    f"Clave admin {equipo['id']} "
                    "(Enter para omitir): "
                )

            if not password:

                datos = registro_base(equipo)
                datos["estado"] = "OMITIDO"

                resultados.append(datos)

                continue

            tareas.append(
                (equipo, password)
            )

        with ThreadPoolExecutor(
            max_workers=MAX_CONEXIONES
        ) as executor:

            futuros = [

                executor.submit(
                    auditar_equipo,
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

        password_comun = None

        if "password" in locals():
            del password

    resultados.sort(
        key=lambda d: d["id"]
    )

    mostrar_resultados(resultados)

    guardar_auditoria(resultados)


if __name__ == "__main__":

    auditar_estudiantes()
