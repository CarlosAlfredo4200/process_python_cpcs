
import json
import re
import time

from pathlib import Path
from datetime import datetime
from getpass import getpass
from uuid import uuid4
from concurrent.futures import ThreadPoolExecutor

from equipos import comprobar_todos
from conexion import conectar_equipo


BASE = Path(__file__).resolve().parent

REPORTES = BASE / "reportes"

USUARIO = "estudiante"

MAX_CONEXIONES = 5


# ==========================================
# CONSULTA REMOTA
# ==========================================

def ejecutar(ssh, comando):

    _, stdout, _ = ssh.exec_command(
        comando + " 2>&1",
        timeout=60
    )

    salida = stdout.read().decode(
        "utf-8",
        errors="replace"
    ).strip()

    codigo = stdout.channel.recv_exit_status()

    return salida, codigo


# ==========================================
# EJECUTAR CON CONTRASENAS PRIVADAS
# ==========================================

def ejecutar_privado(
    ssh,
    comando,
    clave_estudiante,
    clave_admin=None
):

    canal = ssh.get_transport().open_session(
        timeout=30
    )

    canal.get_pty()

    canal.settimeout(10)

    marcador = "CPCS_SUDO_PASSWORD:"

    if clave_admin is not None:

        comando = (
            "/usr/bin/sudo -S -p "
            f"'{marcador}' "
            + comando
        )

    comando = (
        "stty -echo; "
        "export LC_ALL=C; "
        + comando
    )

    salida = ""

    pendiente = ""

    admin_enviado = False

    estudiante_enviado = 0

    limite = time.monotonic() + 90

    try:

        canal.exec_command(comando)

        while time.monotonic() < limite:

            if canal.recv_ready():

                fragmento = canal.recv(
                    65536
                ).decode(
                    "utf-8",
                    errors="replace"
                )

                salida += fragmento

                pendiente += fragmento

                # Solicitud sudo.

                if marcador in pendiente:

                    if (
                        clave_admin is None
                        or admin_enviado
                    ):

                        raise RuntimeError(
                            "Autenticacion sudo fallida"
                        )

                    canal.sendall(
                        (
                            clave_admin + "\n"
                        ).encode("utf-8")
                    )

                    admin_enviado = True

                    pendiente = pendiente.split(
                        marcador, 1
                    )[1]

                # Solicitud de clave estudiantil.

                patron = (
                    r"(?im)^[^\r\n]{0,120}"
                    r"password[^\r\n:]{0,80}"
                    r":\s*$"
                )

                coincidencia = re.search(
                    patron,
                    pendiente
                )

                if coincidencia:

                    solicitud = (
                        coincidencia.group().lower()
                    )

                    if (
                        "old password" in solicitud
                        or "admin password" in solicitud
                        or "current password" in solicitud
                    ):

                        raise RuntimeError(
                            "El sistema solicita una "
                            "clave adicional no prevista"
                        )

                    if estudiante_enviado >= 2:

                        raise RuntimeError(
                            "Demasiadas solicitudes "
                            "de contrasena"
                        )

                    canal.sendall(
                        (
                            clave_estudiante + "\n"
                        ).encode("utf-8")
                    )

                    estudiante_enviado += 1

                    pendiente = ""

            if (
                canal.exit_status_ready()
                and not canal.recv_ready()
            ):

                codigo = canal.recv_exit_status()

                # Evitar devolver secretos
                # que pudieran aparecer en la salida.

                salida = salida.replace(
                    clave_estudiante,
                    "[OCULTO]"
                )

                if clave_admin:

                    salida = salida.replace(
                        clave_admin,
                        "[OCULTO]"
                    )

                return (
                    salida.strip(),
                    codigo,
                    estudiante_enviado
                )

            time.sleep(0.1)

        raise TimeoutError(
            "Tiempo de espera agotado "
            "durante la operacion privada"
        )

    finally:

        canal.close()


# ==========================================
# VERIFICAR CONTRASENA ESTUDIANTIL
# ==========================================

def verificar_clave(ssh, password):

    salida, codigo, enviados = ejecutar_privado(
        ssh,
        "/usr/bin/dscl . -authonly estudiante",
        password
    )

    if codigo == 0 and enviados > 0:

        return "CORRECTA"

    errores_autenticacion = (
        "edsauthfailed",
        "authentication failed",
        "invalid credentials"
    )

    if (
        enviados > 0
        and any(
            error in salida.lower()
            for error in errores_autenticacion
        )
    ):

        return "INCORRECTA"

    return "NO VERIFICADA"


# ==========================================
# EXISTENCIA DEL USUARIO
# ==========================================

def existe_estudiante(ssh):

    salida, codigo = ejecutar(
        ssh,
        "/usr/bin/dscl . -list /Users UniqueID"
    )

    if codigo != 0:

        raise RuntimeError(
            "No se pudo consultar usuarios"
        )

    for linea in salida.splitlines():

        partes = linea.split()

        if (
            len(partes) == 2
            and partes[0] == USUARIO
        ):

            return True

    return False


# ==========================================
# COMPROBAR PERMISOS
# ==========================================

def verificar_permisos(ssh):

    salida, codigo = ejecutar(
        ssh,
        "/usr/bin/id -Gn estudiante"
    )

    if codigo != 0:

        return "NO VERIFICADO"

    if "admin" in salida.split():

        return "ADMINISTRADOR"

    return "ESTANDAR"


# ==========================================
# COMPROBAR GRUPO SSH
# ==========================================

def verificar_ssh(ssh):

    salida, codigo = ejecutar(
        ssh,
        "/usr/sbin/dseditgroup "
        "-o checkmember "
        "-m estudiante com.apple.access_ssh"
    )

    salida = salida.lower()

    if "not a member" in salida:

        return "NO MIEMBRO"

    if (
        codigo == 0
        and salida.startswith("yes")
    ):

        return "MIEMBRO"

    return "NO VERIFICADO"


def verificar_grupo_ssh(ssh):

    _, codigo = ejecutar(
        ssh,
        "/usr/bin/dscl . -read "
        "/Groups/com.apple.access_ssh"
    )

    return codigo == 0


# ==========================================
# COMPROBAR FILEVAULT
# ==========================================

def verificar_filevault(ssh):

    salida, codigo = ejecutar(
        ssh,
        "LC_ALL=C /usr/bin/fdesetup status"
    )

    if codigo != 0:

        return "NO VERIFICADO"

    if salida.lower().startswith(
        "filevault is off"
    ):

        return "OFF"

    if salida.lower().startswith(
        "filevault is on"
    ):

        return "ON"

    return "NO VERIFICADO"


# ==========================================
# COMPROBAR SECURE TOKEN
# ==========================================

def verificar_secure_token(ssh):

    salida, codigo = ejecutar(
        ssh,
        "LC_ALL=C /usr/sbin/sysadminctl "
        "-secureTokenStatus estudiante"
    )

    salida = salida.lower()

    if "secure token is disabled" in salida:

        return "DISABLED"

    if "secure token is enabled" in salida:

        return "ENABLED"

    return "NO VERIFICADO"


# ==========================================
# COMPROBAR SESION ESTUDIANTIL
# ==========================================

def verificar_sesion(ssh):

    salida, codigo = ejecutar(
        ssh,
        "/usr/bin/stat -f '%Su' /dev/console"
    )

    if codigo != 0:

        return "NO VERIFICADA"

    if salida == USUARIO:

        return "ACTIVA"

    salida, codigo = ejecutar(
        ssh,
        "/usr/bin/pgrep -u estudiante"
    )

    if codigo == 0:

        return "ACTIVA"

    if codigo == 1:

        return "INACTIVA"

    return "NO VERIFICADA"


# ==========================================
# CREAR CUENTA ESTUDIANTE
# ==========================================

def crear_estudiante(
    ssh,
    clave_admin,
    clave_estudiante
):

    return ejecutar_privado(
        ssh,
        "/usr/sbin/sysadminctl "
        "-addUser estudiante "
        "-fullName 'Estudiantes CPCS' "
        "-password -",
        clave_estudiante,
        clave_admin
    )


# ==========================================
# RESTABLECER CONTRASENA
# ==========================================

def cambiar_clave(
    ssh,
    clave_admin,
    clave_estudiante
):

    return ejecutar_privado(
        ssh,
        "/usr/sbin/sysadminctl "
        "-resetPasswordFor estudiante "
        "-newPassword -",
        clave_estudiante,
        clave_admin
    )


# ==========================================
# RESULTADO BASE
# ==========================================

def resultado_base(equipo):

    return {
        "id": equipo["id"],
        "nombre": equipo["nombre"],
        "ip": equipo["ip"],
        "cuenta": "NO VERIFICADA",
        "clave": "NO VERIFICADA",
        "permisos": "NO VERIFICADOS",
        "ssh": "NO VERIFICADO",
        "filevault": "NO VERIFICADO",
        "secure_token": "NO VERIFICADO",
        "accion": "NINGUNA",
        "estado": "PENDIENTE",
        "observacion": ""
    }


# ==========================================
# CONFIGURAR UN EQUIPO
# ==========================================

def configurar_equipo(
    equipo,
    clave_admin,
    clave_estudiante,
    modificar
):

    datos = resultado_base(equipo)

    ssh = None

    try:

        ssh = conectar_equipo(
            equipo,
            clave_admin
        )

        existe = existe_estudiante(ssh)

        datos["filevault"] = (
            verificar_filevault(ssh)
        )

        # ==================================
        # CUENTA EXISTENTE
        # ==================================

        if existe:

            datos["cuenta"] = "EXISTE"

            datos["permisos"] = (
                verificar_permisos(ssh)
            )

            datos["ssh"] = verificar_ssh(ssh)

            datos["secure_token"] = (
                verificar_secure_token(ssh)
            )

            datos["clave"] = verificar_clave(
                ssh,
                clave_estudiante
            )

            if (
                datos["permisos"] != "ESTANDAR"
                or datos["ssh"] != "NO MIEMBRO"
            ):

                datos["estado"] = (
                    "REQUIERE REVISION DE PERMISOS"
                )

                return datos

            if datos["clave"] == "CORRECTA":

                datos["estado"] = (
                    "CONTRASENA Y CUENTA CORRECTAS"
                )

                return datos

            if datos["clave"] == "NO VERIFICADA":

                datos["estado"] = (
                    "REQUIERE REVISION"
                )

                datos["observacion"] = (
                    "No se pudo comprobar la clave"
                )

                return datos

            if not modificar:

                datos["estado"] = (
                    "CLAVE DIFERENTE"
                )

                return datos

            # Comprobaciones de seguridad.

            if datos["filevault"] != "OFF":

                datos["estado"] = (
                    "REVISION FILEVAULT"
                )

                return datos

            if datos["secure_token"] != "DISABLED":

                datos["estado"] = (
                    "REVISION SECURE TOKEN"
                )

                return datos

            if verificar_sesion(ssh) != "INACTIVA":

                datos["estado"] = (
                    "REVISION SESION ESTUDIANTIL"
                )

                return datos

            datos["accion"] = (
                "RESTABLECIMIENTO INTENTADO"
            )

            cambiar_clave(
                ssh,
                clave_admin,
                clave_estudiante
            )

        # ==================================
        # CUENTA INEXISTENTE
        # ==================================

        else:

            datos["cuenta"] = "NO EXISTE"

            if not modificar:

                datos["estado"] = (
                    "REQUIERE CREACION"
                )

                return datos

            if datos["filevault"] != "OFF":

                datos["estado"] = (
                    "REVISION FILEVAULT"
                )

                return datos

            if not verificar_grupo_ssh(ssh):

                datos["estado"] = (
                    "REVISION RESTRICCIONES SSH"
                )

                return datos

            datos["accion"] = (
                "CREACION INTENTADA"
            )

            crear_estudiante(
                ssh,
                clave_admin,
                clave_estudiante
            )

        # ==================================
        # VALIDACION POSTERIOR
        # ==================================

        if not existe_estudiante(ssh):

            datos["estado"] = (
                "ERROR CUENTA NO CREADA"
            )

            return datos

        datos["cuenta"] = "EXISTE"

        datos["permisos"] = (
            verificar_permisos(ssh)
        )

        datos["ssh"] = verificar_ssh(ssh)

        datos["secure_token"] = (
            verificar_secure_token(ssh)
        )

        datos["clave"] = verificar_clave(
            ssh,
            clave_estudiante
        )

        if (
            datos["clave"] == "CORRECTA"
            and datos["permisos"] == "ESTANDAR"
            and datos["ssh"] == "NO MIEMBRO"
        ):

            datos["estado"] = (
                "CONFIGURADO CORRECTAMENTE"
            )

        else:

            datos["estado"] = (
                "REQUIERE REVISION"
            )

    except Exception as error:

        datos["estado"] = "ERROR"

        # No registrar salidas remotas privadas.

        datos["observacion"] = (
            type(error).__name__
        )

    finally:

        if ssh is not None:

            ssh.close()

    return datos


# ==========================================
# SELECCIONAR COMPUTADORES
# ==========================================

def seleccionar_equipos():

    equipos = comprobar_todos()

    if not equipos:

        print("No hay equipos registrados.")

        return []

    print("\nEQUIPOS DISPONIBLES")

    for numero, equipo in enumerate(
        equipos, start=1
    ):

        print(
            f"{numero}. "
            f"{equipo['id']} | "
            f"{equipo['nombre']} | "
            f"{equipo['estado']}"
        )

    entrada = input(
        "\nNumeros separados por coma, "
        "TODOS o 0 para cancelar: "
    ).strip().upper()

    if entrada == "0":

        return []

    if entrada == "TODOS":

        return equipos

    try:

        indices = sorted({
            int(numero.strip()) - 1
            for numero in entrada.split(",")
        })

        if any(
            indice < 0
            or indice >= len(equipos)
            for indice in indices
        ):

            raise ValueError()

        return [
            equipos[indice]
            for indice in indices
        ]

    except ValueError:

        print("Seleccion invalida.")

        return []


# ==========================================
# GUARDAR REPORTE
# ==========================================

def guardar_reporte(resultados):

    REPORTES.mkdir(
        parents=True,
        exist_ok=True
    )

    fecha = datetime.now().strftime(
        "%Y%m%d_%H%M%S"
    )

    ruta = REPORTES / (
        f"Configuracion_Estudiantes_{fecha}_"
        f"{uuid4().hex[:6]}.json"
    )

    with ruta.open(
        "w",
        encoding="utf-8"
    ) as archivo:

        json.dump(
            resultados,
            archivo,
            indent=4,
            ensure_ascii=False
        )

    print(f"\nReporte generado:\n{ruta}")


# ==========================================
# MOSTRAR RESULTADOS
# ==========================================

def mostrar_resultados(resultados):

    print("\n" + "=" * 65)

    print("RESULTADOS CUENTAS ESTUDIANTILES")

    print("=" * 65)

    for datos in resultados:

        print(f"\nEquipo: {datos['id']}")

        print(f"IP: {datos['ip']}")

        print(f"Cuenta: {datos['cuenta']}")

        print(f"Clave: {datos['clave']}")

        print(f"Permisos: {datos['permisos']}")

        print(f"Grupo SSH: {datos['ssh']}")

        print(f"FileVault: {datos['filevault']}")

        print(
            f"Secure Token: "
            f"{datos['secure_token']}"
        )

        print(f"Accion: {datos['accion']}")

        print(f"Estado: {datos['estado']}")

        if datos["observacion"]:

            print(
                f"Observacion: "
                f"{datos['observacion']}"
            )

    correctos = sum(
        datos["estado"] in {
            "CONFIGURADO CORRECTAMENTE",
            "CONTRASENA Y CUENTA CORRECTAS"
        }
        for datos in resultados
    )

    print("\n" + "=" * 65)

    print(f"Total equipos: {len(resultados)}")

    print(f"Correctos: {correctos}")

    print(
        f"Pendientes: "
        f"{len(resultados) - correctos}"
    )


# ==========================================
# OPERACION MASIVA
# ==========================================

def operar_estudiantes(modificar=False):

    equipos = seleccionar_equipos()

    if not equipos:

        return

    clave_estudiante = getpass(
        "\nContrasena institucional estudiante: "
    )

    if not clave_estudiante:

        print("La contrasena no puede estar vacia.")

        return

    if any(
        caracter in clave_estudiante
        for caracter in "\r\n\0"
    ):

        print("Contrasena no compatible.")

        return

    if modificar:

        confirmacion = getpass(
            "Repita la contrasena estudiante: "
        )

        if clave_estudiante != confirmacion:

            print("Las contrasenas no coinciden.")

            return

        del confirmacion

    print("\nCREDENCIALES ADMINISTRATIVAS")

    print("1. Misma clave administrativa")

    print("2. Claves administrativas independientes")

    print("0. Cancelar")

    modo = input(
        "\nSeleccione: "
    ).strip()

    if modo not in {"1", "2"}:

        return

    clave_comun = None

    if modo == "1":

        clave_comun = getpass(
            "Clave administrativa comun: "
        )

        if not clave_comun:

            return

        if clave_comun == clave_estudiante:

            print(
                "La clave administrativa debe "
                "ser diferente de la estudiantil."
            )

            return

    resultados = []

    tareas = []

    try:

        for equipo in equipos:

            if (
                equipo["estado"]
                != "SSH DISPONIBLE"
            ):

                datos = resultado_base(equipo)

                datos["estado"] = (
                    "SSH NO DISPONIBLE"
                )

                resultados.append(datos)

                continue

            if modo == "1":

                clave_admin = clave_comun

            else:

                clave_admin = getpass(
                    f"Clave administrativa "
                    f"{equipo['id']}: "
                )

            if (
                not clave_admin
                or clave_admin == clave_estudiante
                or any(
                    c in clave_admin
                    for c in "\r\n\0"
                )
            ):

                datos = resultado_base(equipo)

                datos["estado"] = (
                    "CREDENCIAL ADMIN OMITIDA"
                )

                resultados.append(datos)

                continue

            tareas.append(
                (equipo, clave_admin)
            )

        print("\nRESUMEN DE OPERACION")

        print(
            f"Equipos seleccionados: "
            f"{len(equipos)}"
        )

        print(
            f"Equipos a consultar: "
            f"{len(tareas)}"
        )

        if modificar:

            print(
                "Operacion: CREAR O UNIFICAR "
                "CUENTAS ESTUDIANTILES"
            )

            confirmar = input(
                "\nEscriba CONFIGURAR: "
            ).strip().upper()

            if confirmar != "CONFIGURAR":

                print("Operacion cancelada.")

                return

        else:

            print(
                "Operacion: VERIFICAR "
                "SIN CAMBIAR CONTRASENAS"
            )

        with ThreadPoolExecutor(
            max_workers=MAX_CONEXIONES
        ) as executor:

            futuros = [

                executor.submit(
                    configurar_equipo,
                    equipo,
                    clave_admin,
                    clave_estudiante,
                    modificar
                )

                for equipo, clave_admin in tareas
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

        clave_comun = None

        clave_estudiante = None

        if "clave_admin" in locals():

            del clave_admin

    resultados.sort(
        key=lambda datos: datos["id"]
    )

    mostrar_resultados(resultados)

    guardar_reporte(resultados)


# ==========================================
# MENU PRINCIPAL
# ==========================================

def menu_configurar_estudiantes():

    while True:

        print("\n" + "=" * 65)

        print(
            "CPCS - CONFIGURACION ESTUDIANTIL V6.3"
        )

        print("=" * 65)

        print(
            "1. Verificar contrasena estudiantil"
        )

        print(
            "2. Crear o unificar cuentas estudiante"
        )

        print("0. Regresar")

        opcion = input(
            "\nSeleccione una opcion: "
        ).strip()

        try:

            if opcion == "0":

                break

            elif opcion == "1":

                operar_estudiantes(
                    modificar=False
                )

            elif opcion == "2":

                operar_estudiantes(
                    modificar=True
                )

            else:

                print("Opcion invalida.")

        except KeyboardInterrupt:

            print("\nOperacion interrumpida.")

        except Exception as error:

            print(
                f"ERROR: {type(error).__name__}"
            )


if __name__ == "__main__":

    menu_configurar_estudiantes()
