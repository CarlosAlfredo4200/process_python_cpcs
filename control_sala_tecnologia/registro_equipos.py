
import json
import ipaddress

from pathlib import Path
from datetime import datetime
from uuid import uuid4
from shutil import copy2

from equipos import (
    cargar_equipos,
    comprobar_todos,
    mostrar_equipos
)


BASE = Path(__file__).resolve().parent
CONFIG = BASE / "config"

ARCHIVO = CONFIG / "equipos.json"
RESPALDOS = BASE / "respaldos" / "config"


# ==========================================
# GUARDAR REGISTRO
# ==========================================

def guardar_equipos(equipos):

    CONFIG.mkdir(
        parents=True,
        exist_ok=True
    )

    RESPALDOS.mkdir(
        parents=True,
        exist_ok=True
    )

    if ARCHIVO.exists():

        fecha = datetime.now().strftime(
            "%Y%m%d_%H%M%S"
        )

        respaldo = RESPALDOS / (
            f"equipos_{fecha}_"
            f"{uuid4().hex[:6]}.json"
        )

        copy2(ARCHIVO, respaldo)

    temporal = ARCHIVO.with_suffix(".tmp")

    with temporal.open(
        "w", encoding="utf-8"
    ) as archivo:

        json.dump(
            equipos,
            archivo,
            indent=4,
            ensure_ascii=False
        )

    temporal.replace(ARCHIVO)

    print("\nRegistro guardado correctamente.")


# ==========================================
# GENERAR IDENTIFICADOR
# ==========================================

def siguiente_id(equipos):

    existentes = {
        e["id"].upper()
        for e in equipos
    }

    numero = 1

    while True:

        identificador = f"MAC-{numero:02d}"

        if identificador not in existentes:
            return identificador

        numero += 1


# ==========================================
# VALIDAR DIRECCION IP
# ==========================================

def solicitar_ip(equipos, actual=None):

    while True:

        entrada = input(
            f"Direccion IP [{actual or ''}]: "
        ).strip()

        entrada = entrada or actual

        try:

            ip = str(
                ipaddress.IPv4Address(entrada)
            )

        except (ValueError, TypeError):

            print("Direccion IP invalida.")
            continue

        duplicada = any(
            e["ip"] == ip
            and e["ip"] != actual
            for e in equipos
        )

        if duplicada:

            print("Esta IP ya esta registrada.")
            continue

        return ip


def solicitar_puerto(actual=22):

    while True:

        entrada = input(
            f"Puerto SSH [{actual}]: "
        ).strip()

        if not entrada:
            return actual

        try:

            puerto = int(entrada)

            if 1 <= puerto <= 65535:
                return puerto

        except ValueError:
            pass

        print("Puerto invalido.")


# ==========================================
# REGISTRAR COMPUTADOR
# ==========================================

def registrar_equipo():

    equipos = cargar_equipos()

    identificador = siguiente_id(equipos)

    print("\nREGISTRAR NUEVO MAC")
    print(f"Identificador: {identificador}")

    nombre = input(
        "Nombre del computador: "
    ).strip() or identificador

    ip = solicitar_ip(equipos)

    usuario = input(
        "Usuario administrativo: "
    ).strip()

    if not usuario:

        print("El usuario es obligatorio.")
        return

    if usuario.lower() == "estudiante":

        print(
            "No utilizar la cuenta estudiante "
            "para administracion."
        )

        return

    puerto = solicitar_puerto()

    ubicacion = input(
        "Ubicacion [Sala de tecnologia]: "
    ).strip() or "Sala de tecnologia"

    equipo = {
        "id": identificador,
        "nombre": nombre,
        "ip": ip,
        "usuario": usuario,
        "puerto": puerto,
        "ubicacion": ubicacion,
        "activo": True
    }

    print("\nDATOS DEL NUEVO EQUIPO")

    for clave, valor in equipo.items():
        print(f"{clave}: {valor}")

    confirmar = input(
        "\nEscriba REGISTRAR: "
    ).strip().upper()

    if confirmar != "REGISTRAR":
        return

    equipos.append(equipo)

    guardar_equipos(equipos)


# ==========================================
# SELECCIONAR REGISTRO
# ==========================================

def seleccionar_registro(equipos):

    if not equipos:

        print("No hay equipos registrados.")
        return None

    for numero, equipo in enumerate(
        equipos, start=1
    ):

        estado = (
            "ACTIVO"
            if equipo.get("activo", True)
            else "INACTIVO"
        )

        print(
            f"{numero}. "
            f"{equipo['id']} | "
            f"{equipo['nombre']} | "
            f"{equipo['ip']} | "
            f"{estado}"
        )

    entrada = input(
        "\nSeleccione equipo o 0: "
    ).strip()

    if not entrada.isdigit():
        return None

    indice = int(entrada) - 1

    if 0 <= indice < len(equipos):
        return equipos[indice]

    return None


# ==========================================
# EDITAR COMPUTADOR
# ==========================================

def editar_equipo():

    equipos = cargar_equipos()

    equipo = seleccionar_registro(equipos)

    if equipo is None:
        return

    print(
        "\nPresione Enter para conservar "
        "los valores actuales."
    )

    actualizado = equipo.copy()

    actualizado["nombre"] = input(
        f"Nombre [{equipo['nombre']}]: "
    ).strip() or equipo["nombre"]

    actualizado["ip"] = solicitar_ip(
        equipos,
        equipo["ip"]
    )

    actualizado["usuario"] = input(
        f"Usuario [{equipo['usuario']}]: "
    ).strip() or equipo["usuario"]

    if actualizado["usuario"].lower() == "estudiante":

        print("Usuario administrativo invalido.")
        return

    actualizado["puerto"] = solicitar_puerto(
        equipo.get("puerto", 22)
    )

    actualizado["ubicacion"] = input(
        f"Ubicacion [{equipo.get('ubicacion', '')}]: "
    ).strip() or equipo.get("ubicacion", "")

    if actualizado["ip"] != equipo["ip"]:

        print(
            "\nADVERTENCIA: los respaldos anteriores "
            "continuan asociados a la IP antigua."
        )

    confirmar = input(
        "\nEscriba GUARDAR: "
    ).strip().upper()

    if confirmar != "GUARDAR":
        return

    equipo.update(actualizado)

    guardar_equipos(equipos)


# ==========================================
# ACTIVAR O DESACTIVAR REGISTRO
# ==========================================

def cambiar_estado():

    equipos = cargar_equipos()

    equipo = seleccionar_registro(equipos)

    if equipo is None:
        return

    nuevo_estado = not equipo.get(
        "activo", True
    )

    accion = (
        "ACTIVAR"
        if nuevo_estado
        else "DESACTIVAR"
    )

    confirmar = input(
        f"\nEscriba {accion}: "
    ).strip().upper()

    if confirmar != accion:
        return

    equipo["activo"] = nuevo_estado

    guardar_equipos(equipos)


# ==========================================
# LISTADO GENERAL
# ==========================================

def listar_registros():

    equipos = cargar_equipos()

    print("\nEQUIPOS REGISTRADOS")
    print("=" * 80)

    for equipo in equipos:

        estado = (
            "ACTIVO"
            if equipo.get("activo", True)
            else "INACTIVO"
        )

        print(
            f"{equipo['id']} | "
            f"{equipo['nombre']} | "
            f"{equipo['ip']} | "
            f"{estado}"
        )

    print("=" * 80)
    print(f"Total: {len(equipos)}")


# ==========================================
# MENU
# ==========================================

def menu_registro_equipos():

    while True:

        print("\n" + "=" * 65)
        print("CPCS - REGISTRO DE COMPUTADORES")
        print("=" * 65)

        print("1. Listar equipos registrados")
        print("2. Registrar nuevo Mac")
        print("3. Editar computador")
        print("4. Activar o desactivar registro")
        print("5. Verificar disponibilidad SSH")
        print("0. Regresar")

        opcion = input(
            "\nSeleccione una opcion: "
        ).strip()

        try:

            if opcion == "0":
                break

            elif opcion == "1":
                listar_registros()

            elif opcion == "2":
                registrar_equipo()

            elif opcion == "3":
                editar_equipo()

            elif opcion == "4":
                cambiar_estado()

            elif opcion == "5":
                mostrar_equipos(
                    comprobar_todos()
                )

            else:
                print("Opcion invalida.")

        except Exception as error:

            print(f"ERROR: {error}")


if __name__ == "__main__":

    menu_registro_equipos()
