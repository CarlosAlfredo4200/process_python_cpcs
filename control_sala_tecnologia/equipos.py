
import json
import socket

from pathlib import Path
from concurrent.futures import ThreadPoolExecutor


BASE = Path(__file__).resolve().parent

ARCHIVO_EQUIPOS = BASE / "config" / "equipos.json"


def cargar_equipos():

    if not ARCHIVO_EQUIPOS.exists():
        raise FileNotFoundError(
            f"No existe {ARCHIVO_EQUIPOS}"
        )

    with ARCHIVO_EQUIPOS.open(
        encoding="utf-8-sig"
    ) as archivo:

        return json.load(archivo)


def comprobar_conexion(equipo):

    try:

        with socket.create_connection(
            (
                equipo["ip"],
                equipo.get("puerto", 22)
            ),
            timeout=3
        ):

            estado = "SSH DISPONIBLE"

    except OSError:

        estado = "SIN CONEXION SSH"

    return {
        **equipo,
        "estado": estado
    }


def comprobar_todos():

    equipos = [
        equipo for equipo in cargar_equipos()
        if equipo.get("activo", True)
    ]

    with ThreadPoolExecutor(
        max_workers=10
    ) as executor:

        return list(
            executor.map(
                comprobar_conexion,
                equipos
            )
        )


def mostrar_equipos(equipos):

    print("\n" + "=" * 90)
    print("CPCS - EQUIPOS REGISTRADOS")
    print("=" * 90)

    for numero, equipo in enumerate(
        equipos, start=1
    ):

        print(
            f"{numero}. "
            f"{equipo['id']} | "
            f"{equipo['nombre']} | "
            f"{equipo['ip']} | "
            f"{equipo.get('estado', 'SIN VERIFICAR')}"
        )

    print("=" * 90)
    print(f"Total equipos: {len(equipos)}")


def seleccionar_equipo():

    equipos = comprobar_todos()

    if not equipos:

        print("No hay equipos registrados.")
        return None

    mostrar_equipos(equipos)

    opcion = input(
        "\nSeleccione un equipo o 0 para salir: "
    ).strip()

    if opcion == "0":
        return None

    if not opcion.isdigit():

        print("Opcion invalida.")
        return None

    indice = int(opcion) - 1

    if not 0 <= indice < len(equipos):

        print("Equipo no valido.")
        return None

    equipo = equipos[indice]

    if equipo["estado"] != "SSH DISPONIBLE":

        print("El servicio SSH no esta disponible.")
        return None

    return equipo


if __name__ == "__main__":

    mostrar_equipos(
        comprobar_todos()
    )
