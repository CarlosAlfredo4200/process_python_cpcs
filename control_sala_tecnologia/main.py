
from equipos import (
    comprobar_todos,
    mostrar_equipos,
    seleccionar_equipo
)

from conexion import conectar_equipo

from inventario import (
    COMANDOS,
    consultar,
    generar_inventario,
    exportar_excel
)

from usuarios import menu_usuarios

from limpieza import menu_limpieza

from aplicaciones import menu_aplicaciones

from inventario_masivo import (
    generar_inventario_masivo
)

from registro_equipos import (
    menu_registro_equipos
)

from usuarios_masivo import (
    auditar_estudiantes
)

from configurar_estudiantes import (
    menu_configurar_estudiantes
)


VERSION = "6.3"


# ==========================================
# MENU INDIVIDUAL
# ==========================================

def menu_equipo(ssh, equipo):

    opciones = list(COMANDOS.keys())

    while True:

        print("\n" + "=" * 65)
        print(f"CPCS MAC MANAGER V{VERSION}")
        print("=" * 65)

        print(f"Equipo: {equipo['nombre']}")
        print(f"ID: {equipo['id']}")
        print(f"IP: {equipo['ip']}")
        print(f"Usuario: {equipo['usuario']}")

        print("-" * 65)

        for numero, nombre in enumerate(
            opciones, start=1
        ):

            print(f"{numero}. {nombre}")

        print("-" * 65)

        print("11. Generar inventario Excel")
        print("12. Administracion de usuarios")
        print("13. Mantenimiento y limpieza")
        print("14. Administracion de aplicaciones")
        print("0. Desconectar y regresar")

        opcion = input(
            "\nSeleccione una opcion: "
        ).strip()

        if opcion == "0":
            break

        try:

            transporte = ssh.get_transport()

            if (
                transporte is None
                or not transporte.is_active()
            ):

                print("Conexion SSH perdida.")
                break

            if opcion == "11":

                inventario = generar_inventario(ssh)

                exportar_excel(inventario)

            elif opcion == "12":

                menu_usuarios(ssh)

            elif opcion == "13":

                menu_limpieza(
                    ssh,
                    equipo["ip"]
                )

            elif opcion == "14":

                menu_aplicaciones(
                    ssh,
                    equipo["ip"]
                )

            elif opcion.isdigit():

                indice = int(opcion) - 1

                if 0 <= indice < len(opciones):

                    categoria = opciones[indice]

                    resultado, error = consultar(
                        ssh,
                        COMANDOS[categoria]
                    )

                    print("\n" + "=" * 65)
                    print(categoria.upper())
                    print("=" * 65)

                    print(resultado)

                    if error:
                        print(error)

                else:

                    print("Opcion invalida.")

            else:

                print("Opcion invalida.")

        except Exception as error:

            print(f"ERROR: {error}")


# ==========================================
# ADMINISTRAR EQUIPO
# ==========================================

def administrar_equipo():

    equipo = seleccionar_equipo()

    if equipo is None:
        return

    ssh = None

    try:

        ssh = conectar_equipo(equipo)

        menu_equipo(ssh, equipo)

    except KeyboardInterrupt:

        print("\nOperacion interrumpida.")

    except Exception as error:

        print(f"\nERROR: {error}")

    finally:

        if ssh is not None:

            ssh.close()

            print(
                f"\nConexion finalizada: "
                f"{equipo['nombre']}"
            )


# ==========================================
# ESTADO GENERAL
# ==========================================

def estado_general():

    equipos = comprobar_todos()

    mostrar_equipos(equipos)

    disponibles = sum(
        e["estado"] == "SSH DISPONIBLE"
        for e in equipos
    )

    print("\nRESUMEN DE LA SALA")

    print(f"Equipos activos: {len(equipos)}")

    print(f"SSH disponible: {disponibles}")

    print(
        f"SSH no disponible: "
        f"{len(equipos) - disponibles}"
    )


# ==========================================
# MENU PRINCIPAL
# ==========================================

def main():

    while True:

        print("\n" + "=" * 65)
        print("        COLEGIO PANAMERICANO")
        print("            COLOMBO SUECO")
        print(f"      CPCS MAC MANAGER V{VERSION}")
        print("=" * 65)

        print("1. Estado general de la sala")
        print("2. Seleccionar y administrar Mac")
        print("3. Generar inventario general Excel")
        print("4. Gestionar registro de computadores")
        print("5. Auditar cuentas estudiantiles")
        print("6. Configurar cuentas estudiantiles")
        print("0. Salir del programa")

        opcion = input(
            "\nSeleccione una opcion: "
        ).strip()

        try:

            if opcion == "1":

                estado_general()

            elif opcion == "2":

                administrar_equipo()

            elif opcion == "3":

                generar_inventario_masivo()

            elif opcion == "4":

                menu_registro_equipos()

            elif opcion == "5":

                auditar_estudiantes()

            elif opcion == "6":

                menu_configurar_estudiantes()

            elif opcion == "0":

                print("\nPrograma finalizado.")
                break

            else:

                print("Opcion invalida.")

        except KeyboardInterrupt:

            print("\nOperacion interrumpida.")

        except Exception as error:

            print(f"\nERROR: {error}")


if __name__ == "__main__":

    main()
