
from inventario import consultar


def listar_usuarios(ssh):

    comando = (
        "dscl . -list /Users UniqueID | "
        "awk '$2 >= 500 && $2 < 65534'"
    )

    resultado, error = consultar(ssh, comando)

    print("\n=== USUARIOS LOCALES ===")
    print(resultado)

    if error:
        print(error)


def verificar_administradores(ssh):

    resultado, error = consultar(
        ssh,
        "dscl . -read /Groups/admin GroupMembership"
    )

    print("\n=== ADMINISTRADORES ===")
    print(resultado)

    if error:
        print(error)


def verificar_ssh(ssh):

    resultado, error = consultar(
        ssh,
        "dseditgroup -o checkmember "
        "-m estudiante com.apple.access_ssh"
    )

    print("\n=== ACCESO SSH ESTUDIANTE ===")
    print(resultado)

    if error:
        print(error)


def verificar_filevault(ssh):

    resultado, error = consultar(
        ssh,
        "fdesetup status"
    )

    print("\n=== FILEVAULT ===")
    print(resultado)

    if error:
        print(error)


def verificar_inicio_automatico(ssh):

    resultado, error = consultar(
        ssh,
        "defaults read "
        "/Library/Preferences/com.apple.loginwindow "
        "autoLoginUser"
    )

    print("\n=== INICIO AUTOMATICO ===")

    if resultado.strip():
        print(resultado)
    else:
        print("No se pudo confirmar el inicio automatico.")

    if error:
        print(error)


def verificar_usuario_activo(ssh):

    resultado, error = consultar(
        ssh,
        "stat -f '%Su' /dev/console"
    )

    print("\n=== USUARIO ACTIVO ===")
    print(resultado)

    if error:
        print(error)


def auditoria_usuarios(ssh):

    listar_usuarios(ssh)
    verificar_administradores(ssh)
    verificar_ssh(ssh)
    verificar_filevault(ssh)
    verificar_inicio_automatico(ssh)
    verificar_usuario_activo(ssh)


def menu_usuarios(ssh):

    while True:

        print("\n" + "=" * 55)
        print("     CPCS - ADMINISTRACION DE USUARIOS")
        print("=" * 55)

        print("1. Listar usuarios")
        print("2. Consultar administradores")
        print("3. Verificar acceso SSH estudiante")
        print("4. Verificar FileVault")
        print("5. Verificar inicio automatico")
        print("6. Consultar usuario activo")
        print("7. Auditoria completa de usuarios")
        print("0. Regresar")

        opcion = input(
            "\nSeleccione una opcion: "
        ).strip()

        acciones = {
            "1": listar_usuarios,
            "2": verificar_administradores,
            "3": verificar_ssh,
            "4": verificar_filevault,
            "5": verificar_inicio_automatico,
            "6": verificar_usuario_activo,
            "7": auditoria_usuarios
        }

        if opcion == "0":
            break

        if opcion in acciones:

            try:
                acciones[opcion](ssh)

            except Exception as error:
                print(f"Error: {error}")

        else:
            print("Opcion invalida")
