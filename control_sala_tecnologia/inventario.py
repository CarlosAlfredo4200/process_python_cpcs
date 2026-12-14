
from datetime import datetime
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill


COMANDOS = {
    "Informacion": "hostname; sw_vers; uname -m",

    "Hardware":
        "system_profiler SPHardwareDataType",

    "Almacenamiento":
        "df -h",

    "Aplicaciones":
        "ls -1 /Applications",

    "Usuarios":
        "ls -1 /Users",

    "Fotografias":
        """find "$HOME/Pictures" "$HOME/Downloads" "$HOME/Desktop" \
        -type f \\( -iname '*.jpg' -o -iname '*.jpeg' \
        -o -iname '*.png' -o -iname '*.heic' \\)""",

    "Videos":
        """find "$HOME/Movies" "$HOME/Downloads" "$HOME/Desktop" \
        -type f \\( -iname '*.mp4' -o -iname '*.mov' \
        -o -iname '*.avi' -o -iname '*.mkv' \\)""",

    "Documentos":
        """find "$HOME/Documents" "$HOME/Desktop" "$HOME/Downloads" \
        -type f \\( -iname '*.pdf' -o -iname '*.docx' \
        -o -iname '*.xlsx' -o -iname '*.pptx' \
        -o -iname '*.txt' \\)""",

    "Archivos pesados":
        'find "$HOME" -type f -size +100M',

    "Carpetas":
        'du -sh "$HOME/Desktop" '
        '"$HOME/Documents" '
        '"$HOME/Downloads" '
        '"$HOME/Pictures" '
        '"$HOME/Movies" '
        '"$HOME/Music"'
}


def consultar(ssh, comando):

    _, stdout, stderr = ssh.exec_command(
        comando,
        timeout=180
    )

    resultado = stdout.read().decode(
        "utf-8", errors="replace"
    )

    error = stderr.read().decode(
        "utf-8", errors="replace"
    )

    return resultado, error


def generar_inventario(ssh):

    inventario = {}

    for categoria, comando in COMANDOS.items():

        print(f"Consultando {categoria}...")

        try:

            resultado, error = consultar(
                ssh, comando
            )

            inventario[categoria] = {
                "resultado": resultado,
                "error": error
            }

        except Exception as e:

            inventario[categoria] = {
                "resultado": "",
                "error": str(e)
            }

    return inventario


def exportar_excel(inventario):

    libro = Workbook()
    libro.remove(libro.active)

    for categoria, datos in inventario.items():

        hoja = libro.create_sheet(
            title=categoria[:31]
        )

        hoja.append(["Información encontrada"])

        hoja["A1"].font = Font(
            bold=True,
            color="FFFFFF"
        )

        hoja["A1"].fill = PatternFill(
            "solid",
            fgColor="17365D"
        )

        for linea in datos["resultado"].splitlines():

            celda = hoja.cell(
                row=hoja.max_row + 1,
                column=1
            )

            celda.value = linea
            celda.data_type = "s"

        if datos["error"]:

            hoja.append(["Advertencias de acceso"])

            for linea in datos["error"].splitlines():

                celda = hoja.cell(
                    row=hoja.max_row + 1,
                    column=1
                )

                celda.value = linea
                celda.data_type = "s"

        hoja.column_dimensions["A"].width = 110
        hoja.freeze_panes = "A2"

    Path("reportes").mkdir(exist_ok=True)

    fecha = datetime.now().strftime(
        "%Y-%m-%d_%H-%M-%S"
    )

    ruta = f"reportes/Inventario_MAC_{fecha}.xlsx"

    libro.save(ruta)

    print(f"\nReporte generado: {ruta}")

    return ruta
