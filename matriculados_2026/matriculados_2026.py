import pandas as pd
import unicodedata
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

# --------------------------------------------------------------------
# 1. CONFIGURACIÓN GENERAL
# --------------------------------------------------------------------

ANIO = "2027"

input_columns = [0, 2, 5, 7, 16, 18]

ruta_pre_jardin = (
    "./data/DATA_PRE-JARDIN_JARDIN_TRANSICION/pre-jar-trans.xlsx"
)

ruta_primero_once = "./data/DATA_1_11/1-11-2026.xlsx"

ruta_salida = f"./base_matriculados_{ANIO}.xlsx"

GRADOS = [
    "PRE-JARDIN",
    "JARDIN",
    "TRANSICION",
    "PRIMERO",
    "SEGUNDO",
    "TERCERO",
    "CUARTO",
    "QUINTO",
    "SEXTO",
    "SEPTIMO",
    "OCTAVO",
    "NOVENO",
    "DECIMO",
    "ONCE"
]

# --------------------------------------------------------------------
# 2. NORMALIZAR TEXTOS
# --------------------------------------------------------------------

def normalizar_texto(texto):

    if pd.isna(texto):
        return ""

    texto = str(texto).strip().upper()

    texto = unicodedata.normalize("NFD", texto)

    texto = "".join(
        c for c in texto
        if unicodedata.category(c) != "Mn"
    )

    return " ".join(texto.split())


# --------------------------------------------------------------------
# 3. FUNCIÓN DE LIMPIEZA
# --------------------------------------------------------------------

def procesar_archivo(ruta_excel):

    data = pd.read_excel(
        ruta_excel,
        usecols=input_columns
    )

    # Asignar nombres a las columnas
    data.columns = [
        "Estudiante",
        "Acudiente",
        "Grado",
        "Concepto",
        "Abono",
        "Estado"
    ]

    df = data.copy()

    # Eliminar filas completamente vacías
    df = df.dropna(how="all")

    # Conservar únicamente filas con información real
    df = df.dropna(
        subset=["Estudiante", "Grado", "Concepto", "Estado"]
    )

    # Guardar identificación original antes de limpiar
    # el nombre del estudiante
    df["Identificador"] = (
        df["Estudiante"]
        .apply(normalizar_texto)
    )

    # Limpiar nombres
    df["Estudiante"] = (
        df["Estudiante"]
        .astype("string")
        .str.split("\n").str[0]
        .str.strip()
    )

    df["Acudiente"] = (
        df["Acudiente"]
        .astype("string")
        .str.split("\n").str[0]
        .str.strip()
    )

    # Excluir encabezados y textos informativos
    patrones_excluir = (
        r"^Principal\s*-|"
        r"^Sede\s*-|"
        r"^Estudiante$|"
        r"^www\.q10\.com|"
        r"^Total\s+Principal"
    )

    df = df[
        ~df["Estudiante"].str.contains(
            patrones_excluir,
            case=False,
            regex=True,
            na=False
        )
    ].copy()

    # Extraer año directamente del grado original
    df["Año"] = (
        df["Grado"]
        .astype("string")
        .str.extract(r"(20\d{2})", expand=False)
    )

    # Filtrar exclusivamente el año seleccionado
    df = df[df["Año"] == ANIO].copy()

    # Normalizar grado, concepto y estado
    df["Grado"] = df["Grado"].apply(normalizar_texto)

    df["Concepto"] = df["Concepto"].apply(normalizar_texto)

    df["Estado"] = df["Estado"].apply(normalizar_texto)

    # Extraer grado limpio
    df["Grado"] = df["Grado"].str.extract(
        r"^([A-Z]+(?:-[A-Z]+)*)",
        expand=False
    )

    # Conservar exclusivamente grados válidos
    df = df[df["Grado"].isin(GRADOS)].copy()

    # Conservar exclusivamente matrículas
    df = df[df["Concepto"] == "MATRICULA"].copy()

    # Eliminar registros exactamente iguales
    df = df.drop_duplicates()

    # Mostrar resultados por archivo
    print(f"\nArchivo procesado: {ruta_excel}")
    print(f"Año seleccionado: {ANIO}")
    print(f"Registros encontrados: {len(df)}")

    print("\nMatrículas pagadas por grado:")

    print(
        df[df["Estado"] == "PAGADO"]
        .groupby("Grado")
        .size()
    )

    return df.reset_index(drop=True)


# --------------------------------------------------------------------
# 4. PROCESAR AMBOS ARCHIVOS
# --------------------------------------------------------------------

df_pre_jardin = procesar_archivo(ruta_pre_jardin)

df_primero_once = procesar_archivo(ruta_primero_once)


# --------------------------------------------------------------------
# 5. UNIFICAR TODA LA INFORMACIÓN
# --------------------------------------------------------------------

data_ed = pd.concat(
    [df_pre_jardin, df_primero_once],
    ignore_index=True
)

# Priorizar registros pagados si existen duplicados
data_ed["_Prioridad"] = (
    data_ed["Estado"] == "PAGADO"
).astype(int)

data_ed = (
    data_ed
    .sort_values("_Prioridad", ascending=False)
    .drop_duplicates(
        subset=["Identificador", "Grado", "Año"],
        keep="first"
    )
    .drop(columns=["_Prioridad", "Identificador"])
    .reset_index(drop=True)
)

# Ordenar por grado
data_ed["Grado"] = pd.Categorical(
    data_ed["Grado"],
    categories=GRADOS,
    ordered=True
)

data_ed = (
    data_ed
    .sort_values(["Grado", "Estudiante"])
    .reset_index(drop=True)
)


# --------------------------------------------------------------------
# 6. MATRÍCULAS PAGADAS
# --------------------------------------------------------------------

data_ed_PAGADOS = data_ed[
    data_ed["Estado"] == "PAGADO"
].copy()


def pagados(grado):

    return data_ed_PAGADOS[
        data_ed_PAGADOS["Grado"] == grado
    ]


# --------------------------------------------------------------------
# 7. VERIFICACIÓN ESPECÍFICA DE JARDÍN
# --------------------------------------------------------------------

print("\n" + "=" * 60)
print(f"VERIFICACIÓN DE JARDÍN - {ANIO}")
print("=" * 60)

jardin = pagados("JARDIN")

print(
    jardin[
        ["Estudiante", "Grado", "Año", "Concepto", "Abono", "Estado"]
    ].to_string(index=False)
)

print(f"\nTOTAL JARDÍN PAGADOS: {len(jardin)}")


# --------------------------------------------------------------------
# 8. EXPORTAR BASE
# --------------------------------------------------------------------

data_ed.to_excel(
    ruta_salida,
    index=False
)

print("\nArchivo generado:", ruta_salida)


# --------------------------------------------------------------------
# 9. ESTILOS DE EXCEL
# --------------------------------------------------------------------

wb = load_workbook(ruta_salida)
ws = wb.active

ws.title = f"Matriculados {ANIO}"

header_fill = PatternFill(
    start_color="1F4E78",
    end_color="1F4E78",
    fill_type="solid"
)

header_font = Font(
    color="FFFFFF",
    bold=True,
    size=12
)

for cell in ws[1]:

    cell.fill = header_fill

    cell.font = header_font

    cell.alignment = Alignment(
        horizontal="center"
    )

# Congelar encabezados
ws.freeze_panes = "A2"

# Activar filtros
ws.auto_filter.ref = ws.dimensions

# Ajustar ancho de columnas
for column in ws.columns:

    max_len = max(
        len(str(cell.value))
        if cell.value is not None else 0
        for cell in column
    )

    ws.column_dimensions[
        column[0].column_letter
    ].width = max_len + 3


# --------------------------------------------------------------------
# 10. RESUMEN FINAL
# --------------------------------------------------------------------

fila = ws.max_row + 2

totales = {
    "TOTAL GENERAL": len(data_ed),

    "TOTAL PAGADOS": len(data_ed_PAGADOS),

    "TOTAL PENDIENTES": (
        len(data_ed) - len(data_ed_PAGADOS)
    )
}

# Generar totales automáticamente por grado
for grado in GRADOS:

    totales[f"PAGADOS {grado}"] = len(
        pagados(grado)
    )

for key, value in totales.items():

    ws[f"A{fila}"] = key

    ws[f"A{fila}"].font = Font(
        bold=True,
        size=11
    )

    ws[f"B{fila}"] = value

    ws[f"B{fila}"].font = Font(
        bold=True,
        size=12,
        color="007300"
    )

    fila += 1


# --------------------------------------------------------------------
# 11. NOTA FINAL
# --------------------------------------------------------------------

# Actualizar manualmente estos valores antes de activar
# la nota para el nuevo año.

# nota = (
#     "Nota: 18 son deudores morosos con más de 4 pensiones. "
#     "12 son de fundación y 20 sin reserva de cupo."
# )
#
# ws[f"A{fila+1}"] = nota
#
# ws[f"A{fila+1}"].font = Font(
#     bold=True,
#     italic=True,
#     size=11,
#     color="000080"
# )
#
# ws.merge_cells(f"A{fila+1}:E{fila+1}")
#
# ws[f"A{fila+1}"].alignment = Alignment(
#     horizontal="left"
# )


# --------------------------------------------------------------------
# 12. GUARDAR ARCHIVO FINAL
# --------------------------------------------------------------------

wb.save(ruta_salida)

print("\n" + "=" * 60)
print(f"RESUMEN GENERAL DE MATRÍCULAS {ANIO}")
print("=" * 60)

for key, value in totales.items():

    print(f"{key}: {value}")

print("\nArchivo FINAL generado correctamente.")