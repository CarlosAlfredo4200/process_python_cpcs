import pandas as pd
import unicodedata
import re
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

# --------------------------------------------------------------------
# 1. CONFIGURACIÓN GENERAL
# --------------------------------------------------------------------

ANIO = "2027"

MONTO_MINIMO = 300000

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
# 3. CONVERTIR VALORES MONETARIOS A NÚMEROS
# --------------------------------------------------------------------

def convertir_moneda(valor):

    if pd.isna(valor):
        return 0

    # Si ya es un número, conservar su valor
    if not isinstance(valor, str):
        try:
            return float(valor)
        except (ValueError, TypeError):
            return 0

    valor = valor.strip()

    # Eliminar símbolo de moneda y espacios
    valor = valor.replace("$", "")
    valor = re.sub(r"\s+", "", valor)

    # Formato colombiano: 935.385,50
    if "," in valor:
        valor = valor.replace(".", "")
        valor = valor.replace(",", ".")

    # Formato colombiano sin decimales: 935.385
    elif re.fullmatch(r"\d{1,3}(?:\.\d{3})+", valor):
        valor = valor.replace(".", "")

    # Convertir a número
    try:
        return float(valor)

    except (ValueError, TypeError):
        return 0


# --------------------------------------------------------------------
# 4. VALIDAR ESTADO DEL PAGO
# --------------------------------------------------------------------

def validar_pago(df):

    estado = df["Estado"].apply(normalizar_texto)

    valor_numerico = df["Estado"].apply(convertir_moneda)

    # Es válido si:
    # 1. Tiene estado PAGADO
    # 2. Tiene un valor superior a $300.000

    return (
        (estado == "PAGADO") |
        (valor_numerico > MONTO_MINIMO)
    )


# --------------------------------------------------------------------
# 5. FUNCIÓN DE LIMPIEZA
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
        subset=[
            "Estudiante",
            "Grado",
            "Concepto",
            "Estado"
        ]
    ).copy()

    # Guardar identificación original antes de limpiar el nombre
    df["Identificador"] = (
        df["Estudiante"]
        .apply(normalizar_texto)
    )

    # Limpiar nombres de estudiantes
    df["Estudiante"] = (
        df["Estudiante"]
        .astype("string")
        .str.split("\n").str[0]
        .str.strip()
    )

    # Limpiar nombres de acudientes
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

    # Normalizar grado y concepto
    df["Grado"] = df["Grado"].apply(normalizar_texto)

    df["Concepto"] = df["Concepto"].apply(normalizar_texto)

    # Conservar los valores numéricos originales de Estado
    df["Estado"] = df["Estado"].apply(
        lambda valor: normalizar_texto(valor)
        if isinstance(valor, str)
        else valor
    )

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

    print("\nMatrículas válidas por grado:")

    print(
        df[validar_pago(df)]
        .groupby("Grado")
        .size()
    )

    return df.reset_index(drop=True)


# --------------------------------------------------------------------
# 6. PROCESAR AMBOS ARCHIVOS
# --------------------------------------------------------------------

df_pre_jardin = procesar_archivo(ruta_pre_jardin)

df_primero_once = procesar_archivo(ruta_primero_once)


# --------------------------------------------------------------------
# 7. UNIFICAR TODA LA INFORMACIÓN
# --------------------------------------------------------------------

data_ed = pd.concat(
    [df_pre_jardin, df_primero_once],
    ignore_index=True
)

# Priorizar registros:
# 2 = PAGADO
# 1 = Valor superior a $300.000
# 0 = No válido

data_ed["_Prioridad"] = validar_pago(data_ed).astype(int)

data_ed.loc[
    data_ed["Estado"].apply(normalizar_texto) == "PAGADO",
    "_Prioridad"
] = 2

# Eliminar estudiantes duplicados conservando el mejor estado
data_ed = (
    data_ed
    .sort_values("_Prioridad", ascending=False, kind="stable")
    .drop_duplicates(
        subset=[
            "Identificador",
            "Grado",
            "Año"
        ],
        keep="first"
    )
    .drop(columns=[
        "_Prioridad",
        "Identificador"
    ])
    .reset_index(drop=True)
)

# Ordenar por grado
data_ed["Grado"] = pd.Categorical(
    data_ed["Grado"],
    categories=GRADOS,
    ordered=True
)

# Ordenar por grado y nombre del estudiante
data_ed = (
    data_ed
    .sort_values(["Grado", "Estudiante"])
    .reset_index(drop=True)
)


# --------------------------------------------------------------------
# 8. MATRÍCULAS CON PAGOS VÁLIDOS
# --------------------------------------------------------------------

# Incluye PAGADO o valor superior a $300.000

data_ed_PAGADOS = data_ed[
    validar_pago(data_ed)
].copy()


# Matrículas pagadas completamente según el estado

data_ed_PAGO_COMPLETO = data_ed[
    data_ed["Estado"].apply(normalizar_texto) == "PAGADO"
].copy()


# Matrículas válidas por valor superior al monto mínimo

data_ed_PAGO_PARCIAL = data_ed[
    (data_ed["Estado"].apply(normalizar_texto) != "PAGADO") &
    (data_ed["Estado"].apply(convertir_moneda) > MONTO_MINIMO)
].copy()


# Matrículas que no cumplen las condiciones

data_ed_PENDIENTES = data_ed[
    ~validar_pago(data_ed)
].copy()


# --------------------------------------------------------------------
# 9. CONSULTAR PAGOS POR GRADO
# --------------------------------------------------------------------

def pagados(grado):

    grado = normalizar_texto(grado)

    return data_ed_PAGADOS[
        data_ed_PAGADOS["Grado"] == grado
    ]


def pendientes(grado):

    grado = normalizar_texto(grado)

    return data_ed_PENDIENTES[
        data_ed_PENDIENTES["Grado"] == grado
    ]


# --------------------------------------------------------------------
# 10. VERIFICACIÓN ESPECÍFICA DE JARDÍN
# --------------------------------------------------------------------

print("\n" + "=" * 60)
print(f"VERIFICACIÓN DE JARDÍN - {ANIO}")
print("=" * 60)

jardin = pagados("JARDIN")

print(
    jardin[
        [
            "Estudiante",
            "Grado",
            "Año",
            "Concepto",
            "Abono",
            "Estado"
        ]
    ].to_string(index=False)
)

print(f"\nTOTAL JARDÍN VÁLIDOS: {len(jardin)}")


# --------------------------------------------------------------------
# 11. EXPORTAR BASE
# --------------------------------------------------------------------

data_ed.to_excel(
    ruta_salida,
    index=False
)

print("\nArchivo generado:", ruta_salida)


# --------------------------------------------------------------------
# 12. ESTILOS DE EXCEL
# --------------------------------------------------------------------

wb = load_workbook(ruta_salida)

ws = wb.active

ws.title = f"Matriculados {ANIO}"

# Estilo de encabezados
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


# --------------------------------------------------------------------
# 13. COLOREAR ESTADOS DE PAGO
# --------------------------------------------------------------------

columna_estado = data_ed.columns.get_loc("Estado") + 1

pagado_fill = PatternFill(
    fill_type="solid",
    fgColor="E2F0D9"
)

parcial_fill = PatternFill(
    fill_type="solid",
    fgColor="FFF2CC"
)

pendiente_fill = PatternFill(
    fill_type="solid",
    fgColor="FCE4D6"
)

for fila_excel in range(2, ws.max_row + 1):

    celda = ws.cell(
        row=fila_excel,
        column=columna_estado
    )

    estado = normalizar_texto(celda.value)

    valor = convertir_moneda(celda.value)

    if estado == "PAGADO":

        celda.fill = pagado_fill

        celda.font = Font(
            color="006100",
            bold=True
        )

    elif valor > MONTO_MINIMO:

        celda.fill = parcial_fill

        celda.font = Font(
            color="9C6500",
            bold=True
        )

    else:

        celda.fill = pendiente_fill

        celda.font = Font(
            color="9C0006",
            bold=True
        )


# --------------------------------------------------------------------
# 14. RESUMEN FINAL
# --------------------------------------------------------------------

fila = ws.max_row + 2

totales = {

    "TOTAL GENERAL": len(data_ed),

    "TOTAL PAGADOS": len(data_ed_PAGADOS),

    "TOTAL PAGOS COMPLETOS": len(data_ed_PAGO_COMPLETO),

    "TOTAL PAGOS PARCIALES VÁLIDOS": len(data_ed_PAGO_PARCIAL),

    "TOTAL PENDIENTES": len(data_ed_PENDIENTES)
}

# Generar totales automáticamente por grado
for grado in GRADOS:

    totales[f"PAGADOS {grado}"] = len(
        pagados(grado)
    )

# Escribir resumen en Excel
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
# 15. NOTA FINAL
# --------------------------------------------------------------------

nota = (
    f"Nota: Se consideran matrículas válidas los registros "
    f"con estado PAGADO o con un valor en la columna Estado "
    f"superior a ${MONTO_MINIMO:,.0f}."
)

nota = nota.replace(",", ".")

ws[f"A{fila + 1}"] = nota

ws[f"A{fila + 1}"].font = Font(
    bold=True,
    italic=True,
    size=11,
    color="000080"
)

ws.merge_cells(
    f"A{fila + 1}:G{fila + 1}"
)

ws[f"A{fila + 1}"].alignment = Alignment(
    horizontal="left",
    wrap_text=True
)

ws.row_dimensions[fila + 1].height = 30


# --------------------------------------------------------------------
# 16. AJUSTAR ANCHO DE COLUMNAS
# --------------------------------------------------------------------

for column in ws.columns:

    max_len = max(
        len(str(cell.value))
        if cell.value is not None else 0
        for cell in column
        if cell.row != fila + 1
    )

    ws.column_dimensions[
        column[0].column_letter
    ].width = max_len + 3


# --------------------------------------------------------------------
# 17. GUARDAR ARCHIVO FINAL
# --------------------------------------------------------------------

wb.save(ruta_salida)


# --------------------------------------------------------------------
# 18. MOSTRAR RESUMEN EN TERMINAL
# --------------------------------------------------------------------

print("\n" + "=" * 60)
print(f"RESUMEN GENERAL DE MATRÍCULAS {ANIO}")
print("=" * 60)

for key, value in totales.items():

    print(f"{key}: {value}")

print("\nArchivo FINAL generado correctamente.")