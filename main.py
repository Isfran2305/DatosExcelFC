import os
import re
import pandas as pd
from openpyxl import load_workbook
from tabulate import tabulate

ARCHIVO = "datos.xlsx"

PALABRAS_CORTE_DEFINITIVO = [
    "TOTAL 1",
    "OCEAN FREIGHT",
    "T/T",
    "BALANCE",
    "CONDITIONS",
    "BANK",
    "ADDRESS",
    "PORT",
    "DELIVERY",
    "PRICE IS VALID",
]

PALABRAS_NO_ITEM = [
    "COST",
    "CONSOLIDATE",
    "FREIGHT",
    "TOTAL",
    "PAYMENT",
    "BALANCE"
]

# ===============================
# UTILIDADES
# ===============================

def limpio(valor):
    if valor is None:
        return ""
    return re.sub(r"\s+", " ", str(valor)).strip()

def es_valido(valor):
    v = limpio(valor)
    return v != "" and v.lower() != "nan"

def es_item_real(item_no):
    texto = limpio(item_no).upper()
    if texto == "":
        return False
    return not any(p in texto for p in PALABRAS_NO_ITEM)

def contiene_palabra_corte(fila):
    for v in fila.values:
        texto = limpio(v).upper()
        if any(p in texto for p in PALABRAS_CORTE_DEFINITIVO):
            return True
    return False

def truncar(texto, largo=80):
    if len(texto) <= largo:
        return texto
    return texto[:largo].rstrip() + "..."

def obtener_columna(df, contiene):
    contiene = contiene.upper()
    for col in df.columns:
        if contiene in col.upper():
            return col
    return None

# ===============================
# DETECTAR ENCABEZADO
# ===============================

def detectar_fila_encabezado(path):
    wb = load_workbook(path, data_only=True)
    ws = wb.active

    for r in range(1, 80):
        fila = [limpio(c.value).upper() for c in ws[r]]
        if "ITEM NO." in fila and "DESCRIPTION" in fila:
            return r - 1

    raise RuntimeError("No se pudo detectar el encabezado real")

# ===============================
# LEER TABLA
# ===============================

def leer_tabla():
    header = detectar_fila_encabezado(ARCHIVO)

    df = pd.read_excel(
        ARCHIVO,
        header=header,
        engine="openpyxl"
    )

    df = df.dropna(axis=1, how="all")
    df = df.dropna(axis=0, how="all")
    df.columns = [str(c).strip() for c in df.columns]
    df = df.loc[:, ~df.columns.str.match(r"^Unnamed", na=False)]

    return df.reset_index(drop=True)

# ===============================
# AGRUPAR ÍTEMS (POR ITEM NO.)
# ===============================

def agrupar_items(df):
    items = []
    item_actual = None

    col_gw = obtener_columna(df, "ESTIMATED TOTAL G.W")
    col_price = obtener_columna(df, "UNIT PRICE")
    col_package = obtener_columna(df, "PACKAGE")
    col_packing_ref = obtener_columna(df, "PACKING")

    for _, fila in df.iterrows():

        if contiene_palabra_corte(fila):
            break

        item_no = fila.get("ITEM NO.")
        descripcion = fila.get("DESCRIPTION")
        total = fila.get("TOTAL AMOUNT")

        # Nuevo ítem real
        if es_item_real(item_no):
            if item_actual and item_actual["TOTAL"] > 0:
                items.append(item_actual)

            item_actual = {
                "ITEM NO.": limpio(item_no),
                "DESCRIPCIONES": [],
                "PACKING": None,
                "ESTIMATED_GW": None,
                "UNIT_PRICE": None,
                "TOTAL": 0.0
            }

        if not item_actual:
            continue

        # Descripciones
        if es_valido(descripcion):
            item_actual["DESCRIPCIONES"].append(limpio(descripcion))

        # PACKING
        if item_actual["PACKING"] is None:
            packing = None
            if col_package:
                packing = fila.get(col_package)
            if not packing and col_packing_ref:
                packing = fila.get(col_packing_ref)
            if es_valido(packing):
                item_actual["PACKING"] = limpio(packing)

        # ESTIMATED G.W
        if item_actual["ESTIMATED_GW"] is None and col_gw:
            gw = fila.get(col_gw)
            if es_valido(gw):
                try:
                    item_actual["ESTIMATED_GW"] = float(gw)
                except ValueError:
                    pass

        # UNIT PRICE
        if item_actual["UNIT_PRICE"] is None and col_price:
            price = fila.get(col_price)
            if es_valido(price):
                try:
                    item_actual["UNIT_PRICE"] = float(price)
                except ValueError:
                    pass

        # TOTAL
        if es_valido(total):
            try:
                item_actual["TOTAL"] += float(total)
            except ValueError:
                pass

    # Agregar último ítem solo si tiene TOTAL > 0
    if item_actual and item_actual["TOTAL"] > 0:
        items.append(item_actual)

    return items

# ===============================
# MOSTRAR TABLA
# ===============================

def mostrar_tabla(items):
    tabla = []

    for item in items:
        descripcion = truncar(" | ".join(item["DESCRIPCIONES"]), 80)

        tabla.append([
            item["ITEM NO."],
            descripcion,
            item["PACKING"] or "",
            f"{item['ESTIMATED_GW']:.0f}" if item["ESTIMATED_GW"] else "",
            f"${item['UNIT_PRICE']:,.2f}" if item["UNIT_PRICE"] else "",
            f"${item['TOTAL']:,.2f}",
        ])

    headers = [
        "ITEM NO.",
        "DESCRIPTION",
        "PACKING",
        "EST. G.W (KG)",
        "UNIT PRICE USD",
        "TOTAL USD",
    ]

    print("\n📦 RESUMEN DE ÍTEMS (VISTA TABLA)\n")
    print(
        tabulate(
            tabla,
            headers=headers,
            tablefmt="fancy_grid",
            colalign=("center", "left", "left", "center", "right", "right")
        )
    )

# ===============================
# MAIN
# ===============================

def main():
    if not os.path.exists(ARCHIVO):
        print("❌ No se encontró datos.xlsx")
        return

    df = leer_tabla()
    items = agrupar_items(df)
    mostrar_tabla(items)

if __name__ == "__main__":
    main()

