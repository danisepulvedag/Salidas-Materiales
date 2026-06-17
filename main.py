"""
Registro de salidas de materiales a proyectos desde SAP y Defontana.

Lógica:
1. SAP: filtrar movimientos 601, 602, 647, 648.
2. Anular pares 601↔602 y 647↔648 con misma Referencia + Material + cantidad.
3. Cruzar salidas SAP restantes con PARTE DE ENTRADA de Defontana
   (misma cantidad, hasta 30 días después → son traslados a Defontana, NO salidas a proyecto).
4. Salidas SAP sin cruce → salidas reales a proyecto desde SAP.
5. Defontana: "52 Guia de Despacho" y "ORDEN DE MANTENIMIEN" (ventas Shopify)
   con Salida neta > 0 → salidas reales a proyecto.
6. Cruce de branding: guías de SKUs origen (ej. 414021) que coinciden con un
   PARTE DE ENTRADA del SKU destino (ej. 416854) dentro de la ventana de 30 días,
   o que salen desde BODEGA CONCATENA BRANDING, se marcan como traslados de branding
   y se excluyen como salidas reales. Los pares están definidos en PARES_BRANDING.
7. Material 415556 = 416407 (descontinuado, renombrado).
8. Para salidas Defontana: relacionar Numero de guía con Movimientos Defontana año
   para obtener C.Negocio (CENE).
   - Si año 2024 o 2025: mapear CENE antiguo → CENE nuevo (desde Diccionario).
   - Si año 2026: usar CENE tal cual.
   - CLIENTE: 3ra columna del Diccionario según CENE nuevo.
   - Las ORDEN DE MANTENIMIEN no tienen CENE; su rubro es siempre E-COMMERCE.
"""

import os
import glob
import pandas as pd
from datetime import timedelta

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SAP_FILE = os.path.join(BASE_DIR, "Salidas_materiales.XLS")
DICCIONARIO_FILE = os.path.join(BASE_DIR, "Diccionario.xlsx")
PEP_SAP_FILE = os.path.join(BASE_DIR, "Listado PEP SAP.xlsx")
CENTROS_FILE = os.path.join(BASE_DIR, "Centros-de-Negocios-20200123182945996004-1778527902610.xlsx")
MOVIMIENTOS_PATTERN = os.path.join(BASE_DIR, "Movimientos Defontana *.CSV")
OUTPUT_FILE = os.path.join(BASE_DIR, "salidas_a_proyectos.xlsx")
OUTPUT_MENSUAL_FILE = os.path.join(BASE_DIR, "salidas_mensuales.xlsx")

SKU_ALIAS = {415556: 416407}
MOVS_SALIDA = {601, 647}
MOVS_ENTRADA = {602, 648}
PARES = {602: 601, 648: 647}
VENTANA_DIAS = 30       # ventana máxima para cruzar SAP → Defontana
VENTANA_ALERTA = 10     # días a partir de los cuales se agrega nota de alerta
FECHA_INICIO = pd.Timestamp("2024-01-01")  # ignorar movimientos anteriores a esta fecha

# Documentos Defontana que representan salidas reales de materiales
DOCS_SALIDA_PROYECTO = {"52 Guia de Despacho", "ORDEN DE MANTENIMIEN"}

# Pares de branding: origen (SAP+Defontana) → destino (solo Defontana, vía PARTE DE ENTRADA)
PARES_BRANDING = {
    414021: 416854,
    417431: 418104,
    417703: 417704,
    416377: 417280,
}

# Mapeo inverso: SKU brandeado → SKU original (para normalizar salidas en el resultado final)
REVERSA_BRANDING = {v: k for k, v in PARES_BRANDING.items()}


# ---------------------------------------------------------------------------
# 1. SAP
# ---------------------------------------------------------------------------

def leer_sap() -> pd.DataFrame:
    df = pd.read_csv(SAP_FILE, sep="\t", encoding="utf-16")
    df["Material"] = df["Material"].replace(SKU_ALIAS)
    df["Fe.contab."] = pd.to_datetime(df["Fe.contab."], format="%d.%m.%Y", errors="coerce")
    df["qty_abs"] = df["Cantidad"].abs()
    return df


def filtrar_movimientos(df: pd.DataFrame) -> pd.DataFrame:
    movs = MOVS_SALIDA | MOVS_ENTRADA
    return df[df["CMv"].isin(movs)].copy()


def anular_pares(df: pd.DataFrame) -> pd.DataFrame:
    """
    Cancela salidas en dos pasadas:
    1. Pares estándar: 602 cancela 601, 648 cancela 647.
    2. Auto-reversiones: 647/601 con Cantidad negativa cancela 647/601 positivo
       con mismo Material + Referencia + |cantidad| (SAP a veces revierte con
       el mismo CMv en negativo en lugar de usar 648/602).
    Devuelve solo las salidas positivas no anuladas.
    """
    # En SAP los movimientos de salida (601/647) tienen Cantidad negativa.
    # Si aparece un 647/601 con Cantidad positiva es una auto-reversión.
    salidas_pos = df[df["CMv"].isin(MOVS_SALIDA) & (df["Cantidad"] < 0)].sort_values("Fe.contab.").copy()
    salidas_neg = df[df["CMv"].isin(MOVS_SALIDA) & (df["Cantidad"] > 0)].sort_values("Fe.contab.").copy()
    entradas    = df[df["CMv"].isin(MOVS_ENTRADA)].sort_values("Fe.contab.").copy()

    anuladas = set()

    # Pasada 1: pares estándar (602↔601, 648↔647)
    for _, dev in entradas.iterrows():
        mov_par = PARES[dev["CMv"]]
        candidatas = salidas_pos[
            (~salidas_pos.index.isin(anuladas))
            & (salidas_pos["CMv"] == mov_par)
            & (salidas_pos["Material"] == dev["Material"])
            & (salidas_pos["Referencia"] == dev["Referencia"])
            & (salidas_pos["qty_abs"] == dev["qty_abs"])
        ]
        if not candidatas.empty:
            anuladas.add(candidatas.index[0])

    # Pasada 2: auto-reversiones (647 negativo cancela 647 positivo)
    for _, dev in salidas_neg.iterrows():
        candidatas = salidas_pos[
            (~salidas_pos.index.isin(anuladas))
            & (salidas_pos["CMv"] == dev["CMv"])
            & (salidas_pos["Material"] == dev["Material"])
            & (salidas_pos["Referencia"] == dev["Referencia"])
            & (salidas_pos["qty_abs"] == dev["qty_abs"])
        ]
        if not candidatas.empty:
            anuladas.add(candidatas.index[0])

    reales = salidas_pos[~salidas_pos.index.isin(anuladas)].copy()
    n_anuladas = len(salidas_pos) - len(reales)
    n_auto = len(salidas_neg)
    print(f"  SAP: {len(salidas_pos)} salidas, {n_anuladas} anuladas ({n_auto} auto-reversiones), {len(reales)} reales")
    return reales


# ---------------------------------------------------------------------------
# 2. Defontana (archivos SKU)
# ---------------------------------------------------------------------------

def _parse_csv_defontana(filepath: str) -> pd.DataFrame:
    sku_raw = int(os.path.basename(filepath).split("_")[0])
    sku = SKU_ALIAS.get(sku_raw, sku_raw)

    lines = open(filepath, encoding="latin-1").readlines()
    rows = []
    for line in lines[2:]:                          # skip cabecera período + columnas
        parts = line.strip().split(";")
        if len(parts) >= 8:
            rows.append(parts[:14])

    cols = [
        "Codigo", "Descripcion", "Fecha", "Documento", "Numero",
        "Bodega", "Entrada", "Salida", "Saldo",
        "ValorUnitario", "EntradaVal", "SalidaVal", "SaldoVal", "CostoUnit",
    ]
    df = pd.DataFrame(rows, columns=cols)
    df["SKU"] = sku
    df["Fecha"] = pd.to_datetime(df["Fecha"], format="%d/%m/%Y", errors="coerce")
    df["Entrada"] = pd.to_numeric(df["Entrada"], errors="coerce").fillna(0)
    df["Salida"] = pd.to_numeric(df["Salida"], errors="coerce").fillna(0)
    df["Documento"] = df["Documento"].str.strip()
    df["Numero"] = df["Numero"].str.strip()
    return df


def leer_defontana() -> pd.DataFrame:
    archivos = sorted(glob.glob(os.path.join(BASE_DIR, "*_*.csv")))
    dfs = [_parse_csv_defontana(f) for f in archivos]
    df = pd.concat(dfs, ignore_index=True)
    print(f"  Defontana SKU: {len(archivos)} archivos, {len(df)} filas totales")
    return df


def partes_entrada(defontana: pd.DataFrame) -> pd.DataFrame:
    return defontana[defontana["Documento"] == "PARTE DE ENTRADA"].copy()


def guias_despacho_netas(defontana: pd.DataFrame) -> pd.DataFrame:
    """
    Agrupa 52 Guia de Despacho y ORDEN DE MANTENIMIEN (ventas Shopify) por
    (SKU, Fecha, Numero, Documento) y calcula Salida neta = sum(Salida) - sum(Entrada).
    Solo incluye filas con Salida neta > 0 (excluye traslados entre bodegas).
    """
    gd = defontana[defontana["Documento"].isin(DOCS_SALIDA_PROYECTO)].copy()
    neto = (
        gd.groupby(["SKU", "Fecha", "Numero", "Documento"], as_index=False)
        .agg(Salida_neta=("Salida", "sum"), Entrada_total=("Entrada", "sum"))
    )
    neto["CANTIDAD"] = neto["Salida_neta"] - neto["Entrada_total"]
    neto = neto[neto["CANTIDAD"] > 0].copy()
    n_guias = (neto["Documento"] == "52 Guia de Despacho").sum()
    n_shop  = (neto["Documento"] == "ORDEN DE MANTENIMIEN").sum()
    print(f"  Defontana SKU: {n_guias} guías de despacho y {n_shop} órdenes Shopify con salida neta > 0")
    return neto


# ---------------------------------------------------------------------------
# 3. Movimientos Defontana (archivo contable) → C.Negocio por guía
# ---------------------------------------------------------------------------

def leer_movimientos_defontana() -> dict:
    """
    Lee los archivos Movimientos Defontana <año>.CSV y construye un diccionario:
        {(año, numero_guia): [lista de C.Negocio]}

    Para cada número de guía en un año dado, retorna todos los C.Negocio
    distintos con valor no nulo.
    """
    lookup: dict = {}
    archivos = sorted(glob.glob(MOVIMIENTOS_PATTERN))
    for filepath in archivos:
        year = int(os.path.basename(filepath).split()[-1].replace(".CSV", ""))
        df = pd.read_csv(filepath, sep=";", encoding="latin-1")
        df = df[df["C.Negocio"].notna() & (df["C.Negocio"].str.strip() != "")]
        for num, grupo in df.groupby("Número"):
            cenes = grupo["C.Negocio"].str.strip().unique().tolist()
            key = (year, int(num))
            if key in lookup:
                # Combinar sin duplicados si aparece en múltiples cuentas
                existing = lookup[key]
                lookup[key] = existing + [c for c in cenes if c not in existing]
            else:
                lookup[key] = cenes
    print(f"  Movimientos Defontana: {len(archivos)} archivos, {len(lookup)} guías indexadas")
    return lookup


# ---------------------------------------------------------------------------
# 4. Diccionario CENE antiguo → nuevo + cliente
# ---------------------------------------------------------------------------

def leer_diccionario() -> tuple[dict, dict]:
    """
    Retorna:
        antiguo_a_nuevo: {cene_antiguo: (cene_nuevo, cliente)}
        nuevo_a_cliente: {cene_nuevo: cliente}   ← para resolver 2026 directamente

    El diccionario tiene entradas duplicadas por cada CENE: la fila con el cambio
    real (NUEVO ≠ ANTIGUO) y una fila "mismo→mismo". Se prioriza el cambio real.
    """
    dic = pd.read_excel(DICCIONARIO_FILE, engine="openpyxl")
    dic.columns = ["CENE_ANTIGUO", "CENE_NUEVO", "PROYECTO"]
    dic = dic.dropna(subset=["CENE_ANTIGUO", "CENE_NUEVO"])
    dic["CENE_ANTIGUO"] = dic["CENE_ANTIGUO"].str.strip()
    dic["CENE_NUEVO"] = dic["CENE_NUEVO"].str.strip()

    # Para cada CENE_ANTIGUO: preferir la fila donde NUEVO ≠ ANTIGUO (cambio real).
    # Si solo existe mismo→mismo, usar esa.
    antiguo_a_nuevo: dict = {}
    for cene_ant, grupo in dic.groupby("CENE_ANTIGUO"):
        cambios = grupo[grupo["CENE_NUEVO"] != cene_ant]
        fila = cambios.iloc[0] if not cambios.empty else grupo.iloc[0]
        antiguo_a_nuevo[cene_ant] = (fila["CENE_NUEVO"], fila["PROYECTO"])

    nuevo_a_cliente = {
        row["CENE_NUEVO"]: row["PROYECTO"]
        for _, row in dic.iterrows()
    }
    n_cambios = sum(1 for ant, (nuevo, _) in antiguo_a_nuevo.items() if ant != nuevo)
    print(f"  Diccionario: {len(antiguo_a_nuevo)} entradas ({n_cambios} con cambio de CENE)")
    return antiguo_a_nuevo, nuevo_a_cliente


def leer_pep_sap() -> dict:
    """
    Carga Listado PEP SAP.xlsx y retorna {codigo_proyecto: (nombre_proyecto, rubro)}.
    Columnas esperadas: codigo proyecto | nombre proyecto | rubro.
    """
    df = pd.read_excel(PEP_SAP_FILE, engine="openpyxl", header=0)
    df.columns = ["CODIGO_PROYECTO", "NOMBRE_PROYECTO", "RUBRO"]
    df = df.dropna(subset=["CODIGO_PROYECTO"])
    df["CODIGO_PROYECTO"] = df["CODIGO_PROYECTO"].astype(str).str.strip()
    lookup = {
        row["CODIGO_PROYECTO"]: (row["NOMBRE_PROYECTO"], row["RUBRO"])
        for _, row in df.iterrows()
    }
    print(f"  PEP SAP: {len(lookup)} entradas cargadas")
    return lookup


def leer_centros_negocio() -> dict:
    """
    Carga el archivo de Centros de Negocios y retorna {id_negocio: descripcion}.
    Los rubros están en los IDs de 9 caracteres (ej. COMU06004 → RIDE HAILING).
    """
    df = pd.read_excel(CENTROS_FILE, engine="openpyxl")
    df.columns = [c.strip() for c in df.columns]
    rubros = df[df["ID Negocio"].str.len() == 9].copy()
    lookup = dict(zip(rubros["ID Negocio"].str.strip(), rubros["Descripción"].str.strip()))
    print(f"  Centros de Negocio: {len(lookup)} rubros cargados")
    return lookup


def resolver_rubro(codigo_proyecto: str, centros: dict) -> str | None:
    """
    Dado un CODIGO PROYECTO (puede ser 'A / B' para múltiples CENEs),
    extrae el prefijo de 9 chars de cada CENE y lo busca en centros.
    Devuelve los rubros únicos unidos por ' / '.
    """
    if not codigo_proyecto:
        return None
    rubros = []
    for cene in str(codigo_proyecto).split(" / "):
        cene = cene.strip()
        if len(cene) >= 9:
            rubro = centros.get(cene[:9])
            if rubro and rubro not in rubros:
                rubros.append(rubro)
    return " / ".join(rubros) if rubros else None


def resolver_cene(cene_raw: str, year: int, antiguo_a_nuevo: dict, nuevo_a_cliente: dict):
    """
    Dado un C.Negocio bruto y el año de la salida, devuelve (cene_final, cliente).
    - 2024/2025: mapear antiguo → nuevo via diccionario.
    - 2026:      usar cene_raw tal cual y buscar cliente por cene_nuevo.
    """
    if year in (2024, 2025):
        if cene_raw in antiguo_a_nuevo:
            cene_nuevo, cliente = antiguo_a_nuevo[cene_raw]
        else:
            cene_nuevo = cene_raw
            cliente = nuevo_a_cliente.get(cene_raw)
    else:
        cene_nuevo = cene_raw
        cliente = nuevo_a_cliente.get(cene_raw)
    return cene_nuevo, cliente


# ---------------------------------------------------------------------------
# 5. Cruzar SAP con Defontana PARTE DE ENTRADA
# ---------------------------------------------------------------------------

def cruzar_sap_defontana(
    sap_salidas: pd.DataFrame,
    pe: pd.DataFrame,
) -> pd.DataFrame:
    """
    Empareja cada PARTE DE ENTRADA de Defontana con la salida SAP más cercana
    (mismo SKU, misma cantidad, dentro de [PE_fecha - VENTANA_DIAS, PE_fecha]).
    Iteramos desde el PE hacia el SAP para evitar que una salida lejana
    capture un PE antes que la salida del mismo día.

    Salidas SAP emparejadas = traslados a Defontana (no van directamente a proyecto).
    """
    sap = sap_salidas.copy()
    sap["matched_defontana"] = False
    sap["gap_dias"] = pd.NA

    for _, pe_row in pe.sort_values("Fecha").iterrows():
        sku = pe_row["SKU"]
        qty = pe_row["Entrada"]
        fecha_pe = pe_row["Fecha"]
        if pd.isna(fecha_pe):
            continue

        ventana_inicio = fecha_pe - timedelta(days=VENTANA_DIAS)
        candidatas = sap[
            (~sap["matched_defontana"])
            & (sap["Material"] == sku)
            & (sap["qty_abs"] == qty)
            & (sap["Fe.contab."] >= ventana_inicio)
            & (sap["Fe.contab."] <= fecha_pe)
        ]

        if candidatas.empty:
            continue

        mejor_idx = (fecha_pe - candidatas["Fe.contab."]).abs().idxmin()
        gap = (fecha_pe - sap.at[mejor_idx, "Fe.contab."]).days

        sap.at[mejor_idx, "matched_defontana"] = True
        sap.at[mejor_idx, "gap_dias"] = gap

    n_match = sap["matched_defontana"].sum()
    n_sap = (~sap["matched_defontana"]).sum()
    print(f"  Cruce SAP→Defontana: {n_match} traslados a Defontana, {n_sap} salidas directas a proyecto")
    return sap


def guias_branding_bodega(defontana: pd.DataFrame, sku_origen: int) -> frozenset:
    """
    Retorna el conjunto de (Fecha, Numero) de guías 52 del sku_origen
    con neto de salida positivo desde BODEGA CONCATENA BRANDING.
    Estas guías envían stock al proceso de branding sin importar el gap
    con el PARTE DE ENTRADA del destino.
    """
    df = defontana[
        (defontana["SKU"] == sku_origen)
        & (defontana["Documento"] == "52 Guia de Despacho")
        & (defontana["Bodega"].str.contains("CONCATENA BRANDING", case=False, na=False))
    ].copy()
    neto = (
        df.groupby(["Fecha", "Numero"], as_index=False)
        .agg(Salida_sum=("Salida", "sum"), Entrada_sum=("Entrada", "sum"))
    )
    neto["neto"] = neto["Salida_sum"] - neto["Entrada_sum"]
    keys = neto[neto["neto"] > 0]
    return frozenset(zip(keys["Fecha"], keys["Numero"]))


def cruzar_defontana_branding(
    guias_origen: pd.DataFrame,
    pe_destino: pd.DataFrame,
    branding_bodega_keys: frozenset,
    sku_origen: int = 0,
    sku_destino: int = 0,
) -> pd.DataFrame:
    """
    Marca como traslado de branding las guías 414021 usando dos criterios:
    1. PE-first: PE de 416854 con qty+fecha coincidente (ventana VENTANA_DIAS).
    2. Bodega: guía con neto positivo desde BODEGA CONCATENA BRANDING
       (stock que va al proceso de branding sin match temporal exacto).
    Las ORDEN DE MANTENIMIEN nunca se tocan (son ventas Shopify reales).
    """
    g = guias_origen.copy()
    g["matched_branding"] = False

    solo_guias = g["Documento"] == "52 Guia de Despacho"

    # Criterio 1: PE-first por cantidad + fecha
    n_pe = 0
    for _, pe_row in pe_destino.sort_values("Fecha").iterrows():
        qty      = pe_row["Entrada"]
        fecha_pe = pe_row["Fecha"]
        if pd.isna(fecha_pe):
            continue

        ventana_inicio = fecha_pe - timedelta(days=VENTANA_DIAS)
        cands = g[
            solo_guias
            & (~g["matched_branding"])
            & (g["CANTIDAD"] == qty)
            & (g["Fecha"] >= ventana_inicio)
            & (g["Fecha"] <= fecha_pe)
        ]

        if cands.empty:
            continue

        mejor_idx = (fecha_pe - cands["Fecha"]).abs().idxmin()
        gap = (fecha_pe - g.at[mejor_idx, "Fecha"]).days
        g.at[mejor_idx, "matched_branding"] = True
        n_pe += 1
        print(
            f"    Branding (PE): {sku_origen} guia {g.at[mejor_idx, 'Numero']} "
            f"({g.at[mejor_idx, 'Fecha'].date()}, qty={int(qty)}) "
            f"→ {sku_destino} PE {fecha_pe.date()} (gap={gap}d)"
        )

    # Criterio 2: bodega CONCATENA BRANDING (stock acumulado sin match temporal)
    n_bodega = 0
    for idx, row in g[solo_guias & (~g["matched_branding"])].iterrows():
        if (row["Fecha"], row["Numero"]) in branding_bodega_keys:
            g.at[idx, "matched_branding"] = True
            n_bodega += 1
            print(
                f"    Branding (bodega): {sku_origen} guia {row['Numero']} "
                f"({row['Fecha'].date()}, qty={int(row['CANTIDAD'])})"
            )

    n_match = g["matched_branding"].sum()
    n_real  = (~g["matched_branding"]).sum()
    print(
        f"  Cruce branding: {n_match} traslados "
        f"({n_pe} por PE, {n_bodega} por bodega CONCATENA), "
        f"{n_real} salidas reales {sku_origen}"
    )
    return g


# ---------------------------------------------------------------------------
# 6. Construir tabla final
# ---------------------------------------------------------------------------

def construir_movimientos(
    sap_cruzado: pd.DataFrame,
    guias: pd.DataFrame,
    mov_lookup: dict,
    antiguo_a_nuevo: dict,
    nuevo_a_cliente: dict,
    centros: dict,
    pep_sap: dict,
) -> pd.DataFrame:
    registros = []

    # Salidas SAP directas a proyecto
    directas = sap_cruzado[~sap_cruzado["matched_defontana"]]
    for _, r in directas.iterrows():
        codigo = r.get("Elemento PEP") if pd.notna(r.get("Elemento PEP")) else None
        codigo_str = str(codigo).strip() if codigo is not None else None
        codigo_lookup = codigo_str.rsplit(".", 1)[0] if codigo_str else None
        nombre_proyecto, rubro = pep_sap.get(codigo_lookup, (None, None)) if codigo_lookup else (None, None)
        if rubro is None and r["Material"] in {414021, 416377, 417431}:
            rubro = "E-COMMERCE"
        registros.append({
            "SKU": r["Material"],
            "FECHA": r["Fe.contab."],
            "CANTIDAD": int(r["qty_abs"]),
            "FUENTE": "SAP",
            "CODIGO PROYECTO": codigo_str,
            "PROYECTO": nombre_proyecto,
            "RUBRO": rubro,
            "AÑO_MES": r["Fe.contab."].strftime("%Y-%m") if pd.notna(r["Fe.contab."]) else None,
        })

    # Excluir traslados de branding (414021 → 416854)
    if "matched_branding" in guias.columns:
        guias = guias[~guias["matched_branding"]].copy()

    # Salidas Defontana a proyecto (con CENE, PROYECTO y RUBRO)
    for _, r in guias.iterrows():
        if pd.isna(r["Fecha"]):
            continue

        es_shopify = r["Documento"] == "ORDEN DE MANTENIMIEN"

        if es_shopify:
            # Ventas Shopify: sin CENE (sus números colisionan con guías contables),
            # rubro siempre E-COMMERCE
            codigo_proyecto = None
            cliente_str     = None
            rubro           = "E-COMMERCE"
        else:
            year = r["Fecha"].year
            try:
                num = int(r["Numero"])
            except (ValueError, TypeError):
                num = None

            cenes_raw = mov_lookup.get((year, num), []) if num is not None else []

            if cenes_raw:
                cenes_finales, clientes = [], []
                for cene_raw in cenes_raw:
                    cene_final, cliente = resolver_cene(cene_raw, year, antiguo_a_nuevo, nuevo_a_cliente)
                    cenes_finales.append(cene_final)
                    if cliente:
                        clientes.append(str(cliente))
                codigo_proyecto = " / ".join(cenes_finales)
                cliente_str     = " / ".join(dict.fromkeys(clientes)) if clientes else None
            else:
                codigo_proyecto = None
                cliente_str     = None

            rubro = resolver_rubro(codigo_proyecto, centros)
        registros.append({
            "SKU": int(r["SKU"]),
            "FECHA": r["Fecha"],
            "CANTIDAD": int(r["CANTIDAD"]),
            "FUENTE": "DEFONTANA",
            "CODIGO PROYECTO": codigo_proyecto,
            "PROYECTO": cliente_str,
            "RUBRO": rubro,
            "AÑO_MES": r["Fecha"].strftime("%Y-%m"),
        })

    df = pd.DataFrame(registros)
    if df.empty:
        return df
    df = df.sort_values(["SKU", "FECHA"]).reset_index(drop=True)
    return df


# ---------------------------------------------------------------------------
# 7. Resumen mensual
# ---------------------------------------------------------------------------

def construir_resumen_mensual(resultado: pd.DataFrame) -> pd.DataFrame:
    """
    Por cada SKU genera una fila por mes desde su primer mes con salidas
    hasta el último mes del dataset, rellenando con 0 los meses sin movimientos.
    """
    mensual = (
        resultado.groupby(["SKU", "AÑO_MES"])["CANTIDAD"]
        .sum()
        .reset_index()
    )

    ultimo_mes = mensual["AÑO_MES"].max()

    registros = []
    for sku, grupo in mensual.groupby("SKU"):
        primer_mes = grupo.loc[grupo["CANTIDAD"] > 0, "AÑO_MES"].min()
        if pd.isna(primer_mes):
            continue

        rango = pd.period_range(primer_mes, ultimo_mes, freq="M")
        lookup = dict(zip(grupo["AÑO_MES"], grupo["CANTIDAD"]))

        for periodo in rango:
            mes_str = str(periodo)
            registros.append({
                "SKU": sku,
                "FECHA": mes_str,
                "CANTIDAD": int(lookup.get(mes_str, 0)),
            })

    return pd.DataFrame(registros)


# ---------------------------------------------------------------------------
# 8. Main
# ---------------------------------------------------------------------------

def main():
    print("\n=== Cargando datos SAP ===")
    sap_raw = leer_sap()
    sap_filt = filtrar_movimientos(sap_raw)
    sap_reales = anular_pares(sap_filt)

    sap_reales = sap_reales[sap_reales["Fe.contab."] >= FECHA_INICIO].copy()

    print("\n=== Cargando datos Defontana ===")
    defontana = leer_defontana()
    defontana = defontana[defontana["Fecha"] >= FECHA_INICIO].copy()
    pe = partes_entrada(defontana)
    guias = guias_despacho_netas(defontana)

    print("\n=== Cargando Movimientos Defontana ===")
    mov_lookup = leer_movimientos_defontana()

    print("\n=== Cargando Diccionario ===")
    antiguo_a_nuevo, nuevo_a_cliente = leer_diccionario()

    print("\n=== Cargando PEP SAP ===")
    pep_sap = leer_pep_sap()

    print("\n=== Cargando Centros de Negocio ===")
    centros = leer_centros_negocio()

    print("\n=== Cruzando branding (pares origen → destino) ===")
    guias["matched_branding"] = False
    for sku_origen, sku_destino in PARES_BRANDING.items():
        pe_destino           = pe[pe["SKU"] == sku_destino].copy()
        mask_origen          = guias["SKU"] == sku_origen
        branding_bodega_keys = guias_branding_bodega(defontana, sku_origen)
        if not mask_origen.any():
            continue
        print(f"  Par {sku_origen} → {sku_destino}:")
        guias_cruzadas = cruzar_defontana_branding(
            guias[mask_origen].copy(), pe_destino, branding_bodega_keys,
            sku_origen=sku_origen, sku_destino=sku_destino,
        )
        guias.update(guias_cruzadas[["matched_branding"]])

    print("\n=== Cruzando SAP con Defontana ===")
    sap_cruzado = cruzar_sap_defontana(sap_reales, pe)

    alertas = sap_cruzado[
        sap_cruzado["matched_defontana"] & (sap_cruzado["gap_dias"] > VENTANA_ALERTA)
    ]
    if not alertas.empty:
        print(f"\n  AVISO: {len(alertas)} traslados SAP→Defontana con gap > {VENTANA_ALERTA} días:")
        for _, r in alertas.iterrows():
            print(f"     SKU {r['Material']}  {r['Fe.contab.'].date()}  qty={r['qty_abs']}  gap={int(r['gap_dias'])} días")

    print("\n=== Construyendo tabla final ===")
    resultado = construir_movimientos(sap_cruzado, guias, mov_lookup, antiguo_a_nuevo, nuevo_a_cliente, centros, pep_sap)
    resultado["SKU"] = resultado["SKU"].replace(REVERSA_BRANDING)
    print(f"  Total movimientos: {len(resultado)}")

    # Mostrar filas DEFONTANA para verificar CENE, PROYECTO y RUBRO
    print("\n  Salidas DEFONTANA con CENE, PROYECTO y RUBRO:")
    def_rows = resultado[resultado["FUENTE"] == "DEFONTANA"]
    print(def_rows[["SKU", "FECHA", "CANTIDAD", "CODIGO PROYECTO", "PROYECTO", "RUBRO"]].to_string())

    resultado.to_excel(OUTPUT_FILE, index=False)
    print(f"\nResultado guardado en: {OUTPUT_FILE}")

    resumen_mensual = construir_resumen_mensual(resultado)
    resumen_mensual.to_excel(OUTPUT_MENSUAL_FILE, index=False)
    print(f"Resumen mensual guardado en: {OUTPUT_MENSUAL_FILE}")

    print("\n=== Resumen por SKU ===")
    resumen = (
        resultado.groupby(["SKU", "FUENTE"])["CANTIDAD"]
        .agg(["count", "sum"])
        .rename(columns={"count": "n_movimientos", "sum": "total_unidades"})
    )
    print(resumen.to_string())


if __name__ == "__main__":
    main()
