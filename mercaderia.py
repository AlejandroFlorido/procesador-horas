"""
BRIE › Mercadería retirada por el personal (paso 3 del flujo Liquidar → Adelantos → Mercadería).

Lee el Excel "Merc.a Personal ... CON DESCUENTO" (siempre el mismo formato):
  - Bloques por empleado: fila "Empleado:" (col A) con el nombre (col B) y el código E000xx (col J).
  - Líneas de productos: Fecha (B), Artículo, Descripción, Rubro, Cantidad, SubTotal (G),
    % Desc. (H), Descuento (I), SubTotal c/Desc. (J).
  - Fila "SubTotal Empleado" (col E) y al final "Total General:".
Lo que importa es el nombre del empleado y su SubTotal c/Desc. (los descuentos se cargan a mano
en el archivo, por eso se respeta lo que diga cada línea).

Reglas:
  - El adelanto puede superar el sueldo: se avisa y queda en amarillo (a cobrar negativo).
  - Adelanto + mercadería también puede superar el sueldo: el "A cobrar" queda negativo.
    No bloquear; avisar igual que en Adelantos.
"""
import json
import re

from openpyxl import load_workbook

# ---------------------------------------------------------------------
#  CLASIFICACIÓN POR RUBRO Y DESCUENTO AUTOMÁTICO
#  25% para todo, EXCEPTO: bebidas (con y sin alcohol, hielo), cigarrillos/vapers/encendedores,
#  producción propia BRIE (no las ensaladas), verdulería y carnicería LA ESPERANZA.
#  Nani, ensaladas, huevos y preservativos SÍ llevan descuento.
#  Lo que se clasifique mal se corrige en la página (queda recordado para los meses siguientes).
# ---------------------------------------------------------------------
DESCUENTO_PERSONAL = 0.25

SIN_DESCUENTO = {
    "Cigarrillos, vapers y accesorios", "Bebidas alcohólicas", "Bebidas sin alcohol",
    "Elaboración propia BRIE", "Verdulería", "Carnicería La Esperanza",
}

def _tiene(d, *palabras):
    return any(re.search(r"(?<![A-Z0-9])" + p + r"(?![A-Z0-9])", d) for p in palabras)

def clasificar(descripcion):
    """Devuelve el rubro de un producto a partir de su descripción."""
    d = " " + " ".join(str(descripcion or "").upper().split()) + " "
    d = d.replace("Á", "A").replace("É", "E").replace("Í", "I").replace("Ó", "O").replace("Ú", "U")
    if _tiene(d, "MARLBORO", "LUCKY", "LUCKIES", "PHILIPS? MORRIS", "CAMEL", "CHESTERFIELD", "PALL MALL",
              "PARLIAMENT", "RED POINT", "ELF ?BAR", "IGNITE", "LOST MARY", "VAPER?", "POD", "ENCENDEDOR",
              "CIGARRILLOS?", "TABACO", "SEDAS?"):
        return "Cigarrillos, vapers y accesorios"
    if "LA ESPERANZA" in d:
        return "Carnicería La Esperanza"
    if _tiene(d, "VERDULERIA", "HIDROPONICA", "HIDRO"):
        return "Verdulería"
    if _tiene(d, "NANI"):
        return "Elaboración Nani"
    if _tiene(d, "ENSALADA"):
        return "Ensaladas"
    if (_tiene(d, "BRIE") and "ARCOR/BRIE" not in d) or _tiene(d, "PEBETE", "COMBO JYQ", "SANDWICH MIGA", "PRE HORNO"):
        return "Elaboración propia BRIE"
    alcohol = ("CERVEZA", "QUILMES", "BRAHMA", "STELLA", "HEINEKEN", "CORONA", "BUDWEISER", "AMSTEL",
               "ANDES ORIGEN", "PATAGONIA", "IMPERIAL", "SCHNEIDER", "MILLER", "MICHELOB", "SANTA FE",
               "SALTA", "CAPATAZ", "IPA", "LAGER", "STOUT", "PORTER", "VINO", "MALBEC", "CABERNET", "CHENIN",
               "TORRONTES", "CHAMP", "CHANDON", "SIDRA", "FERNET", "VODKA", "GIN", "WHISKY", "RON", "LICOR",
               "APERITIVO", "APERITIF", "GANCIA", "CINZANO", "RAMAZOTTI", "CAMPARI", "VERMU", "JAGERMEISTER",
               "ABSOLUT", "SMIRNOFF", "DR LEMON", "STONES", "COCKTAILS?", "COKTAILS", "SPRITZ", "COLON SELECTO",
               "DILEMA", "DURMIENTES", "MAS LOCO QUE UNA CABRA", "EXTRA BRUT", "FERIADO")
    if _tiene(d, "AXE", "DESOD", "DEO", "EMP", "EMPANADAS?", "CONGELADOS?", "VASOS?", "CREMOSO", "QUESO", "ACEITUNAS"):
        return "Otros (con descuento)"
    if _tiene(d, *alcohol) or re.match(r" V(\. ?| )[A-Z]", d):
        return "Bebidas alcohólicas"
    sin_alcohol = ("COCA COLA", "PEPSI", "SPRITE", "FANTA", "SEVEN UP", "MIRINDA", "CRUSH", "CEPITA", "ADES",
                   "BAGGIO", "BIG C", "LEVITE", "AQUARIUS", "VILLAVICENCIO", "BENEDICTINO", "ECO DE LOS ANDES",
                   "GLACIAR", "AGUA", "TONICA", "PASO DE LOS TOROS", "SCHWEPPES", "MONSTER", "RED BULL",
                   "SPEED", "BLUE DEMON", "GATORADE", "POWERADE", "FULL SPORT", "SUEROX", "HIELO", "GASEOSA",
                   "ENERGY DRINK", "ENERGIZANTE",
                   "JUGO", "BEBIDA")
    if (_tiene(d, *sin_alcohol) or _tiene(d, "SODA")) and not _tiene(d, "GALL", "GALLETITAS?", "POLVO", "TANG", "CLIGHT"):
        return "Bebidas sin alcohol"
    if _tiene(d, "HUEVOS?") and not _tiene(d, "COFLER", "KINDER", "PASCUA", "CHOCOLATE", "TALLARIN"):
        return "Huevos"
    return "Otros (con descuento)"

def lleva_descuento(rubro):
    return rubro not in SIN_DESCUENTO


def _num(v):
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def _txt(v):
    return " ".join(str(v).split()).lower() if v is not None else ""


# Títulos de columna que se buscan en la fila "Fecha | Articulo | ... | SubTotal" de cada bloque
TITULOS = {
    "subtotal": ("subtotal",),
    "pct": ("% desc.", "% desc", "%desc"),
    "descuento": ("descuento",),
    "con_desc": ("subtotal c/desc.", "subtotal c/desc", "subtotal c/ desc.", "subtotal con desc."),
}


def _columnas(fila):
    """Ubica las columnas a partir de la fila de títulos del bloque."""
    cols = {}
    for i, v in enumerate(fila):
        t = _txt(v)
        for campo, nombres in TITULOS.items():
            if t in nombres and campo not in cols:
                cols[campo] = i
    return cols


def _porcentaje(formula, pct_general):
    """Resuelve la columna % Desc.: un número, o una referencia a la celda del descuento general."""
    n = _num(formula)
    if n is not None:
        return n
    if isinstance(formula, str) and re.fullmatch(r"=\$?C\$?4", formula.strip(), re.I):
        return pct_general
    return None


def procesar(ruta):
    """
    Devuelve un JSON con el total de cada empleado del archivo.
    Sirve para los dos formatos del reporte:
      - el que sale del sistema (Fecha, Articulo, Cantidad, SubTotal): se usa el SubTotal tal cual;
      - el que ya tiene los descuentos cargados (agrega % Desc., Descuento, SubTotal c/Desc.):
        se usa el SubTotal c/Desc.
    Las columnas se ubican por sus títulos, así que no importa en qué posición estén.
    """
    wb_val = load_workbook(ruta, data_only=True)    # valores calculados (si Excel los guardó)
    wb_for = load_workbook(ruta)                    # fórmulas, por si faltan los valores
    filas_v = list(wb_val.worksheets[0].iter_rows(values_only=True))
    filas_f = list(wb_for.worksheets[0].iter_rows(values_only=True))

    titulo = next((str(c) for f in filas_v[:3] for c in f if c and "Desde el" in str(c)), "")
    m = re.search(r"Desde el (\S+) Hasta el (\S+)", titulo)
    periodo = f"{m.group(1)} al {m.group(2)}" if m else ""
    local = next((str(f[0]) for f in filas_v[1:6] if f and f[0] and not str(f[0]).startswith(("Empleado", "Descuento"))), "")
    pct_general = 0.0
    for fila in filas_v[:10]:
        if fila and str(fila[0] or "").startswith("Descuento aplicado"):
            pct_general = next((_num(v) for v in fila[1:] if _num(v) is not None), 0.0)

    empleados, actual, avisos, total_general, cols = [], None, [], None, {}
    con_descuento = False

    def con_descuento_bloque():
        return "con_desc" in cols

    def total_de_fila(fila):
        """Valor de SubTotal c/Desc. (o SubTotal) en una fila de totales."""
        for campo in ("con_desc", "subtotal"):
            if campo in cols and cols[campo] < len(fila) and _num(fila[cols[campo]]) is not None:
                return _num(fila[cols[campo]])
        nums = [_num(v) for v in fila if _num(v) is not None]
        return nums[-1] if nums else None

    def cerrar(fila_subtotal):
        if not actual:
            return
        calculado = round(sum(actual.pop("_lineas")), 2)
        original = round(actual.pop("_original"), 2)
        guardado = total_de_fila(fila_subtotal) if fila_subtotal else None
        if not con_descuento_bloque():
            guardado = None             # reporte sin descuentos: el total sale de las líneas con el 25% aplicado
        actual["total"] = round(guardado if guardado is not None else calculado, 2)
        actual["original"] = original
        actual["descuento"] = round(original - actual["total"], 2)
        if guardado is not None and abs(guardado - calculado) > 0.05:
            avisos.append(f"{actual['nombre']}: el subtotal del archivo ({guardado:.2f}) no coincide con la suma "
                          f"de sus líneas ({calculado:.2f}); se usó el del archivo")
        empleados.append(actual)

    for fv, ff in zip(filas_v, filas_f):
        textos = [_txt(v) for v in fv]
        if textos and textos[0].startswith("empleado:"):
            if actual:
                cerrar(None)            # bloque anterior sin fila "SubTotal Empleado"
            codigo = next((str(v).strip() for v in fv[1:] if re.fullmatch(r"[A-Z]\d{3,}", str(v or "").strip())), "")
            nombre = next((str(v).strip() for v in fv[1:] if v and str(v).strip() != codigo), "")
            actual = {"codigo": codigo or nombre, "nombre": nombre, "items": 0, "_lineas": [], "_original": 0.0,
                      "lineas": []}
        elif "fecha" in textos and "subtotal" in textos:
            cols = _columnas(fv)
            cols["desc_txt"] = next((i for i, t in enumerate(textos) if t in ("descripción", "descripcion")), None)
            cols["cantidad"] = next((i for i, t in enumerate(textos) if t == "cantidad"), None)
            con_descuento = con_descuento or "con_desc" in cols
        elif any(t.startswith("subtotal empleado") for t in textos):
            cerrar(fv)
            actual = None
        elif any(t.startswith("total general") for t in textos):
            total_general = total_de_fila(fv)
        elif actual and len(fv) > 1 and hasattr(fv[1], "year") and "subtotal" in cols:
            sub = _num(fv[cols["subtotal"]])
            if sub is None:
                continue
            # Descripción: la columna titulada, o el primer texto después del código del artículo
            if cols.get("desc_txt") is not None and fv[cols["desc_txt"]]:
                descripcion = str(fv[cols["desc_txt"]])
            else:
                descripcion = next((str(v) for v in fv[3:cols["subtotal"]] if isinstance(v, str) and v.strip()), "")
            descripcion = " ".join(descripcion.split())
            rubro = clasificar(descripcion)
            con_desc = _num(fv[cols["con_desc"]]) if "con_desc" in cols else sub
            if con_desc is None:     # sin valor guardado: calcular igual que la fórmula del archivo
                desc = _num(fv[cols["descuento"]]) if "descuento" in cols else None
                if desc is None:
                    pct = (_porcentaje(ff[cols["pct"]], pct_general) if "pct" in cols else 0) or 0
                    desc = round(sub * pct, 2)
                con_desc = sub - desc
            if "con_desc" not in cols:      # reporte sin descuentos: se aplica el automático
                con_desc = round(sub - (round(sub * DESCUENTO_PERSONAL, 2) if lleva_descuento(rubro) else 0), 2)
            actual["_lineas"].append(con_desc)
            actual["_original"] += sub
            actual["items"] += 1
            actual["lineas"].append({
                "fecha": fv[1].strftime("%d/%m"),
                "descripcion": descripcion,
                "cantidad": _num(fv[cols["cantidad"]]) if cols.get("cantidad") is not None else None,
                "subtotal": round(sub, 2),
                "rubro": rubro,
                # en el reporte que ya trae descuentos se respeta lo del archivo (no se recalcula)
                "fijo": "con_desc" in cols,
                "con_desc": round(con_desc, 2),
                "descuento": lleva_descuento(rubro) if "con_desc" not in cols else round(sub - con_desc, 2) > 0.004,
            })
    if actual:
        cerrar(None)

    if not empleados:
        raise ValueError("No se encontraron empleados. ¿Es el archivo de Mercadería a Personal?")
    suma = round(sum(x["total"] for x in empleados), 2)
    original = round(sum(x["original"] for x in empleados), 2)
    control = suma if con_descuento else original
    if total_general is not None and abs(total_general - control) > 0.05:
        avisos.append(f"La suma por empleado ({control:.2f}) no coincide con el Total General del archivo ({total_general:.2f})")

    return json.dumps({"periodo": periodo, "local": local, "descuento_general": pct_general,
                       "con_descuento": con_descuento, "descuento_auto": DESCUENTO_PERSONAL,
                       "total": suma, "original": original, "empleados": empleados,
                       "avisos": avisos}, ensure_ascii=False)
