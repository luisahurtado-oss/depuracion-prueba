"""
depurador.py — Motor de depuración de datos bancarios para devoluciones.

Contiene SOLO las reglas de negocio. Lo usan igual el cuaderno de Colab (pruebas)
y la app web de Streamlit (lo que usa el equipo). Si cambia una regla, se cambia aquí.
"""
import io
import re
import unicodedata

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill

# ============================================================
# 1. CONFIGURACIÓN — lo único que se ajusta si cambia el archivo
# ============================================================
COLUMNAS = {
    "nombre": "Account's owner full name",
    "telefono": "Colombia Phone Number",
    "identificacion": "Colombia ID Number",
    "cuenta": "Colombia Account Number",
    "banco": "Colombia Bank Name",                    # lo que escribió el cliente
    "banco_convertido": "Colombia Bank Name Converted",
    "tipo_cuenta": "Colombia Account Type Converted",
}

CUENTA_MIN, CUENTA_MAX = 9, 14          # regla de negocio: la cuenta tiene entre 9 y 14 dígitos
ID_MIN, ID_MAX = 6, 10                  # cédula colombiana
TIPO_CUENTA_BILLETERA = "Depósito electrónico"
NOMBRE_EN_MAYUSCULAS_SIN_TILDES = False # True si el archivo de pago del banco lo exige

# Banco normalizado -> palabras con que suele escribirlo el cliente (sin tildes, en minúscula)
BANCOS = {
    "NEQUI": ["nequi"],
    "DAVIPLATA": ["daviplata", "davi plata"],
    "BANCOLOMBIA": ["bancolombia"],
    "DAVIVIENDA": ["davivienda"],
    "BANCO DE BOGOTA": ["bogota"],
    "BBVA": ["bbva"],
    "BANCO DE OCCIDENTE": ["occidente"],
    "BANCO POPULAR": ["popular"],
    "BANCO AV VILLAS": ["av villas", "avvillas"],
    "BANCO CAJA SOCIAL": ["caja social", "bcsc"],
    "SCOTIABANK COLPATRIA": ["colpatria", "scotiabank"],
    "BANCO AGRARIO": ["agrario"],
    "BANCO FALABELLA": ["falabella"],
}
# Longitudes de referencia por banco (ajústalas con las que maneje la compañía).
# Solo se usan para decidir si el último dígito suelto es un dígito de verificación.
LARGOS_BANCO = {
    "BANCOLOMBIA": [11], "DAVIVIENDA": [12], "BANCO DE BOGOTA": [9], "BBVA": [10, 12],
    "BANCO DE OCCIDENTE": [9], "BANCO POPULAR": [9, 12], "BANCO AV VILLAS": [9],
    "BANCO CAJA SOCIAL": [11, 12], "SCOTIABANK COLPATRIA": [10, 13], "BANCO AGRARIO": [12, 14],
    "BANCO FALABELLA": [12, 14], "NEQUI": [10], "DAVIPLATA": [10],
}
# Billeteras que el cliente suele reportar con el nombre del banco "papá"
BILLETERAS = {"BANCOLOMBIA": "NEQUI", "DAVIVIENDA": "DAVIPLATA"}

ETIQUETAS = {"nombre": "Nombre", "telefono": "Teléfono", "identificacion": "Identificación",
             "cuenta": "Cuenta", "banco": "Banco"}
PARTICULAS = {"de", "del", "la", "las", "los", "y", "da", "van", "von"}
MOJIBAKE = [("Ã¡", "á"), ("Ã©", "é"), ("Ã\xad", "í"), ("Ã³", "ó"), ("Ãº", "ú"), ("Ã±", "ñ"),
            ("Ã‘", "Ñ"), ("Ã‰", "É"), ("Ã“", "Ó"), ("Ãš", "Ú"), ("Ã¼", "ü"), ("Ã", "Á")]


# ============================================================
# 2. FUNCIONES AUXILIARES
# ============================================================
def texto(valor):
    """Convierte cualquier celda a texto limpio; vacío si es NaN/None."""
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return ""
    s = str(valor).strip()
    if s.lower() in ("nan", "none"):
        return ""
    if re.fullmatch(r"\d+\.0", s):          # 3001234567.0 -> 3001234567
        s = s[:-2]
    return s


def sin_tildes(s):
    return "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")


def solo_digitos(s):
    return re.sub(r"\D", "", s)


def es_notacion_cientifica(s):
    return bool(re.fullmatch(r"\d+(\.\d+)?[eE][+-]?\d+", s))


# ============================================================
# 3. REGLAS POR CAMPO — cada una devuelve (valor_limpio, valido, observacion)
# ============================================================
def limpiar_nombre(valor):
    s = texto(valor)
    if not s:
        return "", False, "Nombre vacío"
    notas = []
    if "Ã" in s:                                     # texto con codificación dañada
        try:
            s2 = s.encode("cp1252").decode("utf-8")
        except (UnicodeEncodeError, UnicodeDecodeError):
            s2 = s
            for malo, bueno in MOJIBAKE:
                s2 = s2.replace(malo, bueno)
        s = s2
        notas.append("se reparó la codificación")
    if "?" in s:
        limpio = re.sub(r"\s+", " ", re.sub(r"[^\w\s?]", " ", s)).strip()
        return limpio, False, "Nombre con letras perdidas (?): corregir a mano"
    if re.search(r"\d", s):
        notas.append("se quitaron números")
    original = s
    # deja solo letras (con tildes y ñ) y espacios
    s = "".join(c if (unicodedata.category(c).startswith("L") or c.isspace()) else " " for c in s)
    s = re.sub(r"\s+", " ", s).strip()
    if re.sub(r"\s+", " ", original).strip() != s and "se quitaron números" not in notas:
        notas.append("se quitaron símbolos")
    palabras = [p.lower() if (p.lower() in PARTICULAS and i > 0) else p.capitalize()
                for i, p in enumerate(s.split(" "))]
    s = " ".join(palabras)
    if NOMBRE_EN_MAYUSCULAS_SIN_TILDES:
        s = sin_tildes(s).upper()
    if len(s.split()) < 2:
        return s, False, "Nombre incompleto (menos de 2 palabras)"
    return s, True, "; ".join(notas)


def limpiar_telefono(valor):
    s = texto(valor)
    if es_notacion_cientifica(s):
        return s, False, "Teléfono en notación científica: pedir el dato"
    d = solo_digitos(s)
    notas = []
    if d != s:
        notas.append("se quitaron espacios/símbolos")
    if not d or set(d) == {"0"}:
        return d, False, "Teléfono vacío o en 0"
    if len(d) == 12 and d.startswith("57"):
        d = d[2:]
        notas.append("se quitó indicativo 57")
    elif len(d) == 14 and d.startswith("0057"):
        d = d[4:]
        notas.append("se quitó indicativo 0057")
    if len(d) == 10 and d.startswith("3"):
        return d, True, "; ".join(notas)
    if len(d) == 10 and d.startswith("60"):
        return d, False, "Es un número fijo, no celular"
    return d, False, f"Teléfono con {len(d)} dígitos (deben ser 10)"


def limpiar_identificacion(valor):
    s = texto(valor)
    if es_notacion_cientifica(s):
        return s, False, "Identificación en notación científica: pedir el dato"
    d = solo_digitos(s)
    if not d or set(d) == {"0"}:
        return d, False, "Identificación vacía o en 0"
    nota = "se quitaron puntos/letras" if d != s else ""
    if ID_MIN <= len(d) <= ID_MAX:
        return d, True, nota
    return d, False, f"Identificación con {len(d)} dígitos (esperado {ID_MIN}-{ID_MAX})"


def normalizar_banco(valor_cliente, valor_convertido=""):
    s = texto(valor_cliente) or texto(valor_convertido)
    clave = re.sub(r"[^a-z ]", " ", sin_tildes(s).lower())
    clave = re.sub(r"\s+", " ", clave).strip()
    for banco, palabras in BANCOS.items():          # billeteras primero (están arriba en el dict)
        if any(p in clave for p in palabras):
            return banco, True, ""
    return s, False, "Banco no reconocido"


def limpiar_cuenta(valor, banco):
    s = texto(valor)
    if es_notacion_cientifica(s):
        return s, False, "Cuenta en notación científica: pedir el dato"
    grupos = re.findall(r"\d+", s)
    completo = "".join(grupos)
    if not completo or set(completo) == {"0"}:
        return completo, False, "Cuenta vacía o en 0"
    notas = []
    largos = LARGOS_BANCO.get(banco, list(range(CUENTA_MIN, CUENTA_MAX + 1)))
    cuenta = completo
    if len(grupos) >= 2 and len(grupos[-1]) == 1:          # ...algo + separador + 1 dígito suelto
        sin_dv = "".join(grupos[:-1])
        parece_billetera = banco in BILLETERAS and len(sin_dv) == 10 and sin_dv.startswith("3")
        if (sin_dv and len(sin_dv) in largos) or parece_billetera or (
                len(completo) not in largos and CUENTA_MIN <= len(sin_dv) <= CUENTA_MAX):
            cuenta = sin_dv
            notas.append(f"se quitó dígito de verificación ({grupos[-1]})")
    if cuenta == completo and completo != s:
        notas.append("se quitaron espacios/guiones/texto")
    if len(cuenta) < CUENTA_MIN:
        return cuenta, False, f"Cuenta con {len(cuenta)} dígitos (mínimo {CUENTA_MIN})"
    if len(cuenta) > CUENTA_MAX:
        extra = " — posible dígito de verificación pegado" if len(cuenta) == CUENTA_MAX + 1 else ""
        return cuenta, False, f"Cuenta con {len(cuenta)} dígitos (máximo {CUENTA_MAX}){extra}"
    return cuenta, True, "; ".join(notas)


def detectar_billetera(banco, cuenta, telefono):
    """Si dice Bancolombia/Davivienda pero la cuenta es un celular (10 dígitos, empieza por 3) → billetera."""
    if banco in BILLETERAS and len(cuenta) == 10 and cuenta.startswith("3"):
        extra = " (coincide con el celular)" if cuenta == telefono else ""
        return BILLETERAS[banco], f"era {BILLETERAS[banco].title()} reportado como {banco.title()}{extra}"
    return banco, ""


# ============================================================
# 4. PROCESO COMPLETO DE UNA BASE
# ============================================================
def depurar(df):
    """Recibe el DataFrame original y devuelve (df_depurado, celdas_cambiadas, celdas_error)."""
    faltan = [c for k, c in COLUMNAS.items() if c not in df.columns and k != "telefono"]
    if faltan:
        raise ValueError("Al archivo le faltan estas columnas: " + ", ".join(faltan))
    tiene_tel = COLUMNAS["telefono"] in df.columns

    out = df.copy()
    estados, observaciones = [], []
    cambiadas, errores = set(), set()          # (fila, nombre_columna) para colorear

    for i, fila in df.iterrows():
        notas, ok_fila = [], True

        def registrar(campo, original, limpio, valido, obs):
            nonlocal ok_fila
            col = COLUMNAS[campo]
            out.at[i, col] = limpio
            if not valido:
                ok_fila = False
                errores.add((i, col))
                notas.append(f"✖ {obs}")
            elif texto(original) != limpio:
                cambiadas.add((i, col))
                if obs:
                    notas.append(f"✔ {ETIQUETAS[campo]}: {obs}")

        registrar("nombre", fila[COLUMNAS["nombre"]], *limpiar_nombre(fila[COLUMNAS["nombre"]]))

        tel = ""
        if tiene_tel:
            tel, v, o = limpiar_telefono(fila[COLUMNAS["telefono"]])
            registrar("telefono", fila[COLUMNAS["telefono"]], tel, v, o)
            tel = tel if v else ""

        registrar("identificacion", fila[COLUMNAS["identificacion"]],
                  *limpiar_identificacion(fila[COLUMNAS["identificacion"]]))

        banco, v_banco, o_banco = normalizar_banco(fila[COLUMNAS["banco"]], fila[COLUMNAS["banco_convertido"]])
        cuenta, v_cta, o_cta = limpiar_cuenta(fila[COLUMNAS["cuenta"]], banco)

        if v_banco:
            nuevo_banco, nota_bill = detectar_billetera(banco, cuenta, tel)
            if nota_bill:
                banco = nuevo_banco
                out.at[i, COLUMNAS["tipo_cuenta"]] = TIPO_CUENTA_BILLETERA
                cambiadas.add((i, COLUMNAS["tipo_cuenta"]))
                o_banco = nota_bill
        if v_banco and not v_cta and banco in BILLETERAS:
            notas.append(f"⚠ Al corregir la cuenta, verificar si es {BILLETERAS[banco].title()} y no {banco.title()}")
        registrar("banco", fila[COLUMNAS["banco"]], banco, v_banco, o_banco)
        if v_banco:
            out.at[i, COLUMNAS["banco_convertido"]] = banco
            if texto(fila[COLUMNAS["banco_convertido"]]) != banco:
                cambiadas.add((i, COLUMNAS["banco_convertido"]))
        registrar("cuenta", fila[COLUMNAS["cuenta"]], cuenta, v_cta, o_cta)

        estados.append("LISTO" if ok_fila else "REVISAR")
        observaciones.append(" | ".join(notas))

    out["Estado depuración"] = estados
    out["Observaciones depuración"] = observaciones
    return out, cambiadas, errores


def resumen(out, errores):
    total = len(out)
    listos = int((out["Estado depuración"] == "LISTO").sum())
    filas = [("Registros procesados", total), ("Listos para devolución", listos),
             ("Para revisión manual", total - listos)]
    for campo, col in COLUMNAS.items():
        if campo in ("banco_convertido", "tipo_cuenta") or col not in out.columns:
            continue
        filas.append((f"Con error sin resolver en {col}", sum(1 for (_, c) in errores if c == col)))
    return pd.DataFrame(filas, columns=["Indicador", "Cantidad"])


# ============================================================
# 5. EXCEL DE SALIDA (con colores)
# ============================================================
AMARILLO = PatternFill("solid", start_color="FFF2CC")   # corregido automáticamente
ROJO = PatternFill("solid", start_color="F4CCCC")       # requiere revisión
AZUL = PatternFill("solid", start_color="1F3864")


def generar_excel(out, cambiadas, errores):
    buffer = io.BytesIO()
    res = resumen(out, errores)
    with pd.ExcelWriter(buffer, engine="openpyxl") as xw:
        out.to_excel(xw, sheet_name="Depurado", index=False)
        out[out["Estado depuración"] == "LISTO"].to_excel(xw, sheet_name="Listos", index=False)
        out[out["Estado depuración"] == "REVISAR"].to_excel(xw, sheet_name="Revisar", index=False)
        res.to_excel(xw, sheet_name="Resumen", index=False)
        wb = xw.book
        cols = {c: j + 1 for j, c in enumerate(out.columns)}
        ws = wb["Depurado"]
        pos = {idx: n + 2 for n, idx in enumerate(out.index)}
        for (i, c) in cambiadas:
            ws.cell(pos[i], cols[c]).fill = AMARILLO
        for (i, c) in errores:
            ws.cell(pos[i], cols[c]).fill = ROJO
        for nombre in wb.sheetnames:
            hoja = wb[nombre]
            for celda in hoja[1]:
                celda.font = Font(name="Arial", bold=True, color="FFFFFF")
                celda.fill = AZUL
                celda.alignment = Alignment(wrap_text=True, vertical="center")
            for fila in hoja.iter_rows(min_row=2):
                for celda in fila:
                    celda.font = Font(name="Arial")
                    if isinstance(celda.value, str):
                        celda.number_format = "@"   # conserva ceros a la izquierda
            for j, celda in enumerate(hoja[1], 1):
                ancho = 60 if "Observaciones" in str(celda.value) else max(14, min(34, len(str(celda.value)) + 4))
                hoja.column_dimensions[celda.column_letter].width = ancho
            hoja.freeze_panes = "A2"
            hoja.auto_filter.ref = hoja.dimensions
        nota = wb["Resumen"]
        nota["D2"] = "Leyenda (hoja Depurado):"
        nota["D3"], nota["D3"].fill = "Amarillo = corregido automáticamente", AMARILLO
        nota["D4"], nota["D4"].fill = "Rojo = no se pudo corregir, revisar a mano", ROJO
        nota.column_dimensions["A"].width = 52
        nota.column_dimensions["D"].width = 44
    return buffer.getvalue(), res


def leer_excel(archivo):
    """Lee TODO como texto para no perder ceros a la izquierda ni dígitos."""
    return pd.read_excel(archivo, dtype=str, sheet_name=0)
