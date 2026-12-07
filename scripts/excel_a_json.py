"""
Convierte el Excel "Red de hospitales por aseguradoras" en data/hospitales.json,
el archivo que lee index.html.

Uso:
    python scripts/excel_a_json.py ruta/al/archivo.xlsx

Requiere: pip install openpyxl
"""
import json
import re
import sys
import unicodedata
from datetime import date
from pathlib import Path

import openpyxl

RAIZ = Path(__file__).resolve().parent.parent

# ----------------------------------------------------------------- utilidades

SIGLAS = {"ABC", "OCA", "CAM", "HMG", "MAC", "UMI", "AUNA", "HCAC", "CX", "SC", "SA", "CV",
          "II", "III", "IV", "MIG", "AR", "ION", "HSP", "CP", "C.P.", "NL", "N.L.", "CDMX",
          "S.A.", "S.C.", "A.C.", "DE C.V.", "TEC", "OT", "PB", "XXI", "IMSS", "SAPI"}
MINUSCULAS = {"de", "del", "la", "las", "los", "y", "e", "en", "a", "el", "con", "por", "sin"}


def limpiar(v):
    if v is None:
        return ""
    s = str(v).replace("\n", ", ").replace('"', " ").replace(" ", " ")
    s = re.sub(r"\s*,\s*(,\s*)+", ", ", s)
    s = re.sub(r"\s+", " ", s).strip(" ,")
    return s


def sin_acentos(s):
    return "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")


def clave(nombre):
    s = sin_acentos(nombre).upper()
    s = re.sub(r"[^A-Z0-9 ]", " ", s)
    s = re.sub(r"\b(HOSPITAL|CHRISTUS|SUC|SUCURSAL|CLINICA|CENTRO MEDICO|AUNA|DE|Y|LA|EL)\b", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def titulo(s):
    s = limpiar(s)
    if not s:
        return s
    palabras = s.split(" ")
    out = []
    for i, p in enumerate(palabras):
        base = p.strip(",.():")
        inicio = i == 0 or out[-1].endswith((",", ":"))
        if base.upper() in SIGLAS:
            out.append(p.upper())
        elif not inicio and p.lower() in MINUSCULAS:
            out.append(p.lower())
        elif re.match(r"^\d", p):
            out.append(p.upper() if re.fullmatch(r"\d+[a-zA-Z]", p) else p)
        else:
            out.append(p[:1].upper() + p[1:].lower())
    s = " ".join(out)
    # Arreglos frecuentes
    for a, b in [(r"\bTrevi#o\b", "Treviño"), (r"\bLebertad\b", "Libertad"), (r"\bNuevo Leon\b", "Nuevo León"),
                 (r"\bGarza Garcia\b", "Garza García"), (r"\bC\.p\.", "C.P."), (r"\bN\.l\.", "N.L."),
                 (r"\bCiudad de Mexico\b", "Ciudad de México"), (r"\bSan Nicolas\b", "San Nicolás"),
                 (r"\bMedico\b", "Médico"), (r"\bMedica\b", "Médica"), (r"\bClinica\b", "Clínica"),
                 (r"\bQuirurgico\b", "Quirúrgico"), (r"\bOncologia\b", "Oncología"), (r"\bUrologia\b", "Urología"),
                 (r"\bGinecologia\b", "Ginecología"), (r"\bCirugia\b", "Cirugía"), (r"\bVitreo\b", "Vítreo"),
                 (r"\bAngeles\b", "Ángeles"), (r"\bEspecialidad\b", "Especialidad"), (r"\bOftalmologico\b", "Oftalmológico"),
                 (r"\bHemodialisis\b", "Hemodiálisis"), (r"\bInfusion\b", "Infusión"), (r"\bRehabilitacion\b", "Rehabilitación"),
                 (r"\bHospitalizacion\b", "Hospitalización"), (r"\bJose\b", "José"), (r"\bJesus\b", "Jesús"),
                 (r"\bMaria\b", "María"), (r"\bGarcia\b", "García"), (r"\bAvanzada\b", "Avanzada"),
                 (r"\bQuirurgicos\b", "Quirúrgicos"), (r"\bBiologicos\b", "Biológicos"), (r"\bEspanol\b", "Español"),
                 (r"\bMexico\b", "México"), (r"\bAnahuac\b", "Anáhuac"), (r"\bObstetricia\b", "Obstetricia"),
                 (r"\bAmbulatorio\b", "Ambulatorio"), (r"\bRadioterapia\b", "Radioterapia")]:
        s = re.sub(a, b, s)
    return s


def formatear_tel(digitos, lada=""):
    d = re.sub(r"\D", "", str(digitos))
    if len(d) > 10 and d.startswith("01"):
        d = d[2:]
    if len(d) > 10:
        d = d[-10:]
    if len(d) == 8 and lada:  # número local sin lada
        d = lada + d
    elif len(d) == 8:
        return d[:4] + " " + d[4:]
    if len(d) != 10:
        return ""
    if d[:2] in ("55", "81", "33"):
        return f"{d[:2]} {d[2:6]} {d[6:]}"
    return f"{d[:3]} {d[3:6]} {d[6:]}"


def separar_tel(direccion):
    """Si la dirección termina en un teléfono, lo separa (el sufijo más corto con 10+ dígitos)."""
    s = limpiar(direccion)
    m = re.search(r"[\d()\s.\-]+$", s)
    if not m:
        return s, ""
    cola = m.group(0)
    mejor = None
    for i in range(len(cola)):
        if i and cola[i - 1].isdigit():
            continue  # solo cortes al inicio de un grupo de dígitos
        if len(re.sub(r"\D", "", cola[i:])) >= 10:
            mejor = i
    if mejor is None:
        return s, ""
    return s[: m.start() + mejor].strip(" ,.("), formatear_tel(cola[mejor:])


MUNICIPIOS = [
    ("SAN PEDRO GARZA GARCIA", "San Pedro Garza García", "Nuevo León"),
    ("SAN NICOLAS DE LOS GARZA", "San Nicolás de los Garza", "Nuevo León"),
    ("GENERAL ESCOBEDO", "General Escobedo", "Nuevo León"),
    ("CADEREYTA", "Cadereyta Jiménez", "Nuevo León"),
    ("SANTA CATARINA", "Santa Catarina", "Nuevo León"),
    ("MONTEMORELOS", "Montemorelos", "Nuevo León"),
    ("APODACA", "Apodaca", "Nuevo León"),
    ("GUADALUPE", "Guadalupe", "Nuevo León"),
    ("ALLENDE", "Allende", "Nuevo León"),
    ("ESCOBEDO, NUEVO", "General Escobedo", "Nuevo León"),
    ("MONTERREY", "Monterrey", "Nuevo León"),
    ("GARCIA, NUEVO", "García", "Nuevo León"),
    ("GARCIA, N", "García", "Nuevo León"),
    ("LOS CABOS", "Los Cabos", "Baja California Sur"),
    ("HUIXQUILUCAN", "Huixquilucan", "Estado de México"),
    ("CIUDAD DE MEXICO", "Ciudad de México", "Ciudad de México"),
    ("DISTRITO FEDERAL", "Ciudad de México", "Ciudad de México"),
]


def ubicar(texto, ciudad_def="", estado_def=""):
    t = sin_acentos(str(texto or "")).upper()
    for patron, ciudad, estado in MUNICIPIOS:
        if patron in t:
            return ciudad, estado
    return ciudad_def, estado_def


def hospital(nombre, direccion="", tel="", ciudad="", estado="", nivel=0, extras=None, nota="", estado_def=""):
    d, t2 = separar_tel(direccion)
    if not ciudad or not estado:
        c, e = ubicar(direccion, ciudad, estado)
        ciudad, estado = ciudad or c, estado or e
    if not estado and re.search(r"\b6[4-7]\d{3}\b", d):
        estado = "Nuevo León"
    estado = estado or estado_def
    lada = {"Nuevo León": "81", "Ciudad de México": "55"}.get(estado, "")
    tel = formatear_tel(tel, lada) if tel else t2
    n = titulo(nombre).split(" ")
    for k in range(len(n) // 2, 1, -1):  # "Doctors Hospital Doctors Hospital East" → "Doctors Hospital East"
        if n[:k] == n[k:2 * k]:
            n = n[k:]
            break
    h = {"n": " ".join(n), "d": titulo(d), "t": tel, "c": ciudad, "e": estado, "l": nivel}
    if extras:
        h["x"] = {k: v for k, v in extras.items() if v}
    if nota:
        h["nota"] = nota
    return h


def filas(ws, desde=2):
    for r in ws.iter_rows(min_row=desde, values_only=True):
        if any(v not in (None, "") for v in r):
            yield r


def producto(id_, nombre, niveles, hospitales, tipo="niveles", notas=None, opciones=None,
             nombres_opcion=None, desc=None, resumen=None, fuente=None, penal=None,
             libre=False, grupo=None, prefijo=False):
    """opciones: índices de niveles que se pueden contratar (por defecto todos).
    nombres_opcion: cómo se llama cada nivel en el selector de plan.
    desc: texto por nivel que describe a qué hospitales da acceso.
    resumen: frase principal para planes de red abierta.
    penal: ajuste de coaseguro al atenderse en otro nivel, {"<nivel contratado>-<nivel de atención>": texto}.
    libre: el plan no fija un nivel; incluye todos sus niveles y los muestra agrupados.
    grupo: etiqueta para cada grupo de nivel en planes libres ({n} = nombre del nivel).
    prefijo: en la búsqueda por hospital, anteponer el nombre del plan al nivel."""
    p = {"id": id_, "nombre": nombre, "tipo": tipo, "niveles": niveles, "hospitales": hospitales}
    for k, v in (("notas", notas), ("opciones", opciones), ("nombres_opcion", nombres_opcion),
                 ("desc", desc), ("resumen", resumen), ("fuente", fuente), ("penal", penal),
                 ("libre", libre), ("grupo", grupo), ("prefijo", prefijo)):
        if v:
            p[k] = v
    return p


# ------------------------------------------------------------------ lectores

def gnp(wb):
    ws = wb["Hospitales GNP"]
    grupos = {}
    direcciones = {}
    for plan, nom, dire in (r[:3] for r in filas(ws)):
        if not nom:
            continue
        plan = re.sub(r"\s+", " ", str(plan).upper().replace("PERSONALIZAVARIABLE", "PERSONALIZA VARIABLE")).strip()
        grupos.setdefault(plan, []).append((nom, dire))
        direcciones.setdefault(clave(nom), dire)

    def armar(prefijo_a_nivel):
        out = []
        for plan, lista in grupos.items():
            if plan in prefijo_a_nivel:
                for nom, dire in lista:
                    out.append(hospital(nom, dire, nivel=prefijo_a_nivel[plan]))
        return out

    productos = []

    # Línea Azul: base en la hoja "GNP Mexico y Mty" (trae ciudad y nivel específico)
    la_niveles = ["Premium", "Platino", "Flexible Índigo", "Flexible Ámbar", "Flexible Cuarzo"]
    la_idx = {"PREMIUM": 0, "PLATINO": 1, "FLEXIBLE INDIGO": 2, "FLEXIBLE AMBAR": 3, "FLEXIBLE CUARZO": 4}
    la = {}
    for nom, ciudad, estado, plan, nesp, ngen in (r[:6] for r in filas(wb["GNP Mexico y Mty"])):
        if not nom:
            continue
        est = "Ciudad de México" if str(estado).upper() == "CDMX" else ("Nuevo León" if "NUEVO" in str(estado).upper() else titulo(estado))
        dire = direcciones.get(clave(nom), "")
        la[clave(nom)] = hospital(nom, dire, ciudad=titulo(ciudad).replace("Garcia", "García").replace("Mexico", "México").replace("Nicolas", "Nicolás"),
                                  estado=est, nivel=la_idx[sin_acentos(str(plan)).upper().strip()],
                                  extras={"Nivel específico": nesp, "Nivel general": ngen})
    for plan, lista in grupos.items():
        if plan in la_idx:
            for nom, dire in lista:
                k = clave(nom)
                if k not in la:
                    la[k] = hospital(nom, dire, nivel=la_idx[plan])
    convenio = "Los hospitales sin convenio con GNP cuentan como del nivel más alto de la región donde te atiendas."

    def escalon(n_niveles, bajar, subir):
        """Ajustes de coaseguro entre niveles: bajar(k niveles) y subir(k niveles) devuelven el texto."""
        return {f"{c}-{t}": (bajar(t - c) if t > c else subir(c - t))
                for c in range(n_niveles) for t in range(n_niveles) if t != c}

    productos.append(producto(
        "gnp-linea-azul", "Línea Azul", la_niveles, list(la.values()),
        penal=escalon(5, lambda k: f"−{10 * k} pts de coaseguro",
                      lambda k: f"Penalización de {15 * k}% (ver certificado)"),
        notas=[
            "En un nivel inferior al contratado bajan 10 pts de coaseguro por cada nivel, hasta 0%, y se mantiene tu tope de coaseguro.",
            "En un nivel superior pagas una penalización por cada nivel que subes, sobre los gastos hospitalarios y antes del deducible. El porcentaje viene en tu certificado de cobertura (el Excel indica 15% por nivel). Si subes solo un nivel, la penalización tiene tope.",
            convenio,
            "Con la cobertura opcional Ampliación Hospitalaria Definida no pagas penalización en niveles superiores para padecimientos oncológicos, cardiológicos, neurológicos, cirugía de columna, trasplantes y otros.",
        ],
        fuente="Condiciones generales GNP Premium, Platino y Flexibles (407001)"))

    productos.append(producto(
        "gnp-premier", "Premier", ["Premier 100", "Premier 200", "Premier 300", "Premier 400"],
        armar({"PREMIER 100": 0, "PREMIER 200": 1, "PREMIER 300": 2, "PREMIER 400": 3}),
        penal=escalon(4, lambda k: "Hasta −10 pts de coaseguro",
                      lambda k: f"+{20 * k} pts de coaseguro, sin tope"),
        notas=[
            "En un nivel inferior al contratado bajan hasta 10 pts de coaseguro, hasta 0%, y se mantiene tu tope de coaseguro.",
            "En un nivel superior pagas 20 pts más de coaseguro por cada nivel que subes, sobre los gastos hospitalarios y sin tope.",
            convenio,
        ],
        fuente="Condiciones generales GNP Premier (407001)"))

    # Personaliza: el plan es el acceso hospitalario (Amplio o Esencial); A, B y C son niveles de hospital.
    esencial = {clave(n) for n in ["CHRISTUS MUGUERZA HOSPITAL ALTA ESPECIALIDAD", "CHRISTUS MUGUERZA HOSPITAL CONCHITA",
                                   "HOSPITARIA", "DOCTORS HOSPITAL", "CHRISTUS MUGUERZA HOSPITAL SUR",
                                   "HOSPITAL DE GINECOLOGIA Y OBSTETRICIA GINEQUITO", "CHRISTUS MUGUERZA CLINICA VIDRIERA"]}
    abc = ["Nivel A", "Nivel B", "Nivel C"]
    contacto = "Antes de atenderte por enfermedad, llama a Médica Móvil (55 5482 3710) o a Línea GNP (55 5227 9000). Si no lo haces, pagas 5 pts adicionales sobre los gastos hospitalarios. No aplica en urgencia."
    for tipo, etiqueta in (("FIJA", "Fija"), ("VARIABLE", "Variable")):
        base = armar({f"PERSONALIZA {tipo}-A": 0, f"PERSONALIZA {tipo}-B": 1, f"PERSONALIZA {tipo}-C": 2})
        amplio, solo_esencial = [], []
        for h in base:
            es_esencial = clave(sin_acentos(h["n"])) in esencial
            a_h = dict(h)
            if es_esencial:
                a_h["x"] = {"También en acceso Esencial": "−5 pts de coaseguro"}
            amplio.append(a_h)
            e_h = dict(h)
            e_h["l"] = h["l"] + 1 if es_esencial else 0
            solo_esencial.append(e_h)
        if tipo == "FIJA":
            comun = ["Pagas el mismo deducible y coaseguro en cualquier hospital de tu acceso; los niveles A, B y C solo ordenan los hospitales.",
                     "En un hospital sin convenio con GNP pagas 20 pts adicionales sobre los gastos hospitalarios. No aplica en urgencia."]
            grupo = None
        else:
            comun = ["Tu deducible y coaseguro dependen del nivel (A, B, C o D) del hospital donde te atiendas; los montos vienen en tu certificado. Cuenta el nivel más alto que uses en el año padecimiento.",
                     "En un hospital sin convenio con GNP se aplican el deducible y coaseguro del nivel A. Sin gastos de hospital se aplican los del nivel D."]
            grupo = "Deducible y coaseguro del {n}"
        fuente = f"Condiciones generales GNP Personaliza {etiqueta} ({'407032' if tipo == 'FIJA' else '407033'}) e imagen de niveles del Excel"
        pid = f"gnp-personaliza-{etiqueta.lower()}"
        productos.append(producto(
            pid + "-amplio", f"Personaliza {etiqueta}", abc, amplio, opciones=[0],
            nombres_opcion=["Acceso Amplio", None, None], libre=True, grupo=grupo, prefijo=True,
            notas=comun + ["Si te atiendes en un hospital del acceso Esencial, bajan 5 pts de coaseguro sobre la factura hospitalaria."],
            fuente=fuente))
        productos.append(producto(
            pid + "-esencial", f"Personaliza {etiqueta}", ["Solo en acceso Amplio"] + abc, solo_esencial, opciones=[1],
            nombres_opcion=[None, "Acceso Esencial", None, None], libre=True, grupo=grupo, prefijo=True,
            penal={"1-0": "+20 pts de coaseguro"},
            notas=comun + [contacto,
                           "En un hospital fuera del acceso Esencial pagas 20 pts adicionales, salvo que GNP te haya dado otras opciones por escrito. No aplica en urgencia."],
            fuente=fuente))

    productos.append(producto(
        "gnp-versatil", "Versátil", ["Nivel 100", "Nivel 200", "Nivel 300", "Nivel 400"],
        armar({"VERSATIL- 100": 0, "VERSATIL- 200": 1, "VERSATIL- 300": 2, "VERSATIL- 400": 3}),
        opciones=[0], nombres_opcion=["Cualquier nivel (100 a 400)", None, None, None], libre=True,
        grupo="Deducible y coaseguro del {n}",
        notas=[
            "En Versátil eliges el nivel del hospital al momento de atenderte: pagas el deducible y coaseguro de ese nivel, según tu certificado de cobertura.",
            "Cuenta el nivel más alto que uses en cada año padecimiento. Si no hay gastos de hospital, se aplican los del nivel 300.",
            "El nivel 100 es el más alto y el 400 el más bajo.",
            convenio,
        ],
        fuente="Condiciones generales GNP Versátil (407025)"))
    # Línea Azul Esencial: niveles 200 y 300 de la misma clasificación numérica de GNP (100 a 400)
    productos.append(producto(
        "gnp-esencial", "Línea Azul Esencial", ["Nivel 100", "Nivel 200", "Nivel 300", "Nivel 400"],
        armar({"VERSATIL- 100": 0, "VERSATIL- 200": 1, "VERSATIL- 300": 2, "VERSATIL- 400": 3}),
        opciones=[1, 2], nombres_opcion=[None, "Esencial 200", "Esencial 300", None],
        penal=escalon(4, lambda k: "Sin coaseguro",
                      lambda k: f"+{20 * k} pts sobre gastos hospitalarios"),
        notas=[
            "Si te atiendes en un hospital de nivel inferior al de tu plan, no pagas coaseguro.",
            "En un nivel superior pagas 20 pts adicionales por cada nivel que subes, sobre los gastos hospitalarios y antes del deducible.",
            "El deducible tiene tope de dos por asegurado en una misma vigencia.",
            convenio,
            "Según la cédula 2026: suma asegurada de $5,689,000, coaseguro de 10% y deducible de $22,000 o $37,000.",
            "Los hospitales vienen de la clasificación 100 a 400 de GNP (la misma de Premier y Versátil), porque el Excel no trae una lista propia de Esencial.",
        ],
        fuente="Condiciones generales GNP Línea Azul Esencial (300207) y cédula de producto 2026"))

    return {"id": "gnp", "nombre": "GNP Seguros", "productos": productos}, direcciones


def bxmas(wb):
    gmm, unikuz = [], []
    mapa_gmm = {"GMM-ALTO": 0, "GMM-MEDIO": 1, "GMM-ESTANDAR": 2}
    mapa_uni = {"UNIKUZ-ELITE": 0, "UNIKUZ-PLUS": 1, "UNIKUZ-ESTANDAR": 2}
    for plan, nom, dire in (r[:3] for r in filas(wb["Hospitales BXMAS"])):
        plan = str(plan).strip().upper()
        if plan in mapa_gmm:
            gmm.append(hospital(nom, dire, nivel=mapa_gmm[plan]))
        elif plan in mapa_uni:
            unikuz.append(hospital(nom, dire, nivel=mapa_uni[plan]))
    return {"id": "bxmas", "nombre": "Seguros BX+", "productos": [
        producto("bx-gmm", "GMM BX+ (plan anterior)", ["GMM Alto", "GMM Medio", "GMM Estándar"], gmm),
        producto("bx-unikuz", "Únikuz", ["Únikuz Elite", "Únikuz Plus", "Únikuz Estándar"], unikuz,
                 penal={"0-1": "−5 pts de coaseguro", "0-2": "−5 pts de coaseguro",
                        "1-0": "+10 pts de coaseguro", "1-2": "−5 pts de coaseguro",
                        "2-0": "+20 pts de coaseguro", "2-1": "+10 pts de coaseguro"},
                 notas=["Los ajustes de coaseguro por nivel aplican sobre la factura hospitalaria.",
                        "Los hospitales que no están en convenio se consideran nivel Elite.",
                        "Si te atiendes en un nivel superior o en otra zona, aplica el tope de coaseguro superior para todo el siniestro (por ejemplo, con 10% de coaseguro sube de $40,000 a $120,000).",
                        "Fuera de tu zona también cambia el coaseguro: con póliza de Nuevo León, en CDMX y Edo. Méx. son +10 pts. En emergencia no aplica el aumento por zona."],
                 fuente="Condiciones generales Únikuz B×+ (CNSF-S0016-0182-2020)"),
    ]}


def axa(wb):
    plus, gemas = [], []
    mapa_plus = {"PLUS 360": 0, "PLUS 270": 1, "PLUS 180": 2, "PLUS 90": 3}
    mapa_gem = {"DIAMANTE": 0, "ESMERALDA": 1, "ZAFIRO": 2}
    for plan, nom, dire in (r[:3] for r in filas(wb["Hospitales AXA"])):
        plan = str(plan).strip().upper()
        if plan in mapa_plus:
            plus.append(hospital(nom, dire, nivel=mapa_plus[plan]))
        elif plan in mapa_gem:
            gemas.append(hospital(nom, dire, nivel=mapa_gem[plan]))
    return {"id": "axa", "nombre": "AXA Seguros", "productos": [
        producto("axa-plus", "Plus (plan anterior)", ["Gama 360", "Gama 270", "Gama 180", "Gama 90"], plus,
                 penal={f"{c}-{t}": ("−5 pts de coaseguro" if t > c else
                                     f"+{ {1: 5, 2: 30, 3: 40}[c - t]} pts de coaseguro, sin tope")
                        for c in range(4) for t in range(4) if t != c},
                 notas=["Los ajustes aplican sobre la factura hospitalaria cuando el hospital y los médicos están en convenio y usas pago directo.",
                        "Si el hospital o algún médico no está en convenio, cambian: +15 pts un nivel arriba, +40 pts dos niveles y +50 pts tres niveles; en niveles inferiores pagas el coaseguro contratado (con Gama 270 en un hospital 180, −15 pts).",
                        "Los hospitales fuera de convenio cuentan como Gama 360.",
                        "Si te atiendes en una gama superior a la contratada, se elimina el tope de coaseguro."],
                 fuente="Condiciones generales AXA Gastos Médicos Mayores Plus (CNSF-S0048-0066-2016)"),
        producto("axa-gemas", "Flex Plus", ["Diamante", "Esmeralda", "Zafiro"], gemas,
                 nombres_opcion=["Gama Diamante", "Gama Esmeralda", "Gama Zafiro"],
                 penal={"0-1": "−5 pts de coaseguro", "0-2": "−5 pts de coaseguro",
                        "1-0": "+15 pts de coaseguro", "1-2": "−5 pts de coaseguro",
                        "2-0": "+30 pts de coaseguro, sin tope", "2-1": "+15 pts de coaseguro"},
                 notas=["Los ajustes de coaseguro por gama aplican sobre la factura hospitalaria; el descuento máximo te deja en 0%.",
                        "Los hospitales fuera de convenio cuentan como gama Diamante Elite, sin tope de coaseguro: +30 pts si contrataste Diamante, +60 pts con Esmeralda y +80 pts con Zafiro. Si no contrataste Diamante Elite, se paga por reembolso.",
                        "Si pagas más coaseguro que el contratado, aplica el tope superior para todo el siniestro (con 10% de coaseguro sube de $64,000 a $185,000).",
                        "Fuera de tu zona también cambia el coaseguro: con póliza de Monterrey, en la zona Metropolitana son +10 pts. En emergencia no aplica el aumento por zona."],
                 fuente="Folleto Flex Plus 2026 y condiciones generales Flex Plus (CNSF-S0048-0374-2026)"),
    ]}


def mapfre(wb):
    clasif = {}
    for _, tipo, cl, nom, *_ in filas(wb["Hospitales MAPFRE"]):
        if nom:
            clasif.setdefault(clave(nom), (titulo(tipo), cl))
    idx = {"AMPLIO": 0, "COMPLETO": 1, "OPTIMO": 2, "ESENCIAL": 3}
    hs = []
    for r in filas(wb["MAPFRE-Plan a Tu Medida"]):
        nom, pmm, colec, trad, pref, _rs, ciudad, calle, col, cp, tel = r[:11]
        if not nom or not pmm:
            continue
        cp_txt = f"C.P. {cp}" if cp and str(cp) not in limpiar(calle) else ""
        dire = ", ".join(p for p in [limpiar(calle), limpiar(col), cp_txt] if p)
        tipo, cl = clasif.get(clave(nom), ("", ""))
        ciudad_t = titulo(ciudad).replace("Garcia", "García").replace("Nicolas", "Nicolás").replace("Jimenez", "Jiménez")
        if ciudad_t == "Escobedo":
            ciudad_t = "General Escobedo"
        hs.append(hospital(nom, dire, tel=tel, ciudad=ciudad_t, estado="Nuevo León", nivel=idx[sin_acentos(str(pmm)).upper().strip()],
                           extras={"Clasificación": cl, "Tipo": tipo, "Red colectiva": colec,
                                   "Red tradicional / individual": trad, "Red preferente": ("Sí" if str(pref).upper() == "SI" else "No")}))
    return {"id": "mapfre", "nombre": "MAPFRE", "productos": [
        producto("mapfre-pmm", "Protección Médica a tu Medida", ["Red Amplia", "Red Completa", "Red Óptima", "Red Esencial"], hs,
                 penal={"0-1": "−10 pts de coaseguro", "0-2": "−15 pts de coaseguro", "0-3": "−20 pts de coaseguro",
                        "1-0": "Coaseguro de al menos 50%, sin tope", "1-2": "−10 pts de coaseguro", "1-3": "−15 pts de coaseguro",
                        "2-0": "Coaseguro de al menos 60%, sin tope", "2-1": "Coaseguro de al menos 35%, sin tope", "2-3": "−10 pts de coaseguro",
                        "3-0": "Coaseguro de al menos 60%, sin tope", "3-1": "Coaseguro de al menos 50%, sin tope", "3-2": "Coaseguro de al menos 30%, sin tope"},
                 notas=["Los ajustes de coaseguro por red aplican sobre el gasto hospitalario; el descuento máximo te deja en 0%.",
                        "En un hospital que no pertenece a ninguna red: coaseguro de al menos 60%, sin tope y sin pago directo.",
                        "Con la cobertura opcional Red Doble Protección puedes usar una red mayor para trasplantes, radioterapia, cirugía cardiaca, neurológica o de columna, entre otros.",
                        "Atenderte en otro estado puede sumar puntos de coaseguro (con póliza de Nuevo León, en CDMX son +10 pts). No aplica en accidente o emergencia."],
                 fuente="Condiciones generales Protección Médica a tu Medida 2026 (PPAQ-S0041-0074-2025)"),
    ]}


def plan_seguro(wb):
    idx = {"SERIE 500": 0, "SERIE 400": 1, "SERIE 300": 2, "SERIE 200": 3, "SERIE 100": 4}
    hs = []
    for r in filas(wb["Hospitales PLAN SEGURO"]):
        plan, nom, dire, tel = (list(r) + [None] * 4)[:4]
        if not plan or not nom or not str(plan).upper().startswith("SERIE"):
            continue
        p = str(plan).upper()
        base = p.split("(")[0].strip()
        nota = "Solo cirugía programada" if "CIRUGIA PROGRAMADA" in sin_acentos(p) else ""
        t = tel if tel and re.sub(r"\D", "", str(tel)) and len(re.sub(r"\D", "", str(tel))) >= 8 else ""
        if t and "/" in str(t):
            t = str(t).split("/")[0]
        hs.append(hospital(nom, dire, tel=t, nivel=idx[base], nota=nota))
    series = ["Serie 500", "Serie 400", "Serie 300", "Serie 200", "Serie 100"]
    nombres = ["Nivel hospitalario 500", "Nivel hospitalario 400", "Nivel hospitalario 300",
               "Nivel hospitalario 200", "Nivel hospitalario 100"]
    # Niveles hospitalarios que se pueden contratar en cada plan (tabla "Parámetros flexibles" del Excel)
    planes = [
        ("ps-optimo-plus", "Óptimo Plus", [1, 2, 3], "Coaseguro: sin coaseguro o 10, 15, 20, 25 y 30%. Tabulador médico quirúrgico de 21 a 60 UMAM y de acuerdo a GUA."),
        ("ps-optimo", "Óptimo", [1, 2, 3], "Coaseguro: 10, 15, 20, 25 y 30%. Tabulador médico quirúrgico de 21 a 60 UMAM y de acuerdo a GUA."),
        ("ps-avanzado", "Avanzado", [1, 2, 3, 4], "Coaseguro: 10, 15, 20, 25 y 30%. Tabulador médico quirúrgico de 27 a 60 UMAM y de acuerdo a GUA."),
        ("ps-intermedio", "Intermedio", [1, 2, 3, 4], "Coaseguro: 10, 15 y 20%. Tabulador médico quirúrgico de 24 a 48 UMAM."),
        ("ps-esencial", "Esencial", [2, 3, 4], "Coaseguro: 10, 15 y 20%. Tabulador médico quirúrgico de 24 a 40 UMAM."),
    ]
    cg = [
        "Si te atiendes en una clasificación hospitalaria superior a la contratada, pagas 15 puntos adicionales de coaseguro por cada nivel superior y no aplica el tope de coaseguro.",
        "En emergencia médica no aplica la penalización por acudir a una clasificación hospitalaria superior.",
        "Puedes elegir libremente al prestador: los médicos y hospitales en convenio son de uso opcional.",
        "Con médicos y hospitales en convenio y pago directo, se reduce 1 UMAM del deducible y 5 pts del coaseguro (no aplica en una clasificación superior ni en reembolso).",
    ]
    productos = []
    for pid, nom, ops, param in planes:
        disp = ", ".join(series[i].split()[1] for i in sorted(ops, reverse=True))
        notas = [f"Niveles hospitalarios que puedes contratar: {disp}.", param]
        notas += cg
        penal = {f"{c}-{a}": f"+{15 * (c - a)} pts de coaseguro, sin tope" for c in ops for a in range(c)}
        productos.append(producto(pid, nom, series, hs, notas=notas, opciones=ops, nombres_opcion=nombres, penal=penal,
                                  fuente="Condiciones generales Plan Seguro 2026 (CNSF-H0701-0099-2026 y CNSF-H0701-0100-2026)"))
    return {"id": "plan-seguro", "nombre": "Plan Seguro", "productos": productos}


def banorte(wb):
    def lista(ws, col0):
        hs = []
        for r in filas(ws, desde=3):
            r = list(r) + [None] * 16
            nom, esp, dom, lada, tel = r[col0 + 1:col0 + 6]
            if not nom or str(esp or "").strip().upper() != "HOSPITALES":
                continue
            t = f"{lada or ''}{tel or ''}"
            hs.append(hospital(nom, dom, tel=t, ciudad="", estado="Nuevo León"))
        return hs
    total = lista(wb["Hospitales BANORTE-Total"], 0)
    esencial = lista(wb["Hospital BANORTE-Esencial"], 8)
    nb = ["Estos hospitales están en convenio con Seguros Banorte: ahí tienes pago directo y solo pagas deducible y coaseguro.",
          "Las condiciones generales indican que si te atiendes con un proveedor fuera de la red de tu cobertura, el gasto queda a tu cargo; la definición de Red Médica dice que la lista no limita tu libre elección. Confírmalo con Banorte antes de atenderte fuera de la lista.",
          "En emergencia, llama al 800 201 6764 y acude a un hospital en convenio de acuerdo con tu plan."]
    return {"id": "banorte", "nombre": "Seguros Banorte", "productos": [
        producto("banorte-total", "Médico Total", [], total, tipo="lista", notas=nb,
                 fuente="Condiciones generales Seguros Banorte GMM Médico Total"),
        producto("banorte-esencial", "Médico Esencial", [], esencial, tipo="lista", notas=nb,
                 fuente="Condiciones generales Seguros Banorte GMM Médico Esencial"),
    ]}


def bupa(direcciones_gnp):
    vital = ["DOCTORS HOSPITAL", "HOSPITAL Y CLINICA OCA", "HOSPITAL DE GINECOLOGIA Y OBSTETRICIA GINEQUITO",
             "CHRISTUS MUGUERZA CLINICA VIDRIERA", "CHRISTUS MUGUERZA HOSPITAL CONCHITA", "HOSPITAL LA CARLOTA",
             "SWISS HOSPITAL", "HOSPITARIA"]
    hs = [hospital(n, direcciones_gnp.get(clave(n), ""), estado="Nuevo León") for n in vital]
    return {"id": "bupa", "nombre": "BUPA", "productos": [
        producto("bupa-nacional", "Nacional Plus", [], [], tipo="abierta",
                 resumen="Te puedes atender en cualquier hospital de la República Mexicana, por pago directo o reembolso. No hay cobertura en el extranjero.",
                 notas=["Zonas: 1 = Ciudad de México, Estado de México y Nuevo León; 2 = Baja California, Baja California Sur, Jalisco (excepto Lagos de Moreno), Morelos, Puebla, Sonora, Tlaxcala, Querétaro y Quintana Roo; 3 = el resto del país.",
                        "Fuera de tu zona pagas coaseguro adicional sin tope: con Zona 2, +20 pts en Zona 1; con Zona 3, +35 pts en Zona 1 y +15 pts en Zona 2.",
                        "Avisa a Bupa al menos 72 horas antes de cirugías, hospitalizaciones de más de 48 horas, tratamiento oncológico y otros tratamientos programados.",
                        "Si pides reembolso de esos tratamientos en lugar de pago directo, pagas 20% adicional de los gastos cubiertos, después del deducible y coaseguro."],
                 fuente="Condiciones generales Bupa Nacional Plus (ago. 2026)"),
        producto("bupa-vital", "Nacional Vital", [], hs, tipo="lista",
                 notas=["Red cerrada: solo los hospitales de esta lista.",
                        "Bupa no cubre la atención fuera de la red de proveedores en convenio, salvo emergencia médica grave sin proveedor en convenio a menos de 30 km: en ese caso hay reembolso con tabulador y sin tope de coaseguro.",
                        "Zona 1 = toda la República Mexicana. Zona 2 = el país excepto Ciudad de México, su zona metropolitana y Monterrey; con Zona 2, programar una hospitalización en esos lugares suma 20 pts de coaseguro, sin tope."],
                 fuente="Condiciones generales Bupa Nacional Vital (2026)"),
        producto("bupa-elite", "Global Elite", [], [], tipo="abierta",
                 resumen="Libre elección de médicos y hospitales en todo el mundo.",
                 notas=["Límite anual de US$5 millones, reinstalable cada año.",
                        "Sin cobertura para gastos en Cuba, Siria, Libia, Irán o Corea del Norte.",
                        "Bupa paga conforme al gasto usual, acostumbrado y razonable del país donde te atiendas."],
                 fuente="Condiciones generales Global Elite Health Plan (nov. 2026)"),
        producto("bupa-premier", "Global Premier", [], [], tipo="abierta",
                 resumen="Cobertura mundial. En el extranjero, solo con proveedores de la red en convenio.",
                 notas=["Fuera de México no se cubre la atención con proveedores fuera de la red en convenio (Bupa Global y Blue Cross Blue Shield Global).",
                        "En México, las condiciones generales no limitan la atención a hospitales en convenio.",
                        "Límite anual de US$3 millones, reinstalable cada año.",
                        "Sin cobertura para gastos en Cuba, Siria, Libia, Irán o Corea del Norte."],
                 fuente="Condiciones generales Global Premier Health Plan (nov. 2026)"),
        producto("bupa-select", "Global Select", [], [], tipo="abierta",
                 resumen="Cobertura mundial. En el extranjero, solo con proveedores de la red en convenio.",
                 notas=["Fuera de México no se cubre la atención con proveedores fuera de la red en convenio (Bupa Global y Blue Cross Blue Shield Global).",
                        "En México, las condiciones generales no limitan la atención a hospitales en convenio.",
                        "Límite anual de US$2 millones, reinstalable cada año.",
                        "Sin cobertura para gastos en Cuba, Siria, Libia, Irán o Corea del Norte."],
                 fuente="Condiciones generales Global Select Health Plan (nov. 2026)"),
    ]}


def allianz(wb):
    idx = {"MASTER": 1, "AMPLIO": 2, "CLASICO": 3}
    hs = []
    for r in filas(wb["HSP"], desde=5):
        r = list(r) + [None] * 17
        estado, _, muni, _, nom, _rs, tipo, _cod, lada, tel, _tel2, calle, ext, inte, col, cp, serv = r[:17]
        tipo = sin_acentos(str(tipo or "")).upper().strip()
        if not nom or tipo not in idx:
            continue
        num = " ".join(str(x) for x in (ext, inte) if x)
        dire = ", ".join(p for p in [f"{limpiar(calle)} {num}".strip(), limpiar(col), (f"C.P. {cp}" if cp else "")] if p)
        t = f"{lada or ''}{tel or ''}" if tel else ""
        hs.append(hospital(nom, dire, tel=t, ciudad=titulo(muni), estado=titulo(estado), nivel=idx[tipo],
                           extras={"Servicios": titulo(serv).replace(" / ", " · ") if serv else ""}))
    return {"id": "allianz", "nombre": "Allianz", "productos": [
        producto("allianz-red", "Gastos médicos", ["Internacional", "Máster", "Amplio", "Clásico"], hs,
                 desc=["Te puedes atender por cualquier enfermedad o accidente en hospitales nacionales o internacionales que elijas. Abajo está el directorio en México.",
                       "Puedes recibir atención en cualquier hospital de la zona donde radicas.",
                       "Ingresas a cualquier hospital del lugar donde radicas, con acceso restringido a hospitales de mayor costo.",
                       "Acceso a una red de hospitales que cumplen con los estándares de calidad y servicio de Allianz."],
                 nombres_opcion=["Plan Internacional", "Plan Máster", "Plan Amplio", "Plan Clásico"],
                 penal={"0-2": "−10 pts de coaseguro", "0-3": "−10 pts de coaseguro",
                        "1-2": "−10 pts de coaseguro", "1-3": "−10 pts de coaseguro", "2-3": "−10 pts de coaseguro",
                        "2-1": "+15 pts de coaseguro", "3-2": "+15 pts de coaseguro", "3-1": "+40 pts de coaseguro"},
                 notas=["La reducción de 10 pts aplica con hospital y médico en convenio y pago directo; si tu coaseguro es de 10%, queda en 0%.",
                        "Los aumentos por usar un hospital de plan superior aplican si te atiendes sin autorización previa de Allianz y no cuentan para el tope de coaseguro.",
                        "Los hospitales fuera de convenio cuentan como gama Máster.",
                        "Planes nacionales: si te atiendes en una zona de tarifa distinta a la contratada pueden sumarse 20 pts de coaseguro, además del ajuste por plan.",
                        "En urgencia médica no aplican los aumentos; ya estabilizado, la atención debe seguir en tu plan y zona.",
                        "Directorio de hospitales actualizado al 31 de mayo de 2026."],
                 fuente="Condiciones generales Allianz suma asegurada sin límite 2025: Planes Nacionales (CNSF-S0003-0231-2025) e Internacional (CNSF-S0003-0229-2025)"),
    ]}


# ---------------------------------------------------------------------- main

def main(xlsx):
    wb = openpyxl.load_workbook(xlsx, data_only=True)
    gnp_data, dir_gnp = gnp(wb)
    m = re.search(r"(\d{2})-(\d{2})-(\d{4})", Path(xlsx).name)
    fecha = f"{m.group(1)}/{m.group(2)}/{m.group(3)}" if m else date.today().strftime("%d/%m/%Y")
    datos = {
        "fuente": "Red de hospitales por aseguradoras",
        "actualizado": fecha,
        "aseguradoras": [gnp_data, axa(wb), allianz(wb), banorte(wb), bupa(dir_gnp), bxmas(wb), mapfre(wb), plan_seguro(wb)],
    }
    # Completa teléfono/dirección faltantes con el mismo hospital en otra hoja (mismo nombre y estado)
    indice = {}
    for a in datos["aseguradoras"]:
        for p in a["productos"]:
            for h in p["hospitales"]:
                k = (clave(sin_acentos(h["n"])), h["e"])
                ref = indice.setdefault(k, {})
                if h["d"] and len(h["d"]) > len(ref.get("d", "")):
                    ref["d"] = h["d"]
                if h["t"] and len(h["t"]) >= len(ref.get("t", "")):
                    ref["t"] = h["t"]
                if h["c"]:
                    ref.setdefault("c", h["c"])
    for a in datos["aseguradoras"]:
        for p in a["productos"]:
            for h in p["hospitales"]:
                ref = indice.get((clave(sin_acentos(h["n"])), h["e"]), {})
                for campo in ("d", "t", "c"):
                    if not h[campo] and ref.get(campo):
                        h[campo] = ref[campo]

    (RAIZ / "data").mkdir(exist_ok=True)
    (RAIZ / "data" / "hospitales.json").write_text(json.dumps(datos, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")

    for a in datos["aseguradoras"]:
        for p in a["productos"]:
            print(f'{a["nombre"]:<18} {p["nombre"]:<45} {p["tipo"]:<9} {len(p["hospitales"])}')


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit("Uso: python scripts/excel_a_json.py archivo.xlsx")
    main(sys.argv[1])
