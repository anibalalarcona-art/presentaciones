"""
Redacción propuesta para cada gráfico cuando se agrega al Informe de Inflación,
en el estilo del "Reporte Inflación":

  - la primera oración, en negrita, es la conclusión (dirección y nivel del dato)
    y termina con la referencia a la figura: {ref} -> "(Figura N)" / "(Tabla N)";
  - luego el detalle con comparaciones (mes anterior, hace un año, promedio
    histórico, otras fuentes), con conectores del informe: "Por su parte",
    "En contraste", "Con esto", "Cabe señalar que";
  - coma decimal y punto de miles, "% m/m", "% a/a", "ppts", "pp.", "USD MM";
  - términos en inglés en cursiva (*forwards*, *peak*, *spot*).

Cada función recibe el spec del gráfico y devuelve {"parrafo", "resumen"}
(el resumen es la viñeta de la primera página) o None si los datos no alcanzan;
en ese caso se usa `texto_generico`.
"""
import datetime

from charts.util import d

MESES_LARGO = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre",
               "octubre", "noviembre", "diciembre"]
_ABREV = {"ene": 1, "feb": 2, "mar": 3, "abr": 4, "may": 5, "jun": 6, "jul": 7, "ago": 8, "sep": 9, "sept": 9,
          "oct": 10, "nov": 11, "dic": 12}


# ------------------------------------------------------------------ formatos
def nf(x, dec=1, signo=False):
    """0.4754 -> '0,5' (coma decimal, punto de miles); signo=True antepone '+'."""
    s = f"{abs(x):,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".")
    if round(x, dec) < 0:
        s = "-" + s
    elif signo and round(x, dec) > 0:
        s = "+" + s
    return s


def mes_txt(m):
    return MESES_LARGO[d(m).month - 1]


def mes_ano(m):
    m = d(m)
    return f"{MESES_LARGO[m.month - 1]} de {m.year}"


def fecha_larga(f):
    f = d(f)
    return f"{f.day} de {MESES_LARGO[f.month - 1]}"


def etiqueta_mes(txt):
    """'sep-27' / 'Sep-26' -> date(2027, 9, 1); None si no es un mes."""
    try:
        a, b = str(txt).strip().lower().split("-")
        return datetime.date(2000 + int(b) if len(b) == 2 else int(b), _ABREV[a], 1)
    except (ValueError, KeyError):
        return None


def fecha_corta(txt):
    """'13-nov' -> '13 de noviembre'; '4-dic-25' -> '4 de diciembre de 2025' (nombres de las curvas)."""
    try:
        partes = str(txt).split("-")
        dia, mes = partes[0], partes[1]
        anio = f" de 20{partes[2]}" if len(partes) == 3 else ""
        return f"{int(dia)} de {MESES_LARGO[_ABREV[mes.lower()] - 1]}{anio}"
    except (ValueError, KeyError):
        return str(txt)


NUMEROS = ["cero", "uno", "dos", "tres", "cuatro", "cinco", "seis", "siete", "ocho", "nueve", "diez"]


def entre_meses(a, b):
    """'entre febrero y septiembre de 2026' / 'entre noviembre de 2025 y septiembre de 2026'."""
    return f"entre {mes_txt(a)} y {mes_ano(b)}" if a.year == b.year else f"entre {mes_ano(a)} y {mes_ano(b)}"


def _num(txt):
    """'1,035' / '-0.1' (formato de las tablas) -> float."""
    try:
        return float(str(txt).replace(",", ""))
    except ValueError:
        return None


def _ultimo(valores):
    idx = [i for i, v in enumerate(valores) if v is not None]
    return (idx[-1], valores[idx[-1]]) if idx else (None, None)


def _serie(spec, nombre):
    return next((s for s in spec.get("series", []) if s["name"] == nombre), None)


def cambio_pp(nuevo, viejo, dec=1):
    """'aumentó 0,3 pp.' / 'disminuyó 0,3 pp.' / 'se mantuvo' (comparando lo que se informa)."""
    dif = round(nuevo, dec) - round(viejo, dec)
    if abs(dif) < 10 ** -dec / 2:
        return "se mantuvo"
    return f"{'aumentó' if dif > 0 else 'disminuyó'} {nf(abs(dif), dec)} pp"


def _r(parrafo, resumen):
    return {"parrafo": parrafo, "resumen": resumen}


# ------------------------------------------------------------------ actividad y empleo
INSTITUCIONES = {"EEE": "la Encuesta de Expectativas Económicas (EEE)", "Bloomberg": "el consenso de Bloomberg",
                 "FMI": "el FMI", "BCCh": "el Banco Central (IPoM)"}


def texto_pib(spec):
    insts = spec["categories"]
    vint = spec["series"]
    ano = next((w for w in spec.get("title", "").split() if w.isdigit()), "")

    def ultimo(j, hasta=None):  # último dato de la institución j en las encuestas hasta `hasta`
        for s in reversed(vint[:hasta]):
            if s["values"][j] is not None:
                return s["values"][j], s["name"]
        return None, None

    hoy = {k: ultimo(j) for j, k in enumerate(insts)}
    vals = [v for v, _ in hoy.values() if v is not None]
    if len(vals) < 2:
        return None
    lo, hi = min(vals), max(vals)
    rango = f"entre {nf(lo)}% y {nf(hi)}%" if round(lo, 1) != round(hi, 1) else f"en torno a {nf(lo)}%"
    lead = f"Proyecciones de crecimiento para {ano} se ubican {rango} {{ref}}."
    det = []
    if hoy.get("EEE", (None,))[0] is not None:
        v, cuando = hoy["EEE"]
        ant, cuando_ant = ultimo(insts.index("EEE"), -1)
        m_ant = mes_txt(etiqueta_mes(cuando_ant)) if cuando_ant and etiqueta_mes(cuando_ant) else "la encuesta anterior"
        nota = (spec.get("notas_ultimo") or {}).get("EEE", "")
        mes_eee = nota.split(" de ")[-1] if nota and cuando == vint[-1]["name"] else mes_txt(etiqueta_mes(cuando))
        frase = f"La EEE de {mes_eee} anticipa un crecimiento de {nf(v)}%"
        if ant is not None:
            c = cambio_pp(v, ant)
            frase += (f", sin cambios respecto de {m_ant}" if c == "se mantuvo"
                      else f", {'por sobre' if v > ant else 'por debajo de'} lo que esperaba en {m_ant} ({nf(ant)}%)")
        det.append(frase)
    otros = {k: hoy[k][0] for k in insts if k != "EEE" and hoy[k][0] is not None}
    if "Bloomberg" in otros:
        det.append(f"mientras que el consenso de Bloomberg se ubica en {nf(otros.pop('Bloomberg'))}%")
    texto = " " + ", ".join(det) + "." if det else ""
    ipom = (spec.get("notas_ultimo") or {}).get("BCCh", "")
    ipom = f"en su IPoM de {ipom.split(' de ')[-1]}" if ipom else "en su último IPoM"
    resto = [f"el FMI proyecta {nf(otros['FMI'])}%" if "FMI" in otros else None,
             f"el Banco Central, {ipom}, {nf(otros['BCCh'])}%" if "BCCh" in otros else None]
    resto = [x for x in resto if x]
    if resto:
        texto += " Por su parte, " + " y ".join(resto) + "."
    primero = {k: next((s["values"][j] for s in vint if s["values"][j] is not None), None) for j, k in enumerate(insts)}
    if hoy.get("EEE", (None,))[0] is not None and primero.get("EEE") is not None:
        dif = hoy["EEE"][0] - primero["EEE"]
        if abs(dif) >= 0.15:
            texto += (f" Cabe señalar que, desde {mes_ano(etiqueta_mes(vint[0]['name']))}, las expectativas se han corregido "
                      f"{'al alza' if dif > 0 else 'a la baja'} en {nf(abs(dif))} pp.")
    resumen = f"**Proyecciones de crecimiento para {ano} se ubican {rango}.**"
    if hoy.get("EEE", (None,))[0] is not None and hoy.get("Bloomberg", (None,))[0] is not None:
        resumen += f" La EEE anticipa {nf(hoy['EEE'][0])}% y el consenso de Bloomberg, {nf(hoy['Bloomberg'][0])}%."
    return _r(f"**{lead}**{texto}", resumen)


def texto_empleo(spec):
    cats = spec["categories"]
    tot, frm, inf = (_serie(spec, n) for n in ("Total", "Formal", "Informal"))
    if not tot:
        return None
    i, v = _ultimo(tot["values"])
    if i is None or i < 1:
        return None
    m = d(cats[i])
    mil = lambda x: nf(abs(x), 0)  # noqa: E731
    if v < 0:
        lead = f"El empleo se contrajo en {mil(v)} mil puestos en doce meses en el trimestre móvil terminado en {mes_txt(m)} {{ref}}."
    else:
        lead = f"Se crearon {mil(v)} mil empleos en doce meses en el trimestre móvil terminado en {mes_txt(m)} {{ref}}."
    det = ""
    if frm and inf and frm["values"][i] is not None and inf["values"][i] is not None:
        f_, n_ = frm["values"][i], inf["values"][i]
        verbo = lambda x: "aumentó en" if x > 0 else "disminuyó en"  # noqa: E731
        if (f_ < 0) == (v < 0) and (n_ < 0) != (v < 0):
            det = (f" {'La caída' if v < 0 else 'El aumento'} se explicó por el empleo formal, que {verbo(f_)} {mil(f_)} mil "
                   f"puestos, parcialmente compensado por el informal, que {verbo(n_)} {mil(n_)} mil.")
        elif (n_ < 0) == (v < 0) and (f_ < 0) != (v < 0):
            det = (f" {'La caída' if v < 0 else 'El aumento'} se explicó por el empleo informal, que {verbo(n_)} {mil(n_)} mil "
                   f"puestos, parcialmente compensado por el formal, que {verbo(f_)} {mil(f_)} mil.")
        else:
            det = f" El empleo formal {verbo(f_)} {mil(f_)} mil puestos y el informal {verbo(n_)} {mil(n_)} mil."
    prev = tot["values"][i - 1]
    if prev is not None:
        det += (f" En el trimestre móvil anterior, el empleo total había {'caído' if prev < 0 else 'aumentado'} en "
                f"{mil(prev)} mil puestos.")
    if frm:
        racha = 0
        for x in reversed(frm["values"][: i + 1]):
            if x is None or x >= 0:
                break
            racha += 1
        if racha >= 3:
            det += f" **Cabe señalar que el empleo formal acumula {racha} meses consecutivos de caídas interanuales.**"
    resumen = f"**{lead.replace(' {ref}', '')}**"
    return _r(f"**{lead}**{det}", resumen)


# ------------------------------------------------------------------ finanzas públicas
def _balance(v, dec=1):
    return f"un déficit de {nf(abs(v), dec)}% del PIB" if v < 0 else f"un superávit de {nf(v, dec)}% del PIB"


def texto_balance_acumulado(spec):
    actual = next((x for x in spec["series"] if x["name"].isdigit() and any(v is not None for v in x["values"])), None)
    if not actual:
        return None
    i, v = _ultimo(actual["values"])
    mes = MESES_LARGO[i] if i < 12 else spec["categories"][i]
    lead = f"El balance efectivo acumulado a {mes} de {actual['name']} registró {_balance(v)} {{ref}}"
    ant = _serie(spec, str(int(actual["name"]) - 1))
    if ant and ant["values"][i] is not None:
        a = ant["values"][i]
        lead += f", {'mejor' if v > a else 'peor'} que el {_balance(a)[3:]} registrado a igual mes de {ant['name']}"
    lead += "."
    det = ""
    lo = _serie(spec, "Mín")
    banda = next((x for x in spec["series"] if x.get("role") == "band"), None)
    prom = next((x for x in spec["series"] if x["name"].startswith("Promedio")), None)
    if lo and banda and lo["values"][i] is not None and banda["values"][i] is not None:
        mn, mx = lo["values"][i], lo["values"][i] + banda["values"][i]
        a0, a1 = banda["name"].replace("Rango ", "").split("-")
        periodo = f"20{a0[-2:]} y 20{a1[-2:]}"
        pos = "dentro del rango" if mn <= v <= mx else "por debajo del rango" if v < mn else "por sobre el rango"
        det = f" Con esto, el resultado se ubica {pos} observado entre {periodo} para el mismo mes (entre {nf(mn)}% y {nf(mx)}% del PIB)"
        if prom and prom["values"][i] is not None:
            det += f", cuyo promedio fue {nf(prom['values'][i])}% del PIB"
        det += "."
        if prom and prom["values"][-1] is not None and i < 11:
            det += f" Cabe señalar que, en promedio, entre {periodo} el año cerró con {_balance(prom['values'][-1])}."
    resumen = f"**El balance efectivo acumulado a {mes} registró {_balance(v)}.**"
    return _r(f"**{lead}**{det}", resumen)


def texto_gasto(spec):
    cats = spec["categories"]
    tot, cor, cap = (_serie(spec, n) for n in ("Gasto total", "Gasto corriente", "Gasto de capital"))
    if not tot:
        return None
    i, v = _ultimo(tot["values"])
    m = etiqueta_mes(cats[i])
    mes = mes_txt(m) if m else cats[i]
    verbo = "creció" if v >= 0 else "cayó"
    lead = f"El gasto del Gobierno Central {verbo} {nf(abs(v))}% real a/a en {mes} {{ref}}"
    if i >= 1 and tot["values"][i - 1] is not None:
        p = tot["values"][i - 1]
        mp = etiqueta_mes(cats[i - 1])
        if round(v, 1) != round(p, 1):
            lead += f", {'por sobre' if v > p else 'por debajo de'} lo registrado en {mes_txt(mp) if mp else cats[i - 1]} ({nf(p)}%)"
    lead += "."
    det = ""
    if cor and cap and cor["values"][i] is not None and cap["values"][i] is not None:
        c, k = cor["values"][i], cap["values"][i]
        det = (f" Por componentes, el gasto corriente {'aumentó' if c >= 0 else 'disminuyó'} {nf(abs(c))}%, mientras que el "
               f"gasto de capital {'aumentó' if k >= 0 else 'cayó'} {nf(abs(k))}%.")
    vals = [x for x in tot["values"] if x is not None]
    if len(vals) >= 3:
        m0 = etiqueta_mes(cats[0])
        if m0 and m:
            det += f" {_cap(entre_meses(m0, m))}, el gasto total creció en promedio {nf(sum(vals) / len(vals))}% real a/a."
    resumen = f"**El gasto del Gobierno Central {verbo} {nf(abs(v))}% real a/a en {mes}.**"
    return _r(f"**{lead}**{det}", resumen)


def texto_ingresos_gastos(spec):
    cats = [d(c) for c in spec["categories"]]
    ing, gas = _serie(spec, "Ingresos efectivos"), _serie(spec, "Gasto")
    if not ing or not gas:
        return None
    i, vi = _ultimo(ing["values"])
    vg = gas["values"][i]
    if vg is None:
        return None
    m = cats[i]
    lead = (f"En doce meses a {mes_txt(m)}, los ingresos efectivos del Gobierno Central alcanzaron {nf(vi)}% del PIB, "
            f"mientras que el gasto llegó a {nf(vg)}% del PIB {{ref}}.")
    det = ""
    j = next((k for k, c in enumerate(cats) if c == m.replace(year=m.year - 1)), None)
    if j is not None and ing["values"][j] is not None and gas["values"][j] is not None:
        ci, cg = cambio_pp(vi, ing["values"][j]), cambio_pp(vg, gas["values"][j])
        det = f" Respecto de igual mes de {m.year - 1}, la recaudación {ci.replace('se mantuvo', 'se mantuvo estable')}"
        det += f" y el gasto {cg.replace('se mantuvo', 'se mantuvo estable')}."
    det += f" Con esto, el balance efectivo en doce meses se ubica en {_balance(vi - vg)}."
    resumen = (f"**En doce meses a {mes_txt(m)}, los ingresos efectivos llegaron a {nf(vi)}% del PIB y el gasto a "
               f"{nf(vg)}% del PIB.**")
    return _r(f"**{lead}**{det}", resumen)


def texto_balance_12m(spec):
    cats = [d(c) for c in spec["categories"]]
    s = spec["series"][0]
    i, v = _ultimo(s["values"])
    if i is None or i < 1:
        return None
    m = cats[i]
    tipo = "déficit" if v < 0 else "superávit"
    lead = f"El {tipo} efectivo del Gobierno Central se ubicó en {nf(abs(v))}% del PIB en doce meses a {mes_txt(m)} {{ref}}."
    det = []
    p = s["values"][i - 1]
    if p is not None and round(p, 1) != round(v, 1):
        det.append(f"{'menor' if abs(v) < abs(p) else 'mayor'} que el registrado en {mes_txt(cats[i - 1])} ({nf(abs(p))}%)"
                   if (p < 0) == (v < 0) else f"desde {_balance(p)} en {mes_txt(cats[i - 1])}")
    j = next((k for k, c in enumerate(cats) if c == m.replace(year=m.year - 1)), None)
    texto = ""
    if j is not None and s["values"][j] is not None:
        a = s["values"][j]
        texto = f" Hace un año, el balance en doce meses registraba {_balance(a)}."
    if det:
        lead = lead[:-1] + ", " + det[0] + "."
    resumen = f"**El {tipo} efectivo en doce meses se ubicó en {nf(abs(v))}% del PIB a {mes_txt(m)}.**"
    return _r(f"**{lead}**{texto}", resumen)


# ------------------------------------------------------------------ tipo de cambio
MONEDA_PAIS = {"Chile": "el peso chileno", "Brasil": "el real brasilero", "Colombia": "el peso colombiano",
               "México": "el peso mexicano", "Argentina": "el peso argentino", "Europa": "el euro",
               "Reino Unido": "la libra esterlina", "EE.UU.": "el dólar (DXY)", "China": "el yuan",
               "Japón": "el yen", "Corea": "el won", "Canadá": "el dólar canadiense", "Suecia": "la corona sueca",
               "Dinamarca": "la corona danesa", "Noruega": "la corona noruega"}
SENTIDO_REGION = {"Latam": "depreciación", "Desarrollados": "apreciación", "Asia": "depreciación",
                  "Otros desarrollados": "depreciación"}
APRECIA_PAIS = {"Europa", "Reino Unido", "EE.UU."}  # índices en dólares por unidad: aumento = apreciación


def _mov(var, aprecia_si_sube):
    """Variación % del índice -> ('se ha apreciado'|'se ha depreciado', magnitud)."""
    sube = var > 0
    return ("se ha apreciado" if sube == aprecia_si_sube else "se ha depreciado"), abs(var)


def _cap(t):
    return t[0].upper() + t[1:]


def texto_paridades(spec):
    cats = spec["categories"]
    sub = spec.get("subtitle", "")
    periodo = "En lo que va del año" if "1-ene" in sub else "En los últimos doce meses"
    movs = []
    for s in spec["series"]:
        i, v = _ultimo(s["values"])
        if v is not None:
            movs.append((s["name"], v - 100))
    if not movs:
        return None
    region = spec.get("title", "").replace("Paridades ", "")
    # ordenado de más depreciado a más apreciado frente al dólar
    dep = lambda p, x: -x if p in APRECIA_PAIS else x  # noqa: E731
    movs.sort(key=lambda t: dep(*t), reverse=True)
    foco = next((t for t in movs if t[0] == "Chile"), movs[0])
    verbo, mag = _mov(foco[1], foco[0] in APRECIA_PAIS)
    frente = "" if foco[0] == "EE.UU." else " frente al dólar"
    lead = f"{periodo}, {MONEDA_PAIS.get(foco[0], foco[0])} {verbo} {nf(mag)}%{frente} {{ref}}"
    resto = [t for t in movs if t[0] != foco[0]]
    grupo = "de la región" if region in ("Latam", "Asia") else "del grupo"
    if foco == movs[0] and "depreciado" in verbo and len(movs) > 1:
        lead += f", la mayor depreciación entre las monedas {grupo}"
    elif foco == movs[-1] and "apreciado" in verbo and len(movs) > 1:
        lead += f", la mayor apreciación entre las monedas {grupo}"
    lead += "."
    det = ""
    if resto:
        def lista(xs):
            return ", ".join(xs[:-1]) + (" y " if len(xs) > 1 else "") + xs[-1]

        canasta = lambda p: " frente a una canasta de monedas" if p == "EE.UU." else ""  # noqa: E731
        dep = [(p, x) for p, x in resto if _mov(x, p in APRECIA_PAIS)[1] >= 0.5 and "depreciado" in _mov(x, p in APRECIA_PAIS)[0]]
        apr = [(p, x) for p, x in resto if _mov(x, p in APRECIA_PAIS)[1] >= 0.5 and "apreciado" in _mov(x, p in APRECIA_PAIS)[0]]
        est = [(p, x) for p, x in resto if _mov(x, p in APRECIA_PAIS)[1] < 0.5]
        partes = []
        for xs, verbo_s, verbo_p in ((dep, "se ha depreciado", "se han depreciado"), (apr, "se ha apreciado", "se han apreciado")):
            if len(xs) == 1:
                p, x = xs[0]
                partes.append(f"{MONEDA_PAIS.get(p, p)} {verbo_s} {nf(abs(x))}%{canasta(p)}")
            elif xs:
                partes.append(f"{lista([MONEDA_PAIS.get(p, p) for p, _ in xs])} {verbo_p} "
                              f"{lista([nf(abs(x)) + '%' for _, x in xs])}, respectivamente")
        partes += [f"{MONEDA_PAIS.get(p, p)} se mantiene prácticamente sin cambios ({nf(x)}%)" for p, x in est]
        if partes:
            det = " Por su parte, " + (partes[0] if len(partes) == 1 else ", ".join(partes[:-1]) + ", mientras que " + partes[-1]) + "."
    fecha = d(cats[-1])
    det += f" Cifras al {fecha_larga(fecha)}."
    resumen = f"**{lead.replace(' {ref}', '')}**"
    _ = region
    return _r(f"**{lead}**{det}", resumen)


def texto_tabla_tc(spec):
    filas = {r[0]: r for r in spec.get("rows", [])}
    cl = filas.get("Chile")
    if not cl:
        return None
    m1, ytd, w1 = _num(cl[3]), _num(cl[7]), _num(cl[2])
    if m1 is None or ytd is None:
        return None
    v1, g1 = _mov(m1, False)
    vy, gy = _mov(ytd, False)
    lead = (f"El peso chileno {v1.replace('se ha ', 'se ')} {nf(g1)}% frente al dólar en el último mes, "
            f"con lo que acumula una {'depreciación' if 'depreciado' in vy else 'apreciación'} de {nf(gy)}% en lo que va del año {{ref}}.")
    lead = lead.replace("se depreciado", "se depreció").replace("se apreciado", "se apreció")
    det = ""
    if w1 is not None and abs(w1) >= 0.3:
        det += f" Solo en la última semana, el peso {'se depreció' if w1 > 0 else 'se apreció'} {nf(abs(w1))}%."
    us = filas.get("EE.UU.")
    if us and _num(us[3]) is not None:
        x = _num(us[3])
        det += (f" Por su parte, el dólar (DXY) {'se fortaleció' if x > 0 else 'se debilitó'} {nf(abs(x))}% en el mes"
                if abs(x) >= 0.3 else " Por su parte, el dólar (DXY) se mantuvo prácticamente estable en el mes")
    latam = [(p, _num(filas[p][3])) for p in ("Brasil", "Colombia", "México", "Argentina") if p in filas and _num(filas[p][3]) is not None]
    if latam:
        dep = sorted(latam, key=lambda t: t[1], reverse=True)
        det += (f", mientras que en la región {MONEDA_PAIS[dep[0][0]]} "
                f"{'se depreció' if dep[0][1] > 0 else 'se apreció'} {nf(abs(dep[0][1]))}% y {MONEDA_PAIS[dep[-1][0]]} "
                f"{'se depreció' if dep[-1][1] > 0 else 'se apreció'} {nf(abs(dep[-1][1]))}%.")
    elif us:
        det += "."
    resumen = f"**{lead.replace(' {ref}', '')}**"
    return _r(f"**{lead}**{det}", resumen)


def _nivel_fx(v, par=""):
    if par == "DXY":
        return nf(v, 1)
    return nf(v, 0) if v >= 100 else nf(v, 2)


# nombre de la moneda con artículo, y su forma tras "de" ("del peso", "de la libra")
_FEMENINAS = ("libra", "corona")


def _moneda(par, nombre):
    if par == "DXY":
        return "el dólar (DXY)", "del dólar (DXY)"
    n = nombre[0].lower() + nombre[1:]
    return (f"la {n}", f"de la {n}") if n.startswith(_FEMENINAS) else (f"el {n}", f"del {n}")


def texto_fx_proyeccion(spec):
    par = (spec.get("params") or {}).get("moneda") or spec.get("title", "").split("(")[-1].rstrip(")*")
    nombre = spec.get("title", "").split(" (")[0]
    aprecia = par in ("EURUSD", "GBPUSD", "DXY")  # cotizados en dólares por unidad (o índice del dólar)
    cats = spec["categories"]
    et = spec.get("etiqueta_mediana") or "Bloomberg"
    bbg, fwd, bbg0 = (_serie(spec, n) for n in (f"{et} actual", "Forward actual", f"{et} 1 mes"))
    if not bbg or bbg["values"][0] is None:
        return None
    spot = bbg["values"][0]
    # el último trimestre con mediana (los años lejanos suelen tener pocos analistas)
    trim = [i for i in range(1, len(cats)) if etiqueta_mes(cats[i]) and bbg["values"][i] is not None]
    k, fin = (trim[-1], bbg["values"][trim[-1]]) if trim else _ultimo(bbg["values"])
    if not k:
        return None
    plazo_m = etiqueta_mes(cats[k])
    plazo = mes_ano(plazo_m) if plazo_m else cats[k]
    var = (fin / spot - 1) * 100
    moneda, de_moneda = _moneda(par, nombre)
    if abs(var) < 0.5:
        lead = f"Analistas anticipan que {moneda} se mantendría estable hacia {plazo} {{ref}}."
    else:
        tipo = "apreciación" if (var > 0) == aprecia else "depreciación"
        lead = f"Analistas anticipan una {tipo} {de_moneda} hacia {plazo} {{ref}}."
    quien = "la Encuesta de Expectativas Económicas del Banco Central" if et == "EEE" else "Bloomberg"
    det = (f" La mediana de las proyecciones recogidas por {quien} ubica el {par} en {_nivel_fx(fin, par)} a {plazo}, "
           f"{nf(abs(var))}% {'por sobre el' if var > 0 else 'por debajo del'} nivel *spot* ({_nivel_fx(spot, par)})")
    if fwd and fwd["values"][k] is not None:
        det += f", mientras que los *forwards* lo sitúan en {_nivel_fx(fwd['values'][k], par)}"
    det += "."
    if bbg0 and bbg0["values"][k] is not None:
        a = bbg0["values"][k]
        if abs(a / fin - 1) >= 0.002:
            det += (f" Hace un mes, los analistas proyectaban {_nivel_fx(a, par)} para el mismo plazo, por lo que la proyección "
                    f"se corrigió {'al alza' if fin > a else 'a la baja'}.")
        else:
            det += " La proyección se mantiene respecto de hace un mes."
    resumen = f"**{lead.replace(' {ref}', '')}**"
    return _r(f"**{lead}**{det}", resumen)


def texto_tcr(spec):
    cats = spec["categories"]
    prom = next((s for s in spec["series"] if s["name"].startswith("Prom")), None)
    tcr = next((s for s in spec["series"] if s["name"].startswith("TCR")), None)
    if not prom or not tcr or "Chile" not in cats:
        return None
    anos = "".join(ch for ch in prom["name"] if ch.isdigit()) or "5"
    desv = {c: (tcr["values"][i] / prom["values"][i] - 1) * 100 for i, c in enumerate(cats)
            if tcr["values"][i] is not None and prom["values"][i]}
    v = desv["Chile"]
    if abs(v) < 1:
        lead = f"El tipo de cambio real de Chile se ubica en línea con su promedio de los últimos {anos} años {{ref}}."
    else:
        lead = (f"El tipo de cambio real de Chile se ubica {nf(abs(v))}% {'por sobre' if v > 0 else 'por debajo de'} su "
                f"promedio de los últimos {anos} años {{ref}}, lo que indica un peso real "
                f"{'más depreciado' if v > 0 else 'más apreciado'} que en el pasado reciente.")
    # en los índices directos (Europa, Reino Unido, EE.UU.) un aumento es apreciación
    directos = set(spec.get("directos") or ())
    dep = {c: (-x if c in directos else x) for c, x in desv.items()}
    orden = sorted(dep.items(), key=lambda t: t[1])
    hi, lo = orden[-1], orden[0]
    det = (f" Entre las economías seleccionadas, la mayor depreciación real respecto de su promedio se observa en "
           f"{hi[0]} ({nf(hi[1], 1, True)}%) y la mayor apreciación, en {lo[0]} ({nf(lo[1], 1, True)}%).")
    nombre = tcr["name"].replace("TCR estimado ", "")
    if "estimado" in tcr["name"]:
        base = ("la variación del tipo de cambio nominal efectivo diario del BIS" if spec.get("estimacion") == "neer"
                else "las paridades del mes")
        det += f" El TCR de {etiqueta_mes(nombre) and mes_ano(etiqueta_mes(nombre)) or nombre} es una estimación con {base}."
    resumen = f"**{lead.replace(' {ref}', '')}**"
    return _r(f"**{lead}**{det}", resumen)


# ------------------------------------------------------------------ energía
def texto_brent(spec):
    cats = [d(c) for c in spec["categories"]]
    crudo = spec.get("crudo", "Brent")
    brent = _serie(spec, crudo)
    curvas = [s for s in spec["series"] if s["name"] != crudo]
    if not brent or not curvas:
        return None
    i, v = _ultimo(brent["values"])
    m = cats[i]
    verbo = "cerró" if spec.get("historico") == "cierre" else "promedió"
    en_mes = f"en lo que va de {mes_txt(m)}" if spec.get("mes_parcial") == m.isoformat() else f"en {mes_txt(m)}"
    lead = f"El precio del {crudo} {verbo} {'en ' if verbo == 'cerró' else ''}USD {nf(v)} por barril {en_mes} {{ref}}"
    j = next((k for k, c in enumerate(cats) if c == m.replace(year=m.year - 1)), None)
    if j is not None and brent["values"][j] is not None:
        a = brent["values"][j]
        lead += f", {'por sobre' if v > a else 'por debajo de'} los USD {nf(a)} de igual mes de {m.year - 1}"
    lead += "."
    hoy = curvas[0]
    fut = [(cats[k], x) for k, x in enumerate(hoy["values"]) if x is not None and cats[k] > m]
    det = ""
    if fut:
        # diciembre del año siguiente al último dato (si no, el primero que haya)
        dics = [(c, x) for c, x in fut if c.month == 12]
        dics = [t for t in dics if t[0].year > m.year] or dics
        dic = dics[0][1] if dics else None
        fin_c, fin_v = fut[-1]
        det = f" La curva de futuros al {fecha_corta(hoy['name'])} anticipa "
        partes = []
        if dic is not None:
            dc = dics[0][0]
            partes.append(f"USD {nf(dic)} por barril a diciembre de {dc.year}")
        partes.append(f"USD {nf(fin_v)} hacia {mes_ano(fin_c)}")
        det += " y ".join(partes)
        det += "."
        if len(curvas) > 1:
            # se compara en un mismo mes: diciembre (si ambas curvas lo traen) o el último mes en común
            ant = curvas[1]
            comunes = [k for k, c in enumerate(cats) if c > m and hoy["values"][k] is not None and ant["values"][k] is not None]
            if comunes:
                k = next((x for x in comunes if cats[x].month == 12 and cats[x].year > m.year),
                         next((x for x in comunes if cats[x].month == 12), comunes[-1]))
                a, b = ant["values"][k], hoy["values"][k]
                if abs(b - a) < 0.05:
                    det += f" Para {mes_ano(cats[k])}, la curva no cambió respecto de la del {fecha_corta(ant['name'])} (USD {nf(a)})."
                else:
                    det += (f" Para {mes_ano(cats[k])}, la curva del {fecha_corta(ant['name'])} anticipaba USD {nf(a)}, "
                            f"{'por debajo del' if b > a else 'por sobre el'} nivel actual.")
    resumen = f"**El {crudo} {verbo} {'en ' if verbo == 'cerró' else ''}USD {nf(v)} por barril en {mes_txt(m)}.**"
    if fut:
        resumen += f" Los futuros anticipan USD {nf(fut[-1][1])} hacia {mes_ano(fut[-1][0])}."
    return _r(f"**{lead}**{det}", resumen)


def texto_ormuz(spec):
    cats = [d(c) for c in spec["categories"]]
    tot = _serie(spec, "Total")
    eo, oe = _serie(spec, "Este a Oeste"), _serie(spec, "Oeste a Este")
    if not tot:
        return None
    i, v = _ultimo(tot["values"])
    lead = (f"El tránsito por el Estrecho de Ormuz promedió {nf(v, 0)} buques comerciales diarios en los últimos 7 días, "
            f"al {fecha_larga(cats[i])} {{ref}}.")
    det = ""
    if eo and oe and eo["values"][i] is not None and oe["values"][i] is not None:
        det = f" De ellos, {nf(eo['values'][i], 0)} cruzaron de este a oeste y {nf(oe['values'][i], 0)} de oeste a este."
    vals = [x for x in tot["values"] if x is not None]
    if len(vals) > 10:
        prom = sum(vals) / len(vals)
        mx = max(vals)
        k = tot["values"].index(mx)
        det += (f" Esto se compara con un promedio de {nf(prom, 1)} buques diarios desde el {fecha_larga(cats[0])} "
                f"y un máximo de {nf(mx, 0)} el {fecha_larga(cats[k])}.")
    resumen = f"**{lead.replace(' {ref}', '')}**"
    return _r(f"**{lead}**{det}", resumen)


# ------------------------------------------------------------------ inversión (CBC)
def texto_cbc_revision(spec):
    grupos = spec["categories"]
    if not grupos or not isinstance(grupos[0], dict):
        return None
    pos, totales = 0, {}
    for g in grupos:
        n = len(g["items"])
        totales[g["group"]] = [(g["items"][k], sum((s["values"][pos + k] or 0) for s in spec["series"])) for k in range(n)]
        porsec = {s["name"]: s["values"][pos + n - 1] or 0 for s in spec["series"]}
        totales[g["group"] + "_sec"] = porsec
        pos += n
    ano = (spec.get("as_of") or "")[-2:]
    ano = f"20{ano}" if ano.isdigit() else grupos[1]["group"]
    if ano not in totales or len(totales[ano]) < 2:
        ano = next(g["group"] for g in grupos if len(g["items"]) >= 2)
    serie = totales[ano]
    (vint, v), (vint0, v0) = serie[-1], serie[-2]
    var = (v / v0 - 1) * 100 if v0 else 0
    mv, mv0 = etiqueta_mes(vint), etiqueta_mes(vint0)
    lead = (f"El catastro de la CBC de {mes_ano(mv) if mv else vint} estima una inversión de USD {nf(v, 0)} MM a "
            f"materializar en {ano} {{ref}}, {'un alza' if var > 0 else 'una baja'} de {nf(abs(var))}% respecto del "
            f"catastro anterior ({mes_ano(mv0) if mv0 else vint0}).")
    sec = totales[ano + "_sec"]
    top = max(sec.items(), key=lambda t: t[1])
    det = f" Minería concentra {nf(sec.get('Minería', 0) / v * 100, 0)}% del total" if "Minería" in sec and v else ""
    if not det:
        det = f" {top[0]} concentra {nf(top[1] / v * 100, 0)}% del total"
    sig = str(int(ano) + 1)
    if sig in totales and totales[sig]:
        det += f", mientras que para {sig} el catastro estima USD {nf(totales[sig][-1][1], 0)} MM"
    det += "."
    resumen = f"**{lead.replace(' {ref}', '')}**"
    return _r(f"**{lead}**{det}", resumen)


def texto_cbc_top(spec):
    filas = spec.get("rows") or []
    if not filas:
        return None
    cols = spec.get("columns", [])
    k = next((i for i, c in enumerate(cols) if c.startswith("20") and "USD" in c), 3)
    montos = [_num(f[k]) or 0 for f in filas]
    total = sum(montos)
    periodo = cols[k].split(" ")[0] if k < len(cols) else ""
    sectores = {}
    for f in filas:
        sectores[f[1]] = sectores.get(f[1], 0) + 1
    sec, n = max(sectores.items(), key=lambda t: t[1])
    nombre = filas[0][0].title().replace(", ", ", ")
    lead = (f"Los {len(filas)} principales proyectos del catastro suman USD {nf(total, 0)} MM a materializar en "
            f"{periodo} {{ref}}, liderados por {nombre} (USD {nf(montos[0], 0)} MM).")
    det = f" {_cap(NUMEROS[n]) if n <= 10 else n} de ellos corresponden a {sec}"
    est = sum(1 for f in filas if len(f) > 5 and str(f[5]).lower().startswith("estatal"))
    if est:
        det += f" y {NUMEROS[est] if est <= 10 else est} {'es' if est == 1 else 'son'} de origen estatal"
    det += "."
    resumen = f"**{lead.replace(' {ref}', '')}**"
    return _r(f"**{lead}**{det}", resumen)


def texto_cbc_total(spec):
    cats = spec["categories"]
    s = spec["series"][0]
    i, v = _ultimo(s["values"])
    if i is None or i < 1:
        return None
    a = s["values"][i - 1]
    var = (v / a - 1) * 100 if a else 0
    trimestre = (spec.get("as_of") or "3T").split("-")[0]
    lead = (f"La inversión estimada para el quinquenio en el catastro del {trimestre} de {cats[i]} alcanza "
            f"USD {nf(v, 0)} MM {{ref}}, {nf(abs(var))}% {'más' if var > 0 else 'menos'} que en igual catastro de {cats[i - 1]}.")
    vals = [x for x in s["values"] if x is not None]
    det = ""
    if v >= max(vals):
        det = f" Se trata del mayor nivel desde {cats[0]}, inicio de la serie."
    else:
        k = max(range(len(s["values"])), key=lambda j: s["values"][j] or 0)
        det = f" El máximo de la serie se registró en {cats[k]} (USD {nf(s['values'][k], 0)} MM)."
    resumen = f"**{lead.replace(' {ref}', '')}**"
    return _r(f"**{lead}**{det}", resumen)


def texto_cbc_pie(spec):
    cats = spec["categories"]
    s = spec["series"][0]
    pares = sorted([(c, v) for c, v in zip(cats, s["values"]) if v is not None], key=lambda t: t[1], reverse=True)
    if len(pares) < 3:
        return None
    corte = (spec.get("subtitle") or "").split("al ")[-1].rstrip(")")
    lead = (f"{pares[0][0]} concentra {nf(pares[0][1], 0)}% de la inversión total estimada en el catastro"
            f"{' del ' + corte if corte else ''} {{ref}}, seguida por {pares[1][0]} ({nf(pares[1][1])}%) y "
            f"{pares[2][0]} ({nf(pares[2][1])}%).")
    det = f" En conjunto, estos tres sectores explican {nf(sum(v for _, v in pares[:3]), 0)}% del total."
    resumen = f"**{lead.replace(' {ref}', '')}**"
    return _r(f"**{lead}**{det}", resumen)


# ------------------------------------------------------------------ genérico
def _decimales(spec):
    fmt = str(spec.get("number_format") or "0.0")
    return len(fmt.split(".")[1].rstrip("%")) if "." in fmt else 0


def texto_generico(spec):
    """Para gráficos sin redacción propia: el último dato de cada serie y su
    cambio respecto del período anterior (series en el tiempo), o el mayor y
    el menor valor (categorías)."""
    titulo = spec.get("titulo_informe") or " ".join(x for x in [spec.get("title", ""), spec.get("subtitle", "")] if x)
    if spec.get("kind") != "chart" or not spec.get("series"):
        return _r(f"**{titulo} {{ref}}.**", f"**{titulo}.**")
    cats = spec.get("categories") or []
    dec = _decimales(spec)
    if spec.get("cat_type") == "date":
        partes = []
        for s in spec["series"][:3]:
            i, v = _ultimo(s["values"])
            if i is None:
                continue
            frase = f"{s['name']} se ubicó en {nf(v, dec)} en {mes_ano(cats[i])}"
            if i and s["values"][i - 1] is not None:
                frase += f" ({nf(s['values'][i - 1], dec)} en el período anterior)"
            partes.append(frase)
        if not partes:
            return _r(f"**{titulo} {{ref}}.**", f"**{titulo}.**")
        lead = f"{partes[0]} {{ref}}."
        det = (" Por su parte, " + "; ".join(p[0].lower() + p[1:] if not p[:2].isupper() else p for p in partes[1:]) + ".") if partes[1:] else ""
        return _r(f"**{lead}**{det}", f"**{partes[0]}.**")
    hojas = [it for g in cats for it in g["items"]] if cats and isinstance(cats[0], dict) else cats
    s = spec["series"][0]
    pares = [(hojas[i], v) for i, v in enumerate(s["values"]) if v is not None and i < len(hojas)]
    if len(pares) < 2:
        return _r(f"**{titulo} {{ref}}.**", f"**{titulo}.**")
    hi, lo = max(pares, key=lambda x: x[1]), min(pares, key=lambda x: x[1])
    lead = f"{titulo}: el mayor valor corresponde a {hi[0]} ({nf(hi[1], dec)}) y el menor a {lo[0]} ({nf(lo[1], dec)}) {{ref}}."
    return _r(f"**{lead}**", f"**{lead.replace(' {ref}', '')}**")


TEXTOS = {
    "pib_proyecciones": texto_pib, "empleo": texto_empleo,
    "fiscal_balance_acumulado": texto_balance_acumulado, "fiscal_gasto": texto_gasto,
    "fiscal_ingresos_gastos": texto_ingresos_gastos, "fiscal_balance_12m": texto_balance_12m,
    "paridades": texto_paridades, "tabla_tipos_cambio": texto_tabla_tc, "fx_proyeccion": texto_fx_proyeccion,
    "tcr": texto_tcr, "brent_futuros": texto_brent, "wti_futuros": texto_brent, "ormuz": texto_ormuz,
    "cbc_revision_sectores": texto_cbc_revision, "cbc_top10": texto_cbc_top, "cbc_total_3t": texto_cbc_total,
    "cbc_sectores_pie": texto_cbc_pie,
}
