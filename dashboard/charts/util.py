"""Utilidades comunes de los builders: fechas, rótulos en español, formatos."""
import datetime

MESES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]


def d(iso):
    return iso if isinstance(iso, datetime.date) else datetime.date.fromisoformat(str(iso)[:10])


def add_months(day, n):
    m = day.month - 1 + n
    return datetime.date(day.year + m // 12, m % 12 + 1, 1)


def mes_label(day, cap=False):
    """2026-02-01 -> 'feb-26' (o 'Feb-26')."""
    day = d(day)
    s = f"{MESES[day.month - 1]}-{day.year % 100:02d}"
    return s.capitalize() if cap else s


def fecha_txt(day):
    day = d(day)
    return f"{day.day} de {['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'][day.month - 1]} de {day.year}"


def dia_mes(day):
    """2026-11-13 -> '13-nov'."""
    day = d(day)
    return f"{day.day}-{MESES[day.month - 1]}"


def r(x, n=4):
    return None if x is None else round(float(x), n)


def monthly(obs):
    """{iso: v} -> {date(primer día del mes): v} (para series mensuales)."""
    return {d(k).replace(day=1): v for k, v in obs.items()}


def last_on_or_before(obs_sorted, day):
    """obs_sorted: lista [(date, v)] ordenada; último valor <= day."""
    out = None
    for k, v in obs_sorted:
        if k > day:
            break
        out = (k, v)
    return out


def axis_bounds(*series_values, steps=(0.01, 0.02, 0.05, 0.1, 0.2, 0.25, 0.5, 1, 2, 2.5, 5, 10, 20, 25, 50, 100, 200, 250, 500, 1000), ticks=6):
    """Límites "redondos" del eje de valores para gráficos de líneas (que con
    escala automática a veces parten de 0 y aplanan la curva)."""
    import math
    vals = [v for s in series_values for v in s if v is not None]
    if not vals:
        return None
    lo, hi = min(vals), max(vals)
    span = (hi - lo) or abs(hi) or 1
    step = next((s for s in steps if span / s <= ticks), steps[-1])
    mn, mx = math.floor(lo / step) * step, math.ceil(hi / step) * step
    if mn == lo:
        mn -= step
    if mx == hi:
        mx += step
    dec = len(f"{step:g}".split(".")[1]) if "." in f"{step:g}" else 0
    return {"min": round(mn, 6), "max": round(mx, 6), "major": step, "decimals": dec,
            "format": "#,##0" if dec == 0 else "#,##0." + "0" * dec}
