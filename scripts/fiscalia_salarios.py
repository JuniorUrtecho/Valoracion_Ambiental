#!/usr/bin/env python3
"""
Scraper del Portal de Transparencia Estándar (PTE) del Perú para extraer la
planilla de "Personal" del Ministerio Público (Fiscalía de la Nación) y calcular
el salario de los Fiscales Adjuntos.

Página objetivo (formulario ASP.NET WebForms):
  https://www.transparencia.gob.pe/personal/pte_transparencia_personal.aspx
      ?id_entidad=10044&id_tema=32&ver=

Flujo:
  1. GET de la página -> se leen los campos ocultos del ViewState.
  2. Se selecciona el AÑO (postback de ASP.NET que repuebla los meses).
  3. Se selecciona el MES y se dispara la descarga del Excel.
  4. Se parsea el Excel (el PTE suele entregar un .xls que en realidad es una
     tabla HTML) y se filtran las filas de "FISCAL ADJUNTO".

IMPORTANTE: este script debe correrse desde una red con salida a *.gob.pe
(p.ej. tu máquina o Google Colab). En el entorno de Claude Code on the web la
política de egreso bloquea gob.pe y la descarga fallará con un 403 del proxy.

Uso:
  python fiscalia_salarios.py --inspect                 # ver años/meses/botones
  python fiscalia_salarios.py --year 2026 --month 5     # descargar y analizar
  python fiscalia_salarios.py --year 2026 --month 5 --save planilla.xls

Dependencias:
  pip install requests beautifulsoup4 lxml pandas
"""
from __future__ import annotations

import argparse
import io
import re
import sys
from typing import Optional

import requests
from bs4 import BeautifulSoup

BASE = "https://www.transparencia.gob.pe/personal/pte_transparencia_personal.aspx"
DEFAULT_PARAMS = {"id_entidad": "10044", "id_tema": "32", "ver": ""}

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/120.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "es-PE,es;q=0.9",
}

MONTHS = {
    1: "enero", 2: "febrero", 3: "marzo", 4: "abril", 5: "mayo", 6: "junio",
    7: "julio", 8: "agosto", 9: "septiembre", 10: "octubre", 11: "noviembre",
    12: "diciembre",
}


# --------------------------------------------------------------------------- #
# Helpers ASP.NET WebForms
# --------------------------------------------------------------------------- #
def form_state(soup: BeautifulSoup) -> dict:
    """Devuelve el diccionario de campos del <form> (hidden, text y selects)."""
    state: dict = {}
    for inp in soup.select("input"):
        name = inp.get("name")
        if not name:
            continue
        itype = (inp.get("type") or "text").lower()
        if itype in ("submit", "button", "image", "reset"):
            continue
        if itype in ("checkbox", "radio") and not inp.has_attr("checked"):
            continue
        state[name] = inp.get("value", "")
    for sel in soup.select("select"):
        name = sel.get("name")
        if not name:
            continue
        opt = sel.find("option", selected=True) or sel.find("option")
        state[name] = opt.get("value", "") if opt else ""
    return state


def select_options(soup: BeautifulSoup, name: str) -> list[tuple[str, str]]:
    sel = soup.find("select", attrs={"name": name})
    if not sel:
        return []
    return [(o.get("value", ""), o.get_text(strip=True)) for o in sel.find_all("option")]


def find_select(soup: BeautifulSoup, kind: str) -> Optional[str]:
    """Localiza el <select> de 'year' o 'month' por su contenido de opciones."""
    best = None
    for sel in soup.find_all("select"):
        name = sel.get("name")
        if not name:
            continue
        vals = [o.get_text(strip=True) for o in sel.find_all("option")]
        joined = " ".join(vals).lower()
        if kind == "year":
            years = [v for v in vals if re.fullmatch(r"(19|20)\d{2}", v)]
            if len(years) >= 2:
                return name
        elif kind == "month":
            if any(m in joined for m in MONTHS.values()):
                return name
            nums = [v for v in vals if re.fullmatch(r"0?[1-9]|1[0-2]", v)]
            if len(nums) >= 6:
                best = best or name
    return best


def find_download_target(soup: BeautifulSoup) -> Optional[str]:
    """Busca el control que dispara la descarga (Excel/Descargar/Exportar)."""
    patt = re.compile(r"excel|descarg|exportar|xls", re.I)
    # 1) inputs submit/button
    for inp in soup.find_all("input"):
        text = " ".join(filter(None, [inp.get("value", ""), inp.get("id", ""), inp.get("name", "")]))
        if patt.search(text) and (inp.get("type", "").lower() in ("submit", "button", "image", "")):
            return inp.get("name")
    # 2) <a> con __doPostBack
    for a in soup.find_all("a"):
        if patt.search(a.get_text() or "") or patt.search(a.get("id", "")):
            m = re.search(r"__doPostBack\('([^']+)'", a.get("href", "") or "")
            if m:
                return m.group(1)
    # 3) cualquier elemento cuyo id sugiera excel
    el = soup.find(id=patt)
    if el is not None:
        return el.get("name") or el.get("id")
    return None


def value_for(options: list[tuple[str, str]], wanted: str) -> Optional[str]:
    """Encuentra el 'value' de la opción cuyo texto/valor coincide con 'wanted'."""
    wl = wanted.strip().lower()
    for val, txt in options:
        if val.strip().lower() == wl or txt.strip().lower() == wl:
            return val
    # mes por nombre
    for val, txt in options:
        if wl in txt.strip().lower():
            return val
    return None


# --------------------------------------------------------------------------- #
# Scraper
# --------------------------------------------------------------------------- #
def open_page(session: requests.Session) -> BeautifulSoup:
    r = session.get(BASE, params=DEFAULT_PARAMS, headers=HEADERS, timeout=60)
    r.raise_for_status()
    return BeautifulSoup(r.text, "lxml")


def postback(session: requests.Session, soup: BeautifulSoup, target: str,
             overrides: dict) -> requests.Response:
    state = form_state(soup)
    state["__EVENTTARGET"] = target
    state["__EVENTARGUMENT"] = ""
    state.update(overrides)
    return session.post(BASE, params=DEFAULT_PARAMS, data=state,
                        headers=HEADERS, timeout=120)


def inspect() -> None:
    s = requests.Session()
    soup = open_page(s)
    y = find_select(soup, "year")
    m = find_select(soup, "month")
    dl = find_download_target(soup)
    print(f"select AÑO  -> {y}")
    if y:
        print("   opciones:", [t for _, t in select_options(soup, y)][:20])
    print(f"select MES  -> {m}")
    if m:
        print("   opciones:", [t for _, t in select_options(soup, m)][:20])
    print(f"control DESCARGA -> {dl}")
    print("\nSelects detectados en la página:")
    for sel in soup.find_all("select"):
        print(f"  - {sel.get('name')}")


def fetch_excel(year: int, month: int) -> tuple[bytes, str]:
    s = requests.Session()
    soup = open_page(s)

    year_sel = find_select(soup, "year")
    if not year_sel:
        raise RuntimeError("No se encontró el <select> de Año. Usa --inspect.")

    year_val = value_for(select_options(soup, year_sel), str(year))
    if not year_val:
        raise RuntimeError(f"El año {year} no está disponible en la lista.")

    # 1) postback de año -> repuebla meses
    r = postback(s, soup, year_sel, {year_sel: year_val})
    r.raise_for_status()
    soup = BeautifulSoup(r.text, "lxml")

    month_sel = find_select(soup, "month")
    if not month_sel:
        raise RuntimeError("No se encontró el <select> de Mes tras elegir el año.")
    month_val = (value_for(select_options(soup, month_sel), str(month))
                 or value_for(select_options(soup, month_sel), MONTHS[month]))
    if not month_val:
        raise RuntimeError(f"El mes {month} no está disponible para {year}.")

    # 2) (opcional) postback de mes por si también es AutoPostBack
    r = postback(s, soup, month_sel, {year_sel: year_val, month_sel: month_val})
    r.raise_for_status()
    soup = BeautifulSoup(r.text, "lxml")

    # 3) disparar descarga
    dl = find_download_target(soup)
    if not dl:
        raise RuntimeError("No se encontró el botón de descarga. Usa --inspect.")
    r = postback(s, soup, dl, {year_sel: year_val, month_sel: month_val})
    r.raise_for_status()

    ctype = r.headers.get("Content-Type", "")
    disp = r.headers.get("Content-Disposition", "")
    if "text/html" in ctype and "attachment" not in disp and b"<table" not in r.content[:5000].lower():
        raise RuntimeError(
            "La respuesta no parece un Excel; revisa los nombres de control con --inspect."
        )
    return r.content, disp


# --------------------------------------------------------------------------- #
# Parseo y análisis
# --------------------------------------------------------------------------- #
def parse_planilla(content: bytes):
    import pandas as pd
    head = content[:8]
    # xls/xlsx binario real
    if head[:2] == b"PK" or head[:4] == b"\xd0\xcf\x11\xe0":
        return pd.read_excel(io.BytesIO(content), header=None)
    # el PTE suele entregar una tabla HTML con extensión .xls
    try:
        tables = pd.read_html(io.BytesIO(content))
        return max(tables, key=len)
    except ValueError:
        return pd.read_excel(io.BytesIO(content), header=None)


def analizar_fiscal_adjunto(df) -> None:
    import pandas as pd
    txt = df.astype(str).apply(lambda r: " ".join(r.values).upper(), axis=1)
    adj = df[txt.str.contains("FISCAL ADJUNTO")]
    if adj.empty:
        print("No se hallaron filas con 'FISCAL ADJUNTO'. Revisa el archivo crudo.")
        print("Primeras filas:\n", df.head(15).to_string())
        return

    # columna numérica con más valores tipo remuneración
    def to_num(series):
        return pd.to_numeric(
            series.astype(str).str.replace(r"[^\d,.\-]", "", regex=True)
            .str.replace(".", "", regex=False).str.replace(",", ".", regex=False),
            errors="coerce",
        )

    numeric = {c: to_num(adj[c]) for c in adj.columns}
    best_col = max(numeric, key=lambda c: numeric[c].between(1000, 100000).sum())
    adj = adj.assign(_remun=numeric[best_col])

    print(f"Filas 'FISCAL ADJUNTO' encontradas: {len(adj)}")
    print(f"Columna de remuneración usada: {best_col}\n")
    for sub in ("PROVINCIAL", "SUPERIOR", "SUPREMO"):
        mask = txt.loc[adj.index].str.contains(sub)
        grp = adj[mask]
        if not grp.empty:
            print(f"  Fiscal Adjunto {sub.title():9s}: "
                  f"n={len(grp):4d}  promedio=S/ {grp['_remun'].mean():,.2f}  "
                  f"min=S/ {grp['_remun'].min():,.2f}  max=S/ {grp['_remun'].max():,.2f}")
    print(f"\n  TOTAL Fiscales Adjuntos: n={len(adj)}  "
          f"promedio general=S/ {adj['_remun'].mean():,.2f}")


# --------------------------------------------------------------------------- #
def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--inspect", action="store_true",
                    help="muestra años/meses/botones detectados y termina")
    ap.add_argument("--year", type=int, help="año, p.ej. 2026")
    ap.add_argument("--month", type=int, help="mes 1-12")
    ap.add_argument("--save", metavar="ARCHIVO", help="guarda el Excel descargado")
    args = ap.parse_args()

    if args.inspect:
        inspect()
        return 0
    if not (args.year and args.month):
        ap.error("indica --year y --month (o usa --inspect)")

    content, disp = fetch_excel(args.year, args.month)
    print(f"Descargado: {len(content):,} bytes  ({disp or 'sin Content-Disposition'})")
    if args.save:
        with open(args.save, "wb") as fh:
            fh.write(content)
        print(f"Guardado en {args.save}")

    df = parse_planilla(content)
    analizar_fiscal_adjunto(df)
    return 0


if __name__ == "__main__":
    sys.exit(main())
