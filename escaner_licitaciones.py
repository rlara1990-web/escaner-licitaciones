#!/usr/bin/env python3
"""
Escaner diario de licitaciones de Mercado Publico (ChileCompra).

Trae las licitaciones activas, baja el detalle solo de las nuevas (con cache
en disco para cuidar el limite de 10.000 consultas diarias del ticket), las
filtra por rubros subcontratables y genera un Excel ordenado por puntaje.

Uso:
    python escaner_licitaciones.py               # escaneo normal
    python escaner_licitaciones.py --max-detalle 300   # limita consultas de detalle
    python escaner_licitaciones.py --sin-cache   # vuelve a bajar todo

El ticket se lee de la variable de entorno MP_TICKET o del archivo ticket.txt
ubicado junto a este script. No lo compartas ni lo subas a ningun lado.
"""

import argparse
import csv
import json
import os
import re
import sys
import time
import unicodedata
from datetime import datetime, date
from pathlib import Path

try:
    import requests
except ImportError:
    sys.exit("Falta la libreria requests. Instala con:  pip install requests openpyxl")

BASE = "https://api.mercadopublico.cl/servicios/v1/publico/licitaciones.json"
URL_FICHA = "https://www.mercadopublico.cl/Procurement/Modules/RFB/DetailsAcquisition.aspx?idlicitacion={}"
DIR = Path(__file__).resolve().parent
CACHE_DIR = DIR / "cache_detalle"
SALIDA_DIR = DIR / "resultados"

# Tramos de monto por tipo de licitacion (en UTM), segun codigos de Mercado Publico
TRAMOS_UTM = {
    "L1": "< 100 UTM", "LE": "100-1.000 UTM", "LP": "1.000-2.000 UTM",
    "LQ": "2.000-5.000 UTM", "LR": "> 5.000 UTM", "E2": "< 100 UTM (privada)",
    "CO": "100-1.000 UTM (privada)", "B2": "1.000-2.000 UTM (privada)",
}


# ---------------------------------------------------------------- utilidades

def normalizar(texto):
    """Minusculas y sin tildes, para comparar palabras clave."""
    if not texto:
        return ""
    t = unicodedata.normalize("NFKD", str(texto))
    t = "".join(c for c in t if not unicodedata.combining(c))
    return t.lower()


def contiene(texto_norm, palabra):
    """True si la palabra (o frase) aparece al inicio de una palabra del texto."""
    return re.search(r"\b" + re.escape(normalizar(palabra)), texto_norm) is not None


def leer_ticket():
    t = os.environ.get("MP_TICKET", "").strip()
    if not t and (DIR / "ticket.txt").exists():
        t = (DIR / "ticket.txt").read_text(encoding="utf-8").strip()
    if not t:
        sys.exit("No encontre el ticket. Crea el archivo ticket.txt junto al script "
                 "con tu ticket adentro, o define la variable de entorno MP_TICKET.")
    return t


def cargar_config():
    ruta = DIR / "config.json"
    if not ruta.exists():
        sys.exit("No encontre config.json junto al script.")
    with open(ruta, encoding="utf-8") as f:
        return json.load(f)


def parse_fecha(valor):
    if not valor:
        return None
    for fmt in ("%Y-%m-%dT%H:%M:%S", "%Y-%m-%dT%H:%M:%S.%f", "%Y-%m-%dT%H:%M"):
        try:
            return datetime.strptime(str(valor)[:26], fmt)
        except ValueError:
            continue
    return None


# ---------------------------------------------------------------- API

class ClienteAPI:
    def __init__(self, ticket, pausa=1.2, reintentos=5):
        self.ticket = ticket
        self.pausa = pausa
        self.reintentos = reintentos
        self.consultas = 0
        self.s = requests.Session()

    def get(self, **params):
        params["ticket"] = self.ticket
        espera = 3
        for intento in range(self.reintentos):
            time.sleep(self.pausa)
            try:
                r = self.s.get(BASE, params=params, timeout=60)
                self.consultas += 1
                datos = r.json()
            except (requests.RequestException, ValueError) as e:
                print(f"  aviso: error de red ({e}); reintento en {espera}s")
                time.sleep(espera)
                espera *= 2
                continue
            # La API devuelve {"Codigo": ..., "Mensaje": ...} cuando hay error
            if isinstance(datos, dict) and "Codigo" in datos and "Listado" not in datos:
                msg = datos.get("Mensaje", "")
                if "simult" in normalizar(msg) or r.status_code >= 500:
                    print(f"  aviso: la API pide bajar el ritmo; espero {espera}s")
                    time.sleep(espera)
                    espera *= 2
                    continue
                if "ticket" in normalizar(msg):
                    sys.exit(f"Problema con el ticket: {msg}")
                raise RuntimeError(f"Error de la API: {msg}")
            return datos
        raise RuntimeError("La API no respondio despues de varios intentos.")

    def activas(self):
        return self.get(estado="activas").get("Listado", [])

    def detalle(self, codigo):
        lst = self.get(codigo=codigo).get("Listado", [])
        return lst[0] if lst else None


def detalle_con_cache(cliente, codigo, usar_cache=True):
    CACHE_DIR.mkdir(exist_ok=True)
    archivo = CACHE_DIR / (re.sub(r"[^\w\-]", "_", codigo) + ".json")
    if usar_cache and archivo.exists():
        with open(archivo, encoding="utf-8") as f:
            return json.load(f), False
    det = cliente.detalle(codigo)
    if det is not None:
        with open(archivo, "w", encoding="utf-8") as f:
            json.dump(det, f, ensure_ascii=False)
    return det, True


# ---------------------------------------------------------------- evaluacion

def evaluar(lic, cfg, hoy):
    """Devuelve (fila, motivo_descarte). Si motivo_descarte no es None, se descarta."""
    comprador = lic.get("Comprador") or {}
    items = ((lic.get("Items") or {}).get("Listado")) or []

    nombre = lic.get("Nombre", "")
    texto_items = " ".join(
        f"{i.get('NombreProducto','')} {i.get('Descripcion','')}" for i in items
    )
    categorias = normalizar(" ".join(str(i.get("Categoria", "")) for i in items))
    # Los rubros se buscan solo en el nombre y la descripcion de la licitacion: las
    # categorias de los items generan falsos positivos (ej. "fuente de alimentacion").
    texto = normalizar(f"{nombre} {lic.get('Descripcion','')}")
    texto_todo = f"{texto} {normalizar(texto_items)}"

    # Exclusiones duras
    for palabra in cfg["palabras_excluir"]:
        if contiene(texto_todo, palabra):
            return None, f"excluida por '{palabra}'"
    for palabra in cfg.get("categorias_excluir", []):
        if contiene(categorias, palabra):
            return None, "categoria de items excluida (medica/clinica)"

    # Rubros: cuenta coincidencias por grupo
    rubros = []
    pts_rubro = 0
    for grupo, palabras in cfg["rubros"].items():
        hits = [p for p in palabras if contiene(texto, p)]
        if hits:
            rubros.append(grupo)
            pts_rubro += 10 + 2 * (len(hits) - 1)
    if not rubros:
        return None, "sin rubro de interes"

    region = comprador.get("RegionUnidad") or ""
    if cfg["regiones"] and not any(normalizar(r) in normalizar(region) for r in cfg["regiones"]):
        return None, "fuera de las regiones elegidas"

    tipo = (lic.get("Tipo") or lic.get("CodigoTipo") or "").strip()
    if cfg["tipos_permitidos"] and tipo not in cfg["tipos_permitidos"]:
        return None, f"tipo {tipo} no permitido"

    fechas = lic.get("Fechas") or {}
    cierre = parse_fecha(fechas.get("FechaCierre") or lic.get("FechaCierre"))
    dias = (cierre.date() - hoy).days if cierre else None
    if dias is not None and dias < cfg["dias_minimos_para_cierre"]:
        return None, "cierra demasiado pronto"

    monto = lic.get("MontoEstimado")
    try:
        monto = float(monto) if monto not in (None, "") else None
    except (TypeError, ValueError):
        monto = None
    moneda = lic.get("Moneda") or ""
    monto_clp = None
    if monto:
        if moneda == "CLP":
            monto_clp = monto
        elif moneda == "UTM":
            monto_clp = monto * cfg["valor_utm_clp"]
        elif moneda == "CLF":
            monto_clp = monto * cfg["valor_uf_clp"]
        elif moneda == "USD":
            monto_clp = monto * cfg["valor_usd_clp"]
    if monto_clp is not None:
        if monto_clp < cfg["monto_min_clp"] or monto_clp > cfg["monto_max_clp"]:
            return None, "monto fuera de rango"

    # Puntaje
    pts = pts_rubro
    senales = []
    if re.search(cfg["regex_relicitacion"], normalizar(nombre)):
        pts += 25
        senales.append("re-licitacion (posible llamado anterior desierto)")
    if monto_clp is not None:
        pts += 5
    else:
        senales.append("sin monto publicado")
    if dias is not None:
        if 5 <= dias <= 20:
            pts += 5
        elif dias > 20:
            pts += 2
    if str(lic.get("SubContratacion", "")).strip() in ("1", "true", "True", "Si", "SI"):
        pts += 5
        senales.append("bases mencionan subcontratacion")
    if str(lic.get("Obras", "")).strip() in ("1", "2"):
        senales.append("es obra: revisar registro de contratistas, garantias y visita a terreno")
    reclamos = lic.get("CantidadReclamos")
    try:
        if reclamos is not None and int(reclamos) >= cfg["reclamos_alerta"]:
            pts -= 5
            senales.append("organismo con muchos reclamos")
    except (TypeError, ValueError):
        pass

    codigo = lic.get("CodigoExterno", "")
    fila = {
        "Puntaje": pts,
        "Codigo": codigo,
        "Nombre": nombre,
        "Rubros": ", ".join(rubros),
        "Tipo": f"{tipo} ({TRAMOS_UTM.get(tipo, '?')})",
        "Monto estimado CLP": round(monto_clp) if monto_clp else None,
        "Moneda original": moneda,
        "Organismo": comprador.get("NombreOrganismo", ""),
        "Unidad": comprador.get("NombreUnidad", ""),
        "Region": region,
        "Comuna": comprador.get("ComunaUnidad", ""),
        "Cierre": cierre.strftime("%Y-%m-%d %H:%M") if cierre else "",
        "Dias para cierre": dias,
        "Senales": "; ".join(senales),
        "Reclamos organismo": reclamos,
        "Items": len(items),
        "Link": URL_FICHA.format(codigo),
    }
    return fila, None


# ---------------------------------------------------------------- salida

def guardar(filas, ruta_base):
    SALIDA_DIR.mkdir(exist_ok=True)
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font
        from openpyxl.utils import get_column_letter
    except ImportError:
        ruta = ruta_base.with_suffix(".csv")
        with open(ruta, "w", newline="", encoding="utf-8-sig") as f:
            if filas:
                w = csv.DictWriter(f, fieldnames=list(filas[0].keys()), delimiter=";")
                w.writeheader()
                w.writerows(filas)
        return ruta

    wb = Workbook()
    ws = wb.active
    ws.title = "Oportunidades"
    cols = list(filas[0].keys()) if filas else ["Sin resultados"]
    ws.append(cols)
    for c in ws[1]:
        c.font = Font(bold=True)
    for f in filas:
        ws.append([f[k] for k in cols])
    if filas:
        col_link = cols.index("Link") + 1
        for r in range(2, ws.max_row + 1):
            celda = ws.cell(row=r, column=col_link)
            celda.hyperlink = celda.value
            celda.font = Font(color="0563C1", underline="single")
        col_monto = cols.index("Monto estimado CLP") + 1
        for r in range(2, ws.max_row + 1):
            ws.cell(row=r, column=col_monto).number_format = "#,##0"
    anchos = {"Nombre": 60, "Organismo": 35, "Senales": 45, "Link": 30, "Unidad": 30}
    for i, k in enumerate(cols, 1):
        ws.column_dimensions[get_column_letter(i)].width = anchos.get(k, 16)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    ruta = ruta_base.with_suffix(".xlsx")
    wb.save(ruta)
    return ruta


# ---------------------------------------------------------------- principal

def main():
    ap = argparse.ArgumentParser(description="Escaner de licitaciones Mercado Publico")
    ap.add_argument("--max-detalle", type=int, default=None,
                    help="Maximo de consultas de detalle nuevas en esta corrida")
    ap.add_argument("--sin-cache", action="store_true", help="Ignora la cache de detalles")
    args = ap.parse_args()

    cfg = cargar_config()
    cliente = ClienteAPI(leer_ticket(), pausa=cfg.get("pausa_segundos", 1.2))
    hoy = date.today()
    max_det = args.max_detalle or cfg.get("max_detalles_por_corrida", 3000)

    print("Bajando lista de licitaciones activas...")
    activas = cliente.activas()
    print(f"  {len(activas)} licitaciones activas")

    # Prefiltro barato por nombre para no gastar consultas en lo que claramente no sirve
    candidatas = [l for l in activas
                  if not any(contiene(normalizar(l.get("Nombre", "")), p)
                             for p in cfg["palabras_excluir"])]
    if cfg.get("prefiltro_por_nombre", True):
        claves = [p for ps in cfg["rubros"].values() for p in ps]
        regex_re = re.compile(cfg["regex_relicitacion"])
        def interesa(l):
            n = normalizar(l.get("Nombre", ""))
            return any(contiene(n, p) for p in claves) or regex_re.search(n)
        candidatas = [l for l in candidatas if interesa(l)]
    print(f"  {len(candidatas)} pasan el prefiltro por nombre (son las que se consultan en detalle)")

    # Mapa unidad de compra -> region, aprendido de los detalles ya guardados.
    # El prefijo del codigo (ej. "2341" en "2341-15-LE26") identifica la unidad
    # compradora; si ya sabemos que esta fuera de las regiones elegidas, no
    # gastamos una consulta en ella.
    region_unidad = {}
    if cfg["regiones"] and CACHE_DIR.exists():
        for f in CACHE_DIR.glob("*.json"):
            try:
                d = json.loads(f.read_text(encoding="utf-8"))
                reg = (d.get("Comprador") or {}).get("RegionUnidad")
                if reg:
                    region_unidad[str(d.get("CodigoExterno", "")).split("-")[0]] = reg
            except (ValueError, OSError):
                pass
        regiones_norm = [normalizar(r) for r in cfg["regiones"]]
        antes = len(candidatas)
        candidatas = [l for l in candidatas
                      if (u := str(l.get("CodigoExterno", "")).split("-")[0]) not in region_unidad
                      or any(r in normalizar(region_unidad[u]) for r in regiones_norm)]
        print(f"  {antes - len(candidatas)} saltadas por ser de unidades conocidas fuera de la region")

    filas, nuevas, descartes = [], 0, {}
    for n, l in enumerate(candidatas, 1):
        codigo = l.get("CodigoExterno")
        if not codigo:
            continue
        en_cache = (CACHE_DIR / (re.sub(r"[^\w\-]", "_", codigo) + ".json")).exists()
        if not en_cache or args.sin_cache:
            if nuevas >= max_det:
                continue
        try:
            det, fue_nueva = detalle_con_cache(cliente, codigo, not args.sin_cache)
        except RuntimeError as e:
            print(f"  {codigo}: {e}")
            continue
        nuevas += int(fue_nueva)
        if n % 100 == 0:
            print(f"  revisadas {n}/{len(candidatas)} (consultas nuevas: {nuevas})")
        if not det:
            continue
        fila, motivo = evaluar(det, cfg, hoy)
        if fila:
            filas.append(fila)
        else:
            descartes[motivo] = descartes.get(motivo, 0) + 1

    filas.sort(key=lambda f: (-f["Puntaje"], f["Dias para cierre"] if f["Dias para cierre"] is not None else 999))
    ruta = guardar(filas, SALIDA_DIR / f"oportunidades_{hoy.isoformat()}")

    print("\nResumen")
    print(f"  Consultas a la API en esta corrida: {cliente.consultas} (limite diario 10.000)")
    print(f"  Oportunidades encontradas: {len(filas)}")
    for motivo, c in sorted(descartes.items(), key=lambda x: -x[1])[:6]:
        print(f"  descartadas - {motivo}: {c}")
    if nuevas >= max_det:
        print(f"  Ojo: se alcanzo el tope de {max_det} detalles nuevos; corre de nuevo manana "
              "o sube max_detalles_por_corrida.")
    print(f"\nArchivo: {ruta}")


if __name__ == "__main__":
    main()
