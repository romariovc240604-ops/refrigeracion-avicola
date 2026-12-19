from datetime import datetime, timezone
import json
import re
import pandas as pd
import requests
import streamlit as st


def _cfg():
    sec = st.secrets.get("supabase", {})
    url = str(sec.get("url", "")).rstrip("/")
    key = str(sec.get("service_key", "")).strip()
    bucket = str(sec.get("bucket", "rondas-refrigeracion")).strip()
    if not url or not key:
        return None, None, None
    return url, key, bucket


def _headers(key: str, content_type: str | None = None, upsert: bool = False) -> dict:
    h = {
        "apikey": key,
        "Authorization": f"Bearer {key}",
    }
    if content_type:
        h["Content-Type"] = content_type
    if upsert:
        h["x-upsert"] = "true"
    return h


def guardar_ronda_json(fila: dict) -> tuple[bool, str]:
    url, key, bucket = _cfg()
    if not url:
        return False, "Falta configurar [supabase] en Secrets."

    stamp = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    turno_raw = str(fila.get("Turno", "turno"))
    turno_slug = re.sub(r"[^a-zA-Z0-9_-]+", "_", turno_raw).strip("_").lower() or "turno"
    ruta = f"rondas/{stamp}_{turno_slug}.json"
    body = json.dumps({**fila, "guardado_utc": stamp}, ensure_ascii=False).encode("utf-8")

    resp = requests.post(
        f"{url}/storage/v1/object/{bucket}/{ruta}",
        headers=_headers(key, "application/json", upsert=True),
        data=body,
        timeout=15,
    )
    if resp.status_code in (200, 201):
        return True, f"Guardado en {bucket}/{ruta}"
    return False, f"Error ({resp.status_code}): {resp.text[:200]}"


def cargar_rondas_json(limite: int = 120) -> pd.DataFrame:
    url, key, bucket = _cfg()
    if not url:
        return pd.DataFrame()

    resp = requests.post(
        f"{url}/storage/v1/object/list/{bucket}",
        headers=_headers(key, "application/json"),
        json={
            "prefix": "rondas",
            "limit": limite,
            "sortBy": {"column": "name", "order": "desc"},
        },
        timeout=15,
    )
    if resp.status_code != 200:
        return pd.DataFrame()

    filas = []
    for item in resp.json():
        nombre = item.get("name")
        if not nombre or not nombre.endswith(".json"):
            continue
        ruta = f"rondas/{nombre}"
        raw = requests.get(
            f"{url}/storage/v1/object/authenticated/{bucket}/{ruta}",
            headers=_headers(key),
            timeout=15,
        )
        if raw.status_code != 200:
            raw = requests.get(
                f"{url}/storage/v1/object/{bucket}/{ruta}",
                headers=_headers(key),
                timeout=15,
            )
        if raw.status_code == 200:
            try:
                filas.append(raw.json())
            except Exception:
                pass

    return pd.DataFrame(filas) if filas else pd.DataFrame()


def diagnosticar_ronda(r: dict) -> list[dict]:
    hallazgos = []

    dif_calc = round(float(r["mt_poil"]) - float(r["mt_pdis"]), 2)
    if abs(dif_calc - float(r["mt_oil_dif"])) > 0.35:
        hallazgos.append({
            "nivel": "AVISO",
            "equipo": "MOON-TECH LA",
            "problema": f"Oil/Exh Dif ({r['mt_oil_dif']}) no cuadra con P_Oil - P_Dis ({dif_calc}).",
            "causa": "Transductor descalibrado, toma obstruida, filtro de aceite tapado o lectura desfasada.",
            "accion": "Contrastar con manómetros mecánicos y revisar diferencial del filtro de aceite.",
        })

    if abs(float(r["tb_cmd"]) - float(r["tb_fb"])) > 15:
        hallazgos.append({
            "nivel": "CRÍTICO",
            "equipo": "Tubos (Inundado)",
            "problema": f"Discrepancia Cmd ({r['tb_cmd']}%) vs FB ({r['tb_fb']}%).",
            "causa": "Actuador atascado, mapeo invertido en PLC o pérdida de señal 4-20 mA.",
            "accion": "Verificar posición física del vástago y separar falla de lazo de un bloqueo hidráulico.",
        })

    if float(r["tb_pump"]) == 0 and float(r["tb_dp"]) > 1.0:
        hallazgos.append({
            "nivel": "AVISO",
            "equipo": "Bomba 1# Tubos",
            "problema": f"0 A registrados con ΔP de {r['tb_dp']} bar.",
            "causa": "Presión atrapada con válvula cerrada, lectura congelada o estado mal reportado.",
            "accion": "Confirmar amperaje en tablero/variador antes de forzar arranque.",
        })

    if float(r["pl_tout"]) <= float(r["pl_sp"]) + 0.3 or float(r["mt_psuc"]) <= 3.05:
        hallazgos.append({
            "nivel": "CRÍTICO",
            "equipo": "Placas (PHE)",
            "problema": f"Salida {r['pl_tout']} °C (SP {r['pl_sp']} °C) con P_Suc {r['mt_psuc']} bar.",
            "causa": "Margen anti-congelamiento insuficiente, bajo caudal o ajuste de succión sin compensar SP.",
            "accion": "Revisar caudal de agua/glicol y elevar consigna o revisar carga antes de congelar placas.",
        })

    ratio_gly = float(r["gly_usr_bar"]) / max(float(r["gly_int_bar"]), 0.1)
    if ratio_gly > 2.5:
        hallazgos.append({
            "nivel": "AVISO",
            "equipo": "Glicol Packing",
            "problema": f"Relación alta Usr/Int ({r['gly_usr_bar']} vs {r['gly_int_bar']} bar).",
            "causa": "Filtro tapado, restricción en línea o aire atrapado en el circuito.",
            "accion": "Inspeccionar filtros diferenciales, purgar puntos altos y verificar Hz de bomba.",
        })

    return hallazgos
