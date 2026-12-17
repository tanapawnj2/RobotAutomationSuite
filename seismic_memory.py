# -*- coding: utf-8 -*-
"""Remembers each model's seismic site values from AUTO SEISMIC (มยผ.1301-61) so
AUTO LOAD COMBO (ASCE 7-16) can fill S_DS (for Ev = 0.2 S_DS D) by itself.

seismic_sds.json, next to the tool scripts: {model path (case-folded): {"SDS", "SD1",
"zone", "saved"}}. Bangkok-basin zones (มยผ.1302) have no S_DS: SDS is stored as None
so an older value for that model is not reused."""
import json
import os
import time

_HERE = os.path.dirname(os.path.abspath(__file__))
FILE = os.path.join(_HERE, "seismic_sds.json")


def _key(model_path: str) -> str:
    return os.path.normcase(os.path.abspath(model_path)) if model_path else ""


def _read(path) -> dict:
    try:
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def save_site(model_path: str, sds=None, sd1=None, zone=None, path=FILE) -> bool:
    """Store the values for this model; False (nothing written) for an unsaved model."""
    key = _key(model_path)
    if not key:
        return False
    data = _read(path)
    data[key] = {"SDS": sds, "SD1": sd1, "zone": zone,
                 "saved": time.strftime("%Y-%m-%d %H:%M")}
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    return True


def load_site(model_path: str, path=FILE):
    """The stored values for this model, or None."""
    key = _key(model_path)
    return _read(path).get(key) if key else None


def sds_line(site) -> str | None:
    """Console line the launcher's ASCE panel reads to prefill S_DS."""
    if not site or site.get("SDS") is None:
        return None
    return f"#SDS {float(site['SDS']):.4f}"
