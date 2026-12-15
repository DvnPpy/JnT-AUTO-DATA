import json
import os
from copy import deepcopy

DEFAULT_CONFIG = {
    "stuck_safe_max": 2,
    "stuck_warn_max": 4,
    "batch_status_terupdate": 1000,
    "batch_scan_sampai": 500,
    "batch_monitoring_delivery": 200,
    "enable_smart_filter": True,
    "allowed_prefixes": ["JY", "JD", "JZ", "JO", "JJ"],
    "allow_numeric_waybill": True,
    "numeric_min_digits": 10,
    "numeric_max_digits": 12,
    "last_export_dir": "",
    "auto_update": True,
}


def get_config_path() -> str:
    appdata = os.environ.get("APPDATA") or os.path.expanduser("~")
    cfg_dir = os.path.join(appdata, "JnTAutoData")
    os.makedirs(cfg_dir, exist_ok=True)
    return os.path.join(cfg_dir, "config.json")


def load_config() -> dict:
    cfg = deepcopy(DEFAULT_CONFIG)
    path = get_config_path()
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                saved = json.load(f)
            if isinstance(saved, dict):
                cfg.update(saved)
        except Exception:
            pass
    return cfg


def save_config(cfg: dict) -> None:
    path = get_config_path()
    data = deepcopy(DEFAULT_CONFIG)
    data.update(cfg)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)
