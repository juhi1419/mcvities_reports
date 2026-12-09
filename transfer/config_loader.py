import yaml
from functools import lru_cache
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Dict, Tuple

CONFIG_PATH = Path(__file__).resolve().parent / "config 2.yaml"


class ConfigError(Exception):
    """Custom exception for config-related issues."""


@lru_cache(maxsize=1)
def load_config(path: Path | str = CONFIG_PATH) -> Dict[str, Any]:
    path = Path(path)
    if not path.exists():
        raise ConfigError(f"Config file not found: {path}")
    with path.open("r", encoding="utf-8") as f:
        cfg = yaml.safe_load(f)
    if cfg is None:
        cfg = {}
    return cfg


def get_db(role: str = "source", cfg: Dict[str, Any] | None = None) -> Dict[str, Any]:
    cfg = cfg or load_config()
    db = cfg.get("database", {})
    if role not in db:
        raise ConfigError(f"Database role '{role}' not defined in config")
    return db[role]


def _parse_date(val: str | date) -> date:
    if isinstance(val, date):
        return val
    return datetime.strptime(str(val), "%Y-%m-%d").date()


def _last_month_range(today: date) -> Tuple[date, date]:
    first_this_month = today.replace(day=1)
    last_prev_month = first_this_month - timedelta(days=1)
    first_prev_month = last_prev_month.replace(day=1)
    return first_prev_month, last_prev_month


def resolve_date_range(cfg: Dict[str, Any] | None = None, *, as_strings: bool = True) -> Tuple[str | date, str | date]:
    cfg = cfg or load_config()
    dr = cfg.get("date_range", {})
    strategy = str(dr.get("strategy", "day-1")).strip()
    today = date.today()

    start: date
    end: date

    if strategy == "day-1":
        end = today - timedelta(days=1)
        start = end
    elif strategy == "day-2":
        end = today - timedelta(days=2)
        start = end
    elif strategy == "today":
        start = today
        end = today
    elif strategy == "day-3":
        end = today - timedelta(days=3)
        start = end
    elif strategy == "last-3-days":
        end = today - timedelta(days=1)
        start = end - timedelta(days=2)
    elif strategy == "mtd":
        start = today.replace(day=1)
        end = today
    elif strategy == "last_month":
        start, end = _last_month_range(today)
    elif strategy == "custom":
        custom = dr.get("custom") or {}
        if "start" not in custom or "end" not in custom:
            raise ConfigError("custom.start/end required when strategy=custom")
        start = _parse_date(custom["start"])
        end = _parse_date(custom["end"])
    else:
        raise ConfigError(f"Unknown date_range.strategy '{strategy}'")

    if start > end:
        raise ConfigError(f"Invalid date range: start {start} is after end {end}")

    if as_strings:
        return start.isoformat(), end.isoformat()
    return start, end


def get_mail_config(cfg: Dict[str, Any] | None = None) -> Dict[str, Any]:
    cfg = cfg or load_config()
    return cfg.get("mail", {})


def get_platform(platform: str, cfg: Dict[str, Any] | None = None) -> Dict[str, Any]:
    cfg = cfg or load_config()
    platforms = cfg.get("platforms", {})
    if platform not in platforms:
        raise ConfigError(f"Platform '{platform}' not found in config")
    return platforms[platform]


def get_platform_jobs(platform: str, cfg: Dict[str, Any] | None = None) -> Dict[str, Any]:
    plat = get_platform(platform, cfg)
    return plat.get("jobs", {})


def get_transfers(cfg: Dict[str, Any] | None = None) -> Dict[str, Any]:
    cfg = cfg or load_config()
    transfers = cfg.get("transfers", {})
    dest = transfers.get("destination_db")
    if dest and dest not in cfg.get("database", {}):
        raise ConfigError(f"Transfer destination_db '{dest}' missing in database block")
    return transfers


__all__ = [
    "load_config",
    "get_db",
    "resolve_date_range",
    "get_mail_config",
    "get_platform",
    "get_platform_jobs",
    "get_transfers",
    "ConfigError",
]

