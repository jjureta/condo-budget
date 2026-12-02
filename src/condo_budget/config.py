"""Optional settings file (condo-budget.toml)."""

from __future__ import annotations

import datetime as dt
import tomllib
from dataclasses import dataclass, field
from pathlib import Path

CONFIG_NAME = "condo-budget.toml"


class ConfigError(Exception):
    """The settings file is invalid."""


@dataclass
class Config:
    year_start: dt.date | None = None
    output: str | None = None  # file name, relative to the book's folder
    title: str = "Budget and cash flow"
    # Bank accounts to show, in order, mapped to a short code (may be empty).
    accounts: dict[str, str] = field(default_factory=dict)
    # Display labels for GnuCash categories, keyed by full account name. Order = row order.
    labels: dict[str, str] = field(default_factory=dict)


def load_config(path: str | Path | None) -> Config:
    """Load settings; a missing file gives the defaults."""
    if path is None or not Path(path).exists():
        return Config()
    try:
        with open(path, "rb") as f:
            raw = tomllib.load(f)
    except tomllib.TOMLDecodeError as e:
        raise ConfigError(f"{path}: {e}") from e
    cfg = Config()
    if "year_start" in raw:
        ys = raw["year_start"]
        try:
            cfg.year_start = ys if isinstance(ys, dt.date) else dt.date.fromisoformat(str(ys))
        except ValueError as e:
            raise ConfigError(f"{path}: year_start must be a date like 2026-06-01") from e
        if cfg.year_start.day != 1:
            raise ConfigError(f"{path}: year_start must be the first day of a month")
    cfg.output = raw.get("output")
    cfg.title = raw.get("title", cfg.title)
    cfg.accounts = {str(k): str(v) for k, v in raw.get("accounts", {}).items()}
    cfg.labels = {str(k): str(v) for k, v in raw.get("labels", {}).items()}
    return cfg
