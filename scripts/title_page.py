"""Данные титульного листа: общая часть из gost.yaml + поля из заголовка .md.

Постоянное (министерство, вуз, кафедра, город) держится в gost.yaml,
а то, что меняется от отчёта к отчёту (дисциплина, тема, подписи), —
в YAML-заголовке самого Markdown-файла под ключом title_page.
"""
from datetime import date
from pathlib import Path

import yaml


def front_matter(src: Path) -> dict:
    """YAML-заголовок Markdown-файла (между --- и --- или ...)."""
    text = src.read_text(encoding="utf-8")
    if not text.startswith("---"):
        return {}
    lines = text.splitlines()
    for i, line in enumerate(lines[1:], start=1):
        if line.strip() in ("---", "..."):
            return yaml.safe_load("\n".join(lines[1:i])) or {}
    return {}


def _merge(base: dict, over: dict) -> dict:
    out = dict(base)
    for k, v in over.items():
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = _merge(out[k], v)
        else:
            out[k] = v
    return out


def load(cfg: dict, src: Path):
    """Итоговые данные титульного листа или None, если он выключен."""
    tp = cfg.get("title_page") or {}
    local = front_matter(src).get("title_page")
    if local is False:
        return None
    if isinstance(local, dict):
        tp = _merge(tp, local)
    if not tp.get("enabled"):
        return None
    tp = dict(tp)
    tp["year"] = str(tp.get("year") or date.today().year)
    tp["organization"] = list(tp.get("organization") or [])
    tp["signatures"] = list(tp.get("signatures") or [])
    return tp


def author(cfg: dict, tp) -> str:
    """Автор документа для колонтитула и свойств файла.

    Берётся с титульного листа — подпись «Выполнил», а если такой нет,
    первая подпись. Без титула или подписей — document.author из конфига.
    """
    signs = [s for s in (tp or {}).get("signatures", []) if s.get("name")]
    for s in signs:
        if str(s.get("role", "")).lower().startswith("выполн"):
            return s["name"]
    if signs:
        return signs[0]["name"]
    return cfg["document"]["author"]
