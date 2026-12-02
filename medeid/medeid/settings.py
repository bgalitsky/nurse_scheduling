"""Хранилище «правила и настройки» — отдельная папка, доступ только у отдела ИБ.

Содержимое: config.yaml (утверждённые правила и пути хранилищ), roles.yaml (роли),
llm_prompt.yaml (инструкция для модели), dicts/<версия>/ (словари).
Программа берёт настройки ТОЛЬКО отсюда; папка templates/ в программе нужна лишь
для первичного создания этой папки (python -m medeid settings init).

Где лежит:
  переменная окружения MEDEID_SETTINGS, иначе
  Windows: C:\\ProgramData\\medeid\\settings     Linux/macOS: ~/medeid_settings
Личные настройки пользователя (только папки по умолчанию): ~/.medeid/app_prefs.yaml
"""
from __future__ import annotations

import os
import shutil
import sys
from pathlib import Path

PROGRAM_DIR = Path(__file__).resolve().parent.parent
TEMPLATES = PROGRAM_DIR / "templates"


def settings_dir() -> Path:
    env = os.environ.get("MEDEID_SETTINGS")
    if env:
        return Path(env).expanduser()
    if sys.platform.startswith("win"):
        return Path(os.environ.get("PROGRAMDATA", r"C:\ProgramData")) / "medeid" / "settings"
    return Path.home() / "medeid_settings"


def config_path(sd: Path | None = None) -> Path:
    return (sd or settings_dir()) / "config.yaml"


def prefs_path() -> Path:
    return Path.home() / ".medeid" / "app_prefs.yaml"


def is_initialized(sd: Path | None = None) -> bool:
    return config_path(sd).exists()


def _set_line(text: str, key: str, value: str, indent: str = "") -> tuple[str, bool]:
    """Заменить значение ключа в config.yaml, сохранив комментарии шаблона."""
    import json
    import re
    rx = re.compile(rf"^({re.escape(indent)}{re.escape(key)}:[ \t]*)([^#\n]*?)([ \t]*(#.*)?)$", re.M)
    new, n = rx.subn(lambda m: m.group(1) + json.dumps(value, ensure_ascii=False) + (m.group(3) or ""), text, count=1)
    return new, n > 0


def migrate(old_dir: Path | None = None, target: Path | None = None) -> list[str]:
    """Перенос из версий до 2.2: config.yaml и app_settings.yaml лежали в папке программы.
    Переносятся модель (имя, сервер, дайджест, кэш), пути ключей и журнала — в config.yaml папки настроек;
    папки исходников и результатов — в личные настройки пользователя. Правила не переносятся:
    их утверждают заново (выгрузка правил → приказ)."""
    import yaml
    old_dir = Path(old_dir or PROGRAM_DIR)
    target = Path(target or settings_dir())
    done: list[str] = []
    cfg_new = target / "config.yaml"
    if not cfg_new.exists():
        raise RuntimeError(f"сначала создайте папку настроек: python -m medeid settings init ({target})")
    text = cfg_new.read_text(encoding="utf-8")
    old_cfg = old_dir / "config.yaml"
    old_app = old_dir / "app_settings.yaml"
    oc = yaml.safe_load(old_cfg.read_text(encoding="utf-8")) if old_cfg.exists() else {}
    oa = yaml.safe_load(old_app.read_text(encoding="utf-8")) if old_app.exists() else {}
    oc, oa = oc or {}, oa or {}
    m = oc.get("модель") or {}
    for key in ("имя", "сервер", "дайджест", "движок", "файл_модели"):
        if m.get(key):
            text, ok = _set_line(text, key, str(m[key]), "  ")
            if ok:
                done.append(f"модель.{key}")
    for key, val in (("кэш", oa.get("кэш_модели") or m.get("кэш")),):
        if val:
            text, ok = _set_line(text, key, str(val), "  ")
            if ok:
                done.append(f"модель.{key}")
    for key, val in (("хранилище_ключей", oa.get("хранилище_ключей") or oc.get("хранилище_ключей")),
                     ("журнал", oa.get("журнал") or oc.get("журнал"))):
        if val and not str(val).startswith("./"):
            text, ok = _set_line(text, key, str(val))
            if ok:
                done.append(key)
    if oc.get("извлечение"):
        text, ok = _set_line(text, "извлечение", str(oc["извлечение"]))
        if ok:
            done.append("извлечение")
    cfg_new.write_text(text, encoding="utf-8")
    prefs = {k: oa[k] for k in ("исходники", "результаты") if oa.get(k)}
    if prefs:
        p = prefs_path(); p.parent.mkdir(parents=True, exist_ok=True)
        cur = yaml.safe_load(p.read_text(encoding="utf-8")) if p.exists() else {}
        cur = {**(cur or {}), **prefs}
        p.write_text(yaml.safe_dump(cur, allow_unicode=True, sort_keys=False), encoding="utf-8")
        done.append(f"папки исходников и результатов → {p}")
    return done


def init_settings(target: Path | None = None, admin_user: str | None = None) -> Path:
    """Создать папку настроек из шаблонов программы. Существующую папку не перезаписывает."""
    target = Path(target or settings_dir())
    if target.exists() and any(target.iterdir()):
        raise RuntimeError(f"папка настроек {target} уже существует и не пуста")
    target.mkdir(parents=True, exist_ok=True)
    shutil.copy2(TEMPLATES / "config.yaml", target / "config.yaml")
    shutil.copy2(TEMPLATES / "llm_prompt.yaml", target / "llm_prompt.yaml")
    shutil.copytree(TEMPLATES / "dicts", target / "dicts")
    user = admin_user or "user"
    (target / "roles.yaml").write_text(
        "# Роли по учётным записям ОС. Файл ведёт отдел ИБ.\n"
        f"операторы: [{user}]\nадминистраторы: [{user}]\n", encoding="utf-8")
    return target
