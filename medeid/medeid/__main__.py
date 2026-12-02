"""Командная строка. Настройки берутся из папки настроек (см. settings.py) или из -c <config.yaml>.

  python -m medeid settings init [--to ПАПКА]          создать папку настроек из шаблонов (делает ИБ)
  python -m medeid settings where                      где лежит папка настроек
  python -m medeid settings migrate                    перенести дайджест модели, пути и папки из версии до 2.2
  python -m medeid rules [-o deid_rules.docx]          правила обработки для локального акта (.docx или .txt)
  python -m medeid run    -i source/ -o results/       → results/<партия>/DOC-000001.txt
  python -m medeid verify -i source/ -b <партия> [-o results/]   проверка повторяемости
  python -m medeid check-model                         проверка локальной модели
  python -m medeid app                                 окно приложения
  python -m medeid reveal --code ПАЦИЕНТ_0042 --reason "..."   раскрыть код (запись в журнал доступа)
"""
from __future__ import annotations

import argparse
import getpass
import sys
from pathlib import Path

from . import __version__
from .config import ConfigError, load
from .keystore import KeyStore
from .pipeline import Pipeline


def _cfg(a):
    return load(getattr(a, "config", None))


def cmd_settings(a):
    from .settings import PROGRAM_DIR, init_settings, is_initialized, migrate, settings_dir
    if a.action == "migrate":
        done = migrate(Path(a.old) if a.old else PROGRAM_DIR, Path(a.to) if a.to else None)
        print("перенесено: " + (", ".join(done) if done else "нечего переносить (нет старых config.yaml / app_settings.yaml)"))
        if done:
            print("старые config.yaml и app_settings.yaml в папке программы больше не читаются — удалите их "
                  "(в config.yaml мог быть номер приказа)")
        return 0
    if a.action == "where":
        sd = Path(a.to) if a.to else settings_dir()
        print(f"{sd}  ({'создана' if is_initialized(sd) else 'не создана'})")
        return 0
    sd = init_settings(Path(a.to) if a.to else None, getpass.getuser())
    print(f"папка настроек создана: {sd}\n"
          f"  1) закройте к ней доступ всем, кроме отдела ИБ (права NTFS);\n"
          f"  2) отредактируйте roles.yaml и config.yaml (пути хранилищ, дайджест модели);\n"
          f"  3) выгрузите правила (python -m medeid rules) и утвердите их приказом.")
    return 0


def cmd_rules(a):
    from .journal import Journal
    from .rules import default_filename, rules_docx, rules_text
    cfg = _cfg(a)
    out = Path(a.output) if a.output else Path(default_filename(cfg))
    if out.suffix.lower() == ".docx":
        rules_docx(cfg, out)
    else:
        out.write_text(rules_text(cfg), encoding="utf-8")
    jr = Journal(cfg.journal)
    jr.event(getpass.getuser(), "выгрузка_правил", None,
             {"редакция": cfg.rules_id(), "утверждена": cfg.approved})
    jr.close()
    print(f"правила (редакция {cfg.rules_id()}, {'утверждена' if cfg.approved else 'НЕ утверждена'}) → {out}")
    return 0


def cmd_run(a):
    cfg = _cfg(a)
    cfg.run_by = getpass.getuser()          # кто запустил — учётная запись ОС, а не поле конфигурации
    m = Pipeline(cfg).run(Path(a.input), Path(a.output))
    print(f"партия {m['партия']}  правила {m['редакция_правил']}"
          f" ({'утверждены' if m['правила_утверждены'] else 'НЕ утверждены'})  → {m['папка_партии']}")
    for k, v in m["итог"].items():
        print(f"  {k}: {v}")
    print(f"  автопроверка: {m['автопроверка']}")
    if m["итог"].get("требует_проверки"):
        print(f"  ! файлы с замечаниями лежат в {Path(m['папка_партии']) / '_review'}")
    return 0


def cmd_verify(a):
    from .pipeline import verify_batch
    cfg = _cfg(a)
    r = verify_batch(Path(a.input), a.batch, cfg.journal, cfg.settings_dir, Path(a.output) if a.output else None)
    if not r["совпадает_отпечаток"]:
        print("ОТЛИЧАЕТСЯ отпечаток запуска: изменились версии, словари, модель или исходные файлы.")
    if r["изменены_файлы_результата"]:
        print(f"ИЗМЕНЕНЫ сохранённые файлы результата: {', '.join(r['изменены_файлы_результата'])}")
    if not r["различаются"]:
        print(f"ПОВТОРЯЕМО: партия {r['партия']}, {r['всего']} док., результаты побайтно совпадают.")
        return 0 if not r["изменены_файлы_результата"] else 1
    print(f"НЕ СОВПАДАЮТ {len(r['различаются'])} из {r['всего']}: {', '.join(r['различаются'][:20])}")
    if r["ожидаемо_из_за_сдвига"]:
        print("  Ожидаемо: величина сдвига дат удалена после обработки.")
    return 1


def cmd_check_model(a):
    """Проверка установки модели: сервер, дайджест, пробное извлечение на вымышленном тексте."""
    import yaml
    from .llm import LLMClient, LLMError, LLMSettings
    from .settings import config_path
    path = Path(a.config) if a.config else config_path()
    raw = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
    s = LLMSettings.from_raw(raw.get("модель") or {}, path.parent)
    s.cache = None
    try:
        c = LLMClient(s)
        print(f"сервер {s.server}: доступен, адрес внутренний")
        try:
            d = c.verify_model()
            print(f"модель {s.name}: дайджест совпадает ({d[:16]}…)")
        except LLMError as e:
            print(f"модель {s.name}: {e}")
            if "укажите модель.дайджест" not in str(e):
                return 1
        sample = ("ВЫПИСНОЙ ЭПИКРИЗ\nФИО пациента: Тестова Мария Олеговна, тел. +7 900 000-00-00\n"
                  "Адрес: г. Казань, ул. Пробная, д. 1, кв. 2. Консилиум № 77.\n"
                  "Лечащий врач: Проверкин А.А. (кардиолог). Дочь Тестова О.И. проинформирована.\n")
        ents, w = c.extract(sample)
        print("пробное извлечение:")
        for e in ents:
            print(f"  {e.category:18} {e.text}" + (f"  [{e.specialty}]" if e.specialty else ""))
        for x in w:
            print("  !", x)
        print(f"статистика: {c.stats}")
        return 0 if ents else 1
    except LLMError as e:
        print(f"ошибка: {e}"); return 1


def cmd_reveal(a):
    cfg = _cfg(a)
    ks = KeyStore(Path(a.keystore) if a.keystore else cfg.keystore, getpass.getuser(), {})
    row = ks.reveal(a.code, a.reason)
    ks.close()
    if not row:
        print("код не найден"); return 1
    print(f"{row[0]}: {row[1]}, дата рождения {row[2] or '—'} (создан {row[3]}, {row[4]})")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="medeid", description=f"Обезличивание медицинских документов, v{__version__}")
    p.add_argument("--version", action="version", version=__version__)
    sub = p.add_subparsers(dest="cmd", required=True)

    s = sub.add_parser("settings", help="папка настроек (init — создать из шаблонов, where — где лежит)")
    s.add_argument("action", choices=["init", "where", "migrate"]); s.add_argument("--to")
    s.add_argument("--old", help="папка старой версии (по умолчанию — папка программы)")
    s.set_defaults(fn=cmd_settings)

    s = sub.add_parser("rules", help="правила обработки для локального акта (.docx или .txt)")
    s.add_argument("-c", "--config"); s.add_argument("-o", "--output")
    s.set_defaults(fn=cmd_rules)

    s = sub.add_parser("run", help="обработать партию")
    s.add_argument("-c", "--config")
    s.add_argument("-i", "--input", required=True, help="папка исходных документов")
    s.add_argument("-o", "--output", required=True, help="папка результатов (партия — подпапка)")
    s.set_defaults(fn=cmd_run)

    s = sub.add_parser("verify", help="проверить повторяемость партии")
    s.add_argument("-c", "--config")
    s.add_argument("-i", "--input", required=True, help="папка исходных документов")
    s.add_argument("-b", "--batch", required=True, help="номер партии, например 2026-11-19-001")
    s.add_argument("-o", "--output", help="папка результатов: проверить и сохранённые файлы")
    s.set_defaults(fn=cmd_verify)

    s = sub.add_parser("app", help="окно приложения (оператор / администратор)")
    s.set_defaults(fn=lambda a: __import__("medeid.app", fromlist=["main"]).main())

    s = sub.add_parser("check-model", help="проверить, что локальная модель установлена и отвечает")
    s.add_argument("-c", "--config")
    s.set_defaults(fn=cmd_check_model)

    s = sub.add_parser("reveal", help="раскрыть код пациента (запись в журнал доступа)")
    s.add_argument("-c", "--config"); s.add_argument("--keystore")
    s.add_argument("--code", required=True); s.add_argument("--reason", required=True)
    s.set_defaults(fn=cmd_reveal)

    a = p.parse_args(argv)
    try:
        return a.fn(a)
    except ConfigError as e:
        print(e, file=sys.stderr); return 2
    except RuntimeError as e:
        print(f"ошибка: {e}", file=sys.stderr); return 2


if __name__ == "__main__":
    sys.exit(main())
