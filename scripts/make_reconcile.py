"""Одна команда: отчёт сверки итогов комплекта ВОР / СО / ВОР+СО в Excel.

Запуск (venv, -I -X utf8):
  python scripts/make_reconcile.py [папка=data/queries] [метка времени, напр. 20261115_020507]
      [--kit подстрока имени папки комплекта]

Книги лежат в папке комплекта `<шифр>_Изм<N>_<дата>` (так их пишет «Сформировать
отчеты») либо прямо в указанной папке (старые прогоны). Без метки берётся
последний комплект, где есть все три книги (ВОР_, СО_, ВОР+СО_) с общим временем;
из нескольких комплектов с одной меткой — тот, чьи книги новее.
Книги копируются во временную папку, Excel может быть открыт (если файл не занят
эксклюзивно). Результат: <папка комплекта>/Сверка_итогов_<метка>.xlsx
"""
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
BOOKS = ("ВОР", "СО", "ВОР+СО")
_BOOK_RE = re.compile(r"(ВОР\+СО|ВОР|СО)_(\d{8}_\d{6})\.xlsx")


def kits_of(folder: Path, kit: str | None = None) -> list[Path]:
    """Сама папка и её подпапки-комплекты; `kit` — фильтр по подстроке имени."""
    if not folder.is_dir():
        return []
    dirs = [folder] + sorted(path for path in folder.iterdir() if path.is_dir())
    return [path for path in dirs if kit is None or kit in path.name]


def stamps(folder: Path) -> dict[str, list[Path]]:
    """Метка времени -> книги этого штампа в папке."""
    found: dict[str, list[Path]] = {}
    for path in folder.glob("*.xlsx"):
        match = _BOOK_RE.fullmatch(path.name)
        if match and path.is_file():
            found.setdefault(match.group(2), []).append(path)
    return found


def _complete(books: list[Path]) -> bool:
    return {_BOOK_RE.fullmatch(path.name).group(1) for path in books} == set(BOOKS)


def find_book_set(folder: str | Path = "data/queries", stamp: str | None = None,
                  kit: str | None = None) -> tuple[Path, str]:
    """Папка с тремя книгами одного штампа и сам штамп.

    Каталог `folder` просматривается вместе с подпапками комплектов; если
    подходит несколько, берётся комплект с самым свежим штампом (и книгами).
    """
    root = Path(folder)
    if not root.is_dir():
        raise FileNotFoundError(f"нет папки {root}")
    found: list[tuple[str, float, Path]] = []
    for directory in kits_of(root, kit):
        for label, books in stamps(directory).items():
            if stamp is not None and label != stamp:
                continue
            if _complete(books):
                found.append((label, max(path.stat().st_mtime for path in books), directory))
    if not found:
        where = f" в {root}" + (f" (комплект «{kit}»)" if kit else "")
        raise FileNotFoundError(f"нет комплекта из трёх книг ВОР_/СО_/ВОР+СО_ с общим временем{where}")
    label, _mtime, directory = max(found, key=lambda item: (item[0], item[1]))
    return directory, label


def build_report(directory: Path, stamp: str) -> tuple[Path, list[str]]:
    """Отчёт сверки трёх книг комплекта: (путь отчёта, предупреждения)."""
    src = {name: directory / f"{name}_{stamp}.xlsx" for name in BOOKS}
    for path in src.values():
        if not path.is_file():
            raise FileNotFoundError(f"нет файла {path}")
    out = directory / f"Сверка_итогов_{stamp}.xlsx"
    py = [sys.executable, "-I", "-X", "utf8"]
    warnings: list[str] = []
    with tempfile.TemporaryDirectory() as tmp:
        folder = Path(tmp)
        for kind, name in (("ВОР", "v"), ("СО", "s"), ("ВОР+СО", "c")):
            try:
                shutil.copy2(src[kind], folder / f"{name}.xlsx")
            except PermissionError:
                raise PermissionError(f"файл {src[kind].name} занят (закройте его в Excel)") from None
        tsv = folder / "reconcile.tsv"
        for cmd in (py + [str(HERE / "reconcile_totals.py"), str(folder), str(tsv)],
                    py + [str(HERE / "reconcile_to_xlsx.py"), str(tsv), str(out), stamp, "auto"]):
            result = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8")
            if result.returncode:
                raise RuntimeError(f"Ошибка {Path(cmd[4]).name}:\n{result.stderr[-1500:]}")
            warnings += [line for line in result.stdout.splitlines()
                         if line.startswith(("ВНИМАНИЕ", "НЕТ в"))]
    return out, warnings


def main(argv: list[str] | None = None) -> int:
    """Разбор аргументов: [папка] [метка] [--kit подстрока]."""
    args = list(sys.argv[1:] if argv is None else argv)
    kit = None
    if "--kit" in args:
        index = args.index("--kit")
        if index + 1 >= len(args):
            print("после --kit нужна подстрока имени папки комплекта", file=sys.stderr)
            return 1
        kit = args[index + 1]
        del args[index:index + 2]
    folder = Path(args[0]) if args else Path("data/queries")
    stamp = args[1] if len(args) > 1 else None
    try:
        directory, label = find_book_set(folder, stamp, kit)
        out, warnings = build_report(directory, label)
    except (FileNotFoundError, PermissionError, RuntimeError) as exc:
        print(exc, file=sys.stderr)
        return 1
    for line in warnings:
        print(line)
    print("saved", out)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
