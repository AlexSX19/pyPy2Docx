import os
from pathlib import Path
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import sys

# ─── Настройки ────────────────────────────────────────────────
PROJECT_DIR   = r"C:\Users\AlexSX19\Desktop\pyCVEv2"
OUTPUT_DOCX   = r"C:\Users\AlexSX19\Desktop\pyPy2Docx\project_report.docx"
SKIP_DIRS     = {".git", "__pycache__", "node_modules", ".venv",
                 "venv", ".idea", ".vscode", ".mypy_cache", ".pytest_cache"}
SKIP_PATHS = {
    r"C:\Users\AlexSX19\Desktop\pyCVEv2\temp scan test old",
    r"C:\Users\AlexSX19\Desktop\pyCVEv2\data",
    r"C:\Users\AlexSX19\Desktop\pyCVEv2\report",
}

MAX_FILE_SIZE = 20 * 1024 * 1024

TEXT_EXTS = {
    ".py", ".js", ".ts", ".jsx", ".tsx", ".java", ".kt", ".go", ".rs",
    ".c", ".cpp", ".h", ".hpp", ".cs", ".rb", ".php", ".swift", ".m",
    ".sql", ".html", ".css", ".scss", ".sass", ".less", ".xml", ".json",
    ".yaml", ".yml", ".toml", ".ini", ".cfg", ".conf", ".env", ".sh",
    ".bat", ".ps1", ".md", ".txt", ".rst", ".csv", ".tsv", ".log",
    ".vue", ".svelte", ".dart", ".scala", ".clj", ".lua", ".r", ".pl",
    ".gradle", ".dockerfile", ".makefile", ".gitignore",
}
# ──────────────────────────────────────────────────────────────


# ── Утилиты для закладок и гиперссылок ────────────────────────

_bookmark_id = [0]

def _next_bookmark_id() -> str:
    _bookmark_id[0] += 1
    return str(_bookmark_id[0])


def add_bookmark(paragraph, name: str):
    """Добавляет невидимую закладку в абзац."""
    start = OxmlElement('w:bookmarkStart')
    start.set(qn('w:id'), _next_bookmark_id())
    start.set(qn('w:name'), name)
    end = OxmlElement('w:bookmarkEnd')
    end.set(qn('w:id'), start.get(qn('w:id')))
    paragraph._p.insert(0, start)
    paragraph._p.append(end)


def add_internal_hyperlink(paragraph, anchor: str, text: str, level: int = 0):
    """Добавляет кликабельную ссылку на закладку внутри документа."""
    hyperlink = OxmlElement('w:hyperlink')
    hyperlink.set(qn('r:anchor'), anchor)

    new_run = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')

    # Цвет ссылки — синий
    c = OxmlElement('w:color')
    c.set(qn('w:val'), '0563C1')
    rPr.append(c)

    # Подчёркивание
    u = OxmlElement('w:u')
    u.set(qn('w:val'), 'single')
    rPr.append(u)

    # Отступ слева в зависимости от уровня
    if level > 0:
        ind = OxmlElement('w:ind')
        twips = level * 284  # ~0.5 см на уровень
        ind.set(qn('w:left'), str(twips))
        rPr.append(ind)

    new_run.append(rPr)

    t = OxmlElement('w:t')
    t.text = text
    t.set(qn('xml:space'), 'preserve')
    new_run.append(t)

    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


# ── Построение дерева ─────────────────────────────────────────

def _is_skipped(path: Path) -> bool:
    """Проверяет, нужно ли пропустить путь по SKIP_DIRS или SKIP_PATHS."""
    if any(part in SKIP_DIRS for part in path.parts):
        return True
    try:
        resolved = path.resolve()
    except Exception:
        resolved = path
    return any(resolved.is_relative_to(Path(skip)) for skip in SKIP_PATHS)


def collect_children(path: Path) -> list[Path]:
    """Возвращает отсортированный список дочерних элементов (папки, затем файлы)."""
    children = []
    try:
        for c in path.iterdir():
            if c.name in SKIP_DIRS or c.name.startswith("."):
                continue
            if _is_skipped(c):
                continue
            # файлы показываем только с текстовыми расширениями
            if c.is_file() and c.suffix.lower() not in TEXT_EXTS:
                continue
            if c.is_file() and c.name == OUTPUT_DOCX:
                continue
            children.append(c)
    except PermissionError:
        pass
    children.sort(key=lambda c: (not c.is_dir(), c.name.lower()))
    return children


def build_tree(path: Path, prefix: str = "", is_last: bool = True, is_root: bool = True) -> list[str]:
    """Возвращает список строк дерева каталогов с псевдографикой."""
    lines: list[str] = []

    if is_root:
        name = path.resolve().name
        lines.append(f"{name}/")
        children = collect_children(path)
        for i, child in enumerate(children):
            lines.extend(build_tree(child, "", i == len(children) - 1, is_root=False))
        return lines

    # Не-root уровень
    connector = "└── " if is_last else "├── "
    if path.is_dir():
        lines.append(f"{prefix}{connector}{path.name}/")
        children = collect_children(path)
        new_prefix = prefix + ("    " if is_last else "│   ")
        for i, child in enumerate(children):
            lines.extend(build_tree(child, new_prefix, i == len(children) - 1, is_root=False))
    else:
        lines.append(f"{prefix}{connector}{path.name}")

    return lines


# ── Чтение файлов ─────────────────────────────────────────────

def read_file_as_text(filepath: Path) -> str:
    try:
        if filepath.stat().st_size > MAX_FILE_SIZE:
            return f"[Файл слишком большой: {filepath.stat().st_size // 1024} КБ — содержимое пропущено]"
        for enc in ("utf-8", "cp1251", "latin-1"):
            try:
                return filepath.read_text(encoding=enc)
            except (UnicodeDecodeError, ValueError):
                continue
    except Exception as exc:
        return f"[Не удалось прочитать файл: {exc}]"
    return ""


def add_code_block(doc: Document, text: str):
    for line in text.splitlines():
        para = doc.add_paragraph()
        para.paragraph_format.space_after = Pt(0)
        para.paragraph_format.space_before = Pt(0)
        run = para.add_run(line if line else "")
        run.font.name = "Consolas"
        run.font.size = Pt(8)


def log_status(message: str):
    sys.stdout.write("\r" + message.ljust(100))
    sys.stdout.flush()


# ── Основная функция ──────────────────────────────────────────

def main():
    root = Path(PROJECT_DIR).resolve()
    doc = Document()

    # ── Сбор списка файлов ──
    files_to_process = []
    for filepath in sorted(root.rglob("*")):
        if filepath.is_dir():
            continue
        if _is_skipped(filepath):
            continue
        if filepath.suffix.lower() not in TEXT_EXTS:
            continue
        if filepath.name == OUTPUT_DOCX:
            continue
        files_to_process.append(filepath)

    total_files = len(files_to_process)
    log_status(f"Найдено файлов для обработки: {total_files}")

    # ── Заголовок документа ──
    title = doc.add_heading("Отчёт по проекту", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # ── Оглавление ──
    toc_heading = doc.add_heading("Оглавление", level=1)

    # Ссылка на раздел «Структура проекта»
    toc_p1 = doc.add_paragraph()
    add_internal_hyperlink(toc_p1, "bm_structure", "Структура проекта")

    # Ссылка на раздел «Содержимое файлов»
    toc_p2 = doc.add_paragraph()
    add_internal_hyperlink(toc_p2, "bm_content", "Содержимое файлов")

    # Ссылки на каждый файл — будут добавлены ниже,
    # но закладка для списка файлов уже известна.
    # Сначала создадим placeholder-абзацы для ссылок, а текст добавим позже.
    toc_file_paras = []
    for filepath in files_to_process:
        rel_path = filepath.relative_to(root)
        depth = len(rel_path.parts) - 1
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.space_before = Pt(0)
        # Текст ссылки добавим позже, когда будут известны имена закладок
        toc_file_paras.append((p, filepath, depth))

    doc.add_page_break()

    # ── Раздел: Структура проекта ──
    struct_heading = doc.add_heading("Структура проекта", level=1)
    add_bookmark(struct_heading, "bm_structure")
    tree_lines = build_tree(root)
    add_code_block(doc, "\n".join(tree_lines))
    doc.add_page_break()

    # ── Раздел: Содержимое файлов ──
    content_heading = doc.add_heading("Содержимое файлов", level=1)
    add_bookmark(content_heading, "bm_content")

    file_count = 0
    error_count = 0

    for idx, filepath in enumerate(files_to_process, start=1):
        rel_path = filepath.relative_to(root)

        # Статус
        log_status(f"[{idx}/{total_files}] Обработка: {rel_path}")

        # Каждой файловой секции добавим уникальную закладку для оглавления
        bookmark_name = f"bm_file_{idx}"

        # Достаём placeholder-абзац из оглавления и добавляем ссылку
        toc_para, toc_filepath, toc_depth = toc_file_paras[idx - 1]
        add_internal_hyperlink(toc_para, bookmark_name, str(rel_path), level=toc_depth)

        # ── Новая страница перед каждым файлом (кроме первого) ──
        if idx > 1:
            doc.add_page_break()

        # ── Подзаголовок: имя файла ──
        file_heading = doc.add_heading(filepath.name, level=2)
        add_bookmark(file_heading, bookmark_name)

        # Метаданные: только путь (без "Расширение:")
        meta = doc.add_paragraph()
        meta.add_run("Путь: ").bold = True
        meta.add_run(str(rel_path))

        # ── Содержимое файла ──
        content = read_file_as_text(filepath)
        if content:
            if content.startswith("[Файл слишком большой") or content.startswith("[Не удалось"):
                error_count += 1
            add_code_block(doc, content)
        else:
            doc.add_paragraph("[Пустой файл или содержимое не удалось извлечь]")
            error_count += 1

        file_count += 1

    # ── Статистика ──
    doc.add_page_break()
    doc.add_heading("Статистика отчёта", level=1)
    stats = doc.add_paragraph()
    stats.add_run("Всего найдено файлов: ").bold = True
    stats.add_run(str(total_files))
    stats.add_run("\nОбработано успешно: ").bold = True
    stats.add_run(str(file_count))
    stats.add_run("\nПропущено/с ошибками: ").bold = True
    stats.add_run(str(error_count))

    # ── Сохранение ──
    doc.save(OUTPUT_DOCX)
    print("\n✅ Готово!")
    print(f"📄 Документ сохранён: {OUTPUT_DOCX}")
    print(f"📊 Статистика: обработано {file_count} из {total_files} файлов, ошибок/пропусков: {error_count}")


if __name__ == "__main__":
    main()
