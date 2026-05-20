# -*- coding: utf-8 -*-
"""
Скрипт для изменения метаданных .docx файлов.

Пользователь задаёт ВРУЧНУЮ только две вещи:
  1) CREATED_DATE       — дата и время создания документа (в локальном времени ПК)
  2) TOTAL_TIME_MINUTES — общее время правки документа (в минутах)

Дата последнего редактирования автоматически берётся из текущего времени ПК.
Всё остальное (автор, очистка полей и т.д.) — как в исходном скрипте.
"""

import zipfile
from lxml import etree
from datetime import datetime, timezone
import os
import sys
import shutil
import tempfile


# ============================================================
#  НАСТРОЙКИ — МЕНЯЙ ТОЛЬКО ЭТИ ДВА ЗНАЧЕНИЯ
# ============================================================

# 1) Дата и время СОЗДАНИЯ документа (в твоём ЛОКАЛЬНОМ времени ПК).
#    Формат: "ГГГГ-ММ-ДД ЧЧ:ММ:СС"
#    Пример: "2026-05-18 09:15:00"  =  18 мая 2026 года, 09:15:00 по твоему времени
CREATED_DATE = "2026-05-18 09:15:00"

# 2) Общее ВРЕМЯ ПРАВКИ документа в минутах.
#    Примеры:  45 = 45 мин,  90 = 1ч 30мин,  180 = 3 часа
TOTAL_TIME_MINUTES = 120

# ============================================================
#  ОСТАЛЬНОЕ — КАК В ИСХОДНОМ СКРИПТЕ, МЕНЯТЬ НЕ НУЖНО
# ============================================================

AUTHOR = "Алексей Крушельницкий"

# Папка с .docx файлами (по умолчанию — папка со скриптом)
FOLDER_PATH = os.path.dirname(os.path.abspath(__file__))

# True  — заменяет оригинальные файлы
# False — создаёт копии с суффиксом "_modified"
REPLACE_ORIGINAL = True

# ============================================================


def parse_local_datetime(s):
    """
    Парсит строку 'ГГГГ-ММ-ДД ЧЧ:ММ:СС' как ЛОКАЛЬНОЕ время ПК
    и возвращает datetime с правильной таймзоной (локальная зона ПК).
    """
    s = s.strip()
    # Поддерживаем варианты: с секундами и без
    fmts = ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%dT%H:%M")
    dt = None
    for fmt in fmts:
        try:
            dt = datetime.strptime(s, fmt)
            break
        except ValueError:
            continue
    if dt is None:
        raise ValueError(
            f"Не удалось распознать дату: {s!r}. "
            f"Используй формат 'ГГГГ-ММ-ДД ЧЧ:ММ:СС', например '2026-05-18 09:15:00'."
        )
    # Привязываем к локальной таймзоне ПК
    local_tz = datetime.now().astimezone().tzinfo
    return dt.replace(tzinfo=local_tz)


def format_datetime_utc(dt):
    """Форматирует datetime в строку для Word (всегда UTC с Z)."""
    if dt.tzinfo is None:
        # Считаем как локальное время ПК
        dt = dt.replace(tzinfo=datetime.now().astimezone().tzinfo)
    dt_utc = dt.astimezone(timezone.utc)
    return dt_utc.strftime("%Y-%m-%dT%H:%M:%SZ")


def clean_element_text(root, xpath, ns):
    """Очищает текст элемента (делает пустым)."""
    el = root.find(xpath, ns)
    if el is not None:
        el.text = ""


def change_metadata(input_file, output_file,
                    created_date, modified_date, total_time, author):
    """Изменяет метаданные одного .docx файла."""

    print(f"\n📄 Обработка: {os.path.basename(input_file)}")
    print(f"   Дата создания (локально):  {created_date.strftime('%d.%m.%Y %H:%M:%S')} {created_date.tzname()}")
    print(f"   Дата создания (в файле):   {format_datetime_utc(created_date)}")
    print(f"   Дата изменения (локально): {modified_date.strftime('%d.%m.%Y %H:%M:%S')} {modified_date.tzname()}")
    print(f"   Дата изменения (в файле):  {format_datetime_utc(modified_date)}")
    print(f"   Время правки:              {total_time // 60}ч {total_time % 60}мин ({total_time} мин)")

    with zipfile.ZipFile(input_file, "r") as zin:
        with zipfile.ZipFile(output_file, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)

                # ===== core.xml =====
                if item.filename == "docProps/core.xml":
                    root = etree.fromstring(data)
                    ns = {
                        "dc": "http://purl.org/dc/elements/1.1/",
                        "dcterms": "http://purl.org/dc/terms/",
                        "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
                    }

                    # Автор
                    el = root.find(".//dc:creator", ns)
                    if el is not None:
                        el.text = author

                    # Последний изменивший
                    el = root.find(".//cp:lastModifiedBy", ns)
                    if el is not None:
                        el.text = author

                    # Дата создания
                    el = root.find(".//dcterms:created", ns)
                    if el is not None:
                        el.text = format_datetime_utc(created_date)

                    # Дата изменения
                    el = root.find(".//dcterms:modified", ns)
                    if el is not None:
                        el.text = format_datetime_utc(modified_date)

                    # ОЧИСТКА Примечания (description) — "generated by python-docx"
                    clean_element_text(root, ".//dc:description", ns)
                    # ОЧИСТКА Теги (keywords)
                    clean_element_text(root, ".//cp:keywords", ns)
                    # ОЧИСТКА Название (title)
                    clean_element_text(root, ".//dc:title", ns)
                    # ОЧИСТКА Тема (subject)
                    clean_element_text(root, ".//dc:subject", ns)
                    # ОЧИСТКА Категория (category)
                    clean_element_text(root, ".//cp:category", ns)

                    data = etree.tostring(
                        root, xml_declaration=True,
                        encoding="UTF-8", standalone=True
                    )

                # ===== app.xml =====
                elif item.filename == "docProps/app.xml":
                    root = etree.fromstring(data)
                    ns_app = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"

                    # Общее время правки
                    el = root.find(f"{{{ns_app}}}TotalTime")
                    if el is not None:
                        el.text = str(total_time)

                    # Очищаем компанию, менеджера и шаблон на всякий случай
                    for tag in ("Company", "Manager", "Template"):
                        el = root.find(f"{{{ns_app}}}{tag}")
                        if el is not None:
                            el.text = ""

                    data = etree.tostring(
                        root, xml_declaration=True,
                        encoding="UTF-8", standalone=True
                    )

                zout.writestr(item, data)


def validate_settings(created_date, modified_date, total_time):
    """Проверяет, что настройки заданы корректно."""
    if total_time < 0:
        print("❌ TOTAL_TIME_MINUTES не может быть отрицательным.")
        sys.exit(1)

    if modified_date < created_date:
        print("⚠️  ВНИМАНИЕ: дата изменения раньше даты создания!")
        print(f"   Создание:   {created_date}")
        print(f"   Изменение:  {modified_date}")
        print("   (Дата изменения = текущее время ПК. Возможно, ты задал CREATED_DATE в будущем.)")
        answer = input("   Продолжить всё равно? (y/n): ").strip().lower()
        if answer != "y":
            print("Отменено пользователем.")
            sys.exit(0)


def process_folder(folder_path, replace_original=True):
    """Обрабатывает все .docx файлы в папке."""

    # 1) Парсим дату создания (локальное время ПК)
    try:
        created_date = parse_local_datetime(CREATED_DATE)
    except ValueError as e:
        print(f"❌ Ошибка в настройке CREATED_DATE: {e}")
        sys.exit(1)

    # 2) Дата изменения = текущее локальное время ПК
    modified_date = datetime.now().astimezone()

    # 3) Проверки
    validate_settings(created_date, modified_date, TOTAL_TIME_MINUTES)

    docx_files = [
        f for f in os.listdir(folder_path)
        if f.lower().endswith(".docx") and not f.startswith("~$")
    ]

    if not docx_files:
        print(f"❌ В папке нет .docx файлов: {folder_path}")
        return

    print("=" * 60)
    print(f"📁 Папка:               {folder_path}")
    print(f"📊 Найдено .docx:       {len(docx_files)}")
    print("-" * 60)
    print(f"👤 Автор:               {AUTHOR}")
    print(f"📅 Дата создания:       {created_date.strftime('%d.%m.%Y %H:%M:%S')} {created_date.tzname()}")
    print(f"📝 Дата изменения:      {modified_date.strftime('%d.%m.%Y %H:%M:%S')} {modified_date.tzname()} (сейчас)")
    print(f"⏱  Время правки:        {TOTAL_TIME_MINUTES // 60}ч {TOTAL_TIME_MINUTES % 60}мин")
    print("=" * 60)

    success_count = 0
    error_count = 0

    for filename in docx_files:
        input_path = os.path.join(folder_path, filename)

        try:
            if replace_original:
                tmp_fd, tmp_path = tempfile.mkstemp(suffix=".docx")
                os.close(tmp_fd)

                change_metadata(
                    input_path, tmp_path,
                    created_date, modified_date,
                    TOTAL_TIME_MINUTES, AUTHOR
                )

                shutil.move(tmp_path, input_path)
                print(f"   ✅ Сохранено: {filename}")
            else:
                name, ext = os.path.splitext(filename)
                output_path = os.path.join(folder_path, f"{name}_modified{ext}")
                change_metadata(
                    input_path, output_path,
                    created_date, modified_date,
                    TOTAL_TIME_MINUTES, AUTHOR
                )
                print(f"   ✅ Сохранено: {name}_modified{ext}")

            success_count += 1
        except Exception as e:
            print(f"   ❌ Ошибка при обработке {filename}: {e}")
            error_count += 1

    print("\n" + "=" * 60)
    print(f"🎉 Готово! Успешно: {success_count}, Ошибок: {error_count}")
    print("=" * 60)


if __name__ == "__main__":
    if not os.path.isdir(FOLDER_PATH):
        print(f"❌ Папка не найдена: {FOLDER_PATH}")
        input("Нажми Enter для выхода...")
        sys.exit(1)

    process_folder(FOLDER_PATH, replace_original=REPLACE_ORIGINAL)
    input("\nНажми Enter для выхода...")
