# -*- coding: utf-8 -*-
"""
Скрипт для изменения метаданных .docx файлов.

При запуске скрипт ИНТЕРАКТИВНО спрашивает у пользователя:
  1) Дату и время создания документа (в локальном времени ПК)
  2) Общее время правки документа (в минутах или в формате "Хч Ймин")

Дата последнего редактирования берётся автоматически из текущего времени ПК.
Автор и логика очистки полей — как в исходном скрипте.
"""

import zipfile
from lxml import etree
from datetime import datetime, timezone
import os
import re
import sys
import shutil
import tempfile


# ============================================================
#  ПОСТОЯННЫЕ НАСТРОЙКИ (как в исходном скрипте)
# ============================================================

AUTHOR = "Алексей Крушельницкий"

# Папка с .docx файлами (по умолчанию — папка со скриптом)
FOLDER_PATH = os.path.dirname(os.path.abspath(__file__))

# True  — заменяет оригинальные файлы
# False — создаёт копии с суффиксом "_modified"
REPLACE_ORIGINAL = True

# ============================================================


# ------------------------------------------------------------
#  Функции работы с датой/временем
# ------------------------------------------------------------

def parse_local_datetime(s):
    """
    Парсит строку как ЛОКАЛЬНОЕ время ПК и возвращает datetime
    с правильной таймзоной (локальная зона ПК).
    Поддерживаются форматы:
      ГГГГ-ММ-ДД ЧЧ:ММ:СС
      ГГГГ-ММ-ДД ЧЧ:ММ
      ДД.ММ.ГГГГ ЧЧ:ММ:СС
      ДД.ММ.ГГГГ ЧЧ:ММ
    """
    s = s.strip()
    fmts = (
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d %H:%M",
        "%Y-%m-%dT%H:%M:%S",
        "%Y-%m-%dT%H:%M",
        "%d.%m.%Y %H:%M:%S",
        "%d.%m.%Y %H:%M",
    )
    dt = None
    for fmt in fmts:
        try:
            dt = datetime.strptime(s, fmt)
            break
        except ValueError:
            continue
    if dt is None:
        raise ValueError(
            f"Не удалось распознать дату: {s!r}.\n"
            f"   Допустимые форматы:\n"
            f"     2026-05-18 09:15:00\n"
            f"     2026-05-18 09:15\n"
            f"     18.05.2026 09:15:00\n"
            f"     18.05.2026 09:15"
        )
    local_tz = datetime.now().astimezone().tzinfo
    return dt.replace(tzinfo=local_tz)


def parse_total_time(s):
    """
    Парсит общее время правки.
    Поддерживаются форматы:
      "120"          -> 120 минут
      "2ч"           -> 120 минут
      "2ч 30мин"     -> 150 минут
      "1h 30m"       -> 90 минут
      "2:30"         -> 150 минут (часы:минуты)
    Возвращает целое число минут.
    """
    s = s.strip().lower().replace(",", ".")

    if not s:
        raise ValueError("Пустое значение времени правки.")

    # Формат "Ч:М"
    if ":" in s and not re.search(r"[a-zа-я]", s):
        parts = s.split(":")
        if len(parts) != 2:
            raise ValueError(f"Неверный формат времени: {s!r}")
        try:
            h = int(parts[0])
            m = int(parts[1])
        except ValueError:
            raise ValueError(f"Неверный формат времени: {s!r}")
        return h * 60 + m

    # Просто число — это минуты
    if re.fullmatch(r"\d+", s):
        return int(s)

    # Формат "Xч Yмин" / "Xh Ym"
    hours = 0
    minutes = 0
    h_match = re.search(r"(\d+)\s*(?:ч|час|часа|часов|h|hr|hour|hours)\b", s)
    m_match = re.search(r"(\d+)\s*(?:м|мин|минут|минуты|m|min|minutes)\b", s)

    if h_match:
        hours = int(h_match.group(1))
    if m_match:
        minutes = int(m_match.group(1))

    if not h_match and not m_match:
        raise ValueError(
            f"Не удалось распознать время правки: {s!r}.\n"
            f"   Примеры допустимых форматов:\n"
            f"     120        — 120 минут\n"
            f"     2ч 30мин   — 2 часа 30 минут\n"
            f"     1h 30m     — 1 час 30 минут\n"
            f"     2:30       — 2 часа 30 минут"
        )

    total = hours * 60 + minutes
    if total < 0:
        raise ValueError("Время правки не может быть отрицательным.")
    return total


def format_datetime_utc(dt):
    """Форматирует datetime в строку для Word (всегда UTC с Z)."""
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=datetime.now().astimezone().tzinfo)
    dt_utc = dt.astimezone(timezone.utc)
    return dt_utc.strftime("%Y-%m-%dT%H:%M:%SZ")


# ------------------------------------------------------------
#  Интерактивный ввод
# ------------------------------------------------------------

def ask_created_date():
    """Спрашивает у пользователя дату создания документа."""
    print("\n" + "─" * 60)
    print("📅 Введи ДАТУ И ВРЕМЯ СОЗДАНИЯ документа")
    print("   (в твоём локальном времени ПК)")
    print("   Примеры:")
    print("     2026-05-18 09:15:00")
    print("     2026-05-18 09:15")
    print("     18.05.2026 09:15")
    print("─" * 60)
    while True:
        s = input("Дата создания: ").strip()
        if not s:
            print("   ⚠️  Пустой ввод. Попробуй ещё раз.")
            continue
        try:
            return parse_local_datetime(s)
        except ValueError as e:
            print(f"   ❌ {e}")


def ask_total_time():
    """Спрашивает у пользователя общее время правки."""
    print("\n" + "─" * 60)
    print("⏱  Введи ОБЩЕЕ ВРЕМЯ ПРАВКИ документа")
    print("   Примеры:")
    print("     120        — 120 минут")
    print("     2ч 30мин   — 2 часа 30 минут")
    print("     1h 30m     — 1 час 30 минут")
    print("     2:30       — 2 часа 30 минут")
    print("─" * 60)
    while True:
        s = input("Время правки: ").strip()
        if not s:
            print("   ⚠️  Пустой ввод. Попробуй ещё раз.")
            continue
        try:
            return parse_total_time(s)
        except ValueError as e:
            print(f"   ❌ {e}")


# ------------------------------------------------------------
#  Основная логика изменения метаданных
# ------------------------------------------------------------

def clean_element_text(root, xpath, ns):
    """Очищает текст элемента (делает пустым)."""
    el = root.find(xpath, ns)
    if el is not None:
        el.text = ""


def change_metadata(input_file, output_file,
                    created_date, modified_date, total_time, author):
    """Изменяет метаданные одного .docx файла."""

    print(f"\n📄 Обработка: {os.path.basename(input_file)}")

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

                    # ОЧИСТКА полей
                    clean_element_text(root, ".//dc:description", ns)
                    clean_element_text(root, ".//cp:keywords", ns)
                    clean_element_text(root, ".//dc:title", ns)
                    clean_element_text(root, ".//dc:subject", ns)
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

                    # Очищаем компанию, менеджера и шаблон
                    for tag in ("Company", "Manager", "Template"):
                        el = root.find(f"{{{ns_app}}}{tag}")
                        if el is not None:
                            el.text = ""

                    data = etree.tostring(
                        root, xml_declaration=True,
                        encoding="UTF-8", standalone=True
                    )

                zout.writestr(item, data)


def process_folder(folder_path, created_date, modified_date, total_time,
                   replace_original=True):
    """Обрабатывает все .docx файлы в папке."""

    docx_files = [
        f for f in os.listdir(folder_path)
        if f.lower().endswith(".docx") and not f.startswith("~$")
    ]

    if not docx_files:
        print(f"\n❌ В папке нет .docx файлов: {folder_path}")
        return

    print("\n" + "=" * 60)
    print(f"📁 Папка:               {folder_path}")
    print(f"📊 Найдено .docx:       {len(docx_files)}")
    print("-" * 60)
    print(f"👤 Автор:               {AUTHOR}")
    print(f"📅 Дата создания:       {created_date.strftime('%d.%m.%Y %H:%M:%S')} {created_date.tzname()}")
    print(f"📝 Дата изменения:      {modified_date.strftime('%d.%m.%Y %H:%M:%S')} {modified_date.tzname()} (сейчас)")
    print(f"⏱  Время правки:        {total_time // 60}ч {total_time % 60}мин ({total_time} мин)")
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
                    total_time, AUTHOR
                )

                shutil.move(tmp_path, input_path)
                print(f"   ✅ Сохранено: {filename}")
            else:
                name, ext = os.path.splitext(filename)
                output_path = os.path.join(folder_path, f"{name}_modified{ext}")
                change_metadata(
                    input_path, output_path,
                    created_date, modified_date,
                    total_time, AUTHOR
                )
                print(f"   ✅ Сохранено: {name}_modified{ext}")

            success_count += 1
        except Exception as e:
            print(f"   ❌ Ошибка при обработке {filename}: {e}")
            error_count += 1

    print("\n" + "=" * 60)
    print(f"🎉 Готово! Успешно: {success_count}, Ошибок: {error_count}")
    print("=" * 60)


# ------------------------------------------------------------
#  Точка входа
# ------------------------------------------------------------

if __name__ == "__main__":
    if not os.path.isdir(FOLDER_PATH):
        print(f"❌ Папка не найдена: {FOLDER_PATH}")
        input("Нажми Enter для выхода...")
        sys.exit(1)

    print("=" * 60)
    print(" ИЗМЕНЕНИЕ МЕТАДАННЫХ .DOCX ФАЙЛОВ")
    print("=" * 60)
    print(f" Папка обработки: {FOLDER_PATH}")

    # Спрашиваем пользователя
    created_date = ask_created_date()
    total_time = ask_total_time()

    # Дата изменения = текущее локальное время ПК
    modified_date = datetime.now().astimezone()

    # Подтверждение
    print("\n" + "─" * 60)
    print("Будут применены настройки:")
    print(f"   📅 Дата создания:    {created_date.strftime('%d.%m.%Y %H:%M:%S')} {created_date.tzname()}")
    print(f"   📝 Дата изменения:   {modified_date.strftime('%d.%m.%Y %H:%M:%S')} {modified_date.tzname()} (текущее время ПК)")
    print(f"   ⏱  Время правки:     {total_time // 60}ч {total_time % 60}мин ({total_time} мин)")
    print(f"   👤 Автор:            {AUTHOR}")
    print("─" * 60)

    if modified_date < created_date:
        print("⚠️  ВНИМАНИЕ: дата создания позже текущего времени ПК!")
        print("   Это значит, что 'дата изменения' окажется раньше 'даты создания'.")

    answer = input("Продолжить? (Y/n): ").strip().lower()
    if answer in ("n", "no", "н", "нет"):
        print("Отменено пользователем.")
        input("Нажми Enter для выхода...")
        sys.exit(0)

    process_folder(
        FOLDER_PATH,
        created_date=created_date,
        modified_date=modified_date,
        total_time=total_time,
        replace_original=REPLACE_ORIGINAL,
    )
    input("\nНажми Enter для выхода...")
