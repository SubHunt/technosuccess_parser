#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Утилиты для работы с результатами парсинга
"""

import pandas as pd
import os
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment


def analyze_results(excel_file='technosuccess_catalog.xlsx'):
    """Анализ результатов парсинга"""
    if not os.path.exists(excel_file):
        print(f"Файл {excel_file} не найден")
        return

    # Загружаем данные
    df = pd.read_excel(excel_file)

    print("=" * 50)
    print("АНАЛИЗ РЕЗУЛЬТАТОВ ПАРСИНГА")
    print("=" * 50)

    print(f"\nВсего товаров: {len(df)}")
    print(f"Всего колонок: {len(df.columns)}")

    # Анализ по категориям
    if 'Категория' in df.columns:
        print("\n📊 Товары по категориям:")
        category_counts = df['Категория'].value_counts()
        for cat, count in category_counts.items():
            print(f"  - {cat}: {count} шт.")

    # Анализ по подкатегориям
    if 'Подкатегория' in df.columns:
        print("\n📊 Товары по подкатегориям:")
        subcat_counts = df['Подкатегория'].value_counts()
        for subcat, count in subcat_counts.head(10).items():
            if subcat:
                print(f"  - {subcat}: {count} шт.")

    # Проверка заполненности основных полей
    print("\n✅ Заполненность полей:")
    important_fields = ['Наименование', 'Артикул (КОД)', 'Описание (текст)']
    for field in important_fields:
        if field in df.columns:
            filled = df[field].notna().sum()
            percent = (filled / len(df)) * 100
            print(f"  - {field}: {filled}/{len(df)} ({percent:.1f}%)")

    # Количество характеристик
    char_columns = [
        col for col in df.columns if col.startswith('Характеристика:')]
    print(f"\n📝 Найдено уникальных характеристик: {len(char_columns)}")
    if char_columns:
        print("   Примеры характеристик:")
        for char in char_columns[:5]:
            print(f"  - {char}")

    # Проверка изображений
    image_columns = [col for col in df.columns if 'фото' in col.lower()]
    print(f"\n🖼️  Колонок с изображениями: {len(image_columns)}")

    if image_columns:
        main_image = 'Ссылка на детальное фото'
        if main_image in df.columns:
            has_image = df[main_image].notna().sum()
            print(
                f"   Товаров с изображениями: {has_image}/{len(df)} ({(has_image/len(df)*100):.1f}%)")

    print("\n" + "=" * 50)


def add_formatting(excel_file='technosuccess_catalog.xlsx'):
    """Добавление форматирования к Excel файлу"""
    if not os.path.exists(excel_file):
        print(f"Файл {excel_file} не найден")
        return

    print("Добавление форматирования...")

    wb = load_workbook(excel_file)
    ws = wb.active

    # Форматирование заголовков
    header_fill = PatternFill(start_color="366092",
                              end_color="366092", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(
            horizontal='center', vertical='center', wrap_text=True)

    # Выравнивание для всех ячеек
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row:
            cell.alignment = Alignment(vertical='top', wrap_text=True)

    # Закрепляем первую строку
    ws.freeze_panes = 'A2'

    # Автофильтр
    ws.auto_filter.ref = ws.dimensions

    # Сохраняем
    formatted_file = excel_file.replace('.xlsx', '_formatted.xlsx')
    wb.save(formatted_file)
    print(f"Форматированный файл сохранен: {formatted_file}")


def export_to_csv(excel_file='technosuccess_catalog.xlsx'):
    """Экспорт в CSV"""
    if not os.path.exists(excel_file):
        print(f"Файл {excel_file} не найден")
        return

    df = pd.read_excel(excel_file)
    csv_file = excel_file.replace('.xlsx', '.csv')
    df.to_csv(csv_file, index=False, encoding='utf-8-sig')
    print(f"CSV файл сохранен: {csv_file}")


def filter_by_category(excel_file='technosuccess_catalog.xlsx', category_name=''):
    """Фильтрация по категории"""
    if not os.path.exists(excel_file):
        print(f"Файл {excel_file} не найден")
        return

    df = pd.read_excel(excel_file)

    if 'Категория' not in df.columns:
        print("Колонка 'Категория' не найдена")
        return

    filtered = df[df['Категория'].str.contains(
        category_name, case=False, na=False)]

    if len(filtered) == 0:
        print(f"Товары с категорией '{category_name}' не найдены")
        return

    output_file = f"category_{category_name.replace(' ', '_')}.xlsx"
    filtered.to_excel(output_file, index=False)
    print(f"Отфильтровано товаров: {len(filtered)}")
    print(f"Сохранено в: {output_file}")


def check_duplicates(excel_file='technosuccess_catalog.xlsx'):
    """Проверка на дубликаты"""
    if not os.path.exists(excel_file):
        print(f"Файл {excel_file} не найден")
        return

    df = pd.read_excel(excel_file)

    print("\n🔍 Проверка дубликатов:")

    # По артикулу
    if 'Артикул (КОД)' in df.columns:
        duplicates = df[df.duplicated(subset=['Артикул (КОД)'], keep=False)]
        if len(duplicates) > 0:
            print(
                f"  ⚠️  Найдено {len(duplicates)} товаров с дублирующимися артикулами")
            print("  Артикулы-дубликаты:",
                  duplicates['Артикул (КОД)'].unique()[:10])
        else:
            print("  ✅ Дубликатов по артикулу не найдено")

    # По URL
    if 'URL товара' in df.columns:
        url_duplicates = df[df.duplicated(subset=['URL товара'], keep=False)]
        if len(url_duplicates) > 0:
            print(
                f"  ⚠️  Найдено {len(url_duplicates)} товаров с дублирующимися URL")
        else:
            print("  ✅ Дубликатов по URL не найдено")


def main():
    """Главная функция"""
    import sys

    if len(sys.argv) < 2:
        print("Использование:")
        print(
            "  python utils.py analyze [файл.xlsx]        - Анализ результатов")
        print(
            "  python utils.py format [файл.xlsx]         - Добавить форматирование")
        print("  python utils.py csv [файл.xlsx]            - Экспорт в CSV")
        print(
            "  python utils.py filter [файл.xlsx] [категория] - Фильтр по категории")
        print(
            "  python utils.py duplicates [файл.xlsx]     - Проверка дубликатов")
        return

    command = sys.argv[1]
    excel_file = sys.argv[2] if len(
        sys.argv) > 2 else 'technosuccess_catalog.xlsx'

    if command == 'analyze':
        analyze_results(excel_file)
    elif command == 'format':
        add_formatting(excel_file)
    elif command == 'csv':
        export_to_csv(excel_file)
    elif command == 'filter':
        if len(sys.argv) < 4:
            print("Укажите название категории")
            return
        category = sys.argv[3]
        filter_by_category(excel_file, category)
    elif command == 'duplicates':
        check_duplicates(excel_file)
    else:
        print(f"Неизвестная команда: {command}")


if __name__ == "__main__":
    main()
