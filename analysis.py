"""
Скрипт автоматизированно обрабатывает листы "№1-Данные" и "№1-Товары"
и строит графики динамики продаж по каждому типу товара.

Логика подготовки данных совпадает с логикой аналитического отчета,
поэтому итоговые показатели скрипта и отчета идентичны.

Для начала необходимо создать папку data и положить туда файл с данными (ТЗ_Аналитик_e-com)

Запуск: python analysis.py
"""

from pathlib import Path

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import pandas as pd

FILE_NAME = 'e-com_data.xlsx'
SHEET_SALES = '№1-Данные'
SHEET_GOODS = '№1-Товары'
OUTPUT_DIR = Path('output')

COL_ART = 'Артикул'
COL_DAY = 'День №'
COL_REVENUE = 'Заказано на сумму'
COL_UNITS = 'Заказано товаров'
COL_VIEWS = 'Показы в поиске и каталоге'
COL_POSITION = 'Позиция в поиске и каталоге'
COL_INDEX = 'Индекс цен'
COL_STOCK = 'Остаток на конец периода'
COL_TYPE = 'Тип товара'

# В данных пропуск закодирован символом EN DASH (U+2013), а не дефисом
MISSING = '–'
FIGSIZE_PANELS = (11, 15)
FIGSIZE_SINGLE = (12, 6)
DPI = 130
GRID_COLOR = '#DDDDDD'


def find_source_file():
    candidates = [
        Path('data') / FILE_NAME,
        Path(FILE_NAME),
        Path(__file__).resolve().parent / FILE_NAME,
        Path(__file__).resolve().parent.parent / 'data' / FILE_NAME,
    ]

    for path in candidates:
        if path.exists():
            return path

    raise FileNotFoundError(
        f'Файл {FILE_NAME} не найден. Положите его в папку data/ '
        f'или рядом со скриптом.'
    )


def load_data(path):
    """Загружает данные и проверяет наличие необходимых листов"""
    with pd.ExcelFile(path) as xls:
        required = {SHEET_SALES, SHEET_GOODS}
        missing = required - set(xls.sheet_names)

        if missing:
            missing_list = ', '.join(sorted(missing))
            raise ValueError(f'В файле отсутствуют листы: {missing_list}')

        sales = pd.read_excel(xls, sheet_name=SHEET_SALES)
        goods = pd.read_excel(xls, sheet_name=SHEET_GOODS)

    return sales, goods


def clean_data(sales):
    """Очищает и агрегирует данные продаж"""
    sales = sales.copy()

    log = {'Исходных строк': len(sales)}

    # В справочнике артикулы могут содержать завершающий пробел
    sales[COL_ART] = sales[COL_ART].astype(str).str.strip()

    # Прочерк делает колонку текстовой и блокирует вычисления
    sales[COL_STOCK] = pd.to_numeric(sales[COL_STOCK], errors='coerce')
    sales[COL_INDEX] = sales[COL_INDEX].replace(MISSING, 'Без индекса')

    # Удаляются только полностью неинформативные записи
    inactive = (
        (sales[COL_REVENUE] == 0)
        & (sales[COL_UNITS] == 0)
        & (sales[COL_VIEWS] == 0)
        & (sales[COL_STOCK].isna())
    )

    log['Удалено строк без активности'] = int(inactive.sum())
    sales = sales[~inactive].copy()

    # Дубли пары "артикул + день" суммируются, не удаляются
    duplicates = sales.duplicated(subset=[COL_ART, COL_DAY], keep=False)
    log['Строк в дублирующихся парах'] = int(duplicates.sum())

    # Сортировка нужна, чтобы атрибуты 'first' брались из записи с максимальной выручкой
    sales = sales.sort_values(COL_REVENUE, ascending=False)

    cleaned = (
        sales.groupby([COL_ART, COL_DAY])
        .agg(
            Выручка=(COL_REVENUE, 'sum'),
            Штуки=(COL_UNITS, 'sum'),
            Показы=(COL_VIEWS, 'sum'),
            Позиция=(COL_POSITION, 'first'),
            Индекс_цен=(COL_INDEX, 'first'),
            Остаток=(COL_STOCK, 'max'),
        )
        .reset_index()
    )

    log['Свернуто дублирующих строк'] = len(sales) - len(cleaned)
    log['Осталось строк'] = len(cleaned)

    print('--- Журнал подготовки данных ---')
    for key, value in log.items():
        print(f'{key}: {value:,}'.replace(',', ' '))

    return cleaned


def merge_goods(cleaned, goods):
    """Объединяет продажи со справочником товаров"""
    goods = goods.copy()
    goods[COL_ART] = goods[COL_ART].astype(str).str.strip()

    if goods[COL_ART].duplicated().any():
        duplicates = goods.loc[goods[COL_ART].duplicated(), COL_ART].unique()
        duplicates_list = ', '.join(map(str, duplicates))
        raise ValueError(
            f'В справочнике товаров найдены дубли артикулов: {duplicates_list}'
        )

    merged = cleaned.merge(goods, on=COL_ART, how='left')
    merged = merged.rename(columns={COL_TYPE: 'Тип'})

    unmatched = int(merged['Тип'].isna().sum())
    print(f'Строк без определенного типа товара: {unmatched}')

    if unmatched:
        raise ValueError('Объединение со справочником выполнено некорректно.')

    return merged


def prepare_daily_dynamics(merged):
    """Готовит дневную динамику по типам товаров"""
    return (
        merged.groupby(['Тип', COL_DAY])
        .agg(Выручка=('Выручка', 'sum'), Штуки=('Штуки', 'sum'))
        .reset_index()
    )


def plot_panels(daily, metric, ylabel, title, filename):
    """Строит отдельную панель для каждого типа товара"""
    types = sorted(daily['Тип'].unique())

    fig, axes = plt.subplots(
        len(types),
        1,
        figsize=FIGSIZE_PANELS,
        sharex=True,
        squeeze=False,
    )

    axes = axes.flatten()

    for ax, name in zip(axes, types):
        part = daily[daily['Тип'] == name].sort_values(COL_DAY)

        ax.plot(part[COL_DAY], part[metric], marker='o', markersize=4)
        ax.set_title(name, fontsize=11, loc='left')
        ax.set_ylabel(ylabel, fontsize=10)
        ax.grid(color=GRID_COLOR, linewidth=0.7)
        ax.set_axisbelow(True)

    axes[-1].set_xlabel('День', fontsize=10)

    fig.suptitle(title, fontsize=14)
    fig.tight_layout()
    fig.savefig(OUTPUT_DIR / filename, dpi=DPI)
    plt.close(fig)


def plot_combined(daily, metric, ylabel, title, filename):
    """Строит общий график по всем типам товаров"""
    fig, ax = plt.subplots(figsize=FIGSIZE_SINGLE)

    for name, part in daily.groupby('Тип'):
        part = part.sort_values(COL_DAY)
        ax.plot(part[COL_DAY], part[metric], marker='o', markersize=3, label=name)

    ax.set_title(title, fontsize=13)
    ax.set_xlabel('День', fontsize=10)
    ax.set_ylabel(ylabel, fontsize=10)
    ax.grid(color=GRID_COLOR, linewidth=0.7)
    ax.set_axisbelow(True)
    ax.legend(frameon=False, fontsize=9)

    fig.tight_layout()
    fig.savefig(OUTPUT_DIR / filename, dpi=DPI)
    plt.close(fig)


def create_visualizations(daily):
    """Создает все графики"""
    plot_panels(
        daily,
        'Выручка',
        'Выручка, руб.',
        'Динамика выручки по каждому типу товара',
        'dynamics_revenue_by_type.png',
    )

    plot_combined(
        daily,
        'Выручка',
        'Выручка, руб.',
        'Динамика выручки по типам товара',
        'dynamics_revenue_all_types.png',
    )

    plot_panels(
        daily,
        'Штуки',
        'Продано, ед.',
        'Динамика продаж в единицах по каждому типу товара',
        'dynamics_units_by_type.png',
    )

    plot_combined(
        daily,
        'Штуки',
        'Продано, ед.',
        'Динамика продаж в единицах по типам товара',
        'dynamics_units_all_types.png',
    )


def print_summary(merged):
    """Выводит контрольные показатели для сверки с отчетом"""
    summary = (
        merged.groupby('Тип')
        .agg(
            SKU=('Артикул', 'nunique'),
            Выручка=('Выручка', 'sum'),
            Штуки=('Штуки', 'sum'),
        )
        .sort_values('Выручка', ascending=False)
    )

    print('\n--- Контрольные показатели ---')
    print(summary.to_string())

    print(f"\nВыручка всего: {merged['Выручка'].sum():,}".replace(',', ' '))
    print(f"Продано единиц: {merged['Штуки'].sum():,}".replace(',', ' '))
    print(f"SKU: {merged['Артикул'].nunique()}")


def main():
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    source = find_source_file()
    sales, goods = load_data(source)

    cleaned = clean_data(sales)
    merged = merge_goods(cleaned, goods)
    daily = prepare_daily_dynamics(merged)

    create_visualizations(daily)

    merged.to_csv(
        OUTPUT_DIR / 'data_clean.csv',
        index=False,
        encoding='utf-8-sig',
    )

    print_summary(merged)
    print(f'\nРезультаты сохранены в папку {OUTPUT_DIR}/')


if __name__ == '__main__':
    main()