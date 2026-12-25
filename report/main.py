"""Анализ динамики финансовых показателей организации за 2021–2025 гг.

Библиотеки: pandas, numpy, matplotlib, seaborn, openpyxl, python-docx
Установка:  pip install pandas numpy matplotlib seaborn openpyxl python-docx
Запуск:     python financial_analysis.py
Результат:  расчёты на экране, графики PNG и отчёт report.docx
"""
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import seaborn as sns
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

# ===== ЗАПОЛНИТЬ =====
ORG_NAME = "АКЦИОНЕРНОЕ ОБЩЕСТВО 'АРХАНГЕЛЬСКИЙ ЛИКЕРО-ВОДОЧНЫЙ ЗАВОД', 2900000293"
ORG_REASON = "Интересно изучить локальный бизнес региона"
UNITS = "тыс. руб."
FILE = "../2025-2021.xlsx"

YEARS = ["2025", "2024", "2023", "2022", "2021"]
YEAR_COLS = list(range(2, 7))    # значения на конец года
AVG_COLS = list(range(8, 13))    # средние значения (лист баланса)


# ===== 1. ЗАГРУЗКА И ОЧИСТКА ДАННЫХ =====
def load(sheet):
    """Читает лист, приводит числа к float, отрицательные значения в скобках - со знаком минус."""
    df = pd.read_excel(FILE, sheet_name=sheet)
    missing = []
    for i in range(2, df.shape[1]):
        raw = df.iloc[:, i]
        text = raw.astype(str).str.strip()
        negative = text.str.match(r"^\(.*\)$")
        num = pd.to_numeric(
            text.str.replace(r"[\s\xa0()]", "", regex=True).str.replace(",", ".", regex=False),
            errors="coerce",
        )
        if i in YEAR_COLS:   # пропуски считаем только в годовых столбцах
            missing += [str(df.iloc[k, 0]) for k in np.where(num.isna())[0]]
        num = num.fillna(0)
        df.isetitem(i, num.where(~negative, -num.abs()).astype(float))
    df.isetitem(0, df.iloc[:, 0].astype(str).str.replace("\xa0", " ").str.split().str.join(" "))
    return df, sorted(set(missing))


bal, missing_bal = load("Лист1")
pl, missing_pl = load("Лист2")


def find(df, name):
    """Номера строк с заданным названием."""
    return np.where(df.iloc[:, 0].str.lower() == name.lower())[0]


def row(df, name, cols=YEAR_COLS, position=None, required=True):
    positions = find(df, name) if position is None else [position]
    if len(positions) == 0:
        if required:
            raise KeyError(f"Не найдена строка «{name}»")
        return pd.Series(0.0, index=YEARS)
    return pd.Series(df.iloc[positions[0], cols].to_numpy(dtype=float), index=YEARS).sort_index()


def b(name):
    return row(bal, name)


def avg(name):
    return row(bal, name, AVG_COLS)


def p(name, required=True):
    return row(pl, name, required=required)


def div(x, y):
    return x / y.replace(0, np.nan)


def short_investments():
    """Стр. 1240: строка «Финансовые вложения» только из раздела II (без долгосрочных, стр. 1170)."""
    start = find(bal, "Итого по разделу I")[0]
    end = find(bal, "Итого по разделу II")[0]
    inside = [i for i in find(bal, "Финансовые вложения") if start < i < end]
    if not inside:
        print("Внимание: краткосрочные финансовые вложения не найдены, приняты равными 0")
        return pd.Series(0.0, index=sorted(YEARS))
    return row(bal, "Финансовые вложения", position=inside[0])


# ===== 2. РАСЧЁТ ПОКАЗАТЕЛЕЙ =====
cash = b("Денежные средства и денежные эквиваленты") + short_investments()
receivables = b("Дебиторская задолженность")   # вся стр. 1230 (долгосрочная часть не выделена)
A1 = cash
A2 = receivables + b("Прочие оборотные активы")
A3 = b("Запасы") + b("Налог на добавленную стоимость по приобретенным ценностям")
A4 = b("Итого по разделу I")

current = b("Итого по разделу II")
equity = b("Итого по разделу III")
long_term = b("Итого по разделу IV")
short = b("Итого по разделу V")
total = b("БАЛАНС (актив)")
borrowed = total - equity

revenue = p("Выручка")
cost = p("Себестоимость продаж").abs()
full_cost = (cost + p("Коммерческие расходы", False).abs()
             + p("Управленческие расходы", False).abs())
sales_profit = p("Прибыль (убыток) от продаж")
net_profit = p("Чистая прибыль (убыток)")
ebt_rows = pl.iloc[:, 0][pl.iloc[:, 0].str.contains("до налогообложения", case=False)]
if ebt_rows.empty:
    raise KeyError("Не найдена прибыль до налогообложения")
ebt = p(ebt_rows.iloc[0])

avg_assets = avg("БАЛАНС (актив)")
avg_equity = avg("Итого по разделу III")
avg_receivables = avg("Дебиторская задолженность")
avg_payables = avg("Кредиторская задолженность").abs()
avg_stocks = avg("Запасы")

# Каждый коэффициент: название -> (числитель, знаменатель, название числителя, название знаменателя, множитель)
ratios = {
    "Ликвидность и платежеспособность": {
        "Коэффициент абсолютной ликвидности": (cash, short, "денежные средства и краткосрочные вложения", "краткосрочные обязательства", 1),
        "Коэффициент быстрой ликвидности": (cash + receivables, short, "ликвидные активы с дебиторской задолженностью", "краткосрочные обязательства", 1),
        "Коэффициент текущей ликвидности": (current, short, "оборотные активы", "краткосрочные обязательства", 1),
    },
    "Финансовая устойчивость": {
        "Коэффициент автономии": (equity, total, "собственный капитал", "валюта баланса", 1),
        "Коэффициент финансового рычага": (borrowed, equity, "заемный капитал", "собственный капитал", 1),
        "Коэффициент обеспеченности собственными оборотными средствами": (equity - A4, current, "собственные оборотные средства", "оборотные активы", 1),
        "Коэффициент долгосрочной финансовой независимости": (equity + long_term, total, "собственный капитал и долгосрочные обязательства", "валюта баланса", 1),
    },
    "Деловая активность (оборачиваемость)": {
        "Оборачиваемость дебиторской задолженности": (revenue, avg_receivables, "выручка", "средняя дебиторская задолженность", 1),
        "Оборачиваемость кредиторской задолженности": (cost, avg_payables, "себестоимость", "средняя кредиторская задолженность", 1),
        "Оборачиваемость запасов": (cost, avg_stocks, "себестоимость", "средние запасы", 1),
        "Оборачиваемость активов": (revenue, avg_assets, "выручка", "средняя стоимость активов", 1),
    },
    "Рентабельность": {
        "Рентабельность продаж (ROS), %": (net_profit, revenue, "чистая прибыль", "выручка", 100),
        "Рентабельность активов (ROA), %": (net_profit, avg_assets, "чистая прибыль", "средняя стоимость активов", 100),
        "Рентабельность собственного капитала (ROE), %": (net_profit, avg_equity, "чистая прибыль", "средний собственный капитал", 100),
        "Рентабельность продукции, %": (sales_profit, full_cost, "прибыль от продаж", "полная себестоимость", 100),
    },
}
results = {group: pd.DataFrame({name: div(v[0], v[1]) * v[4] for name, v in items.items()})
           for group, items in ratios.items()}

property_abs = pd.DataFrame({
    "Внеоборотные активы": A4, "Оборотные активы": current,
    "Собственный капитал": equity, "Долгосрочные обязательства": long_term,
    "Краткосрочные обязательства": short, "Валюта баланса": total,
})
assets_share = pd.DataFrame({"Внеоборотные активы": A4, "Оборотные активы": current}).div(total, axis=0) * 100
liab_share = pd.DataFrame({"Собственный капитал": equity, "Долгосрочные обязательства": long_term,
                           "Краткосрочные обязательства": short}).div(total, axis=0) * 100
liquidity_groups = pd.DataFrame({"А1": A1, "А2": A2, "А3": A3, "А4": A4})
profits = pd.DataFrame({
    "Валовая прибыль": revenue - cost, "Прибыль от продаж": sales_profit,
    "Прибыль до налогообложения": ebt, "Чистая прибыль": net_profit,
})

# Нормативы, указанные в задании (пунктирные линии на графиках)
TARGETS = {"Коэффициент текущей ликвидности": (1.5, 2.0), "Коэффициент автономии": (0.5,)}

MEANING = {   # что означает рост / снижение показателя
    "Коэффициент абсолютной ликвидности": ("большая часть краткосрочных долгов может быть погашена немедленно", "возможности немедленного погашения долгов сократились"),
    "Коэффициент быстрой ликвидности": ("способность покрывать долги ликвидными активами повысилась", "способность покрывать долги ликвидными активами снизилась"),
    "Коэффициент текущей ликвидности": ("общая платежеспособность улучшилась", "общая платежеспособность ухудшилась"),
    "Коэффициент автономии": ("зависимость от заемных средств уменьшилась", "зависимость от заемных средств увеличилась"),
    "Коэффициент финансового рычага": ("на рубль собственного капитала приходится больше заемных средств", "на рубль собственного капитала приходится меньше заемных средств"),
    "Коэффициент обеспеченности собственными оборотными средствами": ("оборотные активы в большей степени финансируются собственным капиталом", "участие собственного капитала в финансировании оборотных активов сократилось"),
    "Коэффициент долгосрочной финансовой независимости": ("доля устойчивых источников финансирования выросла", "доля устойчивых источников финансирования сократилась"),
    "Оборачиваемость дебиторской задолженности": ("покупатели стали быстрее погашать долги", "покупатели стали медленнее погашать долги"),
    "Оборачиваемость кредиторской задолженности": ("расчеты с поставщиками ускорились", "расчеты с поставщиками замедлились"),
    "Оборачиваемость запасов": ("запасы реализуются быстрее", "запасы реализуются медленнее"),
    "Оборачиваемость активов": ("отдача от активов повысилась", "отдача от активов снизилась"),
    "Рентабельность продаж (ROS), %": ("доля прибыли в выручке увеличилась", "доля прибыли в выручке сократилась"),
    "Рентабельность активов (ROA), %": ("эффективность использования активов повысилась", "эффективность использования активов снизилась"),
    "Рентабельность собственного капитала (ROE), %": ("отдача на средства собственников выросла", "отдача на средства собственников сократилась"),
    "Рентабельность продукции, %": ("окупаемость затрат на производство и продажу повысилась", "окупаемость затрат на производство и продажу снизилась"),
}


# ===== 3. ИНТЕРПРЕТАЦИЯ =====
def fmt(x, digits=2):
    return "–" if pd.isna(x) else f"{x:,.{digits}f}".replace(",", " ").replace(".", ",")


def growth(first, last):
    """Темп прироста, %. Не рассчитывается при нулевой или отрицательной базе."""
    return (last / first - 1) * 100 if first > 0 else np.nan


def describe(name, s, digits=2):
    """Динамика одного показателя: значения, тренд, темп прироста, экстремумы."""
    s = s.dropna()
    if len(s) < 2:
        return f"{name}: данных недостаточно для оценки динамики."
    first, last, steps = s.iloc[0], s.iloc[-1], s.diff().dropna()
    if (steps > 0).all():
        trend = "показатель рос в каждом периоде"
    elif (steps < 0).all():
        trend = "показатель снижался в каждом периоде"
    elif (steps == 0).all():
        trend = "показатель не изменялся"
    else:
        trend = "динамика была неравномерной"
    text = (f"{name}: значение изменилось с {fmt(first, digits)} в {s.index[0]} г. "
            f"до {fmt(last, digits)} в {s.index[-1]} г.; {trend}. ")
    g = growth(first, last)
    if not pd.isna(g):
        text += f"Темп прироста за период составил {fmt(g, 1)} %. "
    text += (f"Максимум ({fmt(s.max(), digits)}) пришелся на {s.idxmax()} г., "
             f"минимум ({fmt(s.min(), digits)}) – на {s.idxmin()} г.")
    return text


def explain(name, spec, s):
    """Интерпретация коэффициента: смысл изменения, факторы и отклонение от норматива."""
    num, den, num_name, den_name, _ = spec
    text = describe(name, s)
    valid = s.dropna()
    if len(valid) < 2:
        return text
    first_year, last_year = valid.index[0], valid.index[-1]
    change = valid.iloc[-1] - valid.iloc[0]
    # при отрицательном собственном капитале рычаг и ROE нельзя трактовать обычным образом
    if ("рычага" in name or "ROE" in name) and (equity <= 0).any():
        text += " В отдельные годы собственный капитал не был положительным, поэтому значения следует трактовать с осторожностью."
    elif change != 0:
        text += f" Сравнение конца и начала периода показывает, что {MEANING[name][0 if change > 0 else 1]}."
    factors = []
    for label, x in ((num_name, num), (den_name, den)):
        g = growth(x[first_year], x[last_year])
        if pd.isna(g):
            factors.append(f"{label}: с {fmt(x[first_year], 0)} до {fmt(x[last_year], 0)} {UNITS}")
        else:
            factors.append(f"{label}: {'+' if g > 0 else ''}{fmt(g, 1)} %")
    text += f" Факторы изменения ({last_year} г. к {first_year} г.) – " + "; ".join(factors) + "."
    if name in TARGETS:
        low = TARGETS[name][0]
        below = [y for y, v in valid.items() if v < low]
        text += (f" Значения ниже норматива ({fmt(low, 1)}) отмечены в следующие годы: {', '.join(below)}."
                 if below else f" Значения ниже норматива ({fmt(low, 1)}) не отмечены.")
        if len(TARGETS[name]) == 2:
            above = [y for y, v in valid.items() if v > TARGETS[name][1]]
            if above:
                text += f" Выше верхней границы ({fmt(TARGETS[name][1], 1)}): {', '.join(above)}."
    return text


# ===== 4. ВИЗУАЛИЗАЦИЯ =====
sns.set_theme(style="whitegrid")


def finish(fig, filename):
    fig.tight_layout()
    fig.savefig(filename, dpi=180, bbox_inches="tight")
    plt.close(fig)
    return filename


def plot_structure():
    fig, axes = plt.subplots(1, 2, figsize=(12, 5))
    for ax, df, title in zip(axes, (assets_share, liab_share), ("Структура активов, %", "Структура пассивов, %")):
        df.plot(kind="bar", stacked=True, ax=ax, rot=0, color=sns.color_palette("deep", df.shape[1]))
        ax.set_title(title)
        ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.08), frameon=False)
    return finish(fig, "structure.png")


def plot_ratios(df, filename):
    rows = int(np.ceil(df.shape[1] / 2))
    fig, axes = plt.subplots(rows, 2, figsize=(12, 4 * rows), squeeze=False)
    for ax, name in zip(axes.flat, df.columns):
        sns.lineplot(x=df.index, y=df[name], marker="o", linewidth=2.5, ax=ax)
        for year, value in df[name].dropna().items():
            ax.annotate(fmt(value), (year, value), xytext=(0, 8), textcoords="offset points", ha="center")
        for level in TARGETS.get(name, ()):
            ax.axhline(level, ls="--", color="gray")
        ax.set_title(name.replace("собственными", "\nсобственными"), fontsize=11)
        ax.set(xlabel="", ylabel="")
        ax.margins(y=0.2)
    for ax in axes.flat[df.shape[1]:]:
        ax.remove()
    return finish(fig, filename)


def plot_bars(df, title, filename):
    long = df.rename_axis("Год").reset_index().melt("Год", var_name="Показатель")
    fig, ax = plt.subplots(figsize=(12, 5))
    sns.barplot(data=long, x="Год", y="value", hue="Показатель", ax=ax)
    ax.set(title=title, xlabel="", ylabel=UNITS)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.08), ncol=4, frameon=False)
    return finish(fig, filename)


# ===== 5. ОТЧЁТ =====
doc = Document()
for style_name in ("Normal", "Heading 1", "Heading 2"):
    style = doc.styles[style_name]
    style.font.name = "Times New Roman"
    style.font.size = Pt(14)
    fonts = style.element.get_or_add_rPr().get_or_add_rFonts()
    for attr in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
        fonts.attrib.pop(qn(f"w:{attr}"), None)
    if style_name != "Normal":
        style.font.color.rgb = RGBColor(0, 0, 0)
normal = doc.styles["Normal"].paragraph_format
normal.line_spacing, normal.space_after = 1.5, Pt(0)
section = doc.sections[0]
section.page_width, section.page_height = Cm(21), Cm(29.7)
section.left_margin, section.right_margin = Cm(3), Cm(1.5)
section.top_margin = section.bottom_margin = Cm(2)


def para(text):
    paragraph = doc.add_paragraph(text)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.first_line_indent = Cm(1.25)


counter = {"table": 0, "figure": 0}


def table(title, df, digits=2):
    """Таблица: показатели по строкам, годы по столбцам."""
    counter["table"] += 1
    doc.add_paragraph(f"Таблица {counter['table']} – {title}")
    t = doc.add_table(rows=1, cols=len(df.index) + 1, style="Table Grid")
    for cell, value in zip(t.rows[0].cells, ["Показатель", *df.index]):
        cell.text = value
    for name in df.columns:
        for cell, value in zip(t.add_row().cells, [name, *(fmt(v, digits) for v in df[name])]):
            cell.text = value
    for r in t.rows:
        for i, cell in enumerate(r.cells):
            cell.width = Cm(6.5 if i == 0 else 2)
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.line_spacing = 1
                for run in paragraph.runs:
                    run.font.size = Pt(10)
    print(f"\n{title}\n{df.T.round(digits).to_string()}")   # вывод на экран


def figure(path, title):
    counter["figure"] += 1
    doc.add_picture(path, width=Cm(16.5))
    doc.add_paragraph(f"Рисунок {counter['figure']} – {title}").alignment = WD_ALIGN_PARAGRAPH.CENTER


doc.add_heading("Введение", 1)
para(f"Цель работы – провести анализ динамики финансовых показателей организации средствами Python. "
     f"Объект исследования – {ORG_NAME}. Период анализа – 2021–2025 гг. "
     f"Источником данных является бухгалтерская (финансовая) отчетность организации: бухгалтерский баланс "
     f"и отчет о финансовых результатах, размещенные на ГИРБО или на сайте организации.")
para(f"Обоснование выбора: {ORG_REASON}. Пятилетний период позволяет проследить тенденции "
     f"изменения показателей, а не только разовые колебания.")

doc.add_heading("1 Методика анализа", 1)
para("Анализ проводится по следующим группам показателей: имущественное положение и структура активов и пассивов, "
     "ликвидность и платежеспособность, финансовая устойчивость, деловая активность, рентабельность, "
     "абсолютные показатели прибыли. Расчеты выполнены с помощью библиотек pandas и numpy, графики построены "
     "с помощью matplotlib и seaborn, отчет сформирован с помощью python-docx.")
para("Активы группируются по степени ликвидности: А1 = стр. 1250 + стр. 1240; А2 = стр. 1230 + стр. 1260; "
     "А3 = стр. 1210 + стр. 1220; А4 = итог раздела I. Долгосрочная дебиторская задолженность в исходных "
     "данных отдельно не выделена, поэтому стр. 1230 полностью отнесена к группе А2.")
para("Доля статьи = статья / валюта баланса × 100 %. Темп прироста = (значение 2025 г. / значение 2021 г. – 1) × 100 %. "
     "Заемный капитал = валюта баланса – собственный капитал. Средние величины взяты из подготовленных "
     "столбцов средних значений листа баланса.")
for group, items in ratios.items():
    for name, (_, _, num_name, den_name, k) in items.items():
        para(f"{name} = {num_name} / {den_name}" + (" × 100 %." if k == 100 else "."))
para("Валовая прибыль = выручка – себестоимость. Прибыль от продаж, прибыль до налогообложения и чистая прибыль "
     "взяты из отчета о финансовых результатах.")

doc.add_heading("2 Подготовка данных", 1)
para("Числовые значения очищены от пробелов и приведены к единому формату, значения в круглых скобках "
     "преобразованы в отрицательные. Пустые и нечисловые ячейки заменены нулями.")
for label, missing in (("балансе", missing_bal), ("отчете о финансовых результатах", missing_pl)):
    para(f"Строки с пропусками в {label}: {', '.join(missing) if missing else 'не обнаружены'}.")
gap = (total - (equity + long_term + short)).abs()
bad = [y for y in gap.index if gap[y] > 2]
para("Проверка равенства актива и суммы разделов III–V: " +
     (f"расхождения в {', '.join(bad)} гг." if bad else "расхождений более 2 единиц не выявлено."))
checked = pd.concat([property_abs, profits, pd.DataFrame({"Выручка": revenue})], axis=1)
jumps = [f"{name} ({year} г.)" for name in checked for year, prev, cur in
         zip(checked.index[1:], checked[name].iloc[:-1], checked[name].iloc[1:])
         if prev != 0 and abs(cur - prev) / abs(prev) > 0.5]
para("В качестве возможных выбросов отмечались изменения более чем на 50 % за год: " +
     (", ".join(jumps) if jumps else "не выявлены") + ". Такие значения из расчета не исключались.")

doc.add_heading("3 Результаты расчетов и их интерпретация", 1)
doc.add_heading("3.1 Имущественное положение и структура баланса", 2)
table(f"Статьи баланса, {UNITS}", property_abs, 0)
table("Структура активов и пассивов, %", pd.concat([assets_share, liab_share], axis=1), 1)
figure(plot_structure(), "Структура активов и пассивов")
for name in property_abs:
    para(describe(name, property_abs[name], 0))
for name, share in pd.concat([assets_share, liab_share], axis=1).items():
    para(describe(f"Доля статьи «{name}», %", share, 1))

for number, (group, items) in enumerate(ratios.items(), start=2):
    doc.add_heading(f"3.{number} {group}", 2)
    if number == 2:
        table(f"Группы активов по ликвидности, {UNITS}", liquidity_groups, 0)
        figure(plot_bars(liquidity_groups, "Группы активов по ликвидности", "liquidity_groups.png"),
               "Группы активов по ликвидности")
        for name in liquidity_groups:
            para(describe(name, liquidity_groups[name], 0))
    table(group, results[group])
    figure(plot_ratios(results[group], f"group_{number}.png"), f"Динамика: {group.lower()}")
    for name, spec in items.items():
        para(explain(name, spec, results[group][name]))

doc.add_heading("3.6 Абсолютные показатели прибыли", 2)
table(f"Показатели прибыли, {UNITS}", profits, 0)
figure(plot_bars(profits, "Динамика прибыли", "profits.png"), "Динамика показателей прибыли")
for name in profits:
    para(describe(name, profits[name], 0))

# Выводы: сравнение 2025 г. с 2021 г.
doc.add_heading("Выводы", 1)
improved, worsened = [], []
for group, df in results.items():
    for name in df:
        s = df[name]
        change = s.iloc[-1] - s.iloc[0]
        # рычаг и оборачиваемость кредиторской задолженности однозначной оценки не имеют
        if pd.isna(change) or change == 0 or "рычага" in name or "кредиторской" in name:
            continue
        if "ROE" in name and (equity <= 0).any():
            continue
        (improved if change > 0 else worsened).append(name.replace(", %", ""))
para(f"Проведен анализ финансовых показателей организации {ORG_NAME} за 2021–2025 гг.")
para("По сравнению с 2021 г. выросли следующие показатели: " + ("; ".join(improved) or "отсутствуют") + ".")
para("Проблемные зоны (показатели, снизившиеся за период): " + ("; ".join(worsened) or "не выявлены") + ".")
for name, levels in TARGETS.items():
    value = next(df[name] for df in results.values() if name in df).iloc[-1]
    para(f"{name} в 2025 г. составил {fmt(value)} при нижней границе норматива {fmt(levels[0], 1)}.")
for label, s in (("Выручка", revenue), ("Чистая прибыль", net_profit)):
    para(describe(label, s, 0))

doc.add_heading("Список источников", 1)
for i, source in enumerate([
    "Государственный информационный ресурс бухгалтерской (финансовой) отчетности (ГИРБО). – URL: https://bo.nalog.gov.ru/",
    f"Бухгалтерская (финансовая) отчетность {ORG_NAME} за 2021–2025 гг.",
    "Документация pandas. – URL: https://pandas.pydata.org/docs/",
    "Документация matplotlib. – URL: https://matplotlib.org/stable/",
    "Документация seaborn. – URL: https://seaborn.pydata.org/",
    "Документация python-docx. – URL: https://python-docx.readthedocs.io/",
], start=1):
    para(f"{i}. {source}")

doc.save("report.docx")
print("\nОтчет сохранен: report.docx")