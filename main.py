import matplotlib.pyplot as plt
import pandas as pd
import seaborn as sns

FILE = "./2025-2021.xlsx"
YEARS = ["2025", "2024", "2023", "2022", "2021"]   # порядок столбцов в файле


# ---------- 1. Загрузка и очистка ----------
def load(sheet):
    df = pd.read_excel(FILE, sheet_name=sheet)
    df.index = df.iloc[:, 0].astype(str).str.strip()         # названия строк
    text = df.iloc[:, 2:].astype(str)
    text = text.replace(r"[\s\xa0)]", "", regex=True)        # убираем пробелы и ")"
    text = text.replace({r"\(": "-", ",": "."}, regex=True)  # "(5" -> "-5", "1,5" -> "1.5"
    return text.apply(pd.to_numeric, errors="coerce")


balance = load("Лист1")
report = load("Лист2")

print("Пропуски в балансе (по годам):", balance.iloc[:, :5].isna().sum().tolist())
print("Пропуски в отчете (по годам):", report.iloc[:, :5].isna().sum().tolist())
balance = balance.fillna(0)
report = report.fillna(0)


def year_values(table, name):
    """Значения на конец года, от 2021 к 2025."""
    return pd.Series(table.loc[[name]].iloc[0, :5].values, index=YEARS)[::-1]


def average_values(name):
    """Средние значения (столбцы 9-13 листа баланса)."""
    return pd.Series(balance.loc[[name]].iloc[0, 6:11].values, index=YEARS)[::-1]


# ---------- 2. Исходные статьи ----------
cash = year_values(balance, "Денежные средства и денежные эквиваленты")
# краткосрочные вложения: строка между итогами разделов I и II
names = balance.index.tolist()
start = names.index("Итого по разделу I")
end = names.index("Итого по разделу II")
found = [i for i, n in enumerate(names) if n.lower().startswith("финансовые вложения")]
print("Строки с финансовыми вложениями:")
for i in found:
    print("  строка Excel", i + 2, "|", names[i], "|", balance.iloc[i, :5].tolist())

inside = [i for i in found if start < i < end]
if inside:
    investments = pd.Series(balance.iloc[inside[0], :5].values, index=YEARS)[::-1]
else:
    print("ВНИМАНИЕ: в разделе II такой строки нет, краткосрочные вложения приняты за 0")
    investments = pd.Series(0, index=YEARS)[::-1]
receivables = year_values(balance, "Дебиторская задолженность")
stocks = year_values(balance, "Запасы")
vat = year_values(balance, "Налог на добавленную стоимость по приобретенным ценностям")
other = year_values(balance, "Прочие оборотные активы")

non_current = year_values(balance, "Итого по разделу I")
current = year_values(balance, "Итого по разделу II")
equity = year_values(balance, "Итого по разделу III")
long_debt = year_values(balance, "Итого по разделу IV")
short_debt = year_values(balance, "Итого по разделу V")
total = year_values(balance, "БАЛАНС (актив)")

revenue = year_values(report, "Выручка")
cost = year_values(report, "Себестоимость продаж").abs()
sales_profit = year_values(report, "Прибыль (убыток) от продаж")
before_tax_name = [n for n in report.index if "до налогообложения" in n.lower()][0]
profit_before_tax = year_values(report, before_tax_name)
net_profit = year_values(report, "Чистая прибыль (убыток)")

full_cost = cost.copy()     # полная себестоимость
for name in ["Коммерческие расходы", "Управленческие расходы"]:
    if name in report.index:
        full_cost += year_values(report, name).abs()


# ---------- 3. Расчёты ----------
structure = pd.DataFrame({
    "Внеоборотные активы": non_current / total * 100,
    "Оборотные активы": current / total * 100,
    "Собственный капитал": equity / total * 100,
    "Долгосрочные обязательства": long_debt / total * 100,
    "Краткосрочные обязательства": short_debt / total * 100,
})

groups = pd.DataFrame({
    "А1": cash + investments,
    "А2": receivables + other,
    "А3": stocks + vat,
    "А4": non_current,
})

liquidity = pd.DataFrame({
    "Абсолютная": (cash + investments) / short_debt,
    "Быстрая": (cash + investments + receivables) / short_debt,
    "Текущая": current / short_debt,
})

stability = pd.DataFrame({
    "Автономия": equity / total,
    "Финансовый рычаг": (total - equity) / equity,
    "Обеспеченность СОС": (equity - non_current) / current,
    "Долгосрочная независимость": (equity + long_debt) / total,
})

turnover = pd.DataFrame({
    "Дебиторская задолженность": revenue / average_values("Дебиторская задолженность"),
    "Кредиторская задолженность": cost / average_values("Кредиторская задолженность"),
    "Запасы": cost / average_values("Запасы"),
    "Активы": revenue / average_values("БАЛАНС (актив)"),
})

profitability = pd.DataFrame({
    "ROS, %": net_profit / revenue * 100,
    "ROA, %": net_profit / average_values("БАЛАНС (актив)") * 100,
    "ROE, %": net_profit / average_values("Итого по разделу III") * 100,
    "Продукции, %": sales_profit / full_cost * 100,
})

profits = pd.DataFrame({
    "Валовая": revenue - cost,
    "От продаж": sales_profit,
    "До налогообложения": profit_before_tax,
    "Чистая": net_profit,
})

results = {
    "Структура баланса, %": structure,
    "Группы активов": groups,
    "Ликвидность": liquidity,
    "Финансовая устойчивость": stability,
    "Оборачиваемость": turnover,
    "Рентабельность": profitability,
    "Прибыль": profits,
}

# ---------- 4. Вывод и графики ----------
sns.set_theme(style="whitegrid")

for title, table in results.items():
    print(f"\n{title}\n{table.T.round(2)}")
    print("Изменение к предыдущему году, %")
    print((table.diff() / table.shift().abs() * 100).iloc[1:].T.round(1))

    if title in ["Структура баланса, %", "Группы активов", "Прибыль"]:
        table.plot(kind="bar", figsize=(12, 5), rot=0)       # столбцы
    else:
        plt.figure(figsize=(10, 5))
        sns.lineplot(data=table, markers=True, dashes=False)  # линии
    plt.title(title)
    plt.legend(bbox_to_anchor=(1, 1))
    plt.tight_layout()
    plt.show()