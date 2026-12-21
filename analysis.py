"""Продажи ТехноМаркета за 2023–2024 годы. Запуск: python analysis.py."""

from pathlib import Path

import matplotlib
import pandas as pd
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

matplotlib.use("Agg")
import matplotlib.pyplot as plt

ROOT = Path(__file__).resolve().parent
DATA = ROOT / "data"
FIG = ROOT / "charts"
FIG.mkdir(exist_ok=True)
pd.set_option("display.max_columns", None)
pd.set_option("display.width", 220)
pd.set_option("display.float_format", "{:,.2f}".format)


def show(title, *items):
    print("\n" + title, *items, sep="\n")


# 1. Первичный осмотр. Заказы 4230 × 9, клиенты 610 × 7, возвраты 320 × 4,
# товары 124 × 7, поставщики 5 × 4. CSV хранит даты как текст, причём
# даты заказов записаны тремя способами. Из-за пропусков идентификатор
# клиента и скидка в заказах прочитаны как вещественные числа.
orders = pd.read_csv(DATA / "orders.csv", sep=";", decimal=",", encoding="utf-8-sig")
customers = pd.read_csv(DATA / "customers.csv", encoding="utf-8-sig")
returns = pd.read_csv(DATA / "returns.csv", encoding="utf-8-sig")
sheets = pd.read_excel(DATA / "products.xlsx", sheet_name=None)
products = sheets["Товары"]
for label, frame in {
    "Заказы": orders,
    "Клиенты": customers,
    "Возвраты": returns,
    **sheets,
}.items():
    show("1. " + label, frame.shape, frame.head(), frame.dtypes)
orders.info()
print(orders.describe())

# 2. Очистка. ISO разбираем явно, чтобы день и месяц не поменялись местами.
dates = orders["Дата"]
iso = dates.str.contains("-")
strict = pd.to_datetime(dates.where(iso), format="%Y-%m-%d").fillna(
    pd.to_datetime(dates.where(~iso), format="mixed", dayfirst=True)
)
# Основной вариант повторяет методику из условия. Проверяем её отдельно.
orders["Дата"] = pd.to_datetime(dates, format="mixed", dayfirst=True)
for col in ["Дата_рождения", "Дата_регистрации"]:
    customers[col] = pd.to_datetime(customers[col])
for label, frame in [("Заказы", orders), ("Клиенты", customers)]:
    print(label, "дублей:", frame.duplicated().sum())
    frame.drop_duplicates(inplace=True)
print("Ошибки количества:", orders["Количество"].le(0).sum())
orders = orders.loc[orders["Количество"] > 0].copy()
orders["customer_id"] = orders.customer_id.astype("Int64")
orders["Скидка_процент"] = orders["Скидка_процент"].fillna(0).astype(int)
customers["Пол"] = customers["Пол"].fillna("Не указан")
customers["Город"] = customers["Город"].str.strip().str.title()
products["Бренд"] = products["Бренд"].str.strip()
medians = products.groupby("Категория")["Себестоимость"].transform("median")
products["Себестоимость"] = products["Себестоимость"].fillna(medians)
assert orders.order_id.is_unique and orders["Дата"].notna().all()
show(
    "2. После очистки",
    orders.shape,
    customers.shape,
    customers["Пол"].value_counts(),
    customers["Город"].unique(),
    products.isna().sum(),
)

# 3. Используем цену в момент продажи, без подмены ценой из каталога.
orders["Строгая дата"] = strict.loc[orders.index]
sales = orders.merge(
    products.drop(columns="Цена"), how="left", on="product_id", validate="m:1"
)
assert sales["Себестоимость"].notna().all()
sales["Выручка"] = (
    sales["Количество"] * sales["Цена"] * (1 - sales["Скидка_процент"] / 100)
)
sales["Прибыль"] = sales["Выручка"] - sales["Количество"] * sales["Себестоимость"]
sales["Год"] = sales["Дата"].dt.year
sales["Месяц"] = sales["Дата"].dt.month
online = sales[(sales["Канал"] == "Онлайн") & (sales["Скидка_процент"] > 0)]
show("3. Онлайн со скидкой", online.nlargest(10, "Выручка"))

# 4. Агрегаты до вычета возвратов, как в контрольных значениях.
total = sales["Выручка"].sum()
profit = sales["Прибыль"].sum()
ticket = sales.groupby("order_id")["Выручка"].sum().mean()
cats = (
    sales.groupby("Категория")
    .agg(
        Выручка=("Выручка", "sum"),
        Прибыль=("Прибыль", "sum"),
        Заказы=("order_id", "nunique"),
        Скидка=("Скидка_процент", "mean"),
    )
    .sort_values("Выручка", ascending=False)
)
cats["Скидка"] /= 100
cats["Маржа"] = cats["Прибыль"] / cats["Выручка"]
channels = sales.groupby("Канал")["Выручка"].sum().sort_values(ascending=False)
show(
    "4. Категории, каналы, выручка, прибыль и средний чек",
    cats,
    channels,
    total,
    profit,
    ticket,
)

# 5. Отдельная группа сохраняет продажи без идентификатора клиента.
wide = pd.merge(sales, customers, how="left", on="customer_id", validate="m:1")
missing = "Без клиента"
wide[["Город", "Сегмент"]] = wide[["Город", "Сегмент"]].fillna(missing)
cities = wide.groupby("Город")["Выручка"].sum().sort_values(ascending=False)
top_cities = cities.drop(missing, errors="ignore").head()
segments = (
    wide.groupby("Сегмент")
    .agg(
        Выручка=("Выручка", "sum"),
        Заказы=("order_id", "nunique"),
        Чек=("Выручка", "mean"),
    )
    .sort_values("Выручка", ascending=False)
)
assert abs(segments["Выручка"].sum() - total) < 0.01
show("5. Объединение, города и сегменты", wide.head(), top_cities, segments)

# 6. Возврат оцениваем по фактически оплаченной цене единицы.
pivot = pd.pivot_table(
    wide,
    values="Выручка",
    index="Категория",
    columns="Канал",
    aggfunc="sum",
    fill_value=0,
)
ret = returns.merge(sales, on="order_id", how="left", validate="m:1")
print("Возвраты без корректного заказа:", ret["Количество"].isna().sum())
ret = ret.dropna(subset=["Количество"]).copy()
units = "Количество_возврата"
ret["Сумма"] = ret[units] * ret["Выручка"] / ret["Количество"]
rate = ret.order_id.nunique() / sales.order_id.nunique()


def returned(group):
    return (
        ret.groupby(group)
        .agg(
            Единицы=(units, "sum"),
            Возвраты=("return_id", "size"),
            Сумма=("Сумма", "sum"),
        )
        .sort_values("Единицы", ascending=False)
    )


by_cat = returned("Категория")
reasons = returned("Причина")
top_ret = (
    returned("Наименование")
    .sort_values(["Возвраты", "Единицы"], ascending=False)
    .head()
)
show(
    "6. Каналы, возвраты и доля заказов с возвратом",
    pivot,
    by_cat,
    reasons,
    top_ret,
    f"{rate:.2%}",
)

# 7. Сравнение IV и III кварталов внутри каждого года.
monthly = sales.set_index("Дата")["Выручка"].resample("ME").sum()
months = monthly.to_frame()
months["Среднее за 3 мес."] = monthly.rolling(3).mean()
months.index = monthly.index.strftime("%Y-%m")
q = monthly.groupby(monthly.index.to_period("Q")).sum()
show(
    "7. Динамика, максимум, минимум и кварталы",
    months,
    monthly.idxmax(),
    monthly.idxmin(),
    q,
)

# 10. Дополнительные расчёты выполняются до экспорта, чтобы включить их в книгу.
abc = (
    sales.groupby("Наименование")[["Выручка", "Прибыль"]]
    .sum()
    .sort_values("Выручка", ascending=False)
)
abc["Доля"] = abc["Выручка"] / total
abc["Накоплено"] = abc["Доля"].cumsum()
abc["ABC"] = pd.cut(abc["Накоплено"], [0, 0.8, 0.95, 1.001], labels=list("ABC"))
show(
    "10.1. ABC",
    abc.head(),
    abc.groupby("ABC", observed=True)["Доля"].agg(["size", "sum"]),
)

# RFM на следующий день после конца периода. Одинаковые показатели
# получают один балл. Лучшими считаем покупателей с тремя пятёрками.
snapshot = pd.Timestamp("2025-01-01")
rfm = sales.groupby("customer_id").agg(
    Последняя=("Дата", "max"),
    Frequency=("order_id", "size"),
    Monetary=("Выручка", "sum"),
)
rfm["Recency"] = (snapshot - rfm.pop("Последняя")).dt.days
for col in ["Recency", "Frequency", "Monetary"]:
    ranks = rfm[col].rank(pct=True, ascending=col != "Recency")
    rfm[col[0]] = pd.cut(ranks, [0, 0.2, 0.4, 0.6, 0.8, 1], labels=False) + 1
rfm["Группа"] = "Остальные"
rfm.loc[rfm[["R", "F", "M"]].sum(axis=1) == 15, "Группа"] = "Лучшие"
rfm = rfm.reindex(customers.customer_id)
rfm["Группа"] = rfm["Группа"].fillna("Нет покупок")
rfm[["Frequency", "Monetary"]] = rfm[["Frequency", "Monetary"]].fillna(0)
rfm = rfm.sort_values(["R", "F", "M", "Monetary"], ascending=False)
show("10.2. RFM", rfm.head(), rfm["Группа"].value_counts())

# Знаменатель — все регистрации месяца. Месяцы вне окна наблюдения пусты.
reg = customers["Дата_регистрации"].dt.to_period("M")
sizes = reg.value_counts().sort_index()
valid = wide[wide["Дата"] >= wide["Дата_регистрации"]].copy()
print("Заказы до регистрации:", (wide["Дата"] < wide["Дата_регистрации"]).sum())
valid["Когорта"] = valid["Дата_регистрации"].dt.to_period("M")
valid["Возраст"] = valid["Дата"].dt.to_period("M").astype(int) - valid[
    "Когорта"
].astype(int)
active = valid.groupby(["Когорта", "Возраст"]).customer_id.nunique().unstack()
start, end = monthly.index.to_period("M")[[0, -1]]
cohort = (
    active.reindex(
        index=sizes.index, columns=range(end.ordinal - sizes.index.min().ordinal + 1)
    )
    .fillna(0)
    .div(sizes, axis=0)
)
for age in cohort:
    observed = (sizes.index + age >= start) & (sizes.index + age <= end)
    cohort.loc[~observed, age] = float("nan")
cohort.columns = [f"M{i}" for i in cohort]
cohort.insert(0, "Клиенты", sizes)
cohort.index = cohort.index.astype(str)
cohort.index.name = "Когорта"
show("10.3. Доля покупателей после регистрации", cohort.iloc[:, :5].tail(12))
print("Сдвиги", (sales["Дата"] != sales["Строгая дата"]).sum())
print(months.tail())
print(cohort.loc["2023-01":"2023-12"].iloc[:, :4].mean())

# Независимая проверка по явно заданным форматам дат.
strict_month = sales.set_index("Строгая дата")["Выручка"].resample("ME").sum()
audit = pd.DataFrame({"По заданию": monthly, "По формату ISO": strict_month})
audit["Разница"] = monthly - strict_month
audit.index = months.index
assert abs(audit["Разница"].sum()) < 0.01
assert len(months) == 24 and abs(monthly.sum() - total) < 0.01

# 8. Диаграммы. Для сопоставимости суммы на графиках показаны в млн ₽.
navy, teal, blue = "#153451", "#008675", "#3975B8"
plt.rcParams.update(
    {
        "text.color": navy,
        "axes.labelcolor": navy,
        "axes.spines.top": False,
        "axes.spines.right": False,
        "axes.spines.left": False,
        "axes.spines.bottom": False,
        "xtick.color": navy,
        "ytick.color": navy,
    }
)


def save(name, title):
    plt.title(title, loc="left", fontsize=16, fontweight="bold", pad=20)
    plt.tight_layout(pad=2)
    plt.savefig(FIG / name, dpi=160)
    plt.close()
    print("График", name)


def bars(series, horizontal=False):
    fig, ax = plt.subplots(figsize=(11, 6))
    values = series / 1e6
    colors = [teal] + [blue] * (len(values) - 1)
    ax.set_axisbelow(True)
    if horizontal:
        rects = ax.barh(values.index, values, color=colors, height=0.65)
        ax.invert_yaxis()
        ax.set(xlabel="Выручка, млн ₽", ylabel="Товар", xlim=(0, values.max() * 1.14))
        ax.grid(axis="x", alpha=0.18)
    else:
        rects = ax.bar(values.index, values, color=colors, width=0.65)
        ax.set(
            ylabel="Выручка, млн ₽", xlabel="Категория", ylim=(0, values.max() * 1.14)
        )
        ax.grid(axis="y", alpha=0.18)
    ax.bar_label(
        rects, labels=[f"{v:.2f}".replace(".", ",") for v in values], padding=5
    )


bars(cats["Выручка"])
save("01_categories.png", "Выручка по категориям за 2023–2024 годы")
fig, ax = plt.subplots(figsize=(11, 5.6))
ax.plot(range(24), monthly / 1e6, "o-", color=blue, label="Выручка", lw=2)
ax.plot(
    range(24),
    monthly.rolling(3).mean() / 1e6,
    color=teal,
    lw=2.5,
    label="Среднее за 3 месяца",
)
ax.set_xticks(range(0, 24, 2), [d.strftime("%m.%Y") for d in monthly.index[::2]])
ax.set(xlabel="Месяц заказа", ylabel="Выручка, млн ₽", ylim=(0, 29))
ax.grid(axis="y", alpha=0.18)
ax.legend(frameon=False)
save("02_months.png", "Динамика продаж по методике задания")
fig, ax = plt.subplots(figsize=(8, 5.5))
ax.pie(
    channels,
    labels=channels.index,
    autopct=lambda v: f"{v:.1f}%".replace(".", ","),
    colors=[teal, navy],
    startangle=90,
    textprops={"color": "white", "weight": "bold"},
    labeldistance=0.65,
    pctdistance=0.45,
    wedgeprops={"edgecolor": "white"},
)
save("03_channels.png", "Доля каналов в выручке за 2023–2024 годы")
bars(abc["Выручка"].head(10), True)
save("04_products.png", "Десять товаров с наибольшей выручкой")

# Выводы для приложенной выгрузки.
notes = {
    "4. Продажи": "Смартфоны принесли 100,60 млн ₽ выручки и 36,42 млн ₽ прибыли. На онлайн-заказы пришлось 73,9% выручки, а самая высокая маржа у наушников (41,9%).",
    "5. Покупатели": "Пермь опередила Уфу всего на 65 тыс. ₽. По выручке лидируют VIP-клиенты (109,65 млн ₽), а по среднему чеку — новые покупатели (80 817 ₽). В общую сумму вошли 25 заказов без клиента на 1,47 млн ₽.",
    "6. Возвраты": "Покупатели вернули 370 единиц из 320 заказов на 19,42 млн ₽. Повреждения при доставке стали причиной возврата 76 единиц на 4,87 млн ₽, поэтому стоит проверить упаковку и условия перевозки.",
    "7. Динамика": "По методике задания максимум пришёлся на октябрь 2024 года (25,24 млн ₽), минимум — на февраль 2023 года (1,50 млн ₽). В IV квартале 2023 года выручка выросла на 68% к III кварталу, а год спустя снизилась на 28%. Данные не подтверждают устойчивый рост в конце каждого года.",
    "10. Клиенты и товары": "Группа A включает 53 товара и даёт около 80% выручки. У 22 клиентов максимальные оценки по давности, частоте и сумме покупок. В среднем по когортам 2023 года покупку в следующем месяце совершили 17% зарегистрированных, через два месяца — 18%.",
    "Проверка дат": "В этом запуске pandas с format=mixed и dayfirst=True меняет местами день и месяц в 819 заказах относительно строгого чтения ISO. При строгом чтении максимум приходится на июль 2024 года (24,98 млн ₽). Годовые суммы совпадают.",
    "Правила расчёта": "Выручка и прибыль рассчитаны после скидок, до возвратов. Стоимость возвратов оценена по цене продажи с учётом количества возвращённых единиц. Неизвестная себестоимость заменена медианой категории.",
    "Как читать когорты": "M0 — месяц регистрации, M1 — следующий месяц. Доля покупателей рассчитана от всех регистраций в когорте. Пустая ячейка означает отсутствие наблюдения. Из когорт исключены 427 заказов до регистрации и 25 без клиента.",
    "Как читать RFM": "На 01.01.2025 Recency — дни после последней покупки, Frequency — число заказов, Monetary — выручка в рублях. Баллы от 1 до 5 выставлены по процентильному рангу. Чем недавнее покупка, тем выше R. Лучшие получили 5 по всем трём показателям.",
}
report = "\n\n".join(f"{key}\n{value}" for key, value in notes.items())
print(report)
(ROOT / "Выводы.txt").write_text(report, encoding="utf-8-sig")

# 9. Формируем книгу после всех расчётов, включая дополнительный блок.
refund = ret["Сумма"].sum()
summary = pd.DataFrame(
    [
        ["Выручка", total, "После скидок, до возвратов"],
        ["Прибыль", profit, "Выручка за вычетом себестоимости"],
        ["Средний чек", ticket, "На один уникальный заказ"],
        ["Заказы", len(sales), "После проверки количества и удаления дублей"],
        ["Клиенты", len(customers), "Уникальные записи справочника"],
        ["Заказы с возвратом", rate, "Доля от всех заказов"],
        ["Стоимость возвратов", refund, "По цене продажи с учётом скидки"],
        ["Выручка после возвратов", total - refund, "Без прочих затрат"],
        ["Лидер продаж", cats.index[0], "По выручке категории"],
        ["Лучший месяц", months["Выручка"].idxmax(), "По методике задания"],
        ["Худший месяц", months["Выручка"].idxmin(), "По методике задания"],
    ],
    columns=["Показатель", "Значение", "Пояснение"],
)
tables = {
    "Сводка": summary,
    "По категориям": cats.reset_index(),
    "По месяцам": months.rename_axis("Месяц").reset_index(),
    "Топ товаров": abc.head(10).reset_index(),
    "Каналы": pivot.reset_index(),
    "Города": cities.reset_index(),
    "Сегменты": segments.reset_index(),
    "Возвраты": by_cat.reset_index(),
    "Причины": reasons.reset_index(),
    "Топ возвратов": top_ret.reset_index(),
    "ABC": abc.reset_index(),
    "RFM": rfm.reset_index(),
    "Когорты": cohort.reset_index(),
    "Проверка дат": audit.rename_axis("Месяц").reset_index(),
}
money = '#,##0.00 "₽"'
amounts = {
    "Выручка",
    "Прибыль",
    "Чек",
    "Магазин",
    "Онлайн",
    "Сумма",
    "Monetary",
    "Среднее за 3 мес.",
    "По заданию",
    "По формату ISO",
    "Разница",
}


def paint(cell, bg, fg="183952", bold=False, size=11):
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.font = Font(name="Calibri", size=size, color=fg, bold=bold)
    cell.alignment = Alignment(vertical="center", wrap_text=True)


with pd.ExcelWriter(ROOT / "otchet.xlsx", engine="openpyxl") as writer:
    for name, table in tables.items():
        table.to_excel(writer, sheet_name=name, index=False, startrow=2)
        ws = writer.sheets[name]
        ws.sheet_view.showGridLines = False
        ws.freeze_panes = "C4" if name == "Когорты" else "B4"
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 3 if name == "Когорты" else 1
        ws.page_setup.fitToHeight = 0
        ws.print_title_rows = "1:3"
        ws.sheet_properties.tabColor = "008675" if name == "Сводка" else "3975B8"
        last = len(table.columns)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last)
        title = (
            "ТехноМаркет   /   Продажи 2023–2024"
            if name == "Сводка"
            else name + "   /   2023–2024"
        )
        paint(ws.cell(1, 1, title), "153451", "FFFFFF", True, 15)
        ws.row_dimensions[1].height = 34
        ws.row_dimensions[2].height = 6
        ws.row_dimensions[3].height = 26
        for j, col in enumerate(table.columns, 1):
            width = max(17, len(col) + 5, max(table[col].astype(str).str.len()) + 3)
            if name == "Когорты" and j > 2:
                width = 10
            if name == "Сводка":
                width = [34, 26, 63][j - 1]
            ws.column_dimensions[get_column_letter(j)].width = width
            paint(ws.cell(3, j), "08796F", "FFFFFF", True)
            for i in range(4, len(table) + 4):
                ws.row_dimensions[i].height = 22
                cell = ws.cell(i, j)
                leader = i == 4 and name in ("По категориям", "Топ товаров", "Сводка")
                bg = "BDEFE1" if leader else ("EFF5FA" if i % 2 == 0 else "FFFFFF")
                paint(cell, bg, bold=leader)
                if col in amounts or (
                    name == "Сводка" and j == 2 and i in (4, 5, 6, 10, 11)
                ):
                    cell.number_format = money
                if (
                    col in ("Скидка", "Маржа", "Доля", "Накоплено")
                    or (name == "Когорты" and j > 2)
                    or (name == "Сводка" and j == 2 and i == 9)
                ):
                    cell.number_format = "0.00%"
        if name == "Сводка":
            for i, (label, note) in enumerate(notes.items(), 16):
                ws.merge_cells(start_row=i, start_column=2, end_row=i, end_column=3)
                paint(ws.cell(i, 1, label), "153451", "FFFFFF", True)
                paint(ws.cell(i, 2, note), "EFF5FA" if i % 2 == 0 else "E0F4EF")
                ws.row_dimensions[i].height = 72
        else:
            ws.auto_filter.ref = f"A3:{get_column_letter(last)}{len(table) + 3}"
        if name == "Когорты":
            ws.conditional_formatting.add(
                f"C4:{get_column_letter(last)}{len(table) + 3}",
                ColorScaleRule(
                    start_type="min",
                    start_color="F4FAFF",
                    end_type="max",
                    end_color="49C4A5",
                ),
            )
        print(name, table.shape)
