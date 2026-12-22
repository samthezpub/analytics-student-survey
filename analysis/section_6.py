"""Пересчитать сравнения из раздела 6 и построить диаграмму по ответам ПГТУ."""

from pathlib import Path

import matplotlib.pyplot as plt
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from scipy.stats import fisher_exact


ROOT = Path(__file__).resolve().parents[1]
PROBLEMS = "V W X Y Z AA AB AC".split()
DAILY = {"Один раз в день", "Несколько раз в день"}
SOURCES = {"Одним": False, "Двумя": True, "Тремя": True, "Не могу точно сказать": None}


def read_answers():
    (source,) = ROOT.glob("2026-12-09 Исследование*.xlsx")
    book = load_workbook(source, read_only=True, data_only=True)
    try:
        sheet = book["Таблица"]
        keys = [get_column_letter(i) for i in range(1, sheet.max_column + 1)]
        rows = [dict(zip(keys, row)) for row in sheet.iter_rows(min_row=2, values_only=True)]
    finally:
        book.close()
    if not rows or len({r["A"] for r in rows if r["A"]}) != len(rows):
        raise ValueError("Проверьте число анкет и уникальность ID.")
    for r in rows:
        if not all(r[k] for k in ("F", "S", "T", "AM", "AN")):
            raise ValueError("Есть пропуски в вопросах с одним вариантом ответа.")
        # В выгрузке встречаются и «4», и «5 - Очень часто».
        for k in ["U", *PROBLEMS]:
            r[k] = int(str(r[k]).split()[0])
            if not 1 <= r[k] <= 5:
                raise ValueError(f"Недопустимая оценка в колонке {k}.")
    return rows


def from_telegram(r):
    return r["AN"].startswith("Telegram")


def prefers_telegram(r):
    return r["AM"] == "Telegram"


def satisfied(r):
    return r["U"] >= 4


def frequent_problem(r):
    return any(r[k] >= 4 for k in PROBLEMS)


def compare(rows, group, outcome):
    # Строки таблицы — две группы, столбцы — наличие и отсутствие признака.
    # None означает, что отнести участника к одной из групп нельзя.
    table = []
    for flag in (True, False):
        sample = [r for r in rows if group(r) is flag]
        yes = sum(outcome(r) for r in sample)
        table.append([yes, len(sample) - yes])
    return table, fisher_exact(table, alternative="two-sided").pvalue


def holm(p_values):
    adjusted = [0.0] * len(p_values)
    previous = 0.0
    for rank, i in enumerate(sorted(range(len(p_values)), key=p_values.__getitem__)):
        previous = min(1.0, max(previous, (len(p_values) - rank) * p_values[i]))
        adjusted[i] = previous
    return adjusted


def plot_preferences(rows):
    groups = [[r for r in rows if from_telegram(r) is flag] for flag in (True, False)]
    width = max(map(len, groups))
    fig, ax = plt.subplots(figsize=(11, 3.8))
    fig.subplots_adjust(0, 0, 1, 1)
    ax.set(xlim=(0, 1), ylim=(0, 1))
    ax.axis("off")
    ink, muted, blue = "#152D45", "#425D73", "#1766AC"
    styles = [(blue, blue), ("#A4B8CB", "#A4B8CB"), ("white", muted)]
    ax.text(.035, .855, "Кто выбрал Telegram для уведомлений об изменениях?", size=18,
            weight="bold", color=ink)
    ax.text(.035, .743, "Каждый кружок обозначает одного участника опроса.", size=12, color=muted)
    ax.text(.035, .60, "Где узнали об опросе", size=11, weight="bold", color=muted)
    ax.text(.967, .60, "Выбрали Telegram", ha="right", size=11, weight="bold", color=muted)
    for group, y, label in zip(groups, [.475, .30], ["В Telegram", "В других источниках"]):
        yes = sum(prefers_telegram(r) for r in group)
        none = sum(r["AM"] == "Мне не нужны уведомления" for r in group)
        ax.text(.035, y, label, size=13, va="center", color=ink)
        for i in range(len(group)):
            category = 0 if i < yes else (2 if i >= len(group) - none else 1)
            fill, border = styles[category]
            ax.scatter(.272 + i * .47 / max(width - 1, 1), y, s=225,
                       color=fill, edgecolors=border, linewidths=1.5)
        share = f"{yes / len(group):.1%}".replace(".", ",")
        ax.text(.967, y, f"{yes} из {len(group)}  ·  {share}", size=13, ha="right",
                weight="bold", va="center", color=blue)
    ax.axhline(.19, .035, .967, color="#D6E1EA", lw=1)
    for x, label, (fill, border) in zip([.045, .30, .65],
                                     ["Telegram", "Другой канал", "Уведомления не нужны"], styles):
        ax.scatter(x, .097, s=105, color=fill, edgecolors=border, linewidths=1.5)
        ax.text(x + .022, .097, label, size=12, va="center", color=ink)
    fig.savefig(ROOT / "pics" / "уведомления_и_источник_опроса.png", dpi=160, facecolor="white")
    plt.close(fig)


def main():
    rows = read_answers()
    tests = [
        ("Источник опроса и выбор Telegram", from_telegram, prefers_telegram),
        ("Частота проверки и автоуведомления", lambda r: r["S"] in DAILY, lambda r: bool(r["AF"])),
        ("Противоречия и удобство", lambda r: r["X"] > 1, satisfied),
        ("Число источников и удобство", lambda r: SOURCES[r["T"]], satisfied),
        ("Курс и частые трудности", lambda r: r["F"] == "1 курс", frequent_problem),
        ("Расписание в Telegram и выбор Telegram", lambda r: any(r[k] for k in "IJK"), prefers_telegram),
    ]
    results = [compare(rows, group, outcome) for _, group, outcome in tests]
    corrected = holm([p for _, p in results])
    print("Частые трудности среди довольных:", sum(frequent_problem(r) for r in rows if satisfied(r)),
          "из", sum(map(satisfied, rows)))
    for (name, _, _), (table, p), adjusted in zip(tests, results, corrected):
        counts = " и ".join(f"{a}/{a + b} ({a / (a + b):.1%})" for a, b in table)
        print(f"{name}: {counts}, p = {p:.4f}, p (Холм) = {adjusted:.4f}")
    plot_preferences(rows)


if __name__ == "__main__":
    main()
