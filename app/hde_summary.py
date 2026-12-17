#!/usr/bin/env python3
"""
Сводная таблица по отчёту HDE AI Analysis — запускать ПОСЛЕ того,
как во все строки внесены комментарии (колонка «Комментарий КСЭ»).

Что делает:
  * лист «Обращения»: «Итого» — все обращения; блок «Оценка» — Корректно / Ошибка / Убрал
    по всем обращениям вместе; дальше по каждому типу (колонка C «Тип запроса») —
    Итого / Корректно / Ошибка / Убрал из потока ассистента по колонке комментария (I);
  * блок «Ответ ИИ» (внизу): сколько обращений ИИ «Ответил», «Перевод на оператора» или «Другое»
    (по колонке «Итог», F) — по всем обращениям и по каждому типу; «Эскалация» = все строки листа «Эскалации»;
  * Эскалация: Итого = число строк листа «Эскалации» минус 1 (заголовок),
    Корректно / Ошибка — по колонке комментария этого листа;
  * пишет лист «Итог» в копию файла: <имя>_итог.xlsx (исходник не трогается).

Запуск:
    python hde_summary.py queue_daily_20261025.xlsx
    python hde_summary.py                     # возьмёт самый свежий .xlsx в папке
"""
import re
import sys
from datetime import date
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string

# ===================== НАСТРОЙКИ =====================
MAIN_SHEET = "Обращения"
ESC_SHEET = "Эскалации"
SUMMARY_SHEET = "Итог"

TYPE_HEADER = "Тип запроса"     # колонка с типом обращения (ищется по заголовку)
TYPE_COL = "C"                  # ...а если заголовок не найден — по букве
COMMENT_COL = "I"               # «Комментарий КСЭ» на листе «Обращения» (если заголовок не найден)
COMMENT_HEADER = "Комментарий КСЭ"   # если найдётся такой заголовок — берётся он, а не буква
ESC_COMMENT_COL = "K"           # колонка комментария на листе «Эскалации» (если заголовок не найден)

# Обычно в «Тип запроса» уже стоит готовое значение (Отмена, Перенос, ...) — оно берётся как есть.
# Если значение другое, ищутся слова ниже. Проверяются СВЕРХУ ВНИЗ, первое совпадение побеждает
# («Подтверждение отмены» стоит выше «Отмены», иначе попадёт в «Отмену»).
# Всё, что не подошло ни под один тип, идёт в «Другое».
TYPES = [
    ("Подтверждение отмены", ["подтвержд"]),
    ("Отмена", ["отмен"]),
    ("Перенос", ["перенос", "смена даты", "изменение даты"]),
    ("Уточнение статуса", ["уточнение статуса"]),
]
OTHER = "Другое"
ORDER = ["Отмена", "Подтверждение отмены", "Перенос", "Уточнение статуса", OTHER]   # порядок в таблице

# Если в «Тип запроса» нет готового типа (пусто / «Другое»), но где-то в СТРОКЕ встречается эта фраза —
# обращение относится к этому типу. Готовые типы (Отмена, Перенос, ...) из колонки C этим не перебиваются.
ROW_TYPES = [
    ("Уточнение статуса", ["уточнение статуса"]),
]

# ---- «Ответ ИИ»: что ИИ сделал с обращением, по колонке «Итог» (F). Регистр и вид стрелки не важны.
RESULT_HEADER = "Итог"
RESULT_COL = "F"
ST_ANSWERED = "Ответил"
ST_OPERATOR = "Перевод на оператора"
ST_OTHER = "Другое"
STATUSES = [ST_ANSWERED, ST_OPERATOR, ST_OTHER]
ESC_LABEL = "Эскалация"
STATUS_PHRASES = [
    (ST_ANSWERED, [
        "Возврат оформлен + ответ клиенту",
        "Дата доставки изменена + ответ клиенту",
        "Дата недоступна → клиенту отправлен список вариантов",
        "Дата уже стоит в УПД → ответ клиенту по шаблону",
        "Запрос подтверждения отмены → ответ клиенту",
        "Отмена невозможна → клиенту дан ответ + оператору",
    ]),
    (ST_OPERATOR, [
        "Подтверждение просят, а отмены не было → оператору",
        "Сбор по заказу ещё не забран → оператору",
        "Сегодня или завтра УПД не дал → оператору",
        "Не удалось автоматически → оператору",
    ]),
    (ST_OTHER, [
        "Не запрос на отмену → оператору (предохранитель)",
        "Не чистая отмена (претензия/уточнение) → оператору",
    ]),
]
# Значение «Итог», которого нет в списке выше, определяется по смыслу («клиенту» → Ответил,
# только «оператору» → Перевод, иначе Другое) и выводится в предупреждении — добавьте его в список.

# Блок «Оценка» — это не тип запроса, а общий итог: Корректно / Ошибка / Убрал
# по ВСЕМ обращениям (сумма по всем типам), без своей строки «Итого».
SCORE_BLOCK = "Оценка"

# Значения комментария: (строка в итоге, слова для поиска). Регистр не важен.
MARKS = [
    ("Корректно", ["корректно"]),
    ("Ошибка", ["ошибк"]),
    ("Убрал из потока ассистента", ["убрал"]),
]
ESC_MARKS = ["Корректно", "Ошибка"]   # для эскалации считаем только эти
TOTAL_INCLUDES_ESC = False           # True = верхнее «Итого» включает и эскалации
# =====================================================


_ARROWS = re.compile(r"\s*(?:→|->|=>|⇒|➔|➜|—>|–>)\s*")


def norm(v) -> str:
    s = str(v or "").replace("\xa0", " ").lower().replace("ё", "е")
    return re.sub(r"\s+", " ", _ARROWS.sub(" → ", s)).strip()


_STATUS_NORM = [(st, [norm(p) for p in phrases]) for st, phrases in STATUS_PHRASES]


def find_col(ws, header: str, fallback_letter: str) -> int:
    for c in ws[1]:
        if norm(c.value) == norm(header):
            return c.column
    return column_index_from_string(fallback_letter)


def mark_of(comment) -> str | None:
    n = norm(comment)
    if not n:
        return None
    for name, words in MARKS:
        if any(w in n for w in words):
            return name
    return None


def type_of(value, row_values=()) -> str:
    n = norm(value)
    for name in ORDER:
        if name != OTHER and n == norm(name):
            return name
    for name, words in TYPES:
        if any(w in n for w in words):
            return name
    text = " | ".join(norm(v) for v in row_values if v not in (None, ""))
    for name, words in ROW_TYPES:
        if any(norm(w) in text for w in words):
            return name
    return OTHER


def status_of(result):
    """«Итог» (F) -> (статус, распознан_ли_по_списку)."""
    n = norm(result)
    if n:
        for st, phrases in _STATUS_NORM:
            if any(p in n for p in phrases):
                return st, True
    if "клиент" in n:
        return ST_ANSWERED, False
    if "оператор" in n:
        return ST_OPERATOR, False
    return ST_OTHER, False


def row_is_empty(ws, row: int) -> bool:
    return all(c.value in (None, "") for c in ws[row])


def count_main(ws):
    tcol = find_col(ws, TYPE_HEADER, TYPE_COL)
    ccol = find_col(ws, COMMENT_HEADER, COMMENT_COL)
    rcol = find_col(ws, RESULT_HEADER, RESULT_COL)
    stats = {t: {"Итого": 0, **{m: 0 for m, _ in MARKS}, "status": {st: 0 for st in STATUSES}} for t in ORDER}
    no_comment, unknown = [], []
    guessed = {}   # значение «Итог», которого нет в списке: {текст: [статус, сколько]}
    for row in range(2, ws.max_row + 1):
        if row_is_empty(ws, row):
            continue
        t = type_of(ws.cell(row, tcol).value, [c.value for c in ws[row]])
        stats[t]["Итого"] += 1
        result = ws.cell(row, rcol).value
        st, known = status_of(result)
        stats[t]["status"][st] += 1
        if not known:
            key = re.sub(r"\s+", " ", str(result or "").strip()) or "(пусто)"
            guessed.setdefault(key, [st, 0])[1] += 1
        comment = ws.cell(row, ccol).value
        m = mark_of(comment)
        if m:
            stats[t][m] += 1
        elif norm(comment):
            unknown.append(row)
        else:
            no_comment.append(row)
    return stats, no_comment, unknown, guessed


def count_esc(ws):
    # Итого — как договорились: строки листа минус заголовок
    total = ws.max_row - 1
    ccol = find_col(ws, COMMENT_HEADER, ESC_COMMENT_COL)
    res = {"Итого": total, **{m: 0 for m in ESC_MARKS}}
    for row in range(2, ws.max_row + 1):
        m = mark_of(ws.cell(row, ccol).value)
        if m in res:
            res[m] += 1
    return res


def date_from_name(name) -> date | None:
    """queue_daily_20261129.xlsx -> 29.11.2026 (первые 8 цифр подряд, похожие на дату)."""
    for m in re.finditer(r"(?<!\d)(20\d{2})(\d{2})(\d{2})(?!\d)", Path(str(name)).name):
        try:
            return date(int(m[1]), int(m[2]), int(m[3]))
        except ValueError:
            pass
    return None


def write_summary(wb, stats, esc, day=None):
    if SUMMARY_SHEET in wb.sheetnames:
        del wb[SUMMARY_SHEET]
    ws = wb.create_sheet(SUMMARY_SHEET, 0)
    bold = Font(bold=True)
    head_fill = PatternFill("solid", fgColor="D9E1F2")
    thin = Side(style="thin", color="BFBFBF")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)

    total = sum(s["Итого"] for s in stats.values()) + (esc["Итого"] if TOTAL_INCLUDES_ESC else 0)
    rows = [("Итого", total, "total")]
    rows.append((f"{SCORE_BLOCK} оглавление", day, "head"))
    for m, _ in MARKS:
        rows.append((m, sum(s[m] for s in stats.values()), ""))
    for t in ORDER:
        rows.append((f"{t} оглавление", day, "head"))
        rows.append(("Итого", stats[t]["Итого"], "sub"))
        for m, _ in MARKS:
            rows.append((m, stats[t][m], ""))
    rows.append(("Эскалация оглавление", day, "head"))
    rows.append(("Итого", esc["Итого"], "sub"))
    for m in ESC_MARKS:
        rows.append((m, esc[m], ""))

    # ---- «Ответ ИИ»: добавлено НИЖЕ прежних блоков, чтобы старые строки остались на своих местах
    tickets = sum(s["Итого"] for s in stats.values())
    rows.append(("Ответ ИИ оглавление", day, "head"))
    rows.append(("Итого (с эскалациями)", tickets + esc["Итого"], "total"))
    for st in STATUSES:
        rows.append((st, sum(s["status"][st] for s in stats.values()), ""))
    rows.append((ESC_LABEL, esc["Итого"], ""))
    for t in ORDER:
        rows.append((f"{t} — ответ ИИ оглавление", day, "head"))
        rows.append(("Итого", stats[t]["Итого"], "sub"))
        for st in STATUSES:
            rows.append((st, stats[t]["status"][st], ""))

    for i, (label, value, kind) in enumerate(rows, 1):
        a = ws.cell(i, 1, label.replace(" оглавление", ""))
        b = ws.cell(i, 2, value)
        for c in (a, b):
            c.border = box
        if kind == "head":
            # заголовок блока не объединяем: справа — дата из имени файла,
            # чтобы правый столбец можно было скопировать целиком
            a.font = b.font = bold
            a.fill = b.fill = head_fill
            if isinstance(value, date):
                b.number_format = "DD.MM.YYYY"
        elif kind in ("total", "sub"):
            a.font = b.font = bold
        b.alignment = Alignment(horizontal="center")
    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 12
    return rows


class SummaryError(Exception):
    pass


def build(path: Path, out: Path | None = None, source_name: str | None = None):
    """Считает итог и сохраняет копию файла с листом «Итог».
    source_name — настоящее имя файла (для даты), если path временный.
    Возвращает (out, rows, no_comment, unknown, day, notes); notes — предупреждения о незнакомых «Итог»; rows — [(подпись, число/дата, вид)]."""
    wb = load_workbook(path)
    for name in (MAIN_SHEET, ESC_SHEET):
        if name not in wb.sheetnames:
            raise SummaryError(f"Нет листа «{name}». Есть: {', '.join(wb.sheetnames)}")
    stats, no_comment, unknown, guessed = count_main(wb[MAIN_SHEET])
    esc = count_esc(wb[ESC_SHEET])
    day = date_from_name(source_name or path.name)
    rows = write_summary(wb, stats, esc, day)
    out = out or path.with_name(path.stem + "_итог.xlsx")
    wb.save(out)
    rows = [(label.replace(" оглавление", ""),
             value.strftime("%d.%m.%Y") if isinstance(value, date) else value, kind)
            for label, value, kind in rows]
    notes = [f"«Итог» = «{k}» ×{n}: нет в списке, засчитано как «{st}». Если это не так — "
             f"добавьте фразу в STATUS_PHRASES (hde_summary.py)." for k, (st, n) in guessed.items()]
    return out, rows, no_comment, unknown, day, notes


def main():
    if len(sys.argv) > 1:
        path = Path(sys.argv[1])
    else:
        files = [f for f in Path(".").glob("*.xlsx")
                 if not f.name.startswith("~$") and not f.stem.endswith("_итог")]
        if not files:
            sys.exit("Нет .xlsx в папке. Запуск: python hde_summary.py файл.xlsx")
        path = max(files, key=lambda f: f.stat().st_mtime)
    print("Файл:", path)
    try:
        out, rows, no_comment, unknown, day, notes = build(path)
    except SummaryError as e:
        sys.exit(str(e))
    except PermissionError:
        sys.exit("Не могу сохранить итог — закройте его в Excel и запустите снова.")

    if not day:
        print("! В имени файла нет даты (queue_daily_ГГГГММДД) — в заголовках блоков дата не проставлена.")
    for label, value, kind in rows:
        print(("\n" if kind == "head" else "  ") + label + ("" if value is None else f": {value}"))
    if no_comment:
        print(f"\n! Без комментария строк: {len(no_comment)} (например: {no_comment[:10]}) — "
              "они вошли в «Итого», но не в Корректно/Ошибка/Убрал.")
    for n in notes:
        print("! " + n)
    if unknown:
        print(f"! Непонятный комментарий в строках: {unknown[:10]} — проверьте написание.")
    print("\nГотово:", out)


if __name__ == "__main__":
    main()
