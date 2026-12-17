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
ETA_TYPE = "Дата доставки"      # тип обращений из файла eta_daily_ГГГГММДД
ORDER = ["Отмена", "Подтверждение отмены", "Перенос", ETA_TYPE, "Уточнение статуса", OTHER]   # порядок в таблице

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

# ---- Файл eta_daily_ГГГГММДД: отдельный лист «Дата доставки» с тикетами про дату доставки.
# Колонки ищутся по заголовку. Комментарий: есть слово «Корректно» → Корректно, любой другой → Ошибка.
ETA_DID_HEADER = "Что сделал ассистент"       # D
ETA_DID_COL = "D"
ETA_COMMENT_COL = "H"                          # «Комментарий КСЭ»
ETA_ANSWERED = ["Ответил клиенту"]             # → «Ответил»
ETA_OPERATOR = ["Передал оператору"]           # → «Перевод на оператора»
ETA_CORRECT = "Корректно"
ETA_WRONG = "Ошибка"

# Что можно проставить вручную на странице (значение пишется в ячейку комментария)
CHOICES_MAIN = ["Корректно", "Ошибка", "Убрал из потока ассистента", "Уточнение статуса"]
CHOICES_ETA = ["Корректно", "Ошибка"]
CHOICES_ESC = ["Корректно", "Ошибка"]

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
    if re.search(r"(?<![а-я])некорректн", n):      # «Некорректно» — это ошибка, а не «Корректно»
        return "Ошибка"
    for name, words in MARKS:
        if any(w in n for w in words):
            return name
    return None


def eta_mark_of(comment) -> str | None:
    """Файл eta: «Корректно» в комментарии → Корректно; любой другой непустой текст → Ошибка
    («Некорректно» — тоже Ошибка). Пусто → None (нужно проставить вручную)."""
    n = norm(comment)
    if not n:
        return None
    if re.search(r"(?<![а-я])корректно", n):
        return ETA_CORRECT
    return ETA_WRONG


def tag_type(comment) -> str | None:
    """Тип, которым вы пометили обращение прямо в комментарии (например «Уточнение статуса»)."""
    n = norm(comment)
    for name, words in ROW_TYPES:
        if n and any(norm(w) in n for w in words):
            return name
    return None


def type_of(value, row_values=(), comment=None) -> str:
    tagged = tag_type(comment)
    if tagged:                       # явная пометка в комментарии важнее колонки «Тип запроса»
        return tagged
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


def eta_status_of(did):
    n = norm(did)
    if any(norm(p) in n for p in ETA_ANSWERED):
        return ST_ANSWERED, True
    if any(norm(p) in n for p in ETA_OPERATOR):
        return ST_OPERATOR, True
    if "ответил" in n:
        return ST_ANSWERED, False
    if "передал" in n or "оператор" in n:
        return ST_OPERATOR, False
    return ST_OTHER, False


def row_is_empty(ws, row: int) -> bool:
    return all(c.value in (None, "") for c in ws[row])


def new_acc():
    return {"stats": {t: {"Итого": 0, **{m: 0 for m, _ in MARKS}, "status": {st: 0 for st in STATUSES}}
                      for t in ORDER},
            "esc": {"Итого": 0, **{m: 0 for m in ESC_MARKS}},
            "pending": [], "unknown": [], "guessed": {}}


def _short(v, n=300):
    return re.sub(r"\s+", " ", str(v or "")).strip()[:n]


def _guess(acc, result, st):
    key = _short(result, 200) or "(пусто)"
    acc["guessed"].setdefault(key, [st, 0])[1] += 1


def count_main(ws, acc, src=0):
    """Лист «Обращения» отчёта queue_daily."""
    stats = acc["stats"]
    tcol = find_col(ws, TYPE_HEADER, TYPE_COL)
    ccol = find_col(ws, COMMENT_HEADER, COMMENT_COL)
    rcol = find_col(ws, RESULT_HEADER, RESULT_COL)
    id_col = find_col(ws, "Заявка", "A")
    cl_col = find_col(ws, "Запрос клиента", "G")
    for row in range(2, ws.max_row + 1):
        if row_is_empty(ws, row):
            continue
        comment = ws.cell(row, ccol).value
        t = type_of(ws.cell(row, tcol).value, [c.value for c in ws[row]], comment)
        stats[t]["Итого"] += 1
        result = ws.cell(row, rcol).value
        st, known = status_of(result)
        stats[t]["status"][st] += 1
        if not known:
            _guess(acc, result, st)
        m = mark_of(comment)
        if m:
            stats[t][m] += 1
        elif tag_type(comment):
            pass                                  # пометка типа («Уточнение статуса») — это не оценка
        elif norm(comment):
            acc["unknown"].append({"f": src, "sheet": ws.title, "row": row})
        else:
            acc["pending"].append({"f": src, "sheet": ws.title, "row": row, "kind": "main",
                                   "ticket": _short(ws.cell(row, id_col).value, 40), "type": t,
                                   "result": _short(result, 120), "text": _short(ws.cell(row, cl_col).value)})


def find_eta_sheet(wb):
    for ws in wb.worksheets:
        if any(norm(c.value) == norm(ETA_DID_HEADER) for c in ws[1]):
            return ws
    return None


def count_eta(ws, acc, src=0):
    """Лист «Дата доставки» файла eta_daily: тип «Дата доставки»."""
    t = acc["stats"][ETA_TYPE]
    dcol = find_col(ws, ETA_DID_HEADER, ETA_DID_COL)
    ccol = find_col(ws, COMMENT_HEADER, ETA_COMMENT_COL)
    id_col = find_col(ws, "Заявка", "A")
    cl_col = find_col(ws, "Запрос клиента", "G")
    for row in range(2, ws.max_row + 1):
        if row_is_empty(ws, row):
            continue
        t["Итого"] += 1
        did = ws.cell(row, dcol).value
        st, known = eta_status_of(did)
        t["status"][st] += 1
        if not known:
            _guess(acc, did, st)
        m = eta_mark_of(ws.cell(row, ccol).value)
        if m:
            t[m] += 1
        else:
            acc["pending"].append({"f": src, "sheet": ws.title, "row": row, "kind": "eta",
                                   "ticket": _short(ws.cell(row, id_col).value, 40), "type": ETA_TYPE,
                                   "result": _short(did, 120), "text": _short(ws.cell(row, cl_col).value)})


def count_esc(ws, acc, src=0):
    # Итого — как договорились: строки листа минус заголовок
    res = acc["esc"]
    res["Итого"] += ws.max_row - 1
    ccol = find_col(ws, COMMENT_HEADER, ESC_COMMENT_COL)
    heads = {norm(c.value): c.column for c in ws[1] if c.value not in (None, "")}
    col = lambda h, d: heads.get(norm(h), d)
    for row in range(2, ws.max_row + 1):
        if row_is_empty(ws, row):
            continue
        m = mark_of(ws.cell(row, ccol).value)
        if m in ESC_MARKS:
            res[m] += 1
        elif m is None and not norm(ws.cell(row, ccol).value):
            acc["pending"].append({"f": src, "sheet": ws.title, "row": row, "kind": "esc",
                                   "ticket": _short(ws.cell(row, col("Заявка", 1)).value, 40),
                                   "type": "Эскалация",
                                   "result": _short(ws.cell(row, col("Кого подключили", 7)).value, 120),
                                   "text": _short(f"{ws.cell(row, col('Офис', 4)).value or ''} · "
                                                  f"{ws.cell(row, col('Итог', 9)).value or ''}")})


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


def kind_of(wb):
    """'queue' (лист «Обращения»), 'eta' (лист с колонкой «Что сделал ассистент») или None."""
    if find_sheet(wb, MAIN_SHEET) is not None:
        return "queue"
    if find_eta_sheet(wb) is not None:
        return "eta"
    return None


def find_sheet(wb, name):
    want = norm(name)
    return next((ws for ws in wb.worksheets if norm(ws.title) == want), None)


def comment_col(ws, kind):
    default = {"main": COMMENT_COL, "eta": ETA_COMMENT_COL, "esc": ESC_COMMENT_COL}[kind]
    return find_col(ws, COMMENT_HEADER, default)


def apply_marks(path: Path, marks):
    """Пишет ручные отметки в КОПИЮ файла (path): marks = [{sheet, row, kind, value}].
    Допустимые значения зависят от вида строки; чужой текст в ячейке не затирается."""
    allowed = {"main": CHOICES_MAIN, "eta": CHOICES_ETA, "esc": CHOICES_ESC}
    wb = load_workbook(path)
    done = 0
    for m in marks:
        ws = find_sheet(wb, m.get("sheet", ""))
        kind, value, row = m.get("kind"), m.get("value"), m.get("row")
        if ws is None or kind not in allowed or value not in allowed[kind] or not isinstance(row, int):
            continue
        if not 2 <= row <= ws.max_row:
            continue
        col = comment_col(ws, kind)
        if ws.cell(row, col).value in (None, ""):
            ws.cell(row, col).value = value
            done += 1
    wb.save(path)
    return done


def build(paths, out: Path | None = None, source_names=None):
    """Считает ОДНУ сводную таблицу по одному или нескольким файлам (обычно queue_daily + eta_daily
    за одну дату) и сохраняет копию основного файла с листом «Итог».
    source_names — настоящие имена файлов (для даты и сообщений), если paths временные.
    Возвращает dict: out, rows [(подпись, число/дата, вид)], pending (строки без комментария: f, sheet, row,
    kind, ticket, type, result, text), unknown (непонятный комментарий: f, sheet, row), day, notes, kinds."""
    paths = [Path(p) for p in ([paths] if isinstance(paths, (str, Path)) else paths)]
    names = list(source_names or [p.name for p in paths])
    wbs, kinds = [], []
    for p, n in zip(paths, names):
        wb = load_workbook(p)
        k = kind_of(wb)
        if k is None:
            raise SummaryError(f"«{n}»: не нашла ни листа «{MAIN_SHEET}», ни листа с колонкой «{ETA_DID_HEADER}». "
                               f"Листы в файле: {', '.join(wb.sheetnames)}")
        if k == "queue" and find_sheet(wb, ESC_SHEET) is None:
            raise SummaryError(f"«{n}»: нет листа «{ESC_SHEET}». Есть: {', '.join(wb.sheetnames)}")
        wbs.append(wb)
        kinds.append(k)
    acc = new_acc()
    for i, (wb, k) in enumerate(zip(wbs, kinds)):
        if k == "queue":
            count_main(find_sheet(wb, MAIN_SHEET), acc, i)
            count_esc(find_sheet(wb, ESC_SHEET), acc, i)
        else:
            count_eta(find_eta_sheet(wb), acc, i)
    days = [date_from_name(n) for n in names]
    day = next((d for d in days if d), None)
    notes = []
    if len({d for d in days if d}) > 1:
        notes.append("В именах файлов разные даты — это разные дни, считайте их отдельно: "
                     + ", ".join(f"{n} ({d.strftime('%d.%m.%Y') if d else 'без даты'})" for n, d in zip(names, days)))
    main_i = kinds.index("queue") if "queue" in kinds else 0
    rows = write_summary(wbs[main_i], acc["stats"], acc["esc"], day)
    out = Path(out) if out else paths[main_i].with_name(paths[main_i].stem + "_итог.xlsx")
    wbs[main_i].save(out)
    rows = [(label.replace(" оглавление", ""),
             value.strftime("%d.%m.%Y") if isinstance(value, date) else value, kind)
            for label, value, kind in rows]
    notes += [f"«Итог» = «{k}» ×{n}: нет в списке, засчитано как «{st}». Если это не так — "
              f"добавьте фразу в STATUS_PHRASES / ETA_ANSWERED / ETA_OPERATOR (hde_summary.py)."
              for k, (st, n) in acc["guessed"].items()]
    pending = acc["pending"]
    return {"out": out, "rows": rows, "pending": pending, "unknown": acc["unknown"], "day": day,
            "notes": notes, "kinds": kinds, "main_index": main_i}


def main():
    if len(sys.argv) > 1:
        paths = [Path(a) for a in sys.argv[1:]]
    else:
        files = [f for f in Path(".").glob("*.xlsx")
                 if not f.name.startswith("~$") and not f.stem.endswith("_итог")]
        if not files:
            sys.exit("Нет .xlsx в папке. Запуск: python hde_summary.py queue_daily_ГГГГММДД.xlsx [eta_daily_ГГГГММДД.xlsx]")
        paths = [max(files, key=lambda f: f.stat().st_mtime)]
    print("Файл(ы):", ", ".join(p.name for p in paths))
    try:
        res = build(paths)
    except SummaryError as e:
        sys.exit(str(e))
    except PermissionError:
        sys.exit("Не могу сохранить итог — закройте его в Excel и запустите снова.")
    if not res["day"]:
        print("! В имени файла нет даты (queue_daily_ГГГГММДД) — в заголовках блоков дата не проставлена.")
    for label, value, kind in res["rows"]:
        print(("\n" if kind == "head" else "  ") + label + ("" if value is None else f": {value}"))
    pend = [p for p in res["pending"] if p["kind"] != "esc"]
    if pend:
        print(f"\n! Без комментария строк: {len(pend)} (например: {[p['row'] for p in pend[:10]]}) — "
              "они вошли в «Итого», но не в Корректно/Ошибка/Убрал. Проставьте их на странице сводки.")
    esc_pend = [p for p in res["pending"] if p["kind"] == "esc"]
    if esc_pend:
        print(f"! Эскалации без комментария: {len(esc_pend)}")
    for n in res["notes"]:
        print("! " + n)
    if res["unknown"]:
        print(f"! Непонятный комментарий в строках: {[u['row'] for u in res['unknown'][:10]]} — проверьте написание.")
    print("\nГотово:", res["out"])


if __name__ == "__main__":
    main()
