import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "app"))
import hde_summary as s  # noqa: E402
import hde_rules as r  # noqa: E402
from openpyxl import Workbook, load_workbook  # noqa: E402

HEAD = ["Заявка", "Время", "Тип запроса", "Тема", "Накладная", "Итог", "Запрос клиента", "Причина / примечание",
        "Комментарий КСЭ"]
ANS = ["Возврат оформлен + ответ клиенту", "Дата доставки изменена + ответ клиенту",
       "Дата недоступна → клиенту отправлен список вариантов",
       "Дата уже стоит в УПД → ответ клиенту по шаблону", "Запрос подтверждения отмены → ответ клиенту",
       "Отмена невозможна → клиенту дан ответ + оператору"]
OPER = ["Подтверждение просят, а отмены не было → оператору", "Сбор по заказу ещё не забран → оператору",
        "Сегодня или завтра УПД не дал → оператору", "Не удалось автоматически → оператору"]
OTH = ["Не запрос на отмену → оператору (предохранитель)", "Не чистая отмена (претензия/уточнение) → оператору"]


def row(typ="Отмена", result=ANS[0], comment=None, subject="", client="текст"):
    return [1, "10:00", typ, subject, "", result, client, "", comment]


def book(rows, esc_rows=3):
    wb = Workbook()
    ws = wb.active
    ws.title = "Обращения"
    ws.append(HEAD)
    for x in rows:
        ws.append(x)
    e = wb.create_sheet("Эскалации")
    e.append(["h"] * 11)
    for _ in range(esc_rows):
        e.append(["x"] * 10 + [None])
    return wb


def build(wb):
    with tempfile.TemporaryDirectory() as d:
        p = Path(d) / "queue_daily_20261201.xlsx"
        wb.save(p)
        res = s.build(p, Path(d) / "o.xlsx")
        return None, res["rows"], res["notes"]


def val(rows, *path):
    """Значение строки по цепочке подписей: val(rows, 'Ответ ИИ', 'Ответил')."""
    started = False
    want = list(path)
    for label, v, kind in rows:
        if kind == "head":
            started = label == want[0]
            continue
        if started and label == want[1]:
            return v
    raise KeyError(path)


class Statuses(unittest.TestCase):
    def test_every_listed_phrase_maps_to_its_status(self):
        for p in ANS:
            self.assertEqual(s.status_of(p), (s.ST_ANSWERED, True), p)
        for p in OPER:
            self.assertEqual(s.status_of(p), (s.ST_OPERATOR, True), p)
        for p in OTH:
            self.assertEqual(s.status_of(p), (s.ST_OTHER, True), p)

    def test_arrow_and_case_do_not_matter(self):
        self.assertEqual(s.status_of("дата недоступна -> клиенту отправлен список вариантов"), (s.ST_ANSWERED, True))
        self.assertEqual(s.status_of("СБОР ПО ЗАКАЗУ ЕЩЁ НЕ ЗАБРАН → ОПЕРАТОРУ"), (s.ST_OPERATOR, True))

    def test_unknown_values_are_guessed_and_flagged(self):
        self.assertEqual(s.status_of("Уже доставлено → ответ клиенту"), (s.ST_ANSWERED, False))
        self.assertEqual(s.status_of("Разные вопросы по накладным → оператору"), (s.ST_OPERATOR, False))
        self.assertEqual(s.status_of("что-то новое"), (s.ST_OTHER, False))
        self.assertEqual(s.status_of(None), (s.ST_OTHER, False))


class StatusType(unittest.TestCase):
    def test_type_column_value(self):
        self.assertEqual(s.type_of("Уточнение статуса"), "Уточнение статуса")
        self.assertEqual(s.type_of("Отмена"), "Отмена")

    def test_phrase_anywhere_in_row_when_type_is_other_or_empty(self):
        rowv = [1, "10:00", "Другое", "Уточнение статуса заказа", "", "Не удалось автоматически → оператору"]
        self.assertEqual(s.type_of("Другое", rowv), "Уточнение статуса")
        self.assertEqual(s.type_of(None, rowv), "Уточнение статуса")
        self.assertEqual(s.type_of("Другое", [1, "x"]), "Другое")

    def test_ready_type_is_not_overridden_by_row_text(self):
        rowv = [1, "10:00", "Отмена", "Уточнение статуса", "", ANS[0]]
        self.assertEqual(s.type_of("Отмена", rowv), "Отмена")


class Summary(unittest.TestCase):
    def setUp(self):
        self.rows_in = (
            [row("Отмена", ANS[0], "Корректно") for _ in range(3)]
            + [row("Отмена", OPER[3], "Ошибка")]
            + [row("Перенос", ANS[1], "Корректно"), row("Перенос", OPER[2])]
            + [row("Уточнение статуса", ANS[0]), row("Уточнение статуса", OPER[3], "Убрал из потока")]
            + [row("Другое", OTH[0]), row("Другое", OTH[1]), row("Другое", "Уже доставлено → ответ клиенту")]
            + [row("Другое", OPER[0], subject="Уточнение статуса заказа")]   # попадёт в новый тип по тексту строки
        )
        _, self.rows, self.notes = build(book(self.rows_in, esc_rows=5))

    def test_totals_and_sums_are_consistent(self):
        total = len(self.rows_in)
        self.assertEqual(self.rows[0][1], total)
        overall = [val(self.rows, "Ответ ИИ", k) for k in (s.ST_ANSWERED, s.ST_OPERATOR, s.ST_OTHER)]
        self.assertEqual(sum(overall), total)
        self.assertEqual(val(self.rows, "Ответ ИИ", "Итого (с эскалациями)"), total + 5)
        self.assertEqual(val(self.rows, "Ответ ИИ", "Эскалация"), 5)

    def test_per_type_status_counts(self):
        h = lambda t, k: val(self.rows, f"{t} — ответ ИИ", k)
        self.assertEqual((h("Отмена", "Итого"), h("Отмена", "Ответил"), h("Отмена", "Перевод на оператора")), (4, 3, 1))
        self.assertEqual((h("Перенос", "Ответил"), h("Перенос", "Перевод на оператора")), (1, 1))
        self.assertEqual((h("Уточнение статуса", "Итого"), h("Уточнение статуса", "Ответил"),
                          h("Уточнение статуса", "Перевод на оператора")), (3, 1, 2))
        self.assertEqual((h("Другое", "Итого"), h("Другое", "Другое"), h("Другое", "Ответил")), (3, 2, 1))
        for t in s.ORDER:
            self.assertEqual(sum(h(t, k) for k in s.STATUSES), h(t, "Итого"), t)

    def test_corrections_blocks_still_work_for_new_type(self):
        self.assertEqual(val(self.rows, "Уточнение статуса", "Итого"), 3)
        self.assertEqual(val(self.rows, "Уточнение статуса", "Убрал из потока ассистента"), 1)
        self.assertEqual(val(self.rows, "Оценка", "Корректно"), 4)
        self.assertEqual(val(self.rows, "Эскалация", "Итого"), 5)

    def test_unknown_result_is_reported(self):
        self.assertEqual(len(self.notes), 1)
        self.assertIn("Уже доставлено", self.notes[0])


ETA_HEAD = ["Заявка", "Время", "Накладные", "Что сделал ассистент", "Статус", "Текст ответа", "Запрос клиента",
            "Комментарий КСЭ"]


def eta_row(did, comment=None, n="#1"):
    return [n, "10:00", "1-2", did, "x", "y", "запрос", comment]


def eta_book(rows):
    wb = Workbook()
    ws = wb.active
    ws.title = "Дата доставки"
    ws.append(ETA_HEAD)
    for x in rows:
        ws.append(x)
    ws.append([None] * 8)                      # пустая строка в конце, как в реальном файле
    return wb


def save(wb, d, name):
    p = Path(d) / name
    wb.save(p)
    return p


class Eta(unittest.TestCase):
    def test_comment_rules(self):
        self.assertEqual(s.eta_mark_of("Корректно"), "Корректно")
        self.assertEqual(s.eta_mark_of("корректно\nКлиент приложил файл"), "Корректно")
        self.assertEqual(s.eta_mark_of("Некорректно\nНе берем в работу второй номер"), "Ошибка")
        self.assertEqual(s.eta_mark_of("Отвечаем по шаблону Лист Пробл, С2-3"), "Ошибка")
        self.assertIsNone(s.eta_mark_of(None))
        self.assertIsNone(s.eta_mark_of("  "))

    def test_status_from_column_d(self):
        self.assertEqual(s.eta_status_of("Ответил клиенту"), (s.ST_ANSWERED, True))
        self.assertEqual(s.eta_status_of("Передал оператору"), (s.ST_OPERATOR, True))
        self.assertEqual(s.eta_status_of("что-то иное")[1], False)

    def test_nekorrektno_is_error_in_queue_files_too(self):
        self.assertEqual(s.mark_of("Некорректно"), "Ошибка")
        self.assertEqual(s.mark_of("Корректно"), "Корректно")

    def test_eta_only_file(self):
        wb = eta_book([eta_row("Ответил клиенту", "Корректно"), eta_row("Передал оператору", "Корректно", "#2"),
                       eta_row("Передал оператору", "Некорректно\nнет", "#3"), eta_row("Передал оператору", None, "#4")])
        with tempfile.TemporaryDirectory() as d:
            res = s.build([save(wb, d, "eta_daily_20261214.xlsx")], Path(d) / "o.xlsx")
        rows = res["rows"]
        self.assertEqual(rows[0][1], 4)                                  # пустая строка не считается
        self.assertEqual(val(rows, "Дата доставки", "Итого"), 4)
        self.assertEqual(val(rows, "Дата доставки", "Корректно"), 2)
        self.assertEqual(val(rows, "Дата доставки", "Ошибка"), 1)
        self.assertEqual(val(rows, "Дата доставки — ответ ИИ", "Ответил"), 1)
        self.assertEqual(val(rows, "Дата доставки — ответ ИИ", "Перевод на оператора"), 3)
        self.assertEqual([(p["kind"], p["ticket"]) for p in res["pending"]], [("eta", "#4")])

    def test_two_files_one_date_make_one_table_and_marks_recount(self):
        q = book([row("Отмена", ANS[0], "Корректно"), row("Отмена", OPER[3])], esc_rows=2)
        e = eta_book([eta_row("Ответил клиенту", "Корректно"), eta_row("Передал оператору", None, "#9")])
        with tempfile.TemporaryDirectory() as d:
            pq, pe = save(q, d, "queue_daily_20261212.xlsx"), save(e, d, "eta_daily_20261212.xlsx")
            res = s.build([pq, pe], Path(d) / "o.xlsx")
            self.assertEqual(res["notes"], [])                           # даты одинаковые — предупреждения нет
            self.assertEqual(res["rows"][0][1], 4)                       # 2 queue + 2 eta
            self.assertEqual(val(res["rows"], "Ответ ИИ", "Итого (с эскалациями)"), 6)
            kinds = sorted(p["kind"] for p in res["pending"])
            self.assertEqual(kinds, ["esc", "esc", "eta", "main"])
            # ручные отметки: пишутся в копию, пересчёт учитывает
            value = {"eta": "Ошибка", "main": "Уточнение статуса", "esc": "Корректно"}
            for i, path in enumerate((pq, pe)):
                s.apply_marks(path, [{"sheet": p["sheet"], "row": p["row"], "kind": p["kind"], "value": value[p["kind"]]}
                                     for p in res["pending"] if p["f"] == i])
            res2 = s.build([pq, pe], Path(d) / "o2.xlsx")
            self.assertEqual(res2["pending"], [])
            self.assertEqual(val(res2["rows"], "Дата доставки", "Ошибка"), 1)
            self.assertEqual(val(res2["rows"], "Уточнение статуса", "Итого"), 1)   # пометка в комментарии = тип
            self.assertEqual(val(res2["rows"], "Эскалация", "Корректно"), 2)

    def test_different_dates_warn(self):
        q = book([row()])
        e = eta_book([eta_row("Ответил клиенту", "Корректно")])
        with tempfile.TemporaryDirectory() as d:
            res = s.build([save(q, d, "queue_daily_20261212.xlsx"), save(e, d, "eta_daily_20261214.xlsx")], Path(d) / "o.xlsx")
        self.assertTrue(any("разные даты" in n for n in res["notes"]))

    def test_marks_are_validated_and_never_overwrite(self):
        e = eta_book([eta_row("Ответил клиенту", "Корректно"), eta_row("Передал оператору", None, "#9")])
        with tempfile.TemporaryDirectory() as d:
            p = save(e, d, "eta_daily_20261212.xlsx")
            n = s.apply_marks(p, [{"sheet": "Дата доставки", "row": 2, "kind": "eta", "value": "Ошибка"},      # занято
                                  {"sheet": "Дата доставки", "row": 3, "kind": "eta", "value": "Убрал"},       # нельзя для eta
                                  {"sheet": "Дата доставки", "row": 3, "kind": "eta", "value": "Корректно"},
                                  {"sheet": "Нет такого", "row": 3, "kind": "eta", "value": "Корректно"},
                                  {"sheet": "Дата доставки", "row": 999, "kind": "eta", "value": "Корректно"}])
            ws = load_workbook(p)["Дата доставки"]
            self.assertEqual((n, ws["H2"].value, ws["H3"].value), (1, "Корректно", "Корректно"))

    def test_comment_tag_overrides_type_column(self):
        self.assertEqual(s.type_of("Перенос", [], "Уточнение статуса"), "Уточнение статуса")


class ManualMarking(unittest.TestCase):
    def make(self):
        wb = book([row("Отмена", ANS[0], client="Отмена заказа"), row("Отмена", OPER[3]), row("Отмена", OPER[3], "Ошибка")])
        wb["Обращения"].append([None] * 9)            # пустая строка в конце не должна попасть в диапазон
        return wb

    def test_dropdown_and_highlight_on_comment_column_only(self):
        wb = self.make()
        r.apply_report(wb, log=lambda *a: None)
        ws = wb["Обращения"]
        dvs = ws.data_validations.dataValidation
        self.assertEqual([(str(d.sqref), d.formula1) for d in dvs],
                         [("I2:I4", '"Корректно,Ошибка,Убрал из потока ассистента"')])
        self.assertFalse(dvs[0].showErrorMessage)          # можно вписать и свой текст
        self.assertEqual([str(c.sqref) for c in ws.conditional_formatting], ["I2:I4"])

    def test_rerun_does_not_duplicate_rules(self):
        wb = self.make()
        for _ in range(3):
            r.apply_report(wb, log=lambda *a: None)
            r.apply_escalations(wb, log=lambda *a: None)
        ws = wb["Обращения"]
        self.assertEqual(len(ws.data_validations.dataValidation), 1)
        self.assertEqual(len(list(ws.conditional_formatting)), 1)

    def test_survives_save_and_reload_and_does_not_overwrite_manual_text(self):
        wb = self.make()
        r.apply_report(wb, log=lambda *a: None)
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "a.xlsx"
            wb.save(p)
            ws = load_workbook(p)["Обращения"]
            self.assertEqual(len(ws.data_validations.dataValidation), 1)
            self.assertEqual(ws["I2"].value, "Корректно")
            self.assertEqual(ws["I3"].value, None)
            self.assertEqual(ws["I4"].value, "Ошибка")


if __name__ == "__main__":
    unittest.main()
