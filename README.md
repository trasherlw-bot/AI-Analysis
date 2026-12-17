# HDE AI Analysis

Web tool around `hde_ai_analysis.py`. You give it an Excel file with HelpDeskEddy ticket numbers (column **Заявка**).
It downloads the tickets, masks personal data, groups tickets that share one conversation id, and writes the result columns
back into a copy of the workbook. Served at `http://trasherlw.fvds.ru/hde-analysis/`, protected by a password.

## Where things are
| Path | What |
|---|---|
| `/opt/hde-analysis/data/inbox/` | **put your .xlsx files here** (WinSCP) or upload them on the page |
| `/opt/hde-analysis/data/work/` | per-file working copy, result and ticket cache (safe to delete; tickets will be downloaded again) |
| `/opt/hde-analysis/.env` | HDE email and API key, page password. **Secret: keep `chmod 600`, never share** |
| `app/hde_ai_analysis.py` | your script. Only 3 lines changed (read `HDE_DOMAIN`, `DATA_DIR`, `HDE_BASE_URL` from the environment) |
| `app/hde_summary.py` | summary table (Итог) from a processed file **after** all «Комментарий КСЭ» are filled in. Page: `/hde-analysis/summary.html`, or locally: `python hde_summary.py file.xlsx` |
| `nginx-hde-analysis.conf` | nginx rules for `/hde-analysis/` |
| `hub-index.html` | project hub page with the third card |

## Everyday commands (run in /opt/hde-analysis)
    sudo docker compose ps
    sudo docker compose logs --tail 100 hde-analysis
    sudo docker compose up -d --build        # after changing code or INSTALL_NATASHA
    sudo docker compose up -d                # after editing .env

## Changing the HDE API key later
    sudo nano /opt/hde-analysis/.env         # edit HDE_API_KEY
    cd /opt/hde-analysis && sudo docker compose up -d

## Personal names (natasha)
Without `natasha` the script masks emails, phones, links and long numbers, but **not personal names**.
To also mask names set `INSTALL_NATASHA=true` in `.env` and run `sudo docker compose up -d --build`.
It needs roughly 300 MB extra RAM while a job runs; the container is limited to 400 MB, so on a 1 GB server
check the load first (`free -h`) and stop other heavy jobs.

## Two kinds of input file
**1. Ready daily report** (sheet «Обращения» with the columns «Итог» and «Запрос клиента»; normally also «Сводка», «Эскалации»).
Nothing is downloaded from HelpDeskEddy, no HDE key is needed. The script only writes **Корректно** into the column
**«Комментарий КСЭ»** (found by its header, not by letter) and never overwrites a cell that already has your text.
Sheet «Обращения», any one of:
- **Подтверждение отмены:** «Итог» = «Запрос подтверждения отмены → ответ клиенту».
- **Отмена:** the client text (**Запрос клиента**) or the subject (**Тема**) contains a cancel/refusal word (отмена, отказался,
  возврат, вернуть, аннулировать, не актуален, передумал …) **and** «Итог» = «Возврат оформлен + ответ клиенту» (or
  «Отменена часть списка → остальное оператору», or the note contains one of the two old "return registered" phrases).
- **Перенос даты:** the client text or the subject asks to change/move the delivery date **and** «Итог» is one of
  «Дата доставки изменена + ответ клиенту», «Дата уже стоит в УПД → ответ клиенту по шаблону»,
  «Дата недоступна → клиенту отправлен список вариантов».

Sheet «Эскалации» («Комментарий КСЭ»): «Кого подключили» = «Управляющий офисом», the domain of the address in «Адрес» equals the domain of
the **«Кому:»** address in «Изначальные адресаты» (addresses after «Копия:» are ignored), and either «Итог» ≠ «Ждёт рабочего времени офиса»,
or it is equal and the time in «Время» (UTC+3) is outside 09:00–18:00 in the region of «Офис». Regions missing from the timezone table
(`REGION_UTC`) are listed in the log and skipped. Other roles («Региональный управляющий», «ОКОВРС») are not checked automatically.

At the end the log lists what is left for manual review, grouped by «Итог».
The phrases and keywords are constants at the top of `app/hde_rules.py`.

**2. Plain list of ticket numbers** (column «Заявка», no ready report): the tickets are downloaded from HDE (rate limit below) and
the file gets the columns «ID переписки», «Запрос клиента», «Ответы ИИ», «Диалог (размечено)». If the file name contains a date
(`queue_daily_20261025.xlsx`), «Запрос клиента» holds only that day's `Клиент: … / ИИ: …` pairs.

Tests: `python -m unittest discover -s tests`

## API limit (only when tickets are downloaded)
HelpDeskEddy allows 300 requests/min per account and blocks the account for 20 minutes when exceeded. The script keeps a
sliding 60-second window at 90% of the limit (`HDE_RATE_LIMIT_RPM`, `HDE_RATE_SAFETY`), slows down when the response
headers report an almost empty quota, and on HTTP 429 stops at once (no retries) and keeps the tickets already downloaded.
Run it again after about 20 minutes.

## Limits and safety
- One job at a time. The container is limited to 0.5 CPU and 400 MB RAM so it cannot starve the dashboard or tracker.
- Upload limit 25 MB, `.xlsx` only.
- The port (3003) is bound to 127.0.0.1; only nginx can reach it.
- Enable HTTPS before using the page from outside your home network, otherwise the password is sent unencrypted.

## Summary (HDE Сводка)
Page `http://trasherlw.fvds.ru/hde-analysis/summary.html` (same password). Upload the processed report(s) with comments filled in and get
the totals: Итого = all обращения; «Оценка» = Корректно / Ошибка / Убрал из потока over all обращения;
per «Тип запроса» (Отмена, Подтверждение отмены, Перенос, Уточнение статуса, Другое) — Итого / Корректно / Ошибка / Убрал из потока;
Эскалация — rows on sheet «Эскалации» minus the header, Корректно / Ошибка.
**«Ответ ИИ»** block (at the bottom, so the rows above keep their places): by column «Итог» every обращение is
«Ответил» / «Перевод на оператора» / «Другое» (phrase lists in `STATUS_PHRASES`), overall and per type; «Эскалация» = all rows of the
«Эскалации» sheet, and «Итого (с эскалациями)» = all обращения + эскалации. A value of «Итог» that is not in the lists is classified by meaning
(«клиенту» → Ответил, only «оператору» → Перевод, else Другое) and the page lists it so you can add the phrase.
«Уточнение статуса»: «Тип запроса» has that value, or (when the type is «Другое»/empty) the phrase appears anywhere in the row.
The downloaded file is a copy of yours with the «Итог» sheet first.
**Manual marking:** after the automatic pass, the «Комментарий КСЭ» column (and on «Эскалации») gets a drop-down
(Корректно / Ошибка / Убрал из потока ассистента) and empty cells are highlighted yellow; the highlight disappears when you fill the cell.
**Two file types, one table per date.** `queue_daily_YYYYMMDD.xlsx` (sheets Обращения / Эскалации) and `eta_daily_YYYYMMDD.xlsx`
(sheet «Дата доставки»: ticket-type «Дата доставки»). Select both at once: files with the same date in the name are
combined into ONE table, different dates give separate tables. The eta tickets count in every total.
In an eta file column D «Что сделал ассистент» = «Ответил клиенту» → Ответил, «Передал оператору» → Перевод на оператора;
column H «Комментарий КСЭ» containing «Корректно» → Корректно, any other text (incl. «Некорректно») → Ошибка.
**Rows without a comment** are listed on the page (including «Эскалации»): pick Корректно / Ошибка / (Убрал из потока ассистента /
Уточнение статуса for Обращения) and press «Применить отметки и пересчитать». The marks are written into server-side copies; download
«… с отметками» to keep them. A comment «Уточнение статуса» in column I makes the row that type (it is not an evaluation).
CLI: `python hde_summary.py queue_daily_20261212.xlsx eta_daily_20261212.xlsx` (several files = one table).
Rules (column names, words to look for) are in the settings block at the top of `app/hde_summary.py`.
Uploaded copies and results are stored in `data/work/summary/` and deleted after a day.
