# Seller.pro R93 — полный аудит достоверности данных

**Дата:** 20 августа 2026  
**Исходная версия:** `main` commit `31590183169dbde07a31588592fa559cc14a68cc` (R92)  
**Версия исправлений:** `2026.08.20-r93-confirmed-data-truth`  
**Объект проверки:** точный снимок 169 файлов R92; исходные blob SHA до изменений совпали, расхождений — 0.

Аудит охватил Seller OpenAPI, manager-cabinet API, парсеры, Finance/FBO/FBS/DBS,
SQLite, cache/snapshot, 14 фоновых workers, Telegram, PDF, Excel и
мульти-магазинные агрегаты. Проверены 1 023 top-level определения `main.py`,
доменные модули и все клиентские цепочки, в которых появляется число.

## A. ИТОГ

**ЧАСТИЧНО.**

Коду R93 можно доверять в проверенных контрактах и фикстурах: он либо показывает
подтверждённое RAW/CALCULATED значение, либо возвращает `Данные временно
недоступны`. Полная регрессия — **476/476**, обязательные сквозные сверки потерь
и продаж прошли.

Но этот снимок **не развёрнут на BotHost** и не сверялся с текущими live-данными
магазина 41000. Поэтому утверждение «production уже показывает правильные
цифры» было бы недоказанным. Окончательное `ДА` возможно только после deploy и
live-reconciliation по инструкции `BOT_HOST_UPDATE_R93.md`.

Правило R93:

| Категория | Что разрешено показывать |
|---|---|
| RAW | Поле из валидного полного ответа Uzum с provenance |
| CALCULATED | Формула только из подтверждённых RAW-строк одного scope/периода |
| UNAVAILABLE | Число скрывается; показывается причина недоступности |
| GUESSED | Запрещено в клиентских Telegram/PDF/Excel |

Статусы данных: `SUCCESS_EMPTY`, `SUCCESS_WITH_DATA`, `API_ERROR`, `AUTH_ERROR`,
`RATE_LIMIT`, `TIMEOUT`, `PARSING_ERROR`, `INCOMPLETE`, `STALE`, `UNAVAILABLE`,
`LEGACY_UNVERIFIED`. Только первые два считаются подтверждёнными.

## B. КРИТИЧЕСКИЕ ОШИБКИ

| Приоритет | Файл / функция | Проблема и искажённые данные | Почему | Как исправлено |
|---|---|---|---|---|
| P0 | `main.py`: `check_loss_defect_once`, `_load_all_time_loss_rows` | Loss-worker мог получить расширенные manager-данные от имени одного пользователя и разослать их другим; ручной отчёт получателя работал с его более узким scope | Группировка была по токену, а entitlement manager-cabinet — пользовательский | Получатели разбиваются по manager scope; worker и отчёт получают один scoped `TruthSnapshot` |
| P0 | `loss_history/r92_invoice_only_lower_bound.py`, `loss_history/r93_confirmed_truth.py` | Математический нижний предел FBO мог называться точной потерей | У строк были `confirmed_loss=False` и `claim_eligible=False`, но старый клиентский путь их публиковал | R93 оставляет lower bound только в admin diagnostic; клиент видит только confirmed exact rows |
| P0 | `main.py`: `_build_noorza_today_stats`, `_normalize_finance_rows`, digest/report reducers | Отсутствующие quantity, commission, logistics и payout превращались в нули | `or 0`, неполные строки и раздельные поля смешивались с подтверждённым `sellerProfit` | Введены независимые completeness-флаги; неизвестные поля остаются `None`, итог скрывается |
| P0 | `main.py`, `seller_pdf_report.py`, `seller_reports_legacy.py`, `app/premium_workbook.py` | PDF/Excel повторно превращали `None` в `0`; неизвестные итоги выглядели реальными | Presentation-слой заново применял числовые fallback | Ячейки и PDF-поля остаются пустыми/`—`; totals не строятся при неполном покрытии |
| P0 | `main.py`: `_all_shops_business_stats`, `_collect_market_daily_report`, multi-shop digest | Общий итог суммировал известный магазин, игнорируя неизвестный; coverage мог печататься как 0% | Агрегатор не переносил completeness каждого магазина | Финансовый блок скрывается при любой неполной части; подтверждённая выручка остаётся отдельной метрикой |
| P0 | `main.py`, `uzum_client.py`, `uzum_cabinet.py`: paginated loaders | Достижение `max_pages` могло вернуть частичный список как полный | Остановка проверялась только по размеру страницы, без `total/totalPages/hasNext` | `PaginationEvidence.require_complete()` запрещает обновлять snapshot/report неполным ответом |
| P0 | `uzum_client.py`, `uzum_cabinet.py` | HTTP 2xx с невалидным JSON мог стать `{}` и выглядеть как подтверждённый пустой ответ | Ошибка парсинга подавлялась удобным fallback | Невалидный JSON — `PARSING_ERROR`; пустой результат не сертифицируется |
| P0 | `main.py`: dashboard/unit-cost/report caches | Устаревшая себестоимость могла участвовать в прибыли как live | TTL/свежесть не входили в доказательство расчёта | Stale cost исключается; прибыль доступна только при полном свежем Finance/purchasePrice coverage |
| P1 | `main.py`: loss/stock/FBO workers, `_deliver_pending_notifications` | Два процесса могли отправить один alert до дедупликации | Telegram вызывался до атомарной фиксации event key | Durable outbox, unique key и межпроцессный lease; baseline двигается после фиксации события |
| P1 | `main.py`: FBO acceptance reducers | `отправлено − принято` могло интерпретироваться как потеря во время приёмки | Разные операционные состояния сводились к одной арифметике | Недопринятое остаётся `pending/unknown`; потерей не считается без подтверждённого loss source |
| P1 | `main.py`: Finance watcher state | Невалидная Finance-строка могла продвинуть baseline и скрыть будущую исправленную продажу | Identity сохранялась до доказательства quantity/amount | Неполная строка не сохраняется как обработанная и не создаёт ложный alert/zero |
| P1 | `main.py`, отчёты | Наивное серверное время могло менять границу «сегодня» | Использовался `datetime.now()` без бизнес-зоны | Клиентские периоды нормализованы в UTC+5 (`Asia/Tashkent`/`UZT`); отчётный генератор больше не использует наивное now |
| P2 | `main.py` | Недостижимый старый Excel-builder содержал вторую финансовую формулу | Legacy tail оставался после немедленного `return` | 468 строк удалены; один builder вынесен в `app/premium_workbook.py` |
| P2 | release metadata | README, `APP_BUILD`, `RELEASE_VERSION` и manifest описывали разные релизы | Метаданные не обновлялись вместе с кодом | Все идентификаторы сведены к R93; manifest пересчитан по полному дереву |

## C. РАСХОЖДЕНИЕ ПОТЕРЬ

### Почему приходило уведомление

Worker объединял подключения по токену. Если первый пользователь группы имел
manager-cabinet access, worker загружал более широкий набор потерь и мог
разослать его всем пользователям той же группы. Дополнительно R92 мог
публиковать invoice-only lower bound как будто это точная потеря.

### Почему ручной отчёт потом показывал 0

Ручной отчёт заново выполнял scan с правами конкретного получателя. У него мог
не быть manager scope, а Seller OpenAPI мог не подтверждать `quantityMissing`.
Отчёт и worker, таким образом, использовали разные доступы и разные сущности.
При ошибке/неполноте некоторые ветки также смешивали «неизвестно» с пустым
результатом.

### Какой результат был правильным

По историческому инциденту нельзя доказанно выбрать ни число из уведомления, ни
ноль из отчёта: не сохранён общий подтверждённый snapshot того момента. Поэтому
правильным поведением было **не показывать точное число**, пока один и тот же
Uzum source не подтвердит строки.

Контрольные данные Market Plus `94 SKU / 213 шт.` относятся к исторической
сверке и QA-fixture, а не доказывают текущую production-величину магазина 41000.

### Что исправлено

1. `_build_loss_truth_snapshot` формирует канонический снимок с `shop_id`,
   endpoint, scope, status, fetched_at и детальными SKU-строками.
2. Worker и ручные отчёты используют одни confirmed rows; lower bounds удалены
   из клиентского слоя.
3. Event key включает ID loss/damage snapshots и строки изменений.
4. Событие сначала записывается в durable outbox, затем меняется baseline.
5. Перед отложенной доставкой positive delta повторно сверяется с последним
   snapshot; исчезнувшее неподтверждённое событие подавляется с
   `DATA_RECONCILIATION_FAILED`.
6. Integration test доказывает: `SKU-A=2`, `SKU-B=3`, source=5,
   notification=5, report=5, Excel=5, PDF=5.

Инварианты:

```text
sum(truth.rows.quantity) == displayed_loss_quantity
loss_notification_snapshot_id == loss_report_snapshot_id
sum(notification.missing_delta) == report.quantity
```

## D. ПРОДАЖИ

Единый source of truth клиентских продаж — нормализованные строки
`GET /v1/finance/orders` одного `shop_id`, периода и UZT-границы. FBS order API
используется для операционного статуса/обогащения, но не подменяет финансовый
итог.

| Поверхность | Результат проверки | R93-контракт |
|---|---|---|
| Мгновенные уведомления | Проверено | Finance identity; неполная quantity/amount не двигает baseline |
| Ежечасные продажи | Проверено | Durable `sales_digest_queue`; completeness сохраняется в БД |
| Продажи сегодня | Проверено | `_build_noorza_today_stats`; UZT; rows/units/revenue completeness |
| Утренний/дневной отчёт | Проверено | Тот же normalized Finance reducer и тот же период |
| Месячный/period report | Проверено | Полная пагинация; дубли по canonical identity исключаются |
| Telegram | Проверено | Не печатает отсутствующие деньги или quantity как 0 |
| Excel | Проверено | Те же rows; неизвестные cells пустые; total скрывается |
| PDF | Проверено | Те же rows; неизвестные fields показываются `—` |
| Multi-shop | Проверено | Scope каждого магазина изолирован; неполный shop блокирует общий finance total |

Сквозной тест:

```text
Order-1 = 100 000
Order-2 = 200 000
Order-3 = 300 000
Source = Hourly = Telegram = Excel = PDF = 600 000 сум
```

`sellerProfit` может подтверждать payout даже без полной разбивки удержаний.
При этом детализация commission/logistics маркируется неполной, а чистая
прибыль не показывается без полного purchasePrice и expense coverage.

## E. ВСЕ ПРОВЕРЕННЫЕ ФУНКЦИИ

Матрица группирует низкоуровневые helpers по единой клиентской цепочке. Она
охватывает все функциональные контуры, которые получают, сохраняют,
рассчитывают или показывают marketplace-числа.

| Функция / контур | Source of truth / endpoint | Worker / Telegram / PDF / Excel / state | Проверено | Был баг | Исправлено | Данные подтверждены |
|---|---|---|---|---|---|---|
| Магазины и scope | Seller OpenAPI `/v1/shops`; manager `/seller/shop/` | connection handlers; encrypted DB | Да | Риск смешения scope | Да | Да для полного ответа |
| Каталог и FBO stock | `/v1/product/shop/{shop_id}` | stock screens, reports, caches | Да | Partial page/false empty | Да | Да либо unavailable |
| Manager product fallback | `/seller/shop/{shop_id}/product/getProducts` | loss/product full mode; scoped cache | Да | Scope одного user переиспользовался | Да | Только для того же entitlement |
| FBS/DBS stock | `/v3/fbs/sku/stocks` | stock aggregation/alerts | Да | Partial page мог выглядеть полным | Да | Да либо incomplete |
| Физический/sellable stock | Product + FBS/DBS RAW | Telegram/PDF/Excel | Да | Несовместимые состояния могли суммироваться | Да | Отдельные physical/sellable/unavailable |
| Нулевой остаток | Confirmed current stock rows | out-of-stock worker/outbox | Да | Ошибка могла стать нулём | Да | Только confirmed snapshot |
| Низкий остаток | Confirmed sellable stock + confirmed sales velocity | low-stock worker/outbox | Да | Unknown sales/cost участвовали | Да | Иначе unavailable |
| Изменение остатка | Current vs durable scoped snapshot | stock-change worker/outbox/DB | Да | Неатомарная отправка | Да | Delta из двух valid snapshots |
| Прогноз пополнения | Confirmed stock + Finance quantity | Telegram/Excel | Да | Missing quantity считалась 0 | Да | Только при полном matching |
| Dead stock / top SKU | Finance rows + sellable stock | analytics screens | Да | Неоднозначный SKU matching | Да | Неподтверждённые строки исключены |
| FBS/DBS orders | `/v2/fbs/orders`, `/v1/fbs/order/{id}` | order screen/worker/outbox | Да | Pagination/duplicate risk | Да | Canonical order identity |
| FBS count | `/v2/fbs/orders/count` | dashboard | Да | Невалидная shape могла стать 0 | Да | Invalid → parsing error |
| Продажи Finance | `/v1/finance/orders` | все sales reducers | Да | Missing fields/partial pages | Да | Complete rows + provenance |
| Мгновенная продажа | Finance normalized row | sales worker/outbox/Telegram | Да | Malformed row двигала state | Да | State после validation |
| Ежечасный digest | Finance normalized rows | worker/`sales_digest_queue` | Да | None сохранялся как 0 | Да | Поля completeness в DB |
| Сегодня/вчера/7/30 дней | Finance, UZT window | Telegram handlers | Да | Неполные rows давали итог | Да | Total только при completeness |
| Утренний/дневной/monthly | Finance + expenses + costs | scheduled worker/Telegram/PDF/Excel | Да | Разные presentation fallback | Да | Один payload |
| Multi-item order | Каждая Finance order item | sales/report reducers | Да | Риск агрегации только order | Да | Identity и quantity на строку |
| Duplicate sale | Canonical Finance identity | watcher/report | Да | Повторная страница/row | Да | Stable dedupe |
| Отмены | Finance status + FBS detail | cancel worker/outbox/reports | Да | Unknown cancel qty/amount → 0 | Да | Nullable confirmed fields |
| Buyer returns | Finance returned status/quantity | sales/finance reports | Да | Могли смешиваться с cancel | Да | Раздельные counters/statuses |
| Seller returns | `/v1/shop/{shop_id}/return` + detail | reminders/history | Да | Partial/ambiguous state | Да | Terminal/processing разделены |
| Revenue | Sum confirmed Finance gross rows | Telegram/PDF/Excel | Да | Partial aggregate | Да | Сквозная сверка 600 000 |
| Commission | Finance row field | Telegram/PDF/Excel | Да | Missing → 0 | Да | None/unavailable |
| Logistics | Finance row field | Telegram/PDF/Excel | Да | Missing → 0 | Да | None/unavailable |
| Payout | Direct `sellerProfit` or complete bridge | Telegram/PDF/Excel | Да | Детализация ошибочно требовалась всегда | Да | Direct total отделён от breakdown |
| Себестоимость | Fresh `purchasePrice` per matched SKU | profit/unit economy/reports | Да | Stale cache участвовал | Да | Fresh complete coverage only |
| Uzum expenses | `/v1/finance/expenses` | profit/daily/monthly | Да | Absence трактовалась как 0 | Да | `available` обязателен |
| Прибыль | Payout − cost − tax − expenses | `app/business_profit.py`; Telegram/PDF/Excel | Да | Разные формулы/неполная база | Да | Один reducer; иначе unavailable |
| Потери direct | Confirmed product/cabinet counters | report/worker/Telegram/claim files | Да | Разный user scope | Да | Один scoped `TruthSnapshot` |
| Исторические FBO потери | Complete custody reconciliation | admin diagnostics/client only if exact | Да | Lower bound назывался exact | Да | Lower bound diagnostic-only |
| Брак/повреждения | Confirmed defect counter | worker/report/claim files | Да | Мог смешиваться с loss | Да | Отдельный damage snapshot |
| Loss alert | Same confirmed loss rows | worker/durable outbox | Да | Send before dedupe | Да | Atomic event + lease |
| Loss Telegram report | Same confirmed loss rows | handler | Да | Мог показывать 0 при unknown | Да | Empty только `SUCCESS_EMPTY` |
| Loss Excel/PDF | Same compensation rows | files | Да | Missing price/qty → 0 | Да | Nullable price; exact quantity |
| FBO invoices | `/v1/shop/{shop_id}/invoice` + products | supplies screens/history | Да | Max-pages truncation | Да | Pagination evidence |
| FBO acceptance | Invoice + product accepted quantities | watcher/Telegram/PDF/outbox/DB | Да | Temporary difference как итог | Да | pending/unknown/success/discrepancy |
| FBO supplies | Invoice status and quantities | Telegram | Да | Unknown total formatted 0 | Да | Unknown preserved |
| FBO timeslots | manager `/seller/shop/{shop_id}/v2/invoice/time-slot/get` | slot screen/worker | Да | Shop/session scope risk | Да | Isolated manager session + shop check |
| FBO booking/reschedule | manager time-slot `set` mutation | explicit confirmed flow/audit DB | Да | Не относится к числовому SoT | Guarded | Действие, не аналитический показатель |
| Reviews | manager `/seller/product-reviews` | review worker/Telegram/DB | Да | Unknown rating мог стать low | Да | Unknown не классифицируется как negative |
| Barcode labels | `/v1/product/barcodes/types`, `/barcodes/print` | PDF delivery | Да | Не финансовая агрегация | Без P0 | API artifact validated |
| Dashboard | Confirmed sales/stock/review counters | Telegram/cache | Да | Stale/partial totals | Да | Freshness + completeness |
| Action center | Confirmed domain summaries | Telegram/Excel | Да | Unknown amount мог стать 0-effect | Да | Nullable amount/status |
| Full management Excel | Shared normalized payload | `app/premium_workbook.py` | Да | Legacy duplicate builder/false zero | Да | Один fail-closed builder |
| Seller PDF | Shared normalized payload | `seller_pdf_report.py` | Да | `None` → `0` | Да | `—`/section unavailable |
| Daily finance Excel/PDF | Shared market-daily payload | `seller_reports_legacy.py` | Да | Presentation recomputed totals | Да | Payload totals reused |
| Notification outbox | Valid event snapshots | SQLite/lease/retry/dead-letter | Да | Concurrent duplicate window | Да | Unique event key + lease |
| API retry/error mapping | HTTP transport | all loaders | Да | Invalid JSON/429 could look empty | Да | Retry-After + typed status |
| Cache/snapshot | Key includes shop, scope, period/type | SQLite/in-memory | Да | Stale/cross-scope risk | Да | Fail-closed; no invalid update |
| Multi-shop aggregation | Per-shop confirmed payloads | Telegram/digests/reports | Да | Known subset shown as total | Да | Completeness propagated |

Diagnostic trace содержит: function, shop, endpoint без query/secrets,
data_status, pages, raw/normalized/displayed records, snapshot ID и причины
INCOMPLETE. События включают `DATA_NORMALIZED`, `DATA_VALIDATION_FAILED`,
`DATA_RECONCILIATION_OK/FAILED`, `LOSS_DETECTED` и delivery state outbox.

## F. ИЗМЕНЁННЫЕ ФАЙЛЫ

| Путь | Что изменено | Почему |
|---|---|---|
| `main.py` | Fail-closed loaders/reducers, scoped snapshots, outbox leases, UZT, nullable totals; удалён legacy tail; версия R93 | Главные P0/P1 цепочки |
| `app/data_integrity.py` | `DataStatus`, typed errors, pagination proof, `TruthSnapshot`, structured event | Отличать empty от error/incomplete |
| `app/business_profit.py` | Единый reducer прибыли и coverage | Одна формула для всех surfaces |
| `app/fbo_acceptance.py` | Единые FBO quantities/status/notification/PDF | Не смешивать pending с loss |
| `app/premium_workbook.py` | Один fail-closed management workbook | Удалить вторую legacy-формулу |
| `app/runtime_translation.py` | Вынесен чистый RU/UZ pipeline | Вернуть `main.py` под architecture budget |
| `loss_history/r93_confirmed_truth.py` | Exact-only client loss policy | Lower bounds только diagnostic |
| `loss_history/r85_invoice_line_quantities.py` | Уточнена граница quantity/status/custody | Не публиковать неоднозначные units |
| `loss_monitoring.py` | Confirmed source/status propagation | Одна loss entity |
| `uzum_client.py` | Полнота pagination, invalid JSON/error contracts | Не возвращать false empty |
| `uzum_cabinet.py` | Те же contracts для manager-cabinet | Fail-closed full mode |
| `seller_reports_legacy.py` | Nullable financial/quantity cells и totals | Не печатать false zero |
| `seller_pdf_report.py` | Unknown values как `—`, без повторного пересчёта | PDF совпадает с payload |
| `qa/test_api_integrity_r93.py` | API/pagination/invalid response regression | Доказать fail-closed transport |
| `qa/test_data_integrity_r93.py` | DataStatus/PaginationEvidence/TruthSnapshot | Контракт целостности |
| `qa/test_truth_reconciliation_r93.py` | Loss/sales cross-surface reconciliation и false-zero tests | Обязательные инварианты |
| `qa/test_stock_availability.py` | Stock/unknown matching regression | Не смешивать physical/sellable |
| `qa/test_r79_hybrid_invoice_source.py` | Актуальный R93 wrapper contract | Убрать устаревшее object-identity ожидание |
| `qa/test_r34_hardening.py` | Обновлён безопасный contract | Не закреплять старый fallback |
| `qa/release_tests_legacy.py` | Модульные source checks и версия R93 | Architecture refactor |
| `qa/test_full_trial.py` | Версия R93 | Release identity |
| `qa/import_smoke_base.py` | TruthSnapshot/outbox fixtures | Smoke проверяет новый production contract |
| `README.md` | R93 trust contract и актуальная инструкция | Убрать устаревший r44 паспорт |
| `BOT_HOST_UPDATE_R93.md` | Deploy/live verification/rollback | Не выдавать локальный QA за production |
| `RELEASE_MANIFEST.json` | Версия и hash полного дерева | Воспроизводимость |

## G. ТЕСТЫ

```text
Tests total: 476
Passed:      476
Failed:      0
Skipped:     0
```

Ключевые integration/reconciliation tests:

- `test_loss_notification_and_report_use_same_data`;
- `test_sales_notification_telegram_excel_pdf_use_same_data`;
- `test_hourly_digest_does_not_turn_missing_finance_into_zero`;
- `test_profit_result_is_unavailable_instead_of_zero`;
- `test_management_excel_preserves_unavailable_cells`;
- missing sale quantity never certifies an empty period;
- unknown multi-shop cost coverage never prints 0%;
- pagination limit/total/hasNext mismatch fails closed;
- invalid JSON is a parsing error, not `{}`;
- stale cost cache cannot produce profit;
- FBO pending, success and discrepancy remain separate;
- import smoke proves one loss event and one FBO transition through outbox.

Пройденные gates:

| Проверка | Результат |
|---|---|
| `py_compile` / `compileall` | OK |
| configuration validator | 163 documented, 152 canonical examples |
| release context | 15 allowlisted COPY, 34 locked requirements, 7 SHA-pinned Actions |
| architecture guard | 1 023 definitions, 14 workers, 39 893 lines, OK |
| production schema smoke | migrations, encrypted data, integrity, backup restore — OK |
| import smoke | `MAIN_IMPORT_SMOKE_OK` |
| load smoke | 500 requests p95 2.6 ms; 200 isolated artifacts |
| full unittest | 476/476, 53.071 s |

`ruff`, `bandit`, `pip-audit` и `pyright` отсутствовали в локальном runtime и
не отмечены как пройденные. Их точные версии закреплены в CI; production deploy
должен быть запрещён без зелёных CI jobs, gitleaks и Trivy.

## H. ОСТАВШИЕСЯ РИСКИ

1. **Production не проверен.** Нужна live-сверка магазина 41000 после deploy:
   raw rows → snapshot → Telegram → Excel → PDF.
2. **Telegram не предоставляет idempotency key.** Если Telegram принял сообщение,
   а процесс умер до отметки `sent`, возможна повторная доставка после lease.
   Outbox закрывает конкурентные дубли, но не эту сетевую неопределённость.
3. **Не каждый Uzum источник имеет авторитетную lifetime-loss сущность.** Если
   доступны только математические lower bounds, клиентский результат будет
   `Данные временно недоступны`; это сознательная потеря доступности ради
   достоверности.
4. **Manager-cabinet contract может меняться независимо от Seller OpenAPI.**
   Неожиданная shape/permission теперь fail-closed, но потребует адаптации.
5. **SQLite рассчитан на один экземпляр приложения с общим локальным диском.**
   Перед горизонтальным масштабированием нужен общий transactional repository.
6. **Локально не запущены security/type analyzers.** CI Ruff/Bandit/Pyright/
   pip-audit/gitleaks/Trivy остаются обязательным внешним барьером.
7. **Исторический контроль 94 SKU / 213 шт. не является текущим production
   oracle.** Подгонять R93 под него запрещено; сравнение выполняется только с
   текущими строками и одинаковым scope.

Официальный Swagger Seller OpenAPI на дату аудита подтверждает актуальный
постраничный endpoint остатков `/v3/fbs/sku/stocks`:
<https://api-seller.uzum.uz/api/seller-openapi/swagger/swagger-ui/webjars/swagger-ui/index.html>.

Финальный принцип: если конкретные строки Uzum не складываются в показанное
число, число не показывается.
