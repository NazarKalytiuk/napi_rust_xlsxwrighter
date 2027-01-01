# `rust_xlsxwriter` coverage checklist

> Внутрішній трекер повноти `@nazarkalytiuk/rusc-xlsx`. Пінований baseline аудиту — `rust_xlsxwriter 0.109.0` з resolved features `default + constant_memory + zmij`, згенерований з rustdoc JSON (`npm run coverage:sync`).

- Аудит зафіксовано: **2027-01-01**.
- Пакет: **@nazarkalytiuk/rusc-xlsx 2.7.0** / Cargo **rusc-xlsx 2.7.0**.
- Inventory SHA-256 (sorted canonical row ids): `8e60896840ddf0eed9ebb939b5a999255b904992ee6d886cfadb795a17b848d7`.
- Міграція з попереднього baseline: **26 added · 0 changed · 0 removed** stable rows.
- Це item-weighted API checklist, а не usage-weighted оцінка популярності функцій.
- Повний список розбитий на окремі файли за функціональними групами, щоб GitHub/editor не мусив рендерити один файл на 1500+ checkboxes.
- Статуси, mapping, evidence і gap/note редагуються в group-файлах; inventory, `tests:` call sites, лічильники та цей dashboard генеруються. `npm run coverage:check` перевіряє, що вони актуальні.

## Як вести checklist

- `[x] FULL` — capability поведінково еквівалентна upstream у public JavaScript package.
- `[ ] PARTIAL` — шлях існує, але звужені options, return/error semantics, builder access або runtime behavior.
- `[ ] MISSING` — відповідного public N-API/facade шляху немає.
- `N/A` — optional feature не скомпільована або Rust-only compile-time construct не має окремої runtime-операції.
- Для enum variant з payload використовується один checkbox на capability; усі canonical symbol rows залишаються вкладеними.
- При роботі над пунктом змінюйте status послідовно `MISSING` → `PARTIAL` → `FULL`; не ставте `[x]`, не змінивши label та evidence.
- `tests:` виводяться з mapping: перші три call sites відповідних API у `tests/*.test.mjs` (для `JavaScript Error boundary` — перші три `toThrow` assertions).
- Mapping з літеральним аргументом, напр. `Format.prototype.setAlign('left')` чи `Table.prototype.setStyle(0)`, рахує лише виклики, що передають цей літерал — прямо, через константу або через колонку таблиці `test.each`/`it.each`/`describe.each`. Так рядок enum variant посилається на тести саме цього значення.
- `npm run coverage:check` падає, якщо `[x] FULL` рядок має API mapping, але жоден тест його не викликає.

<a id="definition-of-done"></a>
### Definition of done для `[x] FULL`

1. Операція доступна через shipped N-API та/або public facade без прихованого native-only обходу.
2. TypeScript declaration відповідає фактичному runtime.
3. Збережено релевантний option space, return/error semantics та observable XLSX behavior.
4. Є regression test; для складного mapping — direct `rust_xlsxwriter 0.109.0` parity probe або перевірка XLSX/XML.
5. Оновлено local mapping/evidence у capability line; dashboard counts оновлює `npm run coverage:sync`.

## Поточний прогрес

| Режим підрахунку | Усього rows/capabilities | N/A | Denominator | Full | Partial | Missing | Full % |
|---|---:|---:|---:|---:|---:|---:|---:|
| Symbol rows | 1837 | 216 | 1621 | 1446 | 133 | 42 | 89.2% |
| Grouped input capabilities | 1754 | 213 | 1541 | 1405 | 99 | 37 | 91.2% |

## Dashboard і group milestones

| Done | Група | Denominator | Full | Partial | Missing | N/A | Full % |
|---|---|---:|---:|---:|---:|---:|---:|
| [ ] | [Кнопки](coverage-checklist/01-button.md) | 8 | 7 | 1 | 0 | 0 | 87.5% |
| [ ] | [Діаграми](coverage-checklist/02-chart.md) | 404 | 380 | 22 | 2 | 15 | 94.1% |
| [ ] | [Кольори](coverage-checklist/03-color.md) | 21 | 18 | 3 | 0 | 0 | 85.7% |
| N/A | [Comment API](coverage-checklist/04-comment.md) | 0 | 0 | 0 | 0 | 1 | 0.0% |
| [ ] | [Умовне форматування](coverage-checklist/05-conditional-format.md) | 181 | 177 | 0 | 4 | 51 | 97.8% |
| [x] | [Валідація даних](coverage-checklist/06-data-validation.md) | 39 | 39 | 0 | 0 | 17 | 100.0% |
| [ ] | [Дата й час](coverage-checklist/07-datetime.md) | 10 | 0 | 8 | 2 | 16 | 0.0% |
| [ ] | [Помилки](coverage-checklist/08-error.md) | 38 | 0 | 38 | 0 | 3 | 0.0% |
| [ ] | [Фільтри](coverage-checklist/09-filter.md) | 22 | 20 | 2 | 0 | 5 | 90.9% |
| [ ] | [Форматування](coverage-checklist/10-format.md) | 121 | 119 | 2 | 0 | 0 | 98.3% |
| [ ] | [Формули](coverage-checklist/11-formula.md) | 10 | 3 | 0 | 7 | 0 | 30.0% |
| [x] | [Зображення](coverage-checklist/12-image.md) | 25 | 25 | 0 | 0 | 0 | 100.0% |
| [ ] | [Нотатки / коментарі](coverage-checklist/13-note.md) | 13 | 11 | 1 | 1 | 0 | 84.6% |
| [x] | [Зведені таблиці](coverage-checklist/14-pivot-table.md) | 119 | 119 | 0 | 0 | 5 | 100.0% |
| [x] | [Властивості документа](coverage-checklist/15-properties.md) | 15 | 15 | 0 | 0 | 22 | 100.0% |
| [x] | [Захист аркуша](coverage-checklist/16-protection.md) | 18 | 18 | 0 | 0 | 0 | 100.0% |
| N/A | [Серіалізація](coverage-checklist/17-serializer.md) | 0 | 0 | 0 | 0 | 20 | 0.0% |
| [ ] | [Фігури](coverage-checklist/18-shape.md) | 142 | 139 | 2 | 1 | 7 | 97.9% |
| [x] | [Спарклайни](coverage-checklist/19-sparkline.md) | 33 | 33 | 0 | 0 | 0 | 100.0% |
| [x] | [Таблиці](coverage-checklist/20-table.md) | 95 | 95 | 0 | 0 | 0 | 100.0% |
| [x] | [Гіперпосилання](coverage-checklist/21-url.md) | 4 | 4 | 0 | 0 | 0 | 100.0% |
| [x] | [Допоміжні функції](coverage-checklist/22-utility.md) | 12 | 12 | 0 | 0 | 2 | 100.0% |
| [ ] | [Workbook](coverage-checklist/23-workbook.md) | 36 | 30 | 2 | 4 | 4 | 83.3% |
| [ ] | [Worksheet](coverage-checklist/24-worksheet.md) | 175 | 141 | 18 | 16 | 45 | 80.6% |

## Cross-cutting backlogs

- [TypeScript/runtime integrity — 8 open mismatches](coverage-checklist/25-typescript-runtime.md)
- [`0.107.0` → `0.109.0` migration record — 26 added, 0 changed, 0 removed](coverage-checklist/29-drift-0.107.0-0.109.0.md)
- [`0.104.0` → `0.107.0` migration record — 8 added, 0 changed, 0 removed](coverage-checklist/28-drift-0.104.0-0.107.0.md)
- [`0.102.0` → `0.104.0` migration record — 130 added, 0 changed, 0 removed](coverage-checklist/27-drift-0.102.0-0.104.0.md)
- [`0.97.1` → `0.102.0` migration record — 17 added, 4 changed, 2 removed](coverage-checklist/26-drift-0.97.1-0.102.0.md)
- [`0.90.2` → `0.97.1` migration record — 17 added, 11 changed, 3 removed](coverage-checklist/25-drift-0.90.2-0.97.1.md)

## Local-only extras

Ці exports не мають прямого `rust_xlsxwriter` counterpart і не входять у coverage denominator.

- [x] `rustMemoryStats` — Package-specific Rust allocator diagnostics; no rust_xlsxwriter counterpart.
- [x] `rustMemoryResetPeak` — Package-specific peak allocator reset; no rust_xlsxwriter counterpart.

## Audit invariants

- Pinned canonical symbol rows: **1837**.
- Pinned grouped capabilities: **1754**.
- Pinned rustdoc inventory: **rust_xlsxwriter 0.109.0**, SHA-256 `8e60896840ddf0eed9ebb939b5a999255b904992ee6d886cfadb795a17b848d7`.
- Historical drift from `0.107.0`: **26 added, 0 changed, 0 removed**.
- Однакові назви не вважаються доказом parity: статус визначається mapping, semantics і runtime/test evidence.
- Не позначати `FULL` лише тому, що метод існує або test перевіряє тільки `not.toThrow()`.
