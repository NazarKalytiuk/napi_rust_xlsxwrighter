# План розширення покриття `rust_xlsxwriter`

> Складено 2027-01-01 для `rust_xlsxwriter 0.107.0` і пакета `2.7.0`. Актуальні статуси – у [чеклісті](rust-xlsxwriter-coverage-checklist.md); тут лише порядок робіт і рішення. Усі числа – symbol rows.
>
> Файл лежить у корені навмисно: `npm run coverage:sync` видаляє з `coverage-checklist/` усі `.md`, яких не генерує сам.

## Стартова точка

| Full | Partial | Missing | Denominator | Full % |
|---:|---:|---:|---:|---:|
| 592 | 274 | 731 | 1597 | 37,1% |

Діаграми й зведені таблиці – це 486 із 731 відсутніх рядків. Без них повне покриття становить 52,8%.

Ціль плану – закрити корисні можливості, а не довести показник до 100%. Частина рядків не має змісту в JavaScript (див. [Рішення](#рішення-які-треба-ухвалити)).

## Етапи

«Рядки» – скільки незакритих рядків (PARTIAL + MISSING) зачіпає етап. Це верхня межа, а не обіцянка: `FULL` ставиться лише за [definition of done](rust-xlsxwriter-coverage-checklist.md#definition-of-done).

| # | Етап | Рядки | Залежить від |
|---:|---|---:|---|
| 0 | Уточнення статусів | 9 | – |
| 1 | Fluent `Worksheet` | 75 | – |
| 2 | Прості методи `Worksheet` | 30 | 1 |
| 3 | Зображення | 13 | 1 |
| 4 | Умовне форматування | 134 | 1 |
| 5 | Фільтри, валідація, URL, утиліти | 55 | 1 |
| 6 | Діаграми (5 PR) | 374 | – |
| 7 | Зведені таблиці | 120 | 1 |
| 8 | Решта | 108 | 6 (лише chartsheet) |
| – | Потребує рішення | 87 | – |
| | **Разом** | **1005** | |

### 0. Уточнення статусів

- [x] Вісім `Worksheet::write_*_with_format`: MISSING → PARTIAL.
- [x] `Chart::new_area`, `new_bar`, `new_column`, `new_doughnut`, `new_line`, `new_pie`, `new_radar`, `new_scatter`, `new_stock` (9 рядків): MISSING → FULL. Кожен – лише скорочення для `Chart::new(ChartType::X)`, тому мапінг має літерал, напр. `Chart::constructor('area')`. XML усіх дев'яти типів уже перевіряє `tests/complete-coverage.test.mjs`.

### 1. Fluent `Worksheet`

Усі 118 методів фасаду `Worksheet` повертали `void`, хоча upstream повертає `&mut Worksheet`. У 65 із 75 PARTIAL-рядків групи це була частина спільного опису gap.

- [x] Повертати `this` з усіх 118 методів. Зміна лише у `wrapper.ts`, нових N-API об'єктів на рядок не створює.
- [x] Оновити `tests/types.test-d.ts`: він вимагав `void` від `setScreenGridlines`.
- [x] Переглянути кожен із 75 рядків: 54 стали FULL, 21 лишився PARTIAL з конкретним gap.

Нові методи `Worksheet` треба додавати до таблиці в `tests/worksheet-chaining.test.mjs`: методи, що повертають `this`, – до `chainable`, решту (як-от `name`) – до `notChainable` і до винятків у `tests/types.test-d.ts`.

Лишилися PARTIAL:

- `write_{string,number,boolean}_with_format` (немає типізованого методу з форматом), `write_datetime*` (немає `ExcelDateTime`), `write_url*` (немає tip, див. етап 5).
- `write`, `write_with_format`, `write_row*`: не приймають `Formula` і `Url`.
- `write_rich_string*`: порожні сегменти пропускаються, а upstream повертає помилку.
- `insert_*_with_offset` (4): від'ємний зсув не відхиляється, а перетворюється на величезний. Потрібна перевірка в Rust.
- `set_default_note_author`: binding рахує символи, а upstream – одиниці UTF-16, тож частина задовгих імен мовчки ігнорується. Потрібна зміна в Rust.
- `set_tab_color`: колір вкладки не можна скинути (`Color::Default`).

### 2. Прості методи `Worksheet`

- [x] **Запис:** `writeColumn` (з необов'язковим форматом), `writeColumnMatrix`, `writeDynamicArrayFormula` для діапазону, `insertCheckbox` (з необов'язковим форматом).
- [x] **Вкладки й вигляд:** `setActive`, `setSelected`, `setFirstTab`, `setVeryHidden`, `setRightToLeft`, три режими `setView*`, `setFreezePanesTopCell`.
- [x] **Друк:** `setPageBreaks`, `setVerticalPageBreaks`, `setPageOrder`.
- [x] **Решта:** `name`, `showAllNotes`, `unprotectRange` (з options), `setFormulaResult`, `setFormulaResultDefault`, `setNanValue`, `setInfinityValue`, `setNegInfinityValue`, `setVbaName`, `useX14Extensions`.

Зачеплено 30 рядків: 26 стали FULL, 4 – PARTIAL. `setZoomToFit` перенесено до етапу 8: upstream застосовує його лише до chartsheet, а на звичайному аркуші він мовчки нічого не робить.

Ухвалена поведінка:

- `writeColumnMatrix` пише рядок за рядком, тому працює і в constant/low memory mode. Другий `writeColumn` поруч із першим там втрачає вже записані рядки, як і решта методів запису; це описано в TSDoc і README.
- `setFormulaResult` у constant/low memory mode кидає помилку, бо upstream шукає клітинку в поточному рядку й ігнорує переданий `row`; там є `Formula.setResult`. Клітинка без формули теж дає помилку, а не лише попередження.
- `setPageBreaks` і `setVerticalPageBreaks` не приймають порожнього списку (upstream його ігнорує й не скидає попередніх розривів) та `0`. Для списку лише з `0` upstream панікує, тому перевірка в binding обов'язкова.
- `setFreezePanesTopCell` викликається після `setFreezePanes` і не приймає закріпленої клітинки.

Лишилися PARTIAL: `write_column*` (3), які не приймають `Formula` і `Url`, та `set_formula_result`.

### 3. Зображення

- [x] `embedImage` (з необов'язковим форматом), `insertBackgroundImage`.
- [x] `setHeaderImage`, `setFooterImage` з позицією `'left' | 'center' | 'right'`.
- [x] Читання `width`, `height`, `widthDpi`, `heightDpi` в `Image`. Це розмір самого файлу: масштаб і `setWidth`/`setHeight` його не змінюють.
- [x] Перевірити `embedImage` у всіх трьох режимах пам'яті: upstream зберігає id зображення по-різному. Помилок не знайдено.

Зачеплено 13 рядків: 11 стали FULL, 2 – PARTIAL.

Ухвалена поведінка:

- Текст колонтитула з `&[Picture]` чи `&G` у потрібній секції задається до зображення, інакше – `InvalidArg`. Пізніший `setHeader`/`setFooter` без цього місця теж дає помилку, бо зображення зникло б. Binding перевіряє текст сам: upstream не перевіряє пізніших змін і вважає літерал `&&G` місцем для зображення.
- Upstream зберігає вбудований файл один раз на workbook разом з alt text і ознакою decorative. Той самий файл з іншими значеннями дає `InvalidArg`.
- Налаштування, яких ціль не має (розмір і переміщення для вбудованих, посилання для фону й колонтитулів тощо), ігноруються, як і в upstream; це описано в TSDoc і README.

Лишилися PARTIAL: `embed_image` і `embed_image_with_format`. Крім alt text, `InvalidArg` дає зовнішнє посилання з `#`: upstream записує фрагмент двічі – в адресі й у `location`. Після виправлення в upstream обидві перевірки можна прибрати.

### 4. Умовне форматування

- [x] Класи-builder за зразком `Shape*`: 13 типів upstream плюс `ConditionalFormatCustomIcon`.
- [x] Один метод `worksheet.addConditionalFormat(firstRow, firstCol, lastRow, lastCol, conditionalFormat)`.
- [x] Спільні `setMultiRange` (усі типи) і `setStopIfTrue` (9 типів із форматом клітинки).
- [x] `between` / `notBetween`, правила стандартних відхилень, min/mid/max для шкал, повний набір опцій data bar, власні набори іконок.
- [x] 13 наявних `addConditionalFormat*` лишаються короткими формами з тією самою поведінкою.

Зачеплено 134 рядки: 130 стали FULL, 4 лишилися MISSING.

Ухвалена поведінка:

- `setStopIfTrue` немає у шкал, data bar та наборів іконок: Excel не має для них цієї опції, а upstream зберігає її, але не записує.
- Рядок у `ConditionalFormatCell` завжди є текстом, формула задається через `Formula`, `Date` читається як UTC. Лапки ставить binding: upstream записує порожній рядок як порожню формулу, а текст у лапках вважає вже готовим.
- Межі шкал, data bar та іконок мають тип і значення. `InvalidArg` дають невідповідний тип значення, відсоток або percentile поза 0–100, а також `lowest`, `highest` і `automatic` там, де upstream їх лише ігнорує.
- Кількість іконок має збігатися з набором, а перша іконка має правило `percent 0`: інше upstream мовчки замінює.
- Некоректний `setMultiRange` дає `InvalidArg`, бо його Excel мовчки відкидає. Ці діапазони замінюють той, що передано в `addConditionalFormat`.
- Формат без обов'язкового правила дає `InvalidArg` під час додавання. Аркуш зберігає копію.

### 5. Фільтри, валідація, URL, утиліти

- [x] **Фільтри (24):** `FilterCondition`, `worksheet.filterColumn()`, `filterAutomaticOff()`.
- [x] **Валідація (15):** `allowDate*`, `allowTime*`, варіанти з формулою для всіх типів, `notBetween`, `setMultiRange`. Дати приймаються в тих самих формах, що й у `writeDatetime`.
- [x] **URL (4):** клас `Url` з `setText` і `setTip`, який приймають `writeUrl`, `writeUrlWithText` та `Image.setUrl`.
- [x] **Утиліти (12):** `rowColToCell`, `cellRange`, `worksheetRange`, `columnNumberToName`, `quoteSheetName`, `checkSheetName` тощо як окремі функції.

Ухвалена поведінка:

- У constant/low memory mode upstream записує умову фільтра, але рядки на диску лишає видимими. Тому `filterColumn` кидає помилку, доки не викликано `filterAutomaticOff()`; рядки тоді приховує користувач через `setRowHidden()`.
- Так само відхиляються умови, за якими upstream приховав би не ті рядки: `notEqual` і `not*` (зникають числа та порожні клітинки), `*`, `?`, `~` (порівнюються буквально) і пробіли на краях тексту.
- Рядки, приховані збереженням, upstream назад не показує, тому після нього фільтри аркуша змінити не можна.
- Рядок із boolean, `Date` чи формулою в колонці приховує будь-яка умова, а текст порівнюється з числом як текст. Це описано в TSDoc і README.
- `InvalidArg` дають суміш списку та власних умов, третя умова, порожній текст і нескінченні числа. `'5'` і `5` – те саме значення, як і в Excel.
- Час – це рядок `'09:30'` або `{ hour, min?, sec? }` у межах доби. Дати й час перевіряються повністю, бо upstream читає нечислові частини як 0.
- `checkSheetName` і `checkName` нічого не повертають, а для некоректної назви кидають `InvalidArg` із причиною.
- `columnNameToNumber` приймає і малі літери; назви поза `A`–`XFD` дають `InvalidArg`.
- Посилання зображення не має тексту, тому `Image.setUrl` відхиляє `Url` з `setText`.

Лишилися PARTIAL:

- `filter_column` – через описані вище відмови; їх можна прибрати після виправлень в upstream.
- `allow_whole_number` і `allow_decimal_number` – наявні методи приймають дробові, завеликі та нескінченні числа. Суворіша перевірка змінила б їхню поведінку, тож потрібне окреме рішення.

### 6. Діаграми

Найбільший етап. У upstream `ChartAxis`, `ChartTitle` і `ChartLegend` не можна створити окремо: до них є доступ лише через `chart.x_axis()` тощо. Архітектура (детально – у коментарі `src/chart.rs`):

- `RuscChart` володіє діаграмою і має по одному плоскому методу на кожне налаштування такого елемента: `setTitleFont(font)`. Елементи, яких кілька (осі), передаються селектором у першому аргументі. Методи можна тримати в інших модулях: napi дозволяє кілька блоків `#[napi] impl RuscChart`.
- У `wrapper.ts` `chart.title()` повертає невеликий об'єкт, який тримає той самий `RuscChart` і викликає ці методи. Спочатку планувалися `Arc<Mutex<Chart>>` і native-об'єкти з селектором, але вони не потрібні: `insertChart` копіює діаграму, тож нею користується лише потік JavaScript, а зайвих native-об'єктів, які чекають на finalizer, не виникає.
- Формати, шрифти, маркери, точки, підписи й серії – самостійні value-класи, які копіюються під час передавання, як `ShapeFormat`. Спільні з фігурами перевірки й назви варіантів – у `src/drawing.rs`.
- Наявні `addSeries({...})`, `setTitle`, `setXAxisName`, `setYAxisName`, `setLegendHidden` лишаються без змін.

| PR | Зміст | Рядки |
|---|---|---:|
| 6a | `ChartFormat`, `ChartFont`, лінії, заливки, градієнти, `ChartLayout`; заголовок, chart area і plot area | 131 |
| 6b | `ChartSeries`, маркери, точки, підписи даних | 73 |
| 6c | Осі | 73 |
| 6d | Решта `Chart`, легенда, таблиця даних, `combine` | 53 |
| 6e | Лінії тренду й error bars | 44 |

- [x] 6a
- [x] 6b
- [x] 6c
- [ ] 6d
- [ ] 6e

На що зважати:

- Чимало некоректних значень upstream лише супроводжує попередженням (градієнти, поворот шрифту, layout, error bars, одиниці осей). Binding має кидати `InvalidArg`.
- Після 6a легко додати `ShapeGradientFill` (етап 8): API майже однаковий, а розбір типу, кута й точок градієнта в `src/drawing.rs` уже працює і для фігур.

Ухвалена поведінка (6a):

- `setFormat()` елемента приймає `ChartFormat` або одну лінію чи заливку, як `IntoChartFormat` в upstream.
- У `ChartFormat` діє остання задана заливка й остання лінія. Upstream зберігає всі та записує першу за сталим порядком, тож `setNoFill()` уже не можна було б скасувати. `ShapeFormat` поки поводиться як upstream.
- Кольори теми працюють у всіх форматах і шрифтах діаграм. `Automatic` і `Default`, як і деінде в пакеті, не приймаються; без кольору суцільна заливка чорна.
- `InvalidArg` під час передавання дають градієнт без точок (upstream записав би порожній, а схема DrawingML такого не дозволяє) і прозорість лінії без кольору (upstream її не записує).
- Розмір у layout заголовка дає `InvalidArg`: upstream його ігнорує. Для підписів осей (6c) є та сама перевірка – `position_only()`.
- Кут градієнта, відмінного від `linear`, ігнорується, як і в Excel; це описано в TSDoc.

Лишилися незакритими з 6a:

- `ChartTitle::set_name` – PARTIAL: якщо посилання на клітинку замінює текст, upstream далі записує текст, тому binding кидає помилку. Обхід для користувача – спершу `setName('')`. Назви серій і підписи даних (6b) поводяться так само; перевірка спільна – `ElementName` у `src/chart_range.rs`. Назви осей (6c) поводяться так само.
- `ChartFont::set_character_set` – PARTIAL: значення 128–255 відхиляються, бо upstream записує їх без змін, а в DrawingML це signed byte.
- `ChartArea::new` і `ChartPlotArea::new` – MISSING, не плануємо: окремий об'єкт нікуди передати навіть в upstream.

Ухвалена поведінка (6b):

- `addSeries({...})` – коротка форма для значень, категорій і назви, а `pushSeries(series)` приймає `ChartSeries` з усіма налаштуваннями. `addSeries` не приймає `ChartSeries`, щоб не було двох способів зробити те саме.
- `ChartSeries` розбирає діапазони сам (`src/chart_range.rs`): один рядок або стовпець із назвою аркуша, кілька областей у дужках чи колонка таблиці. Решта – `InvalidArg`. Окремого класу `ChartRange` немає: рядок із чисел складає `worksheetRangeAbsolute()`.
- Назва, що починається з `=`, має бути правильним посиланням; це стосується і `chart.title().setName()`.
- Налаштування, з якими файл був би некоректним для цього типу діаграми, дають `InvalidArg` у `pushSeries()`: маркери, `setInvertIfNegative()`, позиції підписів (за [MS-OI29500] 2.1.1456, а не за таблицею upstream: для area, radar і doughnut позицій немає). Зайві точки й підписи – теж. Налаштування без наслідків (`setSmooth`, `setGap` тощо) ігноруються; це описано в TSDoc.
- Те, що залежить від усіх серій разом, перевіряє `RuscChart::checked()` під час вставлення діаграми. Зокрема, хоча б одна серія має бути на основній осі. Після `combine` (6d) ця перевірка стосується лише серій самої діаграми.

Лишилися PARTIAL з 6b через помилки upstream 0.107.0:

- `set_categories` – багаторівневі категорії відхиляються: збереження панікує, якщо в одному з рядків аркуша немає даних. Наявний `addSeries()` їх приймає, тож **там паніка досі завершує процес**; заборона змінила б його поведінку, потрібне окреме рішення.
- `show_series_name`, `show_legend_key` – підпис серії лише з ними отримав би ще й значення.
- `ChartDataLabel::set_font` – власний підпис зі значенням чи форматом числа потребує кольору шрифту: інакше порядок елементів у XML неправильний.
- `set_gap` – типовий проміжок 150 не можна задати поруч з іншим; `delete_from_legend` – серії допоміжної осі мають іти останніми, інакше з легенди зникає інша серія.

Також PARTIAL: `add_series` (не повертає серію) і три рядки `ChartRange`. Лінії тренду й error bars серії – в 6e.

Ухвалена поведінка (6c, код – у `src/chart_axis.rs`):

- `chart.xAxis()`, `yAxis()`, `x2Axis()` і `y2Axis()` повертають `ChartAxis`. Назва осі спільна з `setXAxisName()` і `setYAxisName()`.
- Вид осі (значення чи категорії) випливає з типу діаграми, тому налаштування, якого вісь не може мати, дає `InvalidArg` одразу. У pie і doughnut осей немає, тож помилку дають усі методи, крім давніх `setXAxisName()` і `setYAxisName()`.
- Те, що залежить від `setDateAxis()` або кількох налаштувань, перевіряє `ChartAxes::check()` під час вставлення: мінімум менший за максимум і додатний для логарифмічної шкали; межі й одиниці осі категорій потребують осі дат; інтервали й вирівнювання підписів на осі дат заборонені (інтервали upstream там записує всупереч схемі). Одиниці осі дат – не менше 1, точка перетину – ціла дата ([MS-OI29500] 2.1.1447, 2.1.1493, 2.1.1499).
- Допоміжні осі записуються, лише якщо якась серія їх використовує; інакше їхні налаштування ігноруються й не перевіряються. Допоміжна вісь категорій типово прихована. Вона є віссю дат тоді, коли нею є основна; суперечливі налаштування дають `InvalidArg`. Після `combine` (6d) треба врахувати й серії другої діаграми.
- `setCrossing()` приймає варіант і значення, як межі умовного форматування: `('categoryNumber', 3)`, `('axisValue', 20)`; для осі дат значенням може бути `Date`.

Лишилися PARTIAL з 6c через помилки upstream 0.107.0:

- `set_date_axis` – для bar-діаграм кидає помилку: upstream перевіряє тип осі до того, як міняє осі місцями, і записує звичайну вісь категорій.
- `set_automatic_axis` – лише для осі дат: для інших осей категорій upstream робить навпаки. Там діє `setTextAxis(false)`.
- `set_text_axis` – не для осі дат: upstream зробив би її автоматичною віссю дат. Там діє `setDateAxis(false)`.
- `set_name` – та сама помилка, що й у заголовка (6a).

### 7. Зведені таблиці

- [ ] `PivotTable`, `PivotTableValueField`, `worksheet.addPivotTable()`; 86 рядків із 120 – це стилі, їх закриває одна table-driven перевірка.
- [ ] Якщо джерело – аркуш у constant/low memory mode, потрібен `setFieldNames()`, інакше збереження завершиться помилкою. Описати це в README.
- [ ] Описати обмеження upstream: кеш даних не записується, тому програми, що не оновлюють зведені таблиці під час відкриття, покажуть порожню.
- [ ] Відкрити результат у справжньому Excel: перевірки XML тут недостатньо.

### 8. Решта

- [ ] **`Format` (49):** `unset*`, `setCheckbox`, `setNumFormatIndex`, `setFontCharset`, `setFontFamily`, `merge`; значення `None` для рамок, підкреслення, візерунка й script.
- [ ] **`Shape` (19):** градієнт, `setUrl`, `setTextLink`, решта `ShapeFont`.
- [ ] **`Workbook` (15):** `addChartsheet` (після етапу 6; разом із ним `Worksheet.setZoomToFit`, 1 рядок), `setVbaName`, `addVbaProjectWithSignature`, `addCustomUi`, доступ до аркушів за назвою чи індексом.
- [ ] **`Table` (10):** формати колонок, вимкнення autofilter, власні формули підсумків.
- [ ] **Дрібне (14):** `Note` (4), `DocProperties` – власні властивості й дата створення (3), `Sparkline` (3), `Color` (3), `Image.setUrl` (1).

## Рішення, які треба ухвалити

| Питання | Рядки | Рекомендація |
|---|---:|---|
| Публічний клас `ExcelDateTime` | 10 | Не додавати: `Date`, timestamp, ISO-рядок і частини дати вже покривають потребу. Лишити PARTIAL/MISSING з поясненням. |
| Структуровані `XlsxError` | 72 | Відкласти. `error.code` уже розрізняє `InvalidArg` і `GenericFailure`; назву варіанта можна додати окремою властивістю, не змінюючи `code`. |
| Самостійні аркуші (`Worksheet::new`, `new_chartsheet`, `Worksheet::set_default_format`) | 3 | Не додавати: аркуші пакета завжди належать workbook. |
| `IgnoreError::iterator`, `Comment` | 2 | Вирішено на етапі 0. `Comment` – N/A: публічна лише назва типу, без конструктора, полів і методів. `IgnoreError::iterator` лишається MISSING: це звичайна функція, яка під час виконання повертає всі варіанти, а в JavaScript такого переліку немає (`IgnoreErrorType` – лише тип). Відповідником був би експортований масив значень; поки не плануємо. |

У `Workbook` (етап 8) так само під питанням `push_worksheet`, `new_worksheet_with_*` і `worksheets_mut`.

## Правила для кожного PR

1. Новий метод є і в Rust, і у `wrapper.ts`, має TSDoc, приклад та розділ у README.
2. Некоректний аргумент дає `InvalidArg`. Мовчазний no-op або попередження в stderr неприпустимі.
3. Тести перевіряють згенерований XML, а не лише `not.toThrow()`. Для enum API викликається всередині `.each` з параметром, інакше `coverage:check` не побачить виклик.
4. Поведінку перевірено у звичайному, constant memory і low memory режимах, якщо метод працює з клітинками чи рядками.
5. Сумісність зберігається: наявні методи й native-класи `Rusc*` не змінюють поведінки.
6. Оновлено статуси в `coverage-checklist/`, потім виконано:

```bash
npm run build && npm run build:wrapper
npm test && npm run test:wasm && npm run test:browser
npm run coverage:sync && npm run check
```

Помилки upstream не обходимо: повідомляємо автору, а метод до виправлення не додаємо або він кидає зрозумілу помилку.

## Релізи

Усі етапи додають можливості без порушення сумісності, тому це minor-версії. Зручний поділ: етапи 0–3, етап 4, етап 5, діаграми, зведені таблиці, решта.
