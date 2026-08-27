# sprutXlsx

Библиотека на Java 21: описываете структуру книги, передаёте данные — на выходе `.xlsx`.

Есть два способа собрать файл:

1. **Схема с аннотациями** — для постоянного отчёта в проекте. Компилятор генерирует класс вроде `QuarterlyReportExcel`.
2. **Конструктор `Excel.design()`** — чтобы быстро подобрать тему, сводку и график, без новой схемы и без повторной компиляции.

```java
QuarterlyReportExcel.builder()
        .revenue(revenues)
        .save(Path.of("q1.xlsx"));
```

- [Подключение](#подключение)
- [Как это устроено](#как-это-устроено)
- [Первый файл](#первый-файл)
- [Конструктор: тема, сводка, график](#конструктор-тема-сводка-график)
- [Сгенерированный класс](#сгенерированный-класс)
- [Большие выгрузки](#большие-выгрузки)
- [Колонки и формулы](#колонки-и-формулы)
- [Стили](#стили)
- [Сводки и графики](#сводки-и-графики)
- [Чтение](#чтение)

## Подключение

Нужна Java 21+. Пока артефакт ставится локально: `mvn install` в этом репозитории.

```xml
<dependency>
    <groupId>sprutxlsx</groupId>
    <artifactId>sprutxlsx</artifactId>
    <version>0.1.0-SNAPSHOT</version>
</dependency>
```

Процессор аннотаций лежит в том же JAR. После компиляции рядом со схемой `QuarterlyReport` появляется `QuarterlyReportExcel` (в IDE смотрите generated sources).

## Как это устроено

1. Класс с `@Workbook` задаёт листы, колонки, стили, сводки и графики. Сами данные в него не кладутся.
2. Компилятор генерирует `{Имя}Excel` в том же пакете. В рантайме по полям схемы рефлексии нет.
3. В builder передаёте строки (`List`, `Iterable`, `Stream`, `RowFeed`) и вызываете `save` или `asStream`.

Лист попадает в файл только если для него вызвали сеттер. `@Report` и `@Chart` отдельных списков не требуют: они считаются сами, если исходный лист записан.

`@Sheet(name)` — имя в коде: сеттер в builder и `source` у сводки и графика. `@Sheet(alias)` — подпись вкладки в Excel; если alias пустой, берётся `name`.

## Первый файл

```java
@Workbook(fileName = "q1.xlsx", style = Styles.Corporate.class)
@Report(
        name = "Totals",
        source = "Revenue",
        groupBy = "Region",
        aggregates = {
                @Aggregate(column = "Amount", function = Agg.SUM, header = "Total"),
                @Aggregate(column = "Amount", function = Agg.SHARE, header = "Share")
        }
)
@Chart(name = "Chart", source = "Totals", category = "Region", series = "Total",
        type = ChartType.COLUMN, percent = true)
class QuarterlyReport {

    @Sheet(name = "Revenue", freezeHeader = true, border = true)
    record Revenue(
            @Column(header = "Region") String region,
            @Column(header = "Date", style = Styles.Date.class) LocalDate date,
            @Column(header = "Amount", style = Styles.Currency.class) BigDecimal amount
    ) {}
}

QuarterlyReportExcel.builder()
        .revenue(List.of(
                new QuarterlyReport.Revenue("EU", LocalDate.of(2026, 1, 15), new BigDecimal("100")),
                new QuarterlyReport.Revenue("EU", LocalDate.of(2026, 2, 1), new BigDecimal("50")),
                new QuarterlyReport.Revenue("US", LocalDate.of(2026, 1, 20), new BigDecimal("20"))
        ))
        .save(Path.of("q1.xlsx"));
```

В книге три вкладки: **Revenue** (три строки), **Totals** (EU 150 / 88%, US 20 / 12%) и **Chart** (столбцы с подписями процентов).

Несколько листов — несколько `@Sheet` и столько же сеттеров. Если вызвать только `.costs(...)`, в файле будет только Costs.

## Конструктор: тема, сводка, график

Если схемы ещё нет или нужно быстро сменить тему и посмотреть доли — без `@Workbook` и без повторной компиляции:

```java
record Sale(String day, int qty) {}

List<Sale> sales = List.of(
        new Sale("Mon", 50),
        new Sale("Tue", 30),
        new Sale("Wed", 20)
);

Excel.design("preview.xlsx")
        .style(new Styles.Midnight())   // Corporate, Light, Forest, Slate, Ember, Tide
        .sheet("Sales", sales,
                ColumnSpec.of("Day", "day", Sale::day),
                ColumnSpec.of("Qty", "qty", Sale::qty))
        .freezeHeader()
        .border()
        .report("By day", "Sales", "Day",
                new AggregateSpec("Qty", Agg.SUM, "Qty"),
                new AggregateSpec("Qty", Agg.SHARE, "Share"))
        .chart("Chart", "By day", ChartType.COLUMN, "Day", "Qty")
        .percent()
        .save(Path.of("preview.xlsx"));
```

Цепочка идёт сверху вниз: тема, лист, оформление листа, сводка, график, подписи долей. Сменили `Styles.Ember()`, `Agg.AVG` или убрали `.percent()` — снова `save` и откройте файл.

`freezeHeader()`, `autoFilter()` и `border()` относятся к последнему добавленному листу, `percent()` — к последнему графику.

Когда отчёт стабилизируется, ту же структуру удобно перенести в `@Workbook`: те же имена листов и те же агрегаты.

## Сгенерированный класс

```java
QuarterlyReportExcel.builder()
        .revenue(revenues)
        .save(Path.of("q1.xlsx"));

try (InputStream in = QuarterlyReportExcel.builder().revenue(revenues).asStream()) {
    in.transferTo(response.getOutputStream());
}

QuarterlyReportExcel book = QuarterlyReportExcel.read(path);
List<QuarterlyReport.Revenue> rows = book.revenue();
```

Имя сеттера берётся из `@Sheet(name)`: `Revenue` даёт `revenue(...)`. Если `name = "info"` и `alias = "Заявки"`, вкладка в Excel будет «Заявки», а методы останутся `info(...)`. Константа `FILE_NAME` — подсказка имени файла; путь в `save` она не задаёт.

Строка листа — record. Поля с `@Ignore` в файл не пишутся; при чтении в конструктор уходит `null` или `0`.

## Большие выгрузки

Миллион строк в `ArrayList` — это миллион объектов ещё до Excel. Builder принимает `Iterable` и `Stream`: запись идёт через SXSSF, в памяти держится окно примерно на 200 строк.

```java
.revenue(list);
.revenue(iterable);
.revenue(stream);
```

### JDBC

Читайте курсором с `setFetchSize` и не складывайте строки в список. `ResultSet` должен оставаться открытым до конца `save`.

```java
try (PreparedStatement ps = connection.prepareStatement(sql)) {
    ps.setFetchSize(1000);
    try (ResultSet rs = ps.executeQuery()) {
        ReportFsaExcel.builder()
                .info(RowFeed.of(() -> rs.next()
                        ? new ReportFsa.Info(rs.getString("hierarchy"), rs.getString("owner"), rs.getInt("amount"))
                        : null))
                .save(Path.of("workBook.xlsx"));
    }
}
```

`RowFeed.of` вызывает лямбду снова и снова, пока она не вернёт `null`. Стрим одноразовый. Не вешайте `@Chart` на сырой миллион строк: сначала `@Report`, график — со сводки.

Если размер листа заранее неизвестен, формулы `{Amount:all}` тянутся до последней строки Excel (1 048 576). Это же предел листа; дальше будет исключение.

## Колонки и формулы

Поле без `@Column` тоже становится колонкой, шапка — имя поля. `@Ignore` поле из файла исключает.

| `@Column`          | Смысл                                      |
| ------------------ | ------------------------------------------ |
| `header`           | шапка; пустой — имя поля                   |
| `order`            | меньше — левее; `-1` — как объявили        |
| `format`           | формат Excel, например `#,##0.00`          |
| `width`            | ширина в символах                          |
| `style` / `styles` | стиль колонки                              |
| `formula`          | формула; если есть `@Formula` — он главнее |

`@Formula("{Qty}*{Price}")` пишет в ячейку формулу Excel. При чтении приходит уже число. Плейсхолдер — заголовок колонки или имя поля.

| Плейсхолдер     | Смысл                          |
| --------------- | ------------------------------ |
| `{Qty}`         | ячейка этой строки             |
| `{Qty:all}`     | весь столбец данных            |
| `{Qty:first}`   | первая строка данных           |
| `{Qty:last}`    | последняя                      |
| `{row}`         | номер строки Excel (шапка = 1) |

Итог по колонке: `SUM({Amount:all})`. Ведущий `=` необязателен.

Типы Java пишутся так: числа — числом, `LocalDate` — датой, `LocalDateTime` / `Instant` / `Date` — датой-временем, `Boolean` — boolean, enum — `name()`, остальное — строкой. `null` даёт пустую ячейку.

## Стили

Свойства накладываются каскадом: **книга → лист → колонка → строка**. То, что стиль не задал, остаётся прозрачным.

```java
@Workbook(fileName = "items.xlsx", style = Styles.Corporate.class)
class ItemExport {
    @Sheet(name = "Items")
    record Item(
            @Column(header = "Name") String name,
            @Column(header = "Date", style = Styles.Date.class) LocalDate date,
            @Column(header = "Price", style = Styles.Currency.class) double price,
            @Column(header = "Share", style = Styles.Percent.class) double share
    ) {}
}
```

Готовые темы: `Corporate`, `Light`, `Forest`, `Slate`, `Midnight` (чернила и золото), `Ember` (терракота), `Tide` (океан). `Compact` меняет только шрифт на 9 pt и сочетается с темой: `styles = { Styles.Midnight.class, Styles.Compact.class }`.

Для колонок: `Currency`, `WholeNumber`, `Percent`, `Date`, `DateTime`, `Text`, `Highlight`, `Emphasis`.

`@Sheet(border = true)` рисует тонкую сетку. `freezeHeader` закрепляет шапку, `autoFilter` включает фильтр Excel.

`@RowStyle(when = Rows.Odd.class, style = Styles.Highlight.class)` даёт зебру. Своё условие — класс `RowPredicate` с пустым конструктором.

Свой стиль: класс с пустым конструктором, реализующий `ExcelStyle`. В `apply` задайте только то, за что отвечает этот стиль, иначе колонка перебьёт тему книги.

```java
public final class BrandTheme implements ExcelStyle {
    @Override
    public void apply(StyleBuilder style) {
        style.font("Calibri", 11)
                .header(header -> header.bold().background(Rgb.hex("#1F4E79")).fontColor(Rgb.WHITE).align(Align.CENTER));
    }
}
```

## Сводки и графики

`@Report` добавляет новый лист по уже записанному. Если исходного листа нет, сводки тоже не будет.

`groupBy` — колонка группировки (заголовок или имя поля). Пустое значение даёт одну итоговую строку.

| `@Report`    |                                               |
| ------------ | --------------------------------------------- |
| `name`       | имя вкладки                                   |
| `source`     | лист с данными (`name` или `alias`)           |
| `groupBy`    | группировка; пустая — одна строка             |
| `aggregates` | `@Aggregate`; пустой список — колонка `Count` |
| `border`     | сетка; по умолчанию `true`                    |

| `Agg`         | Смысл                                                          |
| ------------- | -------------------------------------------------------------- |
| `SUM`         | сумма                                                          |
| `COUNT`       | строки группы; с `column` — непустые числа                     |
| `AVG`         | среднее                                                        |
| `MIN` / `MAX` | минимум / максимум                                             |
| `SHARE`       | доля группы в итоге (`0.5` → `50%`). Без `column` — доля строк |

График лучше строить по сводке, а не по сырым повторяющимся строкам: иначе EU, EU, US дадут три столбца.

`@Chart` копирует небольшую таблицу на свою вкладку и рисует диаграмму справа. `percent = true` добавляет колонку `%` и подписи долей.

| `@Chart`   |                                                       |
| ---------- | ----------------------------------------------------- |
| `name`     | вкладка с графиком                                    |
| `source`   | данные или сводка                                     |
| `type`     | `COLUMN`, `BAR`, `LINE`, `AREA`, `PIE`                |
| `category` | ось категорий                                         |
| `series`   | ряды: `"Amount"` или `{"Amount", "Tax"}`              |
| `title`    | подпись; пустая — как `name`                          |
| `percent`  | доли от суммы ряда                                    |

Имена вкладок: от 1 до 31 символа, без `[]:*?/\\`, в книге уникальные.

## Чтение

```java
QuarterlyReportExcel book = QuarterlyReportExcel.read(Path.of("q1.xlsx"));
List<QuarterlyReport.Revenue> rows = book.revenue();
```

Шапка сопоставляется с `@Column(header)` без учёта регистра. Формулы читаются как уже вычисленное значение. Если листа нет, приходит пустой список. Есть перегрузки для `Path` и `byte[]`.

В коде обычно достаточно таких импортов:

```java
import sprutxlsx.Excel;
import sprutxlsx.RowFeed;
import sprutxlsx.annotation.*;
import sprutxlsx.spec.AggregateSpec;
import sprutxlsx.spec.ColumnSpec;
import sprutxlsx.style.*;
```
