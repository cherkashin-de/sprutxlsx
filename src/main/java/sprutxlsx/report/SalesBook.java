package sprutxlsx.report;

import sprutxlsx.annotation.Agg;
import sprutxlsx.annotation.Aggregate;
import sprutxlsx.annotation.Chart;
import sprutxlsx.annotation.ChartType;
import sprutxlsx.annotation.Column;
import sprutxlsx.annotation.Formula;
import sprutxlsx.annotation.Ignore;
import sprutxlsx.annotation.Report;
import sprutxlsx.annotation.RowStyle;
import sprutxlsx.annotation.Sheet;
import sprutxlsx.annotation.Workbook;
import sprutxlsx.style.RowPredicate;
import sprutxlsx.style.Rows;
import sprutxlsx.style.Styles;

import java.time.LocalDate;

@Workbook(fileName = "workBook.xlsx", style = Styles.Midnight.class)
@RowStyle(when = Rows.Odd.class, style = Styles.Highlight.class)
@Report(
        name = "По регионам",
        source = "lines",
        groupBy = "Регион",
        aggregates = {
                @Aggregate(column = "Сумма", function = Agg.SUM, header = "Выручка"),
                @Aggregate(column = "Итого", function = Agg.SUM, header = "Итого"),
                @Aggregate(column = "Скидка", function = Agg.AVG, header = "Ср. скидка"),
                @Aggregate(column = "Кол-во", function = Agg.SUM, header = "Штук"),
                @Aggregate(function = Agg.COUNT, header = "Строк"),
                @Aggregate(column = "Итого", function = Agg.MAX, header = "Макс. чек"),
                @Aggregate(column = "Итого", function = Agg.MIN, header = "Мин. чек"),
                @Aggregate(column = "Итого", function = Agg.SHARE, header = "Доля")
        }
)
@Report(
        name = "Итого",
        source = "По регионам",
        aggregates = {
                @Aggregate(column = "Выручка", function = Agg.SUM, header = "Выручка"),
                @Aggregate(column = "Итого", function = Agg.SUM, header = "Итого"),
                @Aggregate(column = "Строк", function = Agg.SUM, header = "Строк")
        }
)
@Chart(
        name = "График",
        source = "По регионам",
        type = ChartType.COLUMN,
        category = "Регион",
        series = "Итого",
        title = "Итого по регионам",
        percent = true
)
@Chart(
        name = "Доли",
        source = "По регионам",
        type = ChartType.PIE,
        category = "Регион",
        series = "Выручка",
        title = "Выручка по регионам",
        percent = true
)
public class SalesBook {

    @Sheet(name = "lines", alias = "Продажи", freezeHeader = true, autoFilter = true, border = true)
    @RowStyle(when = BigDeal.class, style = Styles.Emphasis.class)
    public record Line(
            @Column(header = "Регион", width = 12) String region,
            @Column(header = "Город", width = 16) String city,
            @Column(header = "Канал", width = 12) String channel,
            @Column(header = "Менеджер", width = 14) String manager,
            @Column(header = "Клиент", width = 18) String client,
            @Column(header = "Товар", width = 16) String product,
            @Column(header = "Категория", width = 12) String category,
            @Column(header = "Дата", width = 12, style = Styles.Date.class) LocalDate date,
            @Column(header = "Кол-во", style = Styles.WholeNumber.class) int qty,
            @Column(header = "Цена", style = Styles.Currency.class) double price,
            @Column(header = "Скидка", style = Styles.Percent.class) double discount,
            @Column(header = "Сумма", style = Styles.Currency.class)
            @Formula("{qty}*{price}")
            double amount,
            @Column(header = "Скидка ₽", style = Styles.Currency.class)
            @Formula("{amount}*{discount}")
            double discountSum,
            @Column(header = "Нетто", style = Styles.Currency.class)
            @Formula("{amount}-{discountSum}")
            double net,
            @Column(header = "НДС", style = Styles.Currency.class)
            @Formula("{net}*0.2")
            double vat,
            @Column(header = "Итого", style = Styles.Currency.class)
            @Formula("{net}+{vat}")
            double total,
            @Column(header = "Маржа", style = Styles.Percent.class)
            @Formula("{net}/{amount}")
            double margin,
            @Column(header = "Доля", style = Styles.Percent.class)
            @Formula("{amount}/SUM({amount:all})")
            double share,
            @Column(header = "Комментарий", width = 28, style = Styles.Text.class) String note,
            @Ignore String secret
    ) {
        public static Line of(
                String region,
                String city,
                String channel,
                String manager,
                String client,
                String product,
                String category,
                LocalDate date,
                int qty,
                double price,
                double discount,
                String note
        ) {
            return new Line(
                    region, city, channel, manager, client, product, category, date,
                    qty, price, discount,
                    0, 0, 0, 0, 0, 0, 0,
                    note, "hidden"
            );
        }
    }

    @Sheet(name = "returns", alias = "Возвраты", freezeHeader = true, border = true)
    public record Refund(
            @Column(header = "Регион", width = 12) String region,
            @Column(header = "Дата", width = 12, style = Styles.Date.class) LocalDate date,
            @Column(header = "Сумма", style = Styles.Currency.class) double amount,
            @Column(header = "Причина", width = 28, style = Styles.Text.class) String reason
    ) {
    }

    /** Крупная сделка: qty × price ≥ 35 000. */
    public static final class BigDeal implements RowPredicate {
        @Override
        public boolean test(Object row, int index) {
            return row instanceof Line line && line.qty() * line.price() >= 35_000;
        }
    }
}
