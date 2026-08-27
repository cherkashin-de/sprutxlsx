package sprutxlsx;

import sprutxlsx.annotation.ChartType;
import sprutxlsx.spec.AggregateSpec;
import sprutxlsx.spec.ChartSpec;
import sprutxlsx.spec.ColumnSpec;
import sprutxlsx.spec.ReportSpec;
import sprutxlsx.spec.SheetSpec;
import sprutxlsx.spec.WorkbookSpec;
import sprutxlsx.style.ExcelStyle;
import java.io.IOException;
import java.io.InputStream;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.List;
import java.util.Objects;

/**
 * Живой конструктор книги без аннотаций и без компиляции схемы.
 * Удобно подбирать тему, сводку и график: поменяли вызов — открыли файл.
 *
 * <pre>{@code
 * Excel.design("preview.xlsx")
 *         .style(new Styles.Midnight())
 *         .sheet("Sales", sales,
 *                 ColumnSpec.of("Day", "day", Sale::day),
 *                 ColumnSpec.of("Qty", "qty", Sale::qty))
 *         .freezeHeader()
 *         .border()
 *         .report("By day", "Sales", "Day",
 *                 new AggregateSpec("Qty", Agg.SUM, "Qty"),
 *                 new AggregateSpec("Qty", Agg.SHARE, "Share"))
 *         .chart("Chart", "By day", ChartType.COLUMN, "Day", "Qty")
 *         .percent()
 *         .save(Path.of("preview.xlsx"));
 * }</pre>
 *
 * Для постоянного отчёта в проекте лучше {@code @Workbook} и сгенерированный {@code *Excel}.
 */
public final class Design {

    private final String fileName;
    private final List<ExcelStyle> styles = new ArrayList<>();
    private final List<SheetSpec> sheets = new ArrayList<>();
    private final List<ReportSpec> reports = new ArrayList<>();
    private final List<ChartSpec> charts = new ArrayList<>();

    private Design(String fileName) {
        this.fileName = Objects.requireNonNull(fileName, "fileName");
    }

    static Design book(String fileName) {
        return new Design(fileName);
    }

    public Design style(ExcelStyle... styles) {
        this.styles.addAll(List.of(styles));
        return this;
    }

    public Design sheet(String name, Iterable<?> rows, ColumnSpec... columns) {
        sheets.add(new SheetSpec(
                name,
                false,
                false,
                false,
                List.of(),
                List.of(),
                List.of(columns),
                rows
        ));
        return this;
    }

    public Design freezeHeader() {
        replaceLastSheet(sheet -> new SheetSpec(
                sheet.name(), true, sheet.autoFilter(), sheet.border(),
                sheet.styles(), sheet.rowStyles(), sheet.columns(), sheet.rows()
        ));
        return this;
    }

    public Design autoFilter() {
        replaceLastSheet(sheet -> new SheetSpec(
                sheet.name(), sheet.freezeHeader(), true, sheet.border(),
                sheet.styles(), sheet.rowStyles(), sheet.columns(), sheet.rows()
        ));
        return this;
    }

    public Design border() {
        replaceLastSheet(sheet -> new SheetSpec(
                sheet.name(), sheet.freezeHeader(), sheet.autoFilter(), true,
                sheet.styles(), sheet.rowStyles(), sheet.columns(), sheet.rows()
        ));
        return this;
    }

    public Design report(String name, String source, String groupBy, AggregateSpec... aggregates) {
        reports.add(new ReportSpec(name, source, groupBy == null ? "" : groupBy, List.of(aggregates)));
        return this;
    }

    public Design chart(String name, String source, ChartType type, String category, String series) {
        return chart(name, source, type, "", category, false, series);
    }

    public Design chart(
            String name,
            String source,
            ChartType type,
            String title,
            String category,
            boolean percent,
            String... series
    ) {
        charts.add(new ChartSpec(name, source, type, title, category, List.of(series), percent));
        return this;
    }

    /**
     * Включает доли на последнем добавленном графике: колонка {@code %} и подписи процентов.
     */
    public Design percent() {
        if (charts.isEmpty()) {
            throw new IllegalStateException("percent() needs a chart(...) first");
        }
        int last = charts.size() - 1;
        ChartSpec chart = charts.get(last);
        charts.set(last, new ChartSpec(
                chart.name(),
                chart.source(),
                chart.type(),
                chart.title(),
                chart.category(),
                chart.series(),
                true
        ));
        return this;
    }

    public void save(Path path) throws IOException {
        Excel.write(spec(), path);
    }

    public InputStream asStream() throws IOException {
        return Excel.asStream(spec());
    }

    public WorkbookSpec spec() {
        return new WorkbookSpec(fileName, List.copyOf(styles), List.copyOf(sheets), List.copyOf(reports), List.copyOf(charts));
    }

    private void replaceLastSheet(java.util.function.UnaryOperator<SheetSpec> update) {
        if (sheets.isEmpty()) {
            throw new IllegalStateException("Call sheet(...) before freezeHeader / autoFilter / border");
        }
        int last = sheets.size() - 1;
        sheets.set(last, update.apply(sheets.get(last)));
    }
}
