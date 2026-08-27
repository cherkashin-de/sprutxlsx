package sprutxlsx.spec;

import sprutxlsx.style.ExcelStyle;
import java.util.List;

/**
 * Описание книги для записи. Собирает сгенерированный {@code *Excel}-класс
 * через method references, без рефлексии.
 */
public record WorkbookSpec(
        String fileName,
        List<ExcelStyle> styles,
        List<SheetSpec> sheets,
        List<ReportSpec> reports,
        List<ChartSpec> charts
) {
    public WorkbookSpec {
        styles = styles == null ? List.of() : List.copyOf(styles);
        sheets = sheets == null ? List.of() : List.copyOf(sheets);
        reports = reports == null ? List.of() : List.copyOf(reports);
        charts = charts == null ? List.of() : List.copyOf(charts);
    }

    public WorkbookSpec(List<ExcelStyle> styles, List<SheetSpec> sheets, List<ReportSpec> reports, List<ChartSpec> charts) {
        this("", styles, sheets, reports, charts);
    }
}
