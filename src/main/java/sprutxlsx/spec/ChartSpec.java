package sprutxlsx.spec;

import sprutxlsx.annotation.ChartType;
import java.util.List;

public record ChartSpec(
        String name,
        String source,
        ChartType type,
        String title,
        String category,
        List<String> series,
        boolean percent
) {
    public ChartSpec {
        series = series == null ? List.of() : List.copyOf(series);
        if (type == null) {
            type = ChartType.COLUMN;
        }
        title = title == null ? "" : title;
    }

    public ChartSpec(String name, String source, ChartType type, String title, String category, List<String> series) {
        this(name, source, type, title, category, series, false);
    }
}
