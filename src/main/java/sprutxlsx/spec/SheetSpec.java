package sprutxlsx.spec;

import sprutxlsx.style.ExcelStyle;
import java.util.List;

public record SheetSpec(
        String name,
        boolean freezeHeader,
        boolean autoFilter,
        boolean border,
        List<ExcelStyle> styles,
        List<RowCondition> rowStyles,
        List<ColumnSpec> columns,
        Iterable<?> rows
) {
    public SheetSpec {
        styles = styles == null ? List.of() : List.copyOf(styles);
        rowStyles = rowStyles == null ? List.of() : List.copyOf(rowStyles);
        columns = columns == null ? List.of() : List.copyOf(columns);
        rows = rows == null ? List.of() : rows;
    }
}
