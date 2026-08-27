package sprutxlsx.spec;

import sprutxlsx.style.ExcelStyle;
import java.util.List;
import java.util.function.Function;

public record ColumnSpec(
        String header,
        String fieldName,
        int width,
        String format,
        String formula,
        List<ExcelStyle> styles,
        Function<Object, Object> getter
) {
    public ColumnSpec {
        styles = styles == null ? List.of() : List.copyOf(styles);
        if (getter == null) {
            getter = row -> null;
        }
    }

    public boolean hasFormula() {
        return formula != null && !formula.isBlank();
    }

    public Object value(Object row) {
        return getter.apply(row);
    }

    @SuppressWarnings("unchecked")
    public static <T> ColumnSpec of(String header, String fieldName, Function<T, ?> getter) {
        return new ColumnSpec(header, fieldName, -1, "", "", List.of(), row -> getter.apply((T) row));
    }

    @SuppressWarnings("unchecked")
    public static <T> ColumnSpec of(
            String header,
            String fieldName,
            int width,
            String format,
            String formula,
            List<ExcelStyle> styles,
            Function<T, ?> getter
    ) {
        return new ColumnSpec(header, fieldName, width, format, formula, styles, row -> getter.apply((T) row));
    }
}
