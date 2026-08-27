package sprutxlsx.spec;

import sprutxlsx.style.ExcelStyle;
import sprutxlsx.style.RowPredicate;
import java.util.List;

public record RowCondition(RowPredicate when, List<ExcelStyle> styles) {
    public RowCondition {
        styles = styles == null ? List.of() : List.copyOf(styles);
    }
}
