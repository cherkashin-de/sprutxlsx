package sprutxlsx.style;

import sprutxlsx.annotation.RowStyle;

/**
 * Partial style. Unset properties stay transparent and are taken from the parent
 * level: workbook → sheet → column → matching {@link RowStyle}.
 */
@FunctionalInterface
public interface ExcelStyle {

    void apply(StyleBuilder style);

    public static final class None implements ExcelStyle {
        @Override
        public void apply(StyleBuilder style) {
        }
    }
}
