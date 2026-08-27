package sprutxlsx.style;

import sprutxlsx.annotation.RowStyle;

/**
 * Готовые условия для {@link RowStyle}.
 */
public final class Rows {

    private Rows() {
    }

    /** Чётные строки данных (1-я, 3-я, … в списке; индекс 0, 2, …). */
    public static final class Even implements RowPredicate {
        @Override
        public boolean test(Object row, int index) {
            return index % 2 == 0;
        }
    }

    /** Нечётные строки данных (2-я, 4-я, … в списке; индекс 1, 3, …). */
    public static final class Odd implements RowPredicate {
        @Override
        public boolean test(Object row, int index) {
            return index % 2 == 1;
        }
    }
}
