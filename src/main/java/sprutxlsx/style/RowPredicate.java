package sprutxlsx.style;

import sprutxlsx.annotation.RowStyle;

/**
 * Условие для {@link RowStyle}: применяется ли стиль к этой строке данных.
 *
 * @see RowStyle
 * @see Rows
 */
@FunctionalInterface
public interface RowPredicate {

    /**
     * @param row   объект строки (тип листа)
     * @param index индекс в списке данных, с нуля
     */
    boolean test(Object row, int index);
}
