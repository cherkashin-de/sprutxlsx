package sprutxlsx.annotation;

import sprutxlsx.style.ExcelStyle;
import sprutxlsx.style.RowPredicate;
import sprutxlsx.style.Rows;
import sprutxlsx.style.Styles;
import java.lang.annotation.ElementType;
import java.lang.annotation.Repeatable;
import java.lang.annotation.Retention;
import java.lang.annotation.RetentionPolicy;
import java.lang.annotation.Target;

/**
 * Условный стиль строки данных. Вешается на {@link Workbook} (все листы),
 * на тип {@link Sheet} или на поле листа. Незаданные свойства стиля прозрачные
 * и накладываются поверх каскада книга → лист → колонка.
 * <p>
 * Сработавшие правила применяются по порядку: сначала с книги, потом с листа.
 *
 * <pre>{@code
 * @Sheet(name = "Items")
 * @RowStyle(when = Rows.Odd.class, style = Styles.Highlight.class)
 * @RowStyle(when = NegativePrice.class, style = Styles.Emphasis.class)
 * record Item(...) {}
 * }</pre>
 *
 * @see RowPredicate
 * @see Rows
 * @see Styles
 */
@Target({ElementType.TYPE, ElementType.FIELD, ElementType.RECORD_COMPONENT})
@Retention(RetentionPolicy.RUNTIME)
@Repeatable(RowStyles.class)
public @interface RowStyle {

    /**
     * Условие. Класс с конструктором без аргументов.
     */
    Class<? extends RowPredicate> when();

    /**
     * Стиль, если условие истинно. Обычно {@code data(...)} — фон, жирность.
     */
    Class<? extends ExcelStyle> style() default ExcelStyle.None.class;

    /**
     * Дополнительные стили правила, слева направо после {@link #style()}.
     */
    Class<? extends ExcelStyle>[] styles() default {};
}
