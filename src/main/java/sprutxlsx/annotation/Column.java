package sprutxlsx.annotation;

import sprutxlsx.style.ExcelStyle;
import sprutxlsx.style.Styles;
import java.lang.annotation.ElementType;
import java.lang.annotation.Retention;
import java.lang.annotation.RetentionPolicy;
import java.lang.annotation.Target;

/**
 * Колонка листа. Вешается на поле или компонент record, который описывает строку.
 * <p>
 * Аннотация необязательна: любое поле без {@link Ignore} и так станет колонкой,
 * а заголовок будет равен имени поля. {@code @Column} нужен, чтобы задать шапку,
 * порядок, формат, ширину или стиль.
 *
 * <pre>{@code
 * record Item(
 *     @Column(header = "Name", order = 1, width = 24) String name,
 *     @Column(header = "Price", format = "#,##0.00", style = Styles.Currency.class)
 *     BigDecimal price
 * ) {}
 * }</pre>
 *
 * @see Sheet
 * @see Ignore
 * @see Styles
 */
@Target({ElementType.FIELD, ElementType.RECORD_COMPONENT, ElementType.METHOD})
@Retention(RetentionPolicy.RUNTIME)
public @interface Column {

    /**
     * Текст шапки. Пустое значение — имя поля.
     */
    String header() default "";

    /**
     * Порядок колонок слева направо: меньше значение — левее колонка.
     * {@code -1} оставляет порядок объявления полей.
     */
    int order() default -1;

    /**
     * Формат ячеек данных в нотации Excel, например {@code #,##0.00} или {@code yyyy-mm-dd}.
     * Пустая строка — без явного формата (для дат библиотека подставит стандартный).
     */
    String format() default "";

    /**
     * Ширина колонки в символах. {@code -1} оставляет ширину Excel по умолчанию.
     */
    int width() default -1;

    /**
     * Формула ячеек данных. То же, что {@link Formula#value()}.
     * Если заданы и {@link Formula}, и это поле, побеждает {@code @Formula}.
     */
    String formula() default "";

    /**
     * Стиль колонки. Перекрывает свойства книги и листа только там, где задан.
     * Обычно это формат и выравнивание данных, а не тема шапки.
     */
    Class<? extends ExcelStyle> style() default ExcelStyle.None.class;

    /**
     * Дополнительные стили колонки. Применяются слева направо после {@link #style()}.
     */
    Class<? extends ExcelStyle>[] styles() default {};
}
