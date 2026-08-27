package sprutxlsx.annotation;

import java.lang.annotation.Retention;
import java.lang.annotation.RetentionPolicy;
import java.lang.annotation.Target;

/**
 * Один столбец агрегата внутри {@link Report}. Не ставится самостоятельно —
 * только в {@link Report#aggregates()}.
 *
 * <pre>{@code
 * @Aggregate(column = "Amount", function = Agg.SUM, header = "Total")
 * }</pre>
 *
 * @see Report
 * @see Agg
 */
@Target({})
@Retention(RetentionPolicy.RUNTIME)
public @interface Aggregate {

    /**
     * Колонка-источник: заголовок {@link Column#header()} или имя поля.
     * Для {@link Agg#COUNT} и {@link Agg#SHARE} можно оставить пустым —
     * тогда считается число строк в группе (и его доля).
     */
    String column() default "";

    /**
     * Функция агрегации. По умолчанию сумма.
     */
    Agg function() default Agg.SUM;

    /**
     * Заголовок колонки в сводке. Пустое значение собирается из функции и имени колонки,
     * например {@code Sum Amount}.
     */
    String header() default "";
}
