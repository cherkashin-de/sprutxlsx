package sprutxlsx.annotation;

import java.lang.annotation.ElementType;
import java.lang.annotation.Repeatable;
import java.lang.annotation.Retention;
import java.lang.annotation.RetentionPolicy;
import java.lang.annotation.Target;

/**
 * Лист с графиком по данным уже существующего {@link Sheet}.
 * Отдельный список в {@code *Excel} для него не нужен: график строится,
 * только если исходный лист реально попал в книгу.
 * <p>
 * Можно вешать на класс {@link Workbook}, на вложенный тип или на поле схемы.
 * Несколько графиков — несколько {@code @Chart} (аннотация повторяемая).
 *
 * <pre>{@code
 * @Chart(
 *     name = "By region",
 *     source = "Revenue",
 *     type = ChartType.COLUMN,
 *     category = "Region",
 *     series = "Amount",
 *     title = "Revenue by region"
 * )
 * }</pre>
 *
 * @see ChartType
 * @see Sheet
 * @see Report
 */
@Target({ElementType.TYPE, ElementType.FIELD, ElementType.RECORD_COMPONENT})
@Retention(RetentionPolicy.RUNTIME)
@Repeatable(Charts.class)
public @interface Chart {

    /**
     * Имя листа, на котором будет график. Пустое значение — имя поля или вложенного типа.
     */
    String name() default "";

    /**
     * Лист с данными: {@link Sheet#name()} или {@link Sheet#alias()}.
     */
    String source();

    /**
     * Вид графика. По умолчанию колоночная гистограмма.
     */
    ChartType type() default ChartType.COLUMN;

    /**
     * Колонка категорий оси: заголовок {@link Column#header()} или имя поля.
     */
    String category();

    /**
     * Колонки значений (ряды). Одна: {@code series = "Amount"}.
     * Несколько: {@code series = {"Amount", "Tax"}}.
     */
    String[] series();

    /**
     * Подпись графика. Пустое значение — как {@link #name()}.
     */
    String title() default "";

    /**
     * Показать долю каждой категории от суммы ряда: колонка {@code %} в таблице
     * рядом с графиком и подписи процентов на столбцах, полосах или секторах.
     */
    boolean percent() default false;
}
