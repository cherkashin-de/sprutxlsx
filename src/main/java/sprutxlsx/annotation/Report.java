package sprutxlsx.annotation;

import java.lang.annotation.ElementType;
import java.lang.annotation.Repeatable;
import java.lang.annotation.Retention;
import java.lang.annotation.RetentionPolicy;
import java.lang.annotation.Target;

/**
 * Лист-сводка по данным уже существующего {@link Sheet}: группировка и агрегаты.
 * Отдельный список в {@code *Excel} не нужен. Отчёт пишется, только если
 * исходный лист попал в книгу.
 * <p>
 * Можно вешать на класс {@link Workbook}, на вложенный тип или на поле схемы.
 * Несколько сводок — несколько {@code @Report}.
 *
 * <pre>{@code
 * @Report(
 *     name = "Totals",
 *     source = "Revenue",
 *     groupBy = "Region",
 *     aggregates = @Aggregate(column = "Amount", function = Agg.SUM, header = "Total")
 * )
 * }</pre>
 *
 * @see Aggregate
 * @see Agg
 * @see Chart
 */
@Target({ElementType.TYPE, ElementType.FIELD, ElementType.RECORD_COMPONENT})
@Retention(RetentionPolicy.RUNTIME)
@Repeatable(Reports.class)
public @interface Report {

    /**
     * Имя листа сводки. Пустое значение — имя поля или вложенного типа.
     */
    String name() default "";

    /**
     * Лист с данными: {@link Sheet#name()} или {@link Sheet#alias()}.
     */
    String source();

    /**
     * Колонка группировки: заголовок или имя поля.
     * Пустая строка — одна итоговая строка по всему листу.
     */
    String groupBy() default "";

    /**
     * Агрегаты. Если массив пустой, добавляется {@link Agg#COUNT Count} по строкам.
     */
    Aggregate[] aggregates() default {};

    /**
     * Тонкая сетка вокруг ячеек шапки и данных сводки.
     */
    boolean border() default true;
}
