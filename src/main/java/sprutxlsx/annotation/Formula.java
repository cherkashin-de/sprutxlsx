package sprutxlsx.annotation;

import java.lang.annotation.ElementType;
import java.lang.annotation.Retention;
import java.lang.annotation.RetentionPolicy;
import java.lang.annotation.Target;

/**
 * Формула Excel в ячейках этой колонки. Значение поля в объект не пишется —
 * в файл уходит формула. При чтении через сгенерированный {@code *Excel}
 * приходит уже вычисленное значение.
 * <p>
 * Можно без ведущего {@code =}. Плейсхолдеры подставляются в координаты листа:
 * <ul>
 *   <li>{@code {Amount}} — ячейка колонки {@code Amount} в текущей строке;</li>
 *   <li>{@code {Amount:all}} — диапазон колонки по всем строкам данных, например {@code C2:C10};</li>
 *   <li>{@code {Amount:first}} / {@code {Amount:last}} — первая и последняя ячейка диапазона;</li>
 *   <li>{@code {row}} — номер текущей строки Excel (шапка = 1);</li>
 *   <li>{@code {firstRow}} / {@code {lastRow}} — первая и последняя строка данных.</li>
 * </ul>
 * Колонку можно указать заголовком {@link Column#header()} или именем поля.
 *
 * <pre>{@code
 * record Line(
 *     @Column(header = "Qty") int qty,
 *     @Column(header = "Price") BigDecimal price,
 *     @Column(header = "Total") @Formula("{Qty}*{Price}") BigDecimal total
 * ) {}
 * }</pre>
 *
 * @see Column
 */
@Target({ElementType.FIELD, ElementType.RECORD_COMPONENT, ElementType.METHOD})
@Retention(RetentionPolicy.RUNTIME)
public @interface Formula {

    /**
     * Текст формулы, например {@code {Qty}*{Price}} или {@code SUM({Amount:all})}.
     */
    String value();
}
