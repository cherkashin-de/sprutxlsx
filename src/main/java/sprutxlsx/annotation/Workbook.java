package sprutxlsx.annotation;

import sprutxlsx.style.ExcelStyle;
import sprutxlsx.style.Styles;
import java.lang.annotation.ElementType;
import java.lang.annotation.Retention;
import java.lang.annotation.RetentionPolicy;
import java.lang.annotation.Target;

/**
 * Схема Excel-книги. На этапе компиляции из неё генерируется класс {@code *Excel}
 * (для {@code QuarterlyReport} — {@code QuarterlyReportExcel}). Сам класс схемы
 * не инстанцируется и не хранит данные — только описание листов, стилей,
 * графиков и отчётов.
 *
 * <pre>{@code
 * @Workbook(fileName = "q1.xlsx", style = Styles.Corporate.class)
 * class QuarterlyReport {
 *     @Sheet(name = "Revenue")
 *     record Revenue(...) {}
 * }
 *
 * QuarterlyReportExcel.builder()
 *     .revenue(rows)
 *     .save(Path.of("q1.xlsx"));
 * }</pre>
 *
 * @see Sheet
 * @see Chart
 * @see Report
 * @see Styles
 */
@Target(ElementType.TYPE)
@Retention(RetentionPolicy.RUNTIME)
public @interface Workbook {

    /**
     * Имя файла по умолчанию, например {@code q1.xlsx}.
     * Попадает в константу {@code FILE_NAME} сгенерированного {@code *Excel}-класса
     * и не задаёт путь в {@code save(Path)}.
     */
    String fileName() default "";

    /**
     * Тема книги. Незаданные свойства стиля прозрачные и наследуются листами и колонками.
     * Если заданы и {@link #style()}, и {@link #styles()}, сначала применяется {@code style}.
     */
    Class<? extends ExcelStyle> style() default ExcelStyle.None.class;

    /**
     * Дополнительные стили книги. Применяются слева направо после {@link #style()};
     * при конфликте одного свойства побеждает последний.
     */
    Class<? extends ExcelStyle>[] styles() default {};
}
