package sprutxlsx.annotation;

import sprutxlsx.style.ExcelStyle;
import java.lang.annotation.ElementType;
import java.lang.annotation.Retention;
import java.lang.annotation.RetentionPolicy;
import java.lang.annotation.Target;

/**
 * Лист с таблицей данных. Описывает страницу книги и тип строки.
 * <p>
 * Куда вешать:
 * <ul>
 *   <li>на вложенный класс или record — сам тип и есть строка листа;</li>
 *   <li>на поле {@code List<RowType>} / массив — тип строки берётся из дженерика.</li>
 * </ul>
 * Данные в схему не кладутся: список строк передаётся в сеттер сгенерированного {@code *Excel}-класса.
 *
 * <pre>{@code
 * @Sheet(name = "info", alias = "Информация о заявках", freezeHeader = true)
 * record Info(
 *     @Column(header = "Region") String region,
 *     @Column(header = "Amount") BigDecimal amount
 * ) {}
 * }</pre>
 *
 * @see Workbook
 * @see Column
 * @see Ignore
 * @see Report
 * @see Chart
 */
@Target({ElementType.TYPE, ElementType.FIELD, ElementType.RECORD_COMPONENT, ElementType.METHOD})
@Retention(RetentionPolicy.RUNTIME)
public @interface Sheet {

    /**
     * Имя листа в коде: сеттер {@code *Excel}-класса и {@link Report#source()} / {@link Chart#source()}.
     * Пустое значение — имя поля или простое имя вложенного типа.
     */
    String name() default "";

    /**
     * Подпись вкладки в Excel. Пустое значение — {@link #name()}, затем имя типа или поля.
     * Не длиннее 31 символа и без запрещённых Excel символов: скобки, двоеточие, звёздочка, вопрос, слэши.
     */
    String alias() default "";

    /**
     * Закрепить первую строку (шапку), чтобы она оставалась видимой при прокрутке.
     */
    boolean freezeHeader() default false;

    /**
     * Включить автофильтр Excel на диапазоне шапки и данных.
     */
    boolean autoFilter() default false;

    /**
     * Тонкая сетка вокруг ячеек шапки и данных.
     */
    boolean border() default false;

    /**
     * Стиль этого листа. Перекрывает одноимённые свойства стиля книги, но не колонок.
     */
    Class<? extends ExcelStyle> style() default ExcelStyle.None.class;

    /**
     * Дополнительные стили листа. Применяются слева направо после {@link #style()}.
     */
    Class<? extends ExcelStyle>[] styles() default {};
}
