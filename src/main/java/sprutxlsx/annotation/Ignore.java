package sprutxlsx.annotation;

import java.lang.annotation.ElementType;
import java.lang.annotation.Retention;
import java.lang.annotation.RetentionPolicy;
import java.lang.annotation.Target;

/**
 * Исключает поле из Excel. Такое поле не становится колонкой и не попадает в файл,
 * даже если рядом стоят другие аннотации.
 *
 * <pre>{@code
 * record User(
 *     @Column(header = "Name") String name,
 *     @Ignore String passwordHash
 * ) {}
 * }</pre>
 *
 * @see Column
 * @see Sheet
 */
@Target({ElementType.FIELD, ElementType.RECORD_COMPONENT, ElementType.METHOD})
@Retention(RetentionPolicy.RUNTIME)
public @interface Ignore {
}
