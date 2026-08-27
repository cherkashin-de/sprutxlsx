package sprutxlsx.annotation;

import java.lang.annotation.ElementType;
import java.lang.annotation.Retention;
import java.lang.annotation.RetentionPolicy;
import java.lang.annotation.Target;

/**
 * Контейнер для нескольких {@link RowStyle} на одном типе.
 * Вручную ставить не нужно: javac собирает его сам из повторяемых {@code @RowStyle}.
 */
@Target({ElementType.TYPE, ElementType.FIELD, ElementType.RECORD_COMPONENT})
@Retention(RetentionPolicy.RUNTIME)
public @interface RowStyles {

    /** Список правил. */
    RowStyle[] value();
}
