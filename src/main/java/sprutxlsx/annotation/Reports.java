package sprutxlsx.annotation;

import java.lang.annotation.ElementType;
import java.lang.annotation.Retention;
import java.lang.annotation.RetentionPolicy;
import java.lang.annotation.Target;

/**
 * Контейнер для нескольких {@link Report} на одном типе.
 * Вручную ставить не нужно: javac собирает его сам из повторяемых {@code @Report}.
 */
@Target({ElementType.TYPE, ElementType.FIELD, ElementType.RECORD_COMPONENT})
@Retention(RetentionPolicy.RUNTIME)
public @interface Reports {

    /** Список сводок. */
    Report[] value();
}
