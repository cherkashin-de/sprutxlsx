package sprutxlsx;

import java.util.Iterator;
import java.util.List;
import java.util.NoSuchElementException;
import java.util.Objects;
import java.util.stream.Stream;

/**
 * Строки для записи без буфера на весь набор: {@link Iterable}, {@link Stream}
 * или по одной из {@code ResultSet}.
 */
public final class RowFeed {

    private RowFeed() {
    }

    @FunctionalInterface
    public interface Next<T> {
        /**
         * Следующая строка. {@code null} — данные кончились.
         */
        T next() throws Exception;
    }

    /**
     * JDBC-стиль: {@code RowFeed.of(() -> rs.next() ? map(rs) : null)}.
     */
    public static <T> Iterable<T> of(Next<T> next) {
        Objects.requireNonNull(next, "next");
        return () -> new Iterator<>() {
            private T pending;
            private boolean primed;
            private boolean done;

            @Override
            public boolean hasNext() {
                prime();
                return !done;
            }

            @Override
            public T next() {
                if (!hasNext()) {
                    throw new NoSuchElementException();
                }
                primed = false;
                return pending;
            }

            private void prime() {
                if (primed || done) {
                    return;
                }
                try {
                    pending = next.next();
                } catch (RuntimeException e) {
                    throw e;
                } catch (Exception e) {
                    throw new IllegalStateException("Failed to read next row", e);
                }
                done = pending == null;
                primed = true;
            }
        };
    }

    public static <T> Iterable<T> of(Stream<T> stream) {
        Objects.requireNonNull(stream, "stream");
        return stream::iterator;
    }

    @SuppressWarnings("unchecked")
    public static <T> List<T> asList(Iterable<T> rows) {
        if (rows == null) {
            return List.of();
        }
        if (rows instanceof List<?> list) {
            return (List<T>) list;
        }
        throw new IllegalStateException(
                "Rows were streamed and are not kept in memory. Pass a List or read them back from the xlsx."
        );
    }
}
