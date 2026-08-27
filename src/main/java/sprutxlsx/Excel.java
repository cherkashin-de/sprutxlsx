package sprutxlsx;

import sprutxlsx.engine.Reader;
import sprutxlsx.engine.Writer;
import sprutxlsx.spec.ReadColumn;
import sprutxlsx.spec.WorkbookSpec;
import java.io.FilterInputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.List;
import java.util.Map;
import java.util.Objects;
import java.util.function.Function;

/**
 * Запись и чтение книг. Постоянный отчёт — сгенерированный {@code *Excel}.
 * Подбор темы и сводки — {@link #design(String)}.
 */
public final class Excel {

    private Excel() {
    }

    /**
     * Конструктор без схемы: лист, сводка, график и тема собираются вызовами.
     * Поменяли параметры — сразу {@code save} и смотрите файл.
     */
    public static Design design(String fileName) {
        return Design.book(fileName);
    }

    public static void write(WorkbookSpec spec, Path path) throws IOException {
        Objects.requireNonNull(path, "path");
        Path parent = path.toAbsolutePath().getParent();
        if (parent != null) {
            Files.createDirectories(parent);
        }
        try (OutputStream out = Files.newOutputStream(path)) {
            write(spec, out);
        }
    }

    public static void write(WorkbookSpec spec, OutputStream out) throws IOException {
        Objects.requireNonNull(spec, "spec");
        Objects.requireNonNull(out, "out");
        Writer.write(spec, out);
    }

    /**
     * Пишет книгу во временный файл и отдаёт {@link InputStream}.
     * После {@code close()} временный файл удаляется — поток нужно закрыть.
     */
    public static InputStream asStream(WorkbookSpec spec) throws IOException {
        Objects.requireNonNull(spec, "spec");
        Path temp = Files.createTempFile("sprutxlsx-", ".xlsx");
        try {
            write(spec, temp);
            InputStream in = Files.newInputStream(temp);
            return new FilterInputStream(in) {
                @Override
                public void close() throws IOException {
                    try {
                        super.close();
                    } finally {
                        Files.deleteIfExists(temp);
                    }
                }
            };
        } catch (IOException e) {
            Files.deleteIfExists(temp);
            throw e;
        }
    }

    public static Book open(Path path) throws IOException {
        Objects.requireNonNull(path, "path");
        return new Book(Reader.open(path));
    }

    public static Book open(byte[] bytes) throws IOException {
        Objects.requireNonNull(bytes, "bytes");
        return new Book(Reader.open(bytes));
    }

    public static Book open(InputStream in) throws IOException {
        Objects.requireNonNull(in, "in");
        return new Book(Reader.open(in));
    }

    public static <T> List<T> read(
            Path path,
            String sheetName,
            List<ReadColumn> columns,
            Function<Map<String, Object>, T> factory
    ) throws IOException {
        try (Book book = open(path)) {
            return book.read(sheetName, columns, factory);
        }
    }

    public static <T> List<T> read(
            InputStream in,
            String sheetName,
            List<ReadColumn> columns,
            Function<Map<String, Object>, T> factory
    ) throws IOException {
        try (Book book = open(in)) {
            return book.read(sheetName, columns, factory);
        }
    }

    public static <T> List<T> read(
            byte[] bytes,
            String sheetName,
            List<ReadColumn> columns,
            Function<Map<String, Object>, T> factory
    ) throws IOException {
        try (Book book = open(bytes)) {
            return book.read(sheetName, columns, factory);
        }
    }

    /**
     * Открытая книга: несколько листов читаются без повторного разбора файла.
     */
    public static final class Book implements AutoCloseable {

        private final Reader.Session session;

        private Book(Reader.Session session) {
            this.session = session;
        }

        public <T> List<T> read(
                String sheetName,
                List<ReadColumn> columns,
                Function<Map<String, Object>, T> factory
        ) {
            Objects.requireNonNull(sheetName, "sheetName");
            Objects.requireNonNull(columns, "columns");
            Objects.requireNonNull(factory, "factory");
            return session.read(sheetName, columns, factory);
        }

        @Override
        public void close() throws IOException {
            session.close();
        }
    }
}
