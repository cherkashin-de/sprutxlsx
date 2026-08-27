package sprutxlsx.engine;

import sprutxlsx.spec.ReadColumn;
import java.io.ByteArrayInputStream;
import java.io.IOException;
import java.io.InputStream;
import java.math.BigDecimal;
import java.nio.file.Path;
import java.time.Instant;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.ZoneId;
import java.time.format.DateTimeParseException;
import java.util.ArrayList;
import java.util.Calendar;
import java.util.Date;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.function.Function;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.FormulaEvaluator;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public final class Reader {

    private Reader() {
    }

    public static Session open(Path path) throws IOException {
        try {
            return new Session(new XSSFWorkbook(path.toFile()));
        } catch (org.apache.poi.openxml4j.exceptions.InvalidFormatException e) {
            throw new IOException("Cannot open workbook: " + path, e);
        }
    }

    public static Session open(byte[] bytes) throws IOException {
        return new Session(new XSSFWorkbook(new ByteArrayInputStream(bytes)));
    }

    public static Session open(InputStream in) throws IOException {
        return new Session(new XSSFWorkbook(in));
    }

    public static <T> List<T> read(
            InputStream in,
            String sheetName,
            List<ReadColumn> columns,
            Function<Map<String, Object>, T> factory
    ) throws IOException {
        try (Session session = open(in)) {
            return session.read(sheetName, columns, factory);
        }
    }

    public static final class Session implements AutoCloseable {

        private final XSSFWorkbook workbook;
        private final FormulaEvaluator evaluator;
        private final DataFormatter formatter;

        private Session(XSSFWorkbook workbook) {
            this.workbook = workbook;
            this.evaluator = workbook.getCreationHelper().createFormulaEvaluator();
            try {
                evaluator.evaluateAll();
            } catch (RuntimeException ignored) {
                // Cached formula results are used if POI cannot evaluate a formula.
            }
            this.formatter = new DataFormatter();
        }

        public <T> List<T> read(
                String sheetName,
                List<ReadColumn> columns,
                Function<Map<String, Object>, T> factory
        ) {
            return readSheet(workbook.getSheet(sheetName), columns, evaluator, formatter, factory);
        }

        @Override
        public void close() throws IOException {
            workbook.close();
        }
    }

    private static <T> List<T> readSheet(
            Sheet sheet,
            List<ReadColumn> columns,
            FormulaEvaluator evaluator,
            DataFormatter formatter,
            Function<Map<String, Object>, T> factory
    ) {
        if (sheet == null) {
            return List.of();
        }
        Row header = sheet.getRow(0);
        if (header == null) {
            return List.of();
        }
        Map<Integer, ReadColumn> mapped = mapHeaders(header, columns, formatter);
        List<T> rows = new ArrayList<>();
        for (int r = 1; r <= sheet.getLastRowNum(); r++) {
            Row row = sheet.getRow(r);
            if (row == null || isEmpty(row)) {
                continue;
            }
            Map<String, Object> values = new LinkedHashMap<>();
            for (Map.Entry<Integer, ReadColumn> entry : mapped.entrySet()) {
                ReadColumn column = entry.getValue();
                Object converted = convert(row.getCell(entry.getKey()), column.type(), evaluator, formatter);
                values.put(column.fieldName(), converted);
                values.put(column.header(), converted);
            }
            rows.add(factory.apply(values));
        }
        return rows;
    }

    private static Map<Integer, ReadColumn> mapHeaders(Row header, List<ReadColumn> columns, DataFormatter formatter) {
        Map<String, ReadColumn> byKey = new LinkedHashMap<>();
        for (ReadColumn column : columns) {
            byKey.putIfAbsent(column.header().trim().toLowerCase(), column);
            byKey.putIfAbsent(column.fieldName().toLowerCase(), column);
        }
        Map<Integer, ReadColumn> mapped = new LinkedHashMap<>();
        short last = header.getLastCellNum();
        if (last < 0) {
            return mapped;
        }
        for (int c = 0; c < last; c++) {
            Cell cell = header.getCell(c);
            if (cell == null) {
                continue;
            }
            String title = formatter.formatCellValue(cell).trim();
            if (title.isEmpty()) {
                continue;
            }
            ReadColumn column = byKey.get(title.toLowerCase());
            if (column != null) {
                mapped.put(c, column);
            }
        }
        return mapped;
    }

    private static boolean isEmpty(Row row) {
        if (row.getLastCellNum() < 0) {
            return true;
        }
        for (int c = 0; c < row.getLastCellNum(); c++) {
            Cell cell = row.getCell(c);
            if (cell != null && cell.getCellType() != CellType.BLANK && cell.getCellType() != CellType._NONE) {
                return false;
            }
        }
        return true;
    }

    private static Object convert(Cell cell, Class<?> target, FormulaEvaluator evaluator, DataFormatter formatter) {
        if (cell == null || cell.getCellType() == CellType.BLANK || cell.getCellType() == CellType._NONE) {
            return defaultValue(target);
        }
        Class<?> type = target;
        CellType cellType = cell.getCellType() == CellType.FORMULA
                ? cell.getCachedFormulaResultType()
                : cell.getCellType();
        if (cell.getCellType() == CellType.FORMULA && evaluator != null) {
            var evaluated = evaluator.evaluate(cell);
            if (evaluated != null) {
                return convertEvaluated(evaluated.getCellType(), cell, evaluated.getNumberValue(),
                        evaluated.getBooleanValue(), evaluated.getStringValue(), type, formatter);
            }
        }
        return convertCell(cellType, cell, type, formatter);
    }

    private static Object convertEvaluated(
            CellType type,
            Cell cell,
            double number,
            boolean bool,
            String text,
            Class<?> target,
            DataFormatter formatter
    ) {
        return switch (type) {
            case NUMERIC -> convertNumber(cell, number, target, formatter);
            case BOOLEAN -> convertBoolean(bool, target);
            case STRING, ERROR -> convertString(text, target);
            default -> defaultValue(target);
        };
    }

    private static Object convertCell(CellType type, Cell cell, Class<?> target, DataFormatter formatter) {
        return switch (type) {
            case NUMERIC -> convertNumber(cell, cell.getNumericCellValue(), target, formatter);
            case BOOLEAN -> convertBoolean(cell.getBooleanCellValue(), target);
            case STRING -> convertString(cell.getStringCellValue(), target);
            default -> convertString(formatter.formatCellValue(cell), target);
        };
    }

    private static Object convertNumber(Cell cell, double number, Class<?> target, DataFormatter formatter) {
        if (isDate(target) && DateUtil.isCellDateFormatted(cell)) {
            return convertDate(DateUtil.getJavaDate(number), target);
        }
        if (target == String.class) {
            return formatter.formatCellValue(cell);
        }
        if (target == boolean.class || target == Boolean.class) {
            return number != 0;
        }
        if (target.isEnum()) {
            return convertString(formatter.formatCellValue(cell), target);
        }
        return convertNumeric(number, target);
    }

    private static Object convertNumeric(double number, Class<?> target) {
        if (target == BigDecimal.class) {
            return BigDecimal.valueOf(number);
        }
        if (target == double.class || target == Double.class || target == Number.class) {
            return number;
        }
        if (target == float.class || target == Float.class) {
            return (float) number;
        }
        if (target == long.class || target == Long.class) {
            return Math.round(number);
        }
        if (target == int.class || target == Integer.class) {
            return (int) Math.round(number);
        }
        if (target == short.class || target == Short.class) {
            return (short) Math.round(number);
        }
        if (target == byte.class || target == Byte.class) {
            return (byte) Math.round(number);
        }
        if (isDate(target)) {
            return convertDate(DateUtil.getJavaDate(number), target);
        }
        return convertString(Double.toString(number), target);
    }

    private static Object convertBoolean(boolean value, Class<?> target) {
        if (target == boolean.class || target == Boolean.class) {
            return value;
        }
        if (target == String.class) {
            return Boolean.toString(value);
        }
        return defaultValue(target);
    }

    @SuppressWarnings({"unchecked", "rawtypes"})
    private static Object convertString(String text, Class<?> target) {
        if (text == null || text.isBlank()) {
            return defaultValue(target);
        }
        String value = text.trim();
        if (target == String.class || target == CharSequence.class) {
            return value;
        }
        if (target == boolean.class || target == Boolean.class) {
            return Boolean.parseBoolean(value);
        }
        try {
            if (target.isEnum()) {
                return Enum.valueOf((Class<Enum>) target, value);
            }
            if (target == BigDecimal.class) {
                return new BigDecimal(value.replace(" ", "").replace(",", ""));
            }
            if (Number.class.isAssignableFrom(box(target)) || target.isPrimitive()) {
                return convertNumeric(Double.parseDouble(value.replace(" ", "").replace(",", "")), target);
            }
            if (target == LocalDate.class) {
                return parseLocalDate(value);
            }
            if (target == LocalDateTime.class) {
                return LocalDateTime.parse(value);
            }
        } catch (IllegalArgumentException | DateTimeParseException ignored) {
            return defaultValue(target);
        }
        return value;
    }

    private static LocalDate parseLocalDate(String value) {
        try {
            return LocalDate.parse(value);
        } catch (DateTimeParseException ex) {
            return LocalDateTime.parse(value).toLocalDate();
        }
    }

    private static Object convertDate(Date date, Class<?> target) {
        if (date == null) {
            return defaultValue(target);
        }
        Instant instant = date.toInstant();
        if (target == Date.class) {
            return date;
        }
        if (target == Instant.class) {
            return instant;
        }
        if (target == LocalDateTime.class) {
            return LocalDateTime.ofInstant(instant, ZoneId.systemDefault());
        }
        if (target == LocalDate.class) {
            return LocalDate.ofInstant(instant, ZoneId.systemDefault());
        }
        if (target == Calendar.class) {
            Calendar calendar = Calendar.getInstance();
            calendar.setTime(date);
            return calendar;
        }
        return date;
    }

    private static boolean isDate(Class<?> target) {
        return target == LocalDate.class
                || target == LocalDateTime.class
                || target == Instant.class
                || target == Date.class
                || target == Calendar.class;
    }

    private static Class<?> box(Class<?> type) {
        if (!type.isPrimitive()) {
            return type;
        }
        return switch (type.getName()) {
            case "int" -> Integer.class;
            case "long" -> Long.class;
            case "double" -> Double.class;
            case "float" -> Float.class;
            case "short" -> Short.class;
            case "byte" -> Byte.class;
            case "boolean" -> Boolean.class;
            case "char" -> Character.class;
            default -> type;
        };
    }

    private static Object defaultValue(Class<?> type) {
        if (!type.isPrimitive()) {
            return null;
        }
        return switch (type.getName()) {
            case "boolean" -> false;
            case "byte" -> (byte) 0;
            case "short" -> (short) 0;
            case "int" -> 0;
            case "long" -> 0L;
            case "float" -> 0f;
            case "double" -> 0d;
            case "char" -> '\0';
            default -> null;
        };
    }
}
