package sprutxlsx.engine;

import sprutxlsx.spec.ColumnSpec;
import java.util.HashSet;
import java.util.List;
import java.util.Set;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * Считает значение колонки на строке: обычный геттер или арифметика {@code @Formula},
 * чтобы сводки и графики видели числа, а не нули из полей-заглушек.
 */
final class FormulaValues {

    private static final Pattern PLACEHOLDER = Pattern.compile("\\{([^}]+)\\}");

    private FormulaValues() {
    }

    static Double numeric(ColumnSpec column, List<ColumnSpec> columns, Object row) {
        Object value = resolve(column, columns, row, new HashSet<>());
        return asNumber(value);
    }

    static Object resolve(ColumnSpec column, List<ColumnSpec> columns, Object row) {
        return resolve(column, columns, row, new HashSet<>());
    }

    private static Object resolve(ColumnSpec column, List<ColumnSpec> columns, Object row, Set<String> visiting) {
        if (!column.hasFormula()) {
            return column.value(row);
        }
        String id = column.fieldName().isBlank() ? column.header() : column.fieldName();
        if (!visiting.add(id)) {
            throw new IllegalStateException("Formula cycle at column \"" + column.header() + "\"");
        }
        try {
            String body = column.formula().trim();
            if (body.startsWith("=")) {
                body = body.substring(1);
            }
            String filled = substitute(body, columns, row, visiting);
            return eval(filled);
        } finally {
            visiting.remove(id);
        }
    }

    private static String substitute(String body, List<ColumnSpec> columns, Object row, Set<String> visiting) {
        Matcher matcher = PLACEHOLDER.matcher(body);
        StringBuilder into = new StringBuilder();
        while (matcher.find()) {
            String token = matcher.group(1).trim();
            Double number = placeholderNumber(token, columns, row, visiting);
            if (number == null) {
                throw new IllegalArgumentException("Formula placeholder {" + token + "} is not numeric");
            }
            matcher.appendReplacement(into, Matcher.quoteReplacement(Double.toString(number)));
        }
        matcher.appendTail(into);
        return into.toString();
    }

    private static Double placeholderNumber(String token, List<ColumnSpec> columns, Object row, Set<String> visiting) {
        String name = token;
        int colon = token.indexOf(':');
        if (colon >= 0) {
            String suffix = token.substring(colon + 1);
            if (!suffix.isEmpty() && !"cell".equals(suffix)) {
                return null;
            }
            name = token.substring(0, colon);
        }
        return switch (name) {
            case "row", "firstRow", "first", "lastRow", "last" -> null;
            default -> numeric(findColumn(columns, name), columns, row, visiting);
        };
    }

    private static Double numeric(ColumnSpec column, List<ColumnSpec> columns, Object row, Set<String> visiting) {
        Object value = resolve(column, columns, row, visiting);
        return asNumber(value);
    }

    private static ColumnSpec findColumn(List<ColumnSpec> columns, String ref) {
        for (ColumnSpec column : columns) {
            if (column.header().equalsIgnoreCase(ref) || column.fieldName().equals(ref)) {
                return column;
            }
        }
        throw new IllegalArgumentException("No column \"" + ref + "\" for formula");
    }

    private static Double asNumber(Object value) {
        return value instanceof Number number ? number.doubleValue() : null;
    }

    private static double eval(String expression) {
        return new Parser(expression).parse();
    }

    private static final class Parser {
        private final String text;
        private int pos;

        private Parser(String text) {
            this.text = text;
        }

        private double parse() {
            double value = expr();
            skip();
            if (pos != text.length()) {
                throw new IllegalArgumentException("Cannot evaluate formula: " + text);
            }
            return value;
        }

        private double expr() {
            double value = term();
            while (true) {
                skip();
                if (match('+')) {
                    value += term();
                } else if (match('-')) {
                    value -= term();
                } else {
                    return value;
                }
            }
        }

        private double term() {
            double value = factor();
            while (true) {
                skip();
                if (match('*')) {
                    value *= factor();
                } else if (match('/')) {
                    value /= factor();
                } else {
                    return value;
                }
            }
        }

        private double factor() {
            skip();
            if (match('+')) {
                return factor();
            }
            if (match('-')) {
                return -factor();
            }
            if (match('(')) {
                double value = expr();
                skip();
                if (!match(')')) {
                    throw new IllegalArgumentException("Missing ) in formula: " + text);
                }
                return value;
            }
            return number();
        }

        private double number() {
            skip();
            int start = pos;
            while (pos < text.length() && (Character.isDigit(text.charAt(pos)) || text.charAt(pos) == '.')) {
                pos++;
            }
            if (start == pos) {
                throw new IllegalArgumentException("Cannot evaluate formula: " + text);
            }
            return Double.parseDouble(text.substring(start, pos));
        }

        private boolean match(char expected) {
            if (pos < text.length() && text.charAt(pos) == expected) {
                pos++;
                return true;
            }
            return false;
        }

        private void skip() {
            while (pos < text.length() && Character.isWhitespace(text.charAt(pos))) {
                pos++;
            }
        }
    }
}
