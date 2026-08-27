package sprutxlsx.spec;

public record ReadColumn(String header, String fieldName, Class<?> type) {
    public ReadColumn {
        if (fieldName == null || fieldName.isBlank()) {
            fieldName = header;
        }
    }

    public ReadColumn(String header, Class<?> type) {
        this(header, header, type);
    }
}
