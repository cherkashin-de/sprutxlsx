package sprutxlsx.processor;

import java.io.IOException;
import java.io.Writer;
import java.util.ArrayList;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Set;
import java.util.function.Supplier;

import javax.annotation.processing.AbstractProcessor;
import javax.annotation.processing.RoundEnvironment;
import javax.annotation.processing.SupportedAnnotationTypes;
import javax.annotation.processing.SupportedSourceVersion;
import javax.lang.model.SourceVersion;
import javax.lang.model.element.Element;
import javax.lang.model.element.ElementKind;
import javax.lang.model.element.Modifier;
import javax.lang.model.element.RecordComponentElement;
import javax.lang.model.element.TypeElement;
import javax.lang.model.element.VariableElement;
import javax.lang.model.type.ArrayType;
import javax.lang.model.type.DeclaredType;
import javax.lang.model.type.MirroredTypeException;
import javax.lang.model.type.MirroredTypesException;
import javax.lang.model.type.TypeKind;
import javax.lang.model.type.TypeMirror;
import javax.tools.Diagnostic;
import javax.tools.JavaFileObject;

import sprutxlsx.annotation.Aggregate;
import sprutxlsx.annotation.Chart;
import sprutxlsx.annotation.Column;
import sprutxlsx.annotation.Formula;
import sprutxlsx.annotation.Ignore;
import sprutxlsx.annotation.Report;
import sprutxlsx.annotation.RowStyle;
import sprutxlsx.annotation.Sheet;
import sprutxlsx.annotation.Workbook;

@SupportedAnnotationTypes("sprutxlsx.annotation.Workbook")
@SupportedSourceVersion(SourceVersion.RELEASE_21)
public final class WorkbookProcessor extends AbstractProcessor {

    private static final Set<String> KEYWORDS = Set.of(
            "abstract", "assert", "boolean", "break", "byte", "case", "catch", "char", "class",
            "const", "continue", "default", "do", "double", "else", "enum", "extends", "final",
            "finally", "float", "for", "goto", "if", "implements", "import", "instanceof", "int",
            "interface", "long", "native", "new", "package", "private", "protected", "public",
            "return", "short", "static", "strictfp", "super", "switch", "synchronized", "this",
            "throw", "throws", "transient", "try", "void", "volatile", "while", "true", "false",
            "null", "var", "yield", "record", "sealed", "permits", "when", "_"
    );

    @Override
    public boolean process(Set<? extends TypeElement> annotations, RoundEnvironment roundEnv) {
        if (roundEnv.processingOver()) {
            return false;
        }
        for (Element element : roundEnv.getElementsAnnotatedWith(Workbook.class)) {
            if (element instanceof TypeElement type) {
                try {
                    write(type);
                } catch (javax.annotation.processing.FilerException ignored) {
                    // Already generated in an earlier round.
                } catch (Exception e) {
                    processingEnv.getMessager().printMessage(
                            Diagnostic.Kind.ERROR,
                            "Cannot generate Excel class: " + (e.getMessage() == null ? e.toString() : e.getMessage()),
                            type
                    );
                }
            }
        }
        return false;
    }

    private void write(TypeElement schema) throws IOException {
        Workbook workbook = schema.getAnnotation(Workbook.class);
        List<SheetModel> sheets = sheets(schema);
        if (sheets.isEmpty()) {
            processingEnv.getMessager().printMessage(Diagnostic.Kind.ERROR, "No @Sheet definitions", schema);
            return;
        }
        checkSheetNames(schema, sheets);
        String pkg = processingEnv.getElementUtils().getPackageOf(schema).getQualifiedName().toString();
        String className = schema.getSimpleName() + "Excel";
        String qualified = pkg.isEmpty() ? className : pkg + "." + className;

        JavaFileObject file = processingEnv.getFiler().createSourceFile(qualified, schema);
        try (Writer out = file.openWriter()) {
            out.write(render(pkg, className, schema, workbook, sheets));
        }
    }

    private List<SheetModel> sheets(TypeElement schema) {
        List<SheetModel> sheets = new ArrayList<>();
        for (Element enclosed : schema.getEnclosedElements()) {
            if (enclosed.getKind() == ElementKind.FIELD && !enclosed.getModifiers().contains(Modifier.STATIC)) {
                Sheet sheet = enclosed.getAnnotation(Sheet.class);
                if (sheet == null) {
                    continue;
                }
                VariableElement field = (VariableElement) enclosed;
                TypeElement rowElement = asTypeElement(rowType(field.asType()));
                if (rowElement == null) {
                    processingEnv.getMessager().printMessage(Diagnostic.Kind.ERROR, "Cannot resolve row type", field);
                    continue;
                }
                sheets.add(new SheetModel(
                        excelTab(sheet, field.getSimpleName().toString()),
                        methodName(field.getSimpleName().toString()),
                        rowElement.getQualifiedName().toString(),
                        rowElement,
                        sheet,
                        columns(rowElement),
                        classNames(field, Sheet.class, "style", "styles"),
                        List.of(enclosed.getAnnotationsByType(RowStyle.class))
                ));
            }
            if ((enclosed.getKind() == ElementKind.CLASS || enclosed.getKind() == ElementKind.RECORD)
                    && enclosed instanceof TypeElement nested) {
                Sheet sheet = nested.getAnnotation(Sheet.class);
                if (sheet == null) {
                    continue;
                }
                sheets.add(new SheetModel(
                        excelTab(sheet, nested.getSimpleName().toString()),
                        methodName(sheet, nested.getSimpleName().toString()),
                        nested.getQualifiedName().toString(),
                        nested,
                        sheet,
                        columns(nested),
                        classNames(nested, Sheet.class, "style", "styles"),
                        List.of(nested.getAnnotationsByType(RowStyle.class))
                ));
            }
        }
        return uniquifyMethods(sheets);
    }

    private List<SheetModel> uniquifyMethods(List<SheetModel> sheets) {
        Set<String> used = new java.util.LinkedHashSet<>();
        List<SheetModel> unique = new ArrayList<>();
        for (SheetModel sheet : sheets) {
            String method = javaName(sheet.method);
            String base = method;
            int suffix = 2;
            while (!used.add(method)) {
                method = base + suffix++;
            }
            unique.add(sheet.withMethod(method));
        }
        return unique;
    }

    private String javaName(String name) {
        if (isIdentifier(name) && !KEYWORDS.contains(name)) {
            return name;
        }
        if (name != null && !name.isEmpty() && name.chars().allMatch(c -> Character.isJavaIdentifierPart((char) c))) {
            String prefixed = "sheet" + (Character.isJavaIdentifierStart(name.charAt(0))
                    ? Character.toUpperCase(name.charAt(0)) + name.substring(1)
                    : name);
            if (isIdentifier(prefixed) && !KEYWORDS.contains(prefixed)) {
                return prefixed;
            }
        }
        if (isIdentifier(name)) {
            return name + "Sheet";
        }
        return "sheet";
    }

    private static boolean isIdentifier(String name) {
        if (name == null || name.isEmpty() || !Character.isJavaIdentifierStart(name.charAt(0))) {
            return false;
        }
        for (int i = 1; i < name.length(); i++) {
            if (!Character.isJavaIdentifierPart(name.charAt(i))) {
                return false;
            }
        }
        return true;
    }

    private List<ColumnModel> columns(TypeElement rowType) {
        List<ColumnModel> columns = new ArrayList<>();
        if (rowType.getKind() == ElementKind.RECORD) {
            int index = 0;
            for (RecordComponentElement component : rowType.getRecordComponents()) {
                if (component.getAnnotation(Ignore.class) != null) {
                    continue;
                }
                columns.add(column(rowType, component, component.getSimpleName().toString(), component.asType().toString(), index++));
            }
            return sort(columns);
        }
        int index = 0;
        for (Element enclosed : rowType.getEnclosedElements()) {
            if (enclosed.getKind() != ElementKind.FIELD || enclosed.getModifiers().contains(Modifier.STATIC)) {
                continue;
            }
            if (enclosed.getAnnotation(Ignore.class) != null) {
                continue;
            }
            columns.add(column(rowType, enclosed, enclosed.getSimpleName().toString(), enclosed.asType().toString(), index++));
        }
        return sort(columns);
    }

    private List<ColumnModel> sort(List<ColumnModel> columns) {
        columns.sort((a, b) -> {
            int cmp = Integer.compare(a.order, b.order);
            return cmp != 0 ? cmp : Integer.compare(a.index, b.index);
        });
        return columns;
    }

    private ColumnModel column(TypeElement rowType, Element element, String name, String type, int index) {
        Column column = element.getAnnotation(Column.class);
        Formula formula = element.getAnnotation(Formula.class);
        String header = column != null && !column.header().isBlank() ? column.header() : name;
        int order = column != null && column.order() >= 0 ? column.order() : index;
        int width = column != null ? column.width() : -1;
        String format = column != null ? column.format() : "";
        String formulaText = formula != null ? formula.value() : column != null ? column.formula() : "";
        List<String> styles = new ArrayList<>();
        if (column != null) {
            styles.addAll(classNames(element, Column.class, "style", "styles"));
        }
        return new ColumnModel(header, name, type, getter(rowType, element, name), order, index, width, format, formulaText, styles);
    }

    private String getter(TypeElement rowType, Element element, String name) {
        String type = rowType.getQualifiedName().toString();
        if (element.getKind() == ElementKind.RECORD_COMPONENT) {
            return type + "::" + name;
        }
        if (element.getKind() == ElementKind.FIELD && element.getModifiers().contains(Modifier.PUBLIC)) {
            return "(" + type + " row) -> row." + name;
        }
        return type + "::" + accessorName(element, name);
    }

    private String accessorName(Element element, String name) {
        if (element.asType().getKind() == TypeKind.BOOLEAN) {
            if (name.length() > 2 && name.startsWith("is") && Character.isUpperCase(name.charAt(2))) {
                return name;
            }
            return "is" + Character.toUpperCase(name.charAt(0)) + name.substring(1);
        }
        return "get" + Character.toUpperCase(name.charAt(0)) + name.substring(1);
    }

    private TypeMirror rowType(TypeMirror type) {
        if (type.getKind() == TypeKind.ARRAY) {
            return ((ArrayType) type).getComponentType();
        }
        if (type instanceof DeclaredType declared && !declared.getTypeArguments().isEmpty()) {
            if (isMap(declared) && declared.getTypeArguments().size() >= 2) {
                return declared.getTypeArguments().get(1);
            }
            return declared.getTypeArguments().getFirst();
        }
        return type;
    }

    private TypeElement asTypeElement(TypeMirror type) {
        Element element = processingEnv.getTypeUtils().asElement(type);
        return element instanceof TypeElement typeElement ? typeElement : null;
    }

    private boolean isMap(DeclaredType declared) {
        TypeElement map = processingEnv.getElementUtils().getTypeElement("java.util.Map");
        if (map == null) {
            return false;
        }
        return processingEnv.getTypeUtils().isAssignable(
                processingEnv.getTypeUtils().erasure(declared),
                processingEnv.getTypeUtils().erasure(map.asType())
        );
    }

    private String excelTab(Sheet sheet, String fallback) {
        if (!sheet.alias().isBlank()) {
            return sheet.alias();
        }
        if (!sheet.name().isBlank()) {
            return sheet.name();
        }
        return fallback;
    }

    private String methodName(Sheet sheet, String typeName) {
        if (!sheet.name().isBlank()) {
            String identifier = toIdentifier(sheet.name());
            if (!identifier.isBlank() && isAsciiIdentifier(identifier)) {
                return identifier;
            }
        }
        return methodName(typeName);
    }

    private static boolean isAsciiIdentifier(String name) {
        return name.chars().allMatch(c -> c <= 127);
    }

    private String methodName(String name) {
        String identifier = toIdentifier(name);
        return identifier.isBlank() ? "sheet" : identifier;
    }

    private String toIdentifier(String name) {
        StringBuilder identifier = new StringBuilder();
        boolean nextUpper = false;
        for (int i = 0; i < name.length(); i++) {
            char c = name.charAt(i);
            if (identifier.length() == 0) {
                if (Character.isJavaIdentifierStart(c)) {
                    identifier.append(Character.toLowerCase(c));
                } else if (Character.isJavaIdentifierPart(c)) {
                    continue;
                } else {
                    nextUpper = true;
                }
                continue;
            }
            if (Character.isJavaIdentifierPart(c)) {
                identifier.append(nextUpper ? Character.toUpperCase(c) : c);
                nextUpper = false;
            } else {
                nextUpper = true;
            }
        }
        return identifier.toString();
    }

    private List<String> classNames(Element element, Class<?> annotation, String single, String many) {
        List<String> names = new ArrayList<>();
        element.getAnnotationMirrors().stream()
                .filter(mirror -> mirror.getAnnotationType().asElement().toString().equals(annotation.getName()))
                .forEach(mirror -> {
                    names.addAll(readClassNames(mirror, single));
                    names.addAll(readClassNames(mirror, many));
                });
        names.removeIf(this::isNone);
        return names;
    }

    private List<String> readClassNames(javax.lang.model.element.AnnotationMirror mirror, String member) {
        List<String> names = new ArrayList<>();
        mirror.getElementValues().forEach((key, value) -> {
            if (!key.getSimpleName().contentEquals(member)) {
                return;
            }
            Object raw = value.getValue();
            if (raw instanceof List<?> list) {
                for (Object item : list) {
                    names.add(typeName(item));
                }
            } else {
                String name = typeName(raw);
                if (!name.isBlank()) {
                    names.add(name);
                }
            }
        });
        return names;
    }

    private String typeName(Object value) {
        if (value instanceof javax.lang.model.element.AnnotationValue annotationValue) {
            return typeName(annotationValue.getValue());
        }
        if (value instanceof TypeMirror type) {
            return type.toString();
        }
        if (value instanceof DeclaredType declared) {
            return declared.asElement().toString();
        }
        return value == null ? "" : value.toString();
    }

    private String render(
            String pkg,
            String className,
            TypeElement schema,
            Workbook workbook,
            List<SheetModel> sheets
    ) {
        StringBuilder java = new StringBuilder();
        if (!pkg.isEmpty()) {
            java.append("package ").append(pkg).append(";\n\n");
        }
        java.append("import sprutxlsx.spec.ChartSpec;\n");
        java.append("import sprutxlsx.spec.ColumnSpec;\n");
        java.append("import sprutxlsx.Excel;\n");
        java.append("import sprutxlsx.spec.ReadColumn;\n");
        java.append("import sprutxlsx.spec.ReportSpec;\n");
        java.append("import sprutxlsx.spec.SheetSpec;\n");
        java.append("import sprutxlsx.spec.WorkbookSpec;\n");
        java.append("import sprutxlsx.RowFeed;\n");
        if (reportsOf(schema).stream().anyMatch(report -> report.value.aggregates().length > 0)) {
            java.append("import sprutxlsx.spec.AggregateSpec;\n");
        }
        if (!chartsOf(schema).isEmpty()) {
            java.append("import sprutxlsx.annotation.ChartType;\n");
        }
        if (hasRowStyles(schema, sheets)) {
            java.append("import sprutxlsx.spec.RowCondition;\n");
        }
        java.append("""
                import java.io.IOException;
                import java.io.InputStream;
                import java.nio.file.Path;
                import java.util.ArrayList;
                import java.util.List;
                import java.util.stream.Stream;
                
                @javax.annotation.processing.Generated("sprutxlsx.processor.WorkbookProcessor")
                %sfinal class %s {
                    public static final String FILE_NAME = "%s";
                
                """.formatted(
                schema.getModifiers().contains(Modifier.PUBLIC) ? "public " : "",
                className,
                escape(workbook.fileName())));

        for (SheetModel sheet : sheets) {
            java.append("    private final Iterable<").append(sheet.rowType).append("> ").append(sheet.method).append(";\n");
        }
        java.append("\n    private ").append(className).append("(");
        for (int i = 0; i < sheets.size(); i++) {
            SheetModel sheet = sheets.get(i);
            if (i > 0) {
                java.append(", ");
            }
            java.append("Iterable<").append(sheet.rowType).append("> ").append(sheet.method);
        }
        java.append(") {\n");
        for (SheetModel sheet : sheets) {
            java.append("        this.").append(sheet.method).append(" = ").append(sheet.method).append(";\n");
        }
        java.append("    }\n\n");
        java.append("    public static Builder builder() {\n        return new Builder();\n    }\n\n");
        for (SheetModel sheet : sheets) {
            java.append("    public List<").append(sheet.rowType).append("> ").append(sheet.method).append("() {\n")
                    .append("        return RowFeed.asList(").append(sheet.method).append(");\n    }\n\n");
        }
        java.append("""
                    public void save(Path path) throws IOException {
                        Excel.write(spec(), path);
                    }
                
                    public InputStream asStream() throws IOException {
                        return Excel.asStream(spec());
                    }
                
                """);
        java.append("    public static ").append(className).append(" read(Path path) throws IOException {\n");
        java.append("        try (Excel.Book book = Excel.open(path)) {\n");
        java.append("            return read(book);\n");
        java.append("        }\n    }\n\n");
        java.append("    public static ").append(className).append(" read(byte[] bytes) throws IOException {\n");
        java.append("        try (Excel.Book book = Excel.open(bytes)) {\n");
        java.append("            return read(book);\n");
        java.append("        }\n    }\n\n");
        java.append("    private static ").append(className).append(" read(Excel.Book book) {\n");
        java.append("        return new ").append(className).append("(\n");
        for (int i = 0; i < sheets.size(); i++) {
            SheetModel sheet = sheets.get(i);
            java.append("                book.read(\"").append(escape(sheet.name)).append("\", ")
                    .append(sheet.method).append("ReadColumns(), values -> ")
                    .append(constructor(sheet)).append(")");
            java.append(i < sheets.size() - 1 ? ",\n" : "\n");
        }
        java.append("        );\n    }\n\n");

        java.append("    private WorkbookSpec spec() {\n");
        java.append("        List<SheetSpec> sheets = new ArrayList<>();\n");
        List<String> bookStyles = classNames(schema, Workbook.class, "style", "styles");
        for (SheetModel sheet : sheets) {
            java.append("        if (").append(sheet.method).append(" != null) {\n");
            java.append("            sheets.add(").append(sheet.method).append("Sheet());\n");
            java.append("        }\n");
        }
        java.append("        return new WorkbookSpec(FILE_NAME, ").append(styleList(bookStyles))
                .append(", sheets, reports(), charts());\n    }\n\n");

        List<RowStyle> bookRowStyles = List.of(schema.getAnnotationsByType(RowStyle.class));
        for (SheetModel sheet : sheets) {
            java.append(sheetMethods(sheet, bookRowStyles));
        }
        java.append(reportsMethod(schema, sheets));
        java.append(chartsMethod(schema, sheets));
        java.append(builderClass(className, sheets));
        java.append("}\n");
        return java.toString();
    }

    private String builderClass(String className, List<SheetModel> sheets) {
        StringBuilder java = new StringBuilder();
        java.append("    public static final class Builder {\n");
        for (SheetModel sheet : sheets) {
            java.append("        private Iterable<").append(sheet.rowType).append("> ").append(sheet.method).append(";\n");
        }
        java.append("\n        private Builder() {\n        }\n\n");
        for (SheetModel sheet : sheets) {
            java.append("        public Builder ").append(sheet.method)
                    .append("(Iterable<").append(sheet.rowType).append("> rows) {\n")
                    .append("            this.").append(sheet.method).append(" = rows;\n")
                    .append("            return this;\n        }\n\n");
            java.append("        public Builder ").append(sheet.method)
                    .append("(Stream<").append(sheet.rowType).append("> rows) {\n")
                    .append("            this.").append(sheet.method).append(" = RowFeed.of(rows);\n")
                    .append("            return this;\n        }\n\n");
        }
        java.append("        public ").append(className).append(" build() {\n");
        java.append("            return new ").append(className).append("(");
        for (int i = 0; i < sheets.size(); i++) {
            if (i > 0) {
                java.append(", ");
            }
            java.append(sheets.get(i).method);
        }
        java.append(");\n        }\n\n");
        java.append("""
                    public void save(Path path) throws IOException {
                        build().save(path);
                    }
            
                    public InputStream asStream() throws IOException {
                        return build().asStream();
                    }
                }
            
            """);
        return java.toString();
    }

    private String sheetMethods(SheetModel sheet, List<RowStyle> bookRowStyles) {
        StringBuilder java = new StringBuilder();
        java.append("    private SheetSpec ").append(sheet.method).append("Sheet() {\n");
        java.append("        return new SheetSpec(\"").append(escape(sheet.name)).append("\", ")
                .append(sheet.sheet.freezeHeader()).append(", ")
                .append(sheet.sheet.autoFilter()).append(", ")
                .append(sheet.sheet.border()).append(", ")
                .append(styleList(sheet.styles)).append(", ")
                .append(rowConditions(concat(bookRowStyles, sheet.rowStyles))).append(", List.of(\n");
        for (int i = 0; i < sheet.columns.size(); i++) {
            ColumnModel column = sheet.columns.get(i);
            java.append("                ColumnSpec.of(\"").append(escape(column.header)).append("\", \"")
                    .append(column.fieldName).append("\", ").append(column.width).append(", \"")
                    .append(escape(column.format)).append("\", \"").append(escape(column.formula)).append("\", ")
                    .append(styleList(column.styles)).append(", ").append(column.getter).append(")");
            java.append(i < sheet.columns.size() - 1 ? ",\n" : "\n");
        }
        java.append("        ), ").append(sheet.method).append(");\n    }\n\n");

        java.append("    private static List<ReadColumn> ").append(sheet.method).append("ReadColumns() {\n");
        java.append("        return List.of(\n");
        for (int i = 0; i < sheet.columns.size(); i++) {
            ColumnModel column = sheet.columns.get(i);
            java.append("                new ReadColumn(\"").append(escape(column.header)).append("\", \"")
                    .append(column.fieldName).append("\", ").append(classLiteral(column.type)).append(")");
            java.append(i < sheet.columns.size() - 1 ? ",\n" : "\n");
        }
        java.append("        );\n    }\n\n");
        return java.toString();
    }

    private String constructor(SheetModel sheet) {
        StringBuilder java = new StringBuilder("new ").append(sheet.rowType).append("(");
        if (sheet.rowElement.getKind() == ElementKind.RECORD) {
            List<String> args = new ArrayList<>();
            for (RecordComponentElement component : sheet.rowElement.getRecordComponents()) {
                String name = component.getSimpleName().toString();
                String type = component.asType().toString();
                if (component.getAnnotation(Ignore.class) != null) {
                    args.add(defaultLiteral(type));
                } else {
                    args.add(cast(name, type));
                }
            }
            java.append(String.join(", ", args));
        } else {
            java.append(sheet.columns.stream()
                    .sorted((a, b) -> Integer.compare(a.index, b.index))
                    .map(column -> cast(column.fieldName, column.type))
                    .reduce((a, b) -> a + ", " + b)
                    .orElse(""));
        }
        java.append(")");
        return java.toString();
    }

    private String cast(String fieldName, String type) {
        String get = "values.get(\"" + fieldName + "\")";
        return switch (type) {
            case "int" -> "(" + get + " instanceof Number n ? n.intValue() : 0)";
            case "long" -> "(" + get + " instanceof Number n ? n.longValue() : 0L)";
            case "double" -> "(" + get + " instanceof Number n ? n.doubleValue() : 0.0)";
            case "float" -> "(" + get + " instanceof Number n ? n.floatValue() : 0f)";
            case "short" -> "(" + get + " instanceof Number n ? n.shortValue() : (short) 0)";
            case "byte" -> "(" + get + " instanceof Number n ? n.byteValue() : (byte) 0)";
            case "boolean" -> "(" + get + " instanceof Boolean b ? b : false)";
            case "char" -> "(" + get + " instanceof Character c ? c : '\\0')";
            default -> "(" + type + ") " + get;
        };
    }

    private String defaultLiteral(String type) {
        return switch (type) {
            case "int" -> "0";
            case "long" -> "0L";
            case "double" -> "0.0";
            case "float" -> "0f";
            case "short" -> "(short) 0";
            case "byte" -> "(byte) 0";
            case "boolean" -> "false";
            case "char" -> "'\\0'";
            default -> "null";
        };
    }

    private String classLiteral(String type) {
        return eraseType(type) + ".class";
    }

    private String eraseType(String type) {
        if (type == null || type.isBlank()) {
            return "java.lang.Object";
        }
        int generic = type.indexOf('<');
        return generic >= 0 ? type.substring(0, generic).trim() : type;
    }

    private void checkSheetNames(TypeElement schema, List<SheetModel> sheets) {
        Map<String, String> used = new LinkedHashMap<>();
        for (SheetModel sheet : sheets) {
            rememberSheetName(schema, used, sheet.name);
        }
        for (NamedAnnotation<Report> report : reportsOf(schema)) {
            rememberSheetName(schema, used, report.name);
        }
        for (NamedAnnotation<Chart> chart : chartsOf(schema)) {
            rememberSheetName(schema, used, chart.name);
        }
    }

    private void rememberSheetName(TypeElement schema, Map<String, String> used, String name) {
        if (name == null || name.isBlank() || name.length() > 31 || name.chars().anyMatch(c -> "[]:*?/\\".indexOf(c) >= 0)) {
            processingEnv.getMessager().printMessage(
                    Diagnostic.Kind.ERROR,
                    "Invalid Excel sheet name \"" + name + "\": 1..31 characters, no []:*?/\\\\",
                    schema
            );
            return;
        }
        String previous = used.put(name.toLowerCase(Locale.ROOT), name);
        if (previous != null) {
            processingEnv.getMessager().printMessage(
                    Diagnostic.Kind.ERROR,
                    "Duplicate sheet name \"" + name + "\"",
                    schema
            );
        }
    }

    private List<NamedAnnotation<Report>> reportsOf(TypeElement schema) {
        return annotations(schema, Report.class, Report::name);
    }

    private List<NamedAnnotation<Chart>> chartsOf(TypeElement schema) {
        return annotations(schema, Chart.class, Chart::name);
    }

    private boolean hasRowStyles(TypeElement schema, List<SheetModel> sheets) {
        if (schema.getAnnotationsByType(RowStyle.class).length > 0) {
            return true;
        }
        return sheets.stream().anyMatch(sheet -> !sheet.rowStyles.isEmpty());
    }

    private String reportsMethod(TypeElement schema, List<SheetModel> sheets) {
        List<NamedAnnotation<Report>> reports = reportsOf(schema);
        if (reports.isEmpty()) {
            return "    private List<ReportSpec> reports() {\n        return List.of();\n    }\n\n";
        }
        StringBuilder java = new StringBuilder("    private List<ReportSpec> reports() {\n        return List.of(\n");
        for (int i = 0; i < reports.size(); i++) {
            NamedAnnotation<Report> named = reports.get(i);
            Report report = named.value;
            java.append("                new ReportSpec(\"").append(escape(named.name)).append("\", \"")
                    .append(escape(resolveSource(sheets, report.source()))).append("\", \"").append(escape(report.groupBy()))
                    .append("\", List.of(");
            Aggregate[] aggregates = report.aggregates();
            for (int a = 0; a < aggregates.length; a++) {
                Aggregate aggregate = aggregates[a];
                java.append("new AggregateSpec(\"").append(escape(aggregate.column())).append("\", sprutxlsx.annotation.Agg.")
                        .append(aggregate.function().name()).append(", \"").append(escape(aggregate.header())).append("\")");
                if (a < aggregates.length - 1) {
                    java.append(", ");
                }
            }
            java.append("), ").append(report.border()).append(")");
            java.append(i < reports.size() - 1 ? ",\n" : "\n");
        }
        java.append("        );\n    }\n\n");
        return java.toString();
    }

    private String chartsMethod(TypeElement schema, List<SheetModel> sheets) {
        List<NamedAnnotation<Chart>> charts = chartsOf(schema);
        if (charts.isEmpty()) {
            return "    private List<ChartSpec> charts() {\n        return List.of();\n    }\n\n";
        }
        StringBuilder java = new StringBuilder("    private List<ChartSpec> charts() {\n        return List.of(\n");
        for (int i = 0; i < charts.size(); i++) {
            NamedAnnotation<Chart> named = charts.get(i);
            Chart chart = named.value;
            java.append("                new ChartSpec(\"").append(escape(named.name)).append("\", \"")
                    .append(escape(resolveSource(sheets, chart.source()))).append("\", ChartType.").append(chart.type().name())
                    .append(", \"").append(escape(chart.title())).append("\", \"")
                    .append(escape(chart.category())).append("\", List.of(");
            String[] series = chart.series();
            for (int s = 0; s < series.length; s++) {
                java.append("\"").append(escape(series[s])).append("\"");
                if (s < series.length - 1) {
                    java.append(", ");
                }
            }
            java.append("), ").append(chart.percent()).append(")");
            java.append(i < charts.size() - 1 ? ",\n" : "\n");
        }
        java.append("        );\n    }\n\n");
        return java.toString();
    }

    private String resolveSource(List<SheetModel> sheets, String source) {
        if (source == null || source.isBlank()) {
            return source;
        }
        for (SheetModel sheet : sheets) {
            if (source.equals(sheet.name)
                    || source.equals(sheet.method)
                    || source.equals(sheet.sheet.name())
                    || source.equals(sheet.sheet.alias())
                    || source.equals(sheet.rowElement.getSimpleName().toString())) {
                return sheet.name;
            }
        }
        return source;
    }

    private <A extends java.lang.annotation.Annotation> List<NamedAnnotation<A>> annotations(
            TypeElement schema,
            Class<A> type,
            java.util.function.Function<A, String> name
    ) {
        List<NamedAnnotation<A>> result = new ArrayList<>();
        addAnnotations(result, schema, "", type, name);
        for (Element enclosed : schema.getEnclosedElements()) {
            addAnnotations(result, enclosed, enclosed.getSimpleName().toString(), type, name);
        }
        return result;
    }

    private <A extends java.lang.annotation.Annotation> void addAnnotations(
            List<NamedAnnotation<A>> result,
            Element element,
            String fallback,
            Class<A> type,
            java.util.function.Function<A, String> name
    ) {
        A[] values = element.getAnnotationsByType(type);
        for (A value : values) {
            String resolved = name.apply(value);
            String sheetName = resolved == null || resolved.isBlank() ? fallback : resolved;
            if (!sheetName.isBlank()) {
                result.add(new NamedAnnotation<>(sheetName, value));
            }
        }
    }

    private List<RowStyle> concat(List<RowStyle> first, List<RowStyle> second) {
        List<RowStyle> all = new ArrayList<>(first);
        all.addAll(second);
        return all;
    }

    private String rowConditions(List<RowStyle> styles) {
        if (styles.isEmpty()) {
            return "List.of()";
        }
        StringBuilder java = new StringBuilder("List.of(");
        for (int i = 0; i < styles.size(); i++) {
            RowStyle style = styles.get(i);
            java.append("new RowCondition(new ").append(className(style::when))
                    .append("(), ").append(styleList(rowStyleClasses(style))).append(")");
            if (i < styles.size() - 1) {
                java.append(", ");
            }
        }
        java.append(")");
        return java.toString();
    }

    private List<String> rowStyleClasses(RowStyle style) {
        List<String> names = new ArrayList<>();
        names.add(className(style::style));
        try {
            for (Class<?> type : style.styles()) {
                names.add(type.getCanonicalName());
            }
        } catch (MirroredTypesException e) {
            for (TypeMirror type : e.getTypeMirrors()) {
                names.add(type.toString());
            }
        }
        names.removeIf(this::isNone);
        return names;
    }

    private String className(Supplier<Class<?>> accessor) {
        try {
            Class<?> type = accessor.get();
            return type == null ? "" : type.getCanonicalName();
        } catch (MirroredTypeException e) {
            return e.getTypeMirror().toString();
        }
    }

    private String styleList(List<String> types) {
        List<String> clean = types.stream().filter(type -> !isNone(type)).toList();
        if (clean.isEmpty()) {
            return "List.of()";
        }
        StringBuilder java = new StringBuilder("List.of(");
        for (int i = 0; i < clean.size(); i++) {
            java.append("new ").append(clean.get(i)).append("()");
            if (i < clean.size() - 1) {
                java.append(", ");
            }
        }
        java.append(")");
        return java.toString();
    }

    private boolean isNone(String type) {
        return type == null || type.isBlank() || type.endsWith(".None") || type.equals("None");
    }

    private String escape(String value) {
        if (value == null) {
            return "";
        }
        return value.replace("\\", "\\\\")
                .replace("\"", "\\\"")
                .replace("\n", "\\n")
                .replace("\r", "\\r")
                .replace("\t", "\\t");
    }

    private record NamedAnnotation<A>(String name, A value) {
    }

    private record SheetModel(
            String name,
            String method,
            String rowType,
            TypeElement rowElement,
            Sheet sheet,
            List<ColumnModel> columns,
            List<String> styles,
            List<RowStyle> rowStyles
    ) {
        SheetModel withMethod(String method) {
            return new SheetModel(name, method, rowType, rowElement, sheet, columns, styles, rowStyles);
        }
    }

    private record ColumnModel(
            String header,
            String fieldName,
            String type,
            String getter,
            int order,
            int index,
            int width,
            String format,
            String formula,
            List<String> styles
    ) {
    }
}
