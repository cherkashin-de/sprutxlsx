package sprutxlsx.engine;

import sprutxlsx.annotation.ChartType;
import sprutxlsx.spec.ChartSpec;
import sprutxlsx.spec.ColumnSpec;
import sprutxlsx.spec.ReportSpec;
import sprutxlsx.spec.RowCondition;
import sprutxlsx.spec.SheetSpec;
import sprutxlsx.spec.WorkbookSpec;
import sprutxlsx.style.Align;
import sprutxlsx.style.ExcelStyle;
import sprutxlsx.style.Rgb;
import sprutxlsx.style.RowPredicate;
import sprutxlsx.style.StyleBuilder;
import sprutxlsx.style.VerticalAlign;
import java.io.IOException;
import java.io.OutputStream;
import java.time.Instant;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.util.ArrayList;
import java.util.Calendar;
import java.util.Collection;
import java.util.Date;
import java.util.HashMap;
import java.util.Iterator;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.function.Consumer;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.DataFormat;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.VerticalAlignment;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xddf.usermodel.PresetColor;
import org.apache.poi.xddf.usermodel.XDDFColor;
import org.apache.poi.xddf.usermodel.XDDFSolidFillProperties;
import org.apache.poi.xddf.usermodel.chart.AxisCrossBetween;
import org.apache.poi.xddf.usermodel.chart.AxisCrosses;
import org.apache.poi.xddf.usermodel.chart.AxisPosition;
import org.apache.poi.xddf.usermodel.chart.BarDirection;
import org.apache.poi.xddf.usermodel.chart.BarGrouping;
import org.apache.poi.xddf.usermodel.chart.ChartTypes;
import org.apache.poi.xddf.usermodel.chart.LegendPosition;
import org.apache.poi.xddf.usermodel.chart.XDDFBarChartData;
import org.apache.poi.xddf.usermodel.chart.XDDFCategoryAxis;
import org.apache.poi.xddf.usermodel.chart.XDDFChartData;
import org.apache.poi.xddf.usermodel.chart.XDDFChartLegend;
import org.apache.poi.xddf.usermodel.chart.XDDFDataSource;
import org.apache.poi.xddf.usermodel.chart.XDDFDataSourcesFactory;
import org.apache.poi.xddf.usermodel.chart.XDDFNumericalDataSource;
import org.apache.poi.xddf.usermodel.chart.XDDFPieChartData;
import org.apache.poi.xddf.usermodel.chart.XDDFValueAxis;
import org.apache.poi.xssf.usermodel.DefaultIndexedColorMap;
import org.apache.poi.xssf.usermodel.XSSFCellStyle;
import org.apache.poi.xssf.usermodel.XSSFChart;
import org.apache.poi.xssf.usermodel.XSSFClientAnchor;
import org.apache.poi.xssf.usermodel.XSSFColor;
import org.apache.poi.xssf.usermodel.XSSFDrawing;
import org.apache.poi.xssf.usermodel.XSSFFont;
import org.apache.poi.xssf.usermodel.XSSFGraphicFrame;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public final class Writer {

    private Writer() {
    }

    private static final int ROW_WINDOW = 200;
    private static final int EXCEL_MAX_ROW = 1_048_576;
    private static final Pattern FORMULA_PLACEHOLDER = Pattern.compile("\\{([^}]+)\\}");

    public static void write(WorkbookSpec spec, OutputStream out) throws IOException {
        SXSSFWorkbook workbook = new SXSSFWorkbook(ROW_WINDOW);
        workbook.setCompressTempFiles(true);
        try {
            DataFormat dataFormat = workbook.createDataFormat();
            StyleKey workbookStyle = resolve(spec.styles());
            Map<StyleKey, CellStyle> cache = new HashMap<>();
            Map<String, SheetSpec> written = new LinkedHashMap<>();
            Map<String, ReportBuilder.Accumulator> accumulators = new LinkedHashMap<>();

            Map<String, SheetSpec> dataByName = new LinkedHashMap<>();
            for (SheetSpec sheet : spec.sheets()) {
                dataByName.put(sheet.name(), sheet);
            }
            for (ReportSpec report : spec.reports()) {
                SheetSpec source = dataByName.get(report.source());
                if (source != null) {
                    accumulators.put(report.name(), ReportBuilder.accumulator(report, source.columns()));
                }
            }

            for (SheetSpec sheet : spec.sheets()) {
                List<ReportBuilder.Accumulator> feed = new ArrayList<>();
                for (ReportSpec report : spec.reports()) {
                    if (sheet.name().equals(report.source())) {
                        ReportBuilder.Accumulator accumulator = accumulators.get(report.name());
                        if (accumulator != null) {
                            feed.add(accumulator);
                        }
                    }
                }
                writeSheet(workbook, dataFormat, cache, workbookStyle, sheet, feed);
                written.put(sheet.name(), sheet);
            }

            List<ReportSpec> pending = new ArrayList<>(spec.reports());
            boolean progress = true;
            while (progress && !pending.isEmpty()) {
                progress = false;
                Iterator<ReportSpec> iterator = pending.iterator();
                while (iterator.hasNext()) {
                    ReportSpec report = iterator.next();
                    ReportBuilder.Accumulator accumulator = accumulators.get(report.name());
                    SheetSpec built;
                    if (accumulator != null) {
                        built = accumulator.finish();
                    } else {
                        SheetSpec source = written.get(report.source());
                        if (source == null || !(source.rows() instanceof Collection<?>)) {
                            continue;
                        }
                        built = ReportBuilder.build(report, source);
                    }
                    writeSheet(workbook, dataFormat, cache, workbookStyle, built, List.of());
                    written.put(built.name(), built);
                    iterator.remove();
                    progress = true;
                }
            }

            XSSFWorkbook xssf = workbook.getXSSFWorkbook();
            for (ChartSpec chart : spec.charts()) {
                SheetSpec source = written.get(chart.source());
                if (source == null) {
                    continue;
                }
                writeChart(xssf, dataFormat, cache, workbookStyle, chart, source);
            }
            workbook.write(out);
        } finally {
            workbook.dispose();
            workbook.close();
        }
    }

    private static int writeSheet(
            Workbook workbook,
            DataFormat dataFormat,
            Map<StyleKey, CellStyle> cache,
            StyleKey workbookStyle,
            SheetSpec model,
            List<ReportBuilder.Accumulator> reports
    ) {
        Sheet sheet = createSheet(workbook, model.name());
        StyleKey sheetStyle = workbookStyle.merge(resolve(model.styles()));
        int knownSize = model.rows() instanceof Collection<?> collection ? collection.size() : -1;
        int lastExcelRow = knownSize >= 0 ? Math.max(2, knownSize + 1) : EXCEL_MAX_ROW;
        List<ColumnPlan> columns = prepareColumns(model, sheetStyle, lastExcelRow);
        List<PreparedRowStyle> rowStyles = prepareRowStyles(model.rowStyles());
        StringBuilder formula = new StringBuilder();

        Row headerRow = sheet.createRow(0);
        for (int i = 0; i < columns.size(); i++) {
            ColumnPlan plan = columns.get(i);
            Cell cell = headerRow.createCell(i);
            cell.setCellValue(plan.column.header());
            applyStyle(workbook, dataFormat, cache, cell, withSheetBorder(plan.headerStyle, model.border()));
            if (plan.column.width() > 0) {
                sheet.setColumnWidth(i, Math.min(plan.column.width(), 255) * 256);
            }
        }

        int r = 0;
        for (Object rowValue : model.rows()) {
            if (r + 1 >= EXCEL_MAX_ROW) {
                throw new IllegalStateException("Excel sheet cannot have more than " + EXCEL_MAX_ROW + " rows");
            }
            for (ReportBuilder.Accumulator report : reports) {
                report.add(rowValue);
            }
            Row row = sheet.createRow(r + 1);
            if (rowValue == null) {
                r++;
                continue;
            }
            int excelRow = r + 2;
            StyleKey rowStyle = rowStyles.isEmpty() ? null : resolveRowStyle(rowStyles, rowValue, r);
            for (int c = 0; c < columns.size(); c++) {
                ColumnPlan plan = columns.get(c);
                Cell cell = row.createCell(c);
                Object value = null;
                if (plan.formula != null) {
                    cell.setCellFormula(renderFormula(plan.formula, excelRow, formula));
                } else {
                    value = plan.column.value(rowValue);
                    writeValue(cell, value);
                }
                StyleKey dataStyle = rowStyle == null ? plan.dataStyle : plan.dataStyle.merge(rowStyle);
                if ((dataStyle.format == null || dataStyle.format.isBlank())) {
                    String implied = impliedFormat(value);
                    if (implied != null) {
                        dataStyle = dataStyle.withFormat(implied);
                    }
                }
                applyStyle(workbook, dataFormat, cache, cell, withSheetBorder(dataStyle, model.border()));
            }
            r++;
        }

        int lastCol = columns.size() - 1;
        if (model.autoFilter() && lastCol >= 0) {
            sheet.setAutoFilter(new CellRangeAddress(0, Math.max(0, r), 0, lastCol));
        }
        if (model.freezeHeader()) {
            sheet.createFreezePane(0, 1);
        }
        return r;
    }

    private static List<ColumnPlan> prepareColumns(SheetSpec model, StyleKey sheetStyle, int lastExcelRow) {
        List<ColumnPlan> columns = new ArrayList<>(model.columns().size());
        for (ColumnSpec column : model.columns()) {
            StyleKey resolved = sheetStyle.merge(resolve(column.styles()));
            StyleKey dataStyle = resolved.data();
            if (column.format() != null && !column.format().isBlank()) {
                dataStyle = dataStyle.withFormat(column.format());
            }
            List<FormulaPart> formula = column.hasFormula()
                    ? compileFormula(column.formula(), model.columns(), lastExcelRow)
                    : null;
            columns.add(new ColumnPlan(column, resolved.header(), dataStyle, formula));
        }
        return columns;
    }

    private static List<PreparedRowStyle> prepareRowStyles(List<RowCondition> rules) {
        if (rules.isEmpty()) {
            return List.of();
        }
        List<PreparedRowStyle> prepared = new ArrayList<>(rules.size());
        for (RowCondition rule : rules) {
            prepared.add(new PreparedRowStyle(rule.when(), resolve(rule.styles()).data()));
        }
        return prepared;
    }

    private static StyleKey resolveRowStyle(List<PreparedRowStyle> rules, Object row, int index) {
        StyleKey applied = null;
        for (PreparedRowStyle rule : rules) {
            if (rule.when().test(row, index)) {
                applied = applied == null ? rule.dataStyle() : applied.merge(rule.dataStyle());
            }
        }
        return applied;
    }

    private static List<FormulaPart> compileFormula(String template, List<ColumnSpec> columns, int lastExcelRow) {
        String body = template.trim();
        if (body.startsWith("=")) {
            body = body.substring(1);
        }
        List<FormulaPart> parts = new ArrayList<>();
        Matcher matcher = FORMULA_PLACEHOLDER.matcher(body);
        int last = 0;
        while (matcher.find()) {
            if (matcher.start() > last) {
                parts.add(new LiteralPart(body.substring(last, matcher.start())));
            }
            parts.add(compileToken(matcher.group(1).trim(), columns, lastExcelRow));
            last = matcher.end();
        }
        if (last < body.length()) {
            parts.add(new LiteralPart(body.substring(last)));
        }
        return List.copyOf(parts);
    }

    private static FormulaPart compileToken(String token, List<ColumnSpec> columns, int lastExcelRow) {
        return switch (token) {
            case "row" -> RowPart.INSTANCE;
            case "firstRow", "first" -> new LiteralPart("2");
            case "lastRow", "last" -> new LiteralPart(Integer.toString(lastExcelRow));
            default -> compileColumnToken(token, columns, lastExcelRow);
        };
    }

    private static FormulaPart compileColumnToken(String token, List<ColumnSpec> columns, int lastExcelRow) {
        String name = token;
        String suffix = "";
        int colon = token.indexOf(':');
        if (colon >= 0) {
            name = token.substring(0, colon);
            suffix = token.substring(colon + 1);
        }
        String letter = columnLetter(formulaColumnIndex(columns, name));
        return switch (suffix) {
            case "", "cell" -> new CellPart(letter);
            case "all", "range" -> new LiteralPart(letter + "2:" + letter + lastExcelRow);
            case "first" -> new LiteralPart(letter + "2");
            case "last" -> new LiteralPart(letter + lastExcelRow);
            default -> throw new IllegalArgumentException("Unknown formula placeholder: {" + token + "}");
        };
    }

    private static String renderFormula(List<FormulaPart> parts, int excelRow, StringBuilder into) {
        if (parts.size() == 1 && parts.getFirst() instanceof LiteralPart literal) {
            return literal.text();
        }
        into.setLength(0);
        for (FormulaPart part : parts) {
            part.append(into, excelRow);
        }
        return into.toString();
    }

    private static int formulaColumnIndex(List<ColumnSpec> columns, String ref) {
        for (int i = 0; i < columns.size(); i++) {
            if (columns.get(i).header().equalsIgnoreCase(ref)) {
                return i;
            }
        }
        for (int i = 0; i < columns.size(); i++) {
            if (columns.get(i).fieldName().equals(ref)) {
                return i;
            }
        }
        throw new IllegalArgumentException("No column \"" + ref + "\" for formula");
    }

    static String columnLetter(int index) {
        StringBuilder letters = new StringBuilder();
        int value = index + 1;
        while (value > 0) {
            int rem = (value - 1) % 26;
            letters.insert(0, (char) ('A' + rem));
            value = (value - 1) / 26;
        }
        return letters.toString();
    }

    private record ColumnPlan(
            ColumnSpec column,
            StyleKey headerStyle,
            StyleKey dataStyle,
            List<FormulaPart> formula
    ) {
    }

    private record PreparedRowStyle(RowPredicate when, StyleKey dataStyle) {
    }

    private sealed interface FormulaPart {
        void append(StringBuilder into, int excelRow);
    }

    private record LiteralPart(String text) implements FormulaPart {
        @Override
        public void append(StringBuilder into, int excelRow) {
            into.append(text);
        }
    }

    private record CellPart(String letter) implements FormulaPart {
        @Override
        public void append(StringBuilder into, int excelRow) {
            into.append(letter).append(excelRow);
        }
    }

    private record RowPart() implements FormulaPart {
        static final RowPart INSTANCE = new RowPart();

        @Override
        public void append(StringBuilder into, int excelRow) {
            into.append(excelRow);
        }
    }

    private static void writeChart(
            XSSFWorkbook workbook,
            DataFormat dataFormat,
            Map<StyleKey, CellStyle> cache,
            StyleKey workbookStyle,
            ChartSpec spec,
            SheetSpec sourceSpec
    ) {
        if (spec.series().isEmpty()) {
            return;
        }
        List<?> rows = chartRows(sourceSpec.rows());
        if (rows.isEmpty()) {
            return;
        }
        XSSFSheet sheet = (XSSFSheet) createSheet(workbook, spec.name());
        int categoryCol = ReportBuilder.columnIndex(sourceSpec.columns(), spec.category());
        List<Integer> seriesCols = spec.series().stream()
                .map(name -> ReportBuilder.columnIndex(sourceSpec.columns(), name))
                .toList();
        List<String> seriesTitles = spec.series().stream()
                .map(name -> sourceSpec.columns().get(ReportBuilder.columnIndex(sourceSpec.columns(), name)).header())
                .toList();
        ColumnSpec category = sourceSpec.columns().get(categoryCol);
        StyleKey headerStyle = workbookStyle.header().withBorder(true);
        StyleKey categoryStyle = chartDataStyle(workbookStyle, category);
        StyleKey percentStyle = workbookStyle.data().withBorder(true).withFormat("0.00%");
        int lastRow = rows.size();
        double[][] seriesValues = new double[seriesCols.size()][lastRow];

        Row headerRow = sheet.createRow(0);
        Cell headerCell = headerRow.createCell(0);
        headerCell.setCellValue(category.header());
        applyStyle(workbook, dataFormat, cache, headerCell, headerStyle);
        for (int i = 0; i < seriesTitles.size(); i++) {
            Cell cell = headerRow.createCell(i + 1);
            cell.setCellValue(seriesTitles.get(i));
            applyStyle(workbook, dataFormat, cache, cell, headerStyle);
        }

        for (int r = 0; r < lastRow; r++) {
            Object rowValue = rows.get(r);
            Row row = sheet.createRow(r + 1);
            String label = chartLabel(FormulaValues.resolve(category, sourceSpec.columns(), rowValue));
            Cell labelCell = row.createCell(0);
            labelCell.setCellValue(label);
            applyStyle(workbook, dataFormat, cache, labelCell, categoryStyle);
            for (int s = 0; s < seriesCols.size(); s++) {
                ColumnSpec seriesColumn = sourceSpec.columns().get(seriesCols.get(s));
                Double number = FormulaValues.numeric(seriesColumn, sourceSpec.columns(), rowValue);
                Cell valueCell = row.createCell(s + 1);
                if (number != null) {
                    valueCell.setCellValue(number);
                    seriesValues[s][r] = number;
                }
                applyStyle(workbook, dataFormat, cache, valueCell, chartDataStyle(workbookStyle, seriesColumn));
            }
        }

        if (spec.percent()) {
            for (int s = 0; s < seriesTitles.size(); s++) {
                Cell cell = headerRow.createCell(seriesCols.size() + 1 + s);
                cell.setCellValue(seriesTitles.get(s) + " %");
                applyStyle(workbook, dataFormat, cache, cell, headerStyle);
            }
            double[] totals = new double[seriesCols.size()];
            for (int s = 0; s < seriesCols.size(); s++) {
                for (int r = 0; r < lastRow; r++) {
                    totals[s] += seriesValues[s][r];
                }
            }
            for (int r = 0; r < lastRow; r++) {
                Row row = sheet.getRow(r + 1);
                for (int s = 0; s < seriesCols.size(); s++) {
                    Cell cell = row.createCell(seriesCols.size() + 1 + s);
                    cell.setCellValue(totals[s] == 0 ? 0 : seriesValues[s][r] / totals[s]);
                    applyStyle(workbook, dataFormat, cache, cell, percentStyle);
                }
            }
        }

        int tableCols = seriesCols.size() + 1 + (spec.percent() ? seriesCols.size() : 0);
        sheet.setColumnWidth(0, Math.max(category.width(), 14) * 256);
        for (int i = 1; i < tableCols; i++) {
            sheet.setColumnWidth(i, 14 * 256);
        }

        XSSFDrawing drawing = sheet.createDrawingPatriarch();
        XSSFClientAnchor anchor = drawing.createAnchor(
                0, 0, 0, 0,
                tableCols + 1, 0,
                tableCols + 13, 18
        );
        XSSFChart chart = drawing.createChart(anchor);
        String title = spec.title().isBlank() ? spec.name() : spec.title();
        chart.setTitleText(title);
        chart.setTitleOverlay(false);
        prepareGraphicFrame(chart.getGraphicFrame());
        prepareChartSpace(chart);

        XDDFChartLegend legend = chart.getOrAddLegend();
        legend.setPosition(LegendPosition.BOTTOM);

        XDDFDataSource<?> categories = XDDFDataSourcesFactory.fromStringCellRange(
                sheet,
                new CellRangeAddress(1, lastRow, 0, 0)
        );
        XDDFChartData data = createChartData(chart, spec.type());
        if (data instanceof XDDFPieChartData pie) {
            pie.setVaryColors(true);
        }
        for (int s = 0; s < seriesCols.size(); s++) {
            XDDFNumericalDataSource<Double> values = XDDFDataSourcesFactory.fromNumericCellRange(
                    sheet,
                    new CellRangeAddress(1, lastRow, s + 1, s + 1)
            );
            XDDFChartData.Series series = data.addSeries(categories, values);
            series.setTitle(seriesTitles.get(s), new CellReference(spec.name(), 0, s + 1, true, true));
            colorSeries(series, s, lastRow, spec.type() == ChartType.PIE);
        }
        chart.plot(data);
        fixAxisIds(chart);
        quoteChartFormulas(chart);
        if (spec.percent()) {
            applyPercentLabels(chart);
        }
    }

    private static void prepareGraphicFrame(XSSFGraphicFrame frame) {
        if (frame == null) {
            return;
        }
        var ct = frame.getCTGraphicalObjectFrame();
        var nv = ct.getNvGraphicFramePr();
        nv.getCNvPr().setId(2);
        var properties = nv.getCNvGraphicFramePr();
        if (!properties.isSetGraphicFrameLocks()) {
            properties.addNewGraphicFrameLocks();
        }
        properties.getGraphicFrameLocks().setNoGrp(true);
    }

    private static void prepareChartSpace(XSSFChart chart) {
        var space = chart.getCTChartSpace();
        if (!space.isSetRoundedCorners()) {
            space.addNewRoundedCorners().setVal(false);
        }
    }

    private static void colorSeries(XDDFChartData.Series series, int index, int points, boolean pie) {
        XDDFSolidFillProperties fill = seriesFill(index);
        series.setFillProperties(fill);
        if (!pie) {
            return;
        }
        for (int i = 0; i < points; i++) {
            series.getDataPoint(i).setFillProperties(seriesFill(i));
        }
    }

    private static final PresetColor[] CHART_COLORS = {
            PresetColor.GOLD,
            PresetColor.STEEL_BLUE,
            PresetColor.CORAL,
            PresetColor.SEA_GREEN,
            PresetColor.MEDIUM_ORCHID,
            PresetColor.SLATE_GRAY,
            PresetColor.DARK_GOLDENROD,
            PresetColor.CADET_BLUE
    };

    private static XDDFSolidFillProperties seriesFill(int index) {
        PresetColor color = CHART_COLORS[Math.floorMod(index, CHART_COLORS.length)];
        return new XDDFSolidFillProperties(XDDFColor.from(color));
    }

    private static void fixAxisIds(XSSFChart chart) {
        var plot = chart.getCTChart().getPlotArea();
        if (plot.sizeOfCatAxArray() == 0 || plot.sizeOfValAxArray() == 0) {
            return;
        }
        long categoryId = 123456;
        long valueId = 123457;
        plot.getCatAxArray(0).getAxId().setVal(categoryId);
        plot.getValAxArray(0).getAxId().setVal(valueId);
        plot.getCatAxArray(0).getCrossAx().setVal(valueId);
        plot.getValAxArray(0).getCrossAx().setVal(categoryId);
        if (plot.getCatAxArray(0).getAuto() != null) {
            plot.getCatAxArray(0).getAuto().setVal(true);
        }
        if (plot.sizeOfBarChartArray() > 0) {
            setAxisRefs(plot.getBarChartArray(0).getAxIdArray(), categoryId, valueId);
        }
        if (plot.sizeOfLineChartArray() > 0) {
            setAxisRefs(plot.getLineChartArray(0).getAxIdArray(), categoryId, valueId);
        }
        if (plot.sizeOfAreaChartArray() > 0) {
            setAxisRefs(plot.getAreaChartArray(0).getAxIdArray(), categoryId, valueId);
        }
    }

    private static void quoteChartFormulas(XSSFChart chart) {
        var plot = chart.getCTChart().getPlotArea();
        for (int i = 0; i < plot.sizeOfBarChartArray(); i++) {
            var bar = plot.getBarChartArray(i);
            for (int s = 0; s < bar.sizeOfSerArray(); s++) {
                var ser = bar.getSerArray(s);
                quoteRefs(ser.getTx(), ser.getCat(), ser.getVal());
            }
        }
        for (int i = 0; i < plot.sizeOfPieChartArray(); i++) {
            var pie = plot.getPieChartArray(i);
            for (int s = 0; s < pie.sizeOfSerArray(); s++) {
                var ser = pie.getSerArray(s);
                quoteRefs(ser.getTx(), ser.getCat(), ser.getVal());
            }
        }
        for (int i = 0; i < plot.sizeOfLineChartArray(); i++) {
            var line = plot.getLineChartArray(i);
            for (int s = 0; s < line.sizeOfSerArray(); s++) {
                var ser = line.getSerArray(s);
                quoteRefs(ser.getTx(), ser.getCat(), ser.getVal());
            }
        }
        for (int i = 0; i < plot.sizeOfAreaChartArray(); i++) {
            var area = plot.getAreaChartArray(i);
            for (int s = 0; s < area.sizeOfSerArray(); s++) {
                var ser = area.getSerArray(s);
                quoteRefs(ser.getTx(), ser.getCat(), ser.getVal());
            }
        }
    }

    private static void quoteRefs(
            org.openxmlformats.schemas.drawingml.x2006.chart.CTSerTx title,
            org.openxmlformats.schemas.drawingml.x2006.chart.CTAxDataSource categories,
            org.openxmlformats.schemas.drawingml.x2006.chart.CTNumDataSource values
    ) {
        if (title != null && title.isSetStrRef()) {
            title.getStrRef().setF(quoteSheet(title.getStrRef().getF()));
        }
        if (categories != null && categories.isSetStrRef()) {
            categories.getStrRef().setF(quoteSheet(categories.getStrRef().getF()));
        }
        if (categories != null && categories.isSetNumRef()) {
            categories.getNumRef().setF(quoteSheet(categories.getNumRef().getF()));
        }
        if (values != null && values.isSetNumRef()) {
            values.getNumRef().setF(quoteSheet(values.getNumRef().getF()));
        }
    }

    private static String quoteSheet(String formula) {
        if (formula == null || formula.startsWith("'") || !formula.contains("!")) {
            return formula;
        }
        int bang = formula.indexOf('!');
        return "'" + formula.substring(0, bang).replace("'", "''") + "'!" + formula.substring(bang + 1);
    }

    private static void applyPercentLabels(XSSFChart chart) {
        var plot = chart.getCTChart().getPlotArea();
        for (int i = 0; i < plot.sizeOfBarChartArray(); i++) {
            var bar = plot.getBarChartArray(i);
            for (int s = 0; s < bar.sizeOfSerArray(); s++) {
                labelPercents(bar.getSerArray(s).isSetDLbls() ? bar.getSerArray(s).getDLbls() : bar.getSerArray(s).addNewDLbls(), true);
            }
        }
        for (int i = 0; i < plot.sizeOfPieChartArray(); i++) {
            var pie = plot.getPieChartArray(i);
            for (int s = 0; s < pie.sizeOfSerArray(); s++) {
                labelPercents(pie.getSerArray(s).isSetDLbls() ? pie.getSerArray(s).getDLbls() : pie.getSerArray(s).addNewDLbls(), false);
            }
        }
        for (int i = 0; i < plot.sizeOfLineChartArray(); i++) {
            var line = plot.getLineChartArray(i);
            for (int s = 0; s < line.sizeOfSerArray(); s++) {
                labelPercents(line.getSerArray(s).isSetDLbls() ? line.getSerArray(s).getDLbls() : line.getSerArray(s).addNewDLbls(), true);
            }
        }
        for (int i = 0; i < plot.sizeOfAreaChartArray(); i++) {
            var area = plot.getAreaChartArray(i);
            for (int s = 0; s < area.sizeOfSerArray(); s++) {
                labelPercents(area.getSerArray(s).isSetDLbls() ? area.getSerArray(s).getDLbls() : area.getSerArray(s).addNewDLbls(), true);
            }
        }
    }

    private static void labelPercents(
            org.openxmlformats.schemas.drawingml.x2006.chart.CTDLbls labels,
            boolean withValue
    ) {
        if (!labels.isSetShowPercent()) {
            labels.addNewShowPercent();
        }
        labels.getShowPercent().setVal(true);
        if (!labels.isSetShowVal()) {
            labels.addNewShowVal();
        }
        labels.getShowVal().setVal(withValue);
        if (!labels.isSetShowCatName()) {
            labels.addNewShowCatName();
        }
        labels.getShowCatName().setVal(false);
        if (!labels.isSetShowSerName()) {
            labels.addNewShowSerName();
        }
        labels.getShowSerName().setVal(false);
        if (!labels.isSetShowLegendKey()) {
            labels.addNewShowLegendKey();
        }
        labels.getShowLegendKey().setVal(false);
    }

    private static void setAxisRefs(
            org.openxmlformats.schemas.drawingml.x2006.chart.CTUnsignedInt[] ids,
            long categoryId,
            long valueId
    ) {
        if (ids != null && ids.length >= 2) {
            ids[0].setVal(categoryId);
            ids[1].setVal(valueId);
        }
    }

    private static StyleKey chartDataStyle(StyleKey workbookStyle, ColumnSpec column) {
        StyleKey key = workbookStyle.merge(resolve(column.styles())).data().withBorder(true);
        if (column.format() != null && !column.format().isBlank()) {
            return key.withFormat(column.format());
        }
        return key;
    }

    private static String chartLabel(Object value) {
        return switch (value) {
            case null -> "";
            case Number number when number.doubleValue() == number.longValue() -> Long.toString(number.longValue());
            default -> String.valueOf(value);
        };
    }

    private static List<?> chartRows(Iterable<?> rows) {
        if (rows instanceof List<?> list) {
            return list;
        }
        if (rows instanceof Collection<?> collection) {
            return List.copyOf(collection);
        }
        return List.of();
    }

    private static Sheet createSheet(Workbook workbook, String name) {
        if (name == null || name.isBlank()) {
            throw new IllegalArgumentException("Sheet name is blank");
        }
        if (name.length() > 31) {
            throw new IllegalArgumentException("Sheet name longer than 31 characters: \"" + name + "\"");
        }
        if (name.chars().anyMatch(c -> "[]:*?/\\".indexOf(c) >= 0)) {
            throw new IllegalArgumentException("Sheet name contains a character Excel does not allow: \"" + name + "\"");
        }
        if (workbook.getSheet(name) != null) {
            throw new IllegalStateException("Duplicate sheet name \"" + name + "\"");
        }
        return workbook.createSheet(name);
    }

    private static XDDFChartData createChartData(XSSFChart chart, ChartType type) {
        if (type == ChartType.PIE) {
            return chart.createData(ChartTypes.PIE, null, null);
        }
        XDDFCategoryAxis categoryAxis = chart.createCategoryAxis(
                type == ChartType.BAR ? AxisPosition.LEFT : AxisPosition.BOTTOM
        );
        XDDFValueAxis valueAxis = chart.createValueAxis(
                type == ChartType.BAR ? AxisPosition.BOTTOM : AxisPosition.LEFT
        );
        valueAxis.setCrosses(AxisCrosses.AUTO_ZERO);
        valueAxis.setCrossBetween(AxisCrossBetween.BETWEEN);
        categoryAxis.setNumberFormat("@");
        valueAxis.setNumberFormat("#,##0");
        ChartTypes poiType = switch (type) {
            case BAR, COLUMN -> ChartTypes.BAR;
            case LINE -> ChartTypes.LINE;
            case AREA -> ChartTypes.AREA;
            case PIE -> ChartTypes.PIE;
        };
        XDDFChartData data = chart.createData(poiType, categoryAxis, valueAxis);
        if (data instanceof XDDFBarChartData bar) {
            bar.setBarDirection(type == ChartType.BAR ? BarDirection.BAR : BarDirection.COL);
            bar.setBarGrouping(BarGrouping.CLUSTERED);
            bar.setGapWidth(150);
        }
        return data;
    }

    private static void writeValue(Cell cell, Object value) {
        switch (value) {
            case null -> {
            }
            case Number number -> cell.setCellValue(number.doubleValue());
            case Boolean bool -> cell.setCellValue(bool);
            case LocalDate date -> cell.setCellValue(date);
            case LocalDateTime dateTime -> cell.setCellValue(dateTime);
            case Instant instant -> cell.setCellValue(Date.from(instant));
            case Date date -> cell.setCellValue(date);
            case Calendar calendar -> cell.setCellValue(calendar);
            case Enum<?> enumeration -> cell.setCellValue(enumeration.name());
            default -> cell.setCellValue(String.valueOf(value));
        }
    }

    private static String impliedFormat(Object value) {
        return switch (value) {
            case null -> null;
            case LocalDate ignored -> "yyyy-mm-dd";
            case LocalDateTime ignored -> "yyyy-mm-dd hh:mm";
            case Instant ignored -> "yyyy-mm-dd hh:mm";
            case Date ignored -> "yyyy-mm-dd hh:mm";
            case Calendar ignored -> "yyyy-mm-dd hh:mm";
            default -> null;
        };
    }

    private static void applyStyle(
            Workbook workbook,
            DataFormat dataFormat,
            Map<StyleKey, CellStyle> cache,
            Cell cell,
            StyleKey key
    ) {
        if (key.isEmpty()) {
            return;
        }
        cell.setCellStyle(cache.computeIfAbsent(key, unused -> toPoi(workbook, dataFormat, key)));
    }

    private static StyleKey withSheetBorder(StyleKey key, boolean border) {
        return border ? key.withBorder(true) : key;
    }

    private static CellStyle toPoi(Workbook workbook, DataFormat dataFormat, StyleKey key) {
        XSSFCellStyle style = (XSSFCellStyle) workbook.createCellStyle();
        if (key.needsFont()) {
            XSSFFont font = (XSSFFont) workbook.createFont();
            if (key.fontName != null) {
                font.setFontName(key.fontName);
            }
            if (key.fontSize != null) {
                font.setFontHeightInPoints(key.fontSize.shortValue());
            }
            if (Boolean.TRUE.equals(key.bold)) {
                font.setBold(true);
            }
            if (key.fontColor != null) {
                font.setColor(xssfColor(key.fontColor));
            }
            style.setFont(font);
        }
        if (key.background != null) {
            style.setFillForegroundColor(xssfColor(key.background));
            style.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        }
        if (key.format != null && !key.format.isBlank()) {
            style.setDataFormat(dataFormat.getFormat(key.format));
        }
        if (Boolean.TRUE.equals(key.border)) {
            style.setBorderTop(BorderStyle.THIN);
            style.setBorderBottom(BorderStyle.THIN);
            style.setBorderLeft(BorderStyle.THIN);
            style.setBorderRight(BorderStyle.THIN);
        }
        if (key.align != null) {
            style.setAlignment(switch (key.align) {
                case GENERAL -> HorizontalAlignment.GENERAL;
                case LEFT -> HorizontalAlignment.LEFT;
                case CENTER -> HorizontalAlignment.CENTER;
                case RIGHT -> HorizontalAlignment.RIGHT;
            });
        }
        if (key.verticalAlign != null) {
            style.setVerticalAlignment(switch (key.verticalAlign) {
                case TOP -> VerticalAlignment.TOP;
                case MIDDLE -> VerticalAlignment.CENTER;
                case BOTTOM -> VerticalAlignment.BOTTOM;
            });
        }
        if (Boolean.TRUE.equals(key.wrap)) {
            style.setWrapText(true);
        }
        return style;
    }

    private static XSSFColor xssfColor(Rgb rgb) {
        return new XSSFColor(rgb.bytes(), new DefaultIndexedColorMap());
    }

    private static StyleKey resolve(List<ExcelStyle> styles) {
        StyleCollector collector = new StyleCollector();
        for (ExcelStyle style : styles) {
            if (style != null) {
                style.apply(collector);
            }
        }
        return collector.toKey();
    }

    private static final class StyleCollector implements StyleBuilder {
        private final Layer base = new Layer();
        private final Layer header = new Layer();
        private final Layer data = new Layer();
        private Layer current = base;

        @Override
        public StyleBuilder font(String name) {
            current.fontName = name;
            return this;
        }

        @Override
        public StyleBuilder font(String name, int size) {
            current.fontName = name;
            current.fontSize = size;
            return this;
        }

        @Override
        public StyleBuilder fontSize(int size) {
            current.fontSize = size;
            return this;
        }

        @Override
        public StyleBuilder bold() {
            current.bold = true;
            return this;
        }

        @Override
        public StyleBuilder bold(boolean bold) {
            current.bold = bold;
            return this;
        }

        @Override
        public StyleBuilder fontColor(Rgb color) {
            current.fontColor = color;
            return this;
        }

        @Override
        public StyleBuilder background(Rgb color) {
            current.background = color;
            return this;
        }

        @Override
        public StyleBuilder format(String pattern) {
            current.format = pattern;
            return this;
        }

        @Override
        public StyleBuilder align(Align align) {
            current.align = align;
            return this;
        }

        @Override
        public StyleBuilder verticalAlign(VerticalAlign align) {
            current.verticalAlign = align;
            return this;
        }

        @Override
        public StyleBuilder wrap() {
            current.wrap = true;
            return this;
        }

        @Override
        public StyleBuilder wrap(boolean wrap) {
            current.wrap = wrap;
            return this;
        }

        @Override
        public StyleBuilder header(Consumer<StyleBuilder> configure) {
            Layer previous = current;
            current = header;
            configure.accept(this);
            current = previous;
            return this;
        }

        @Override
        public StyleBuilder data(Consumer<StyleBuilder> configure) {
            Layer previous = current;
            current = data;
            configure.accept(this);
            current = previous;
            return this;
        }

        StyleKey toKey() {
            StyleKey baseKey = base.toKey();
            return new StyleKey(
                    baseKey,
                    baseKey.merge(header.toKey()),
                    baseKey.merge(data.toKey())
            );
        }
    }

    private static final class Layer {
        String fontName;
        Integer fontSize;
        Boolean bold;
        Rgb fontColor;
        Rgb background;
        String format;
        Align align;
        VerticalAlign verticalAlign;
        Boolean wrap;

        StyleKey toKey() {
            return new StyleKey(
                    fontName,
                    fontSize,
                    bold,
                    fontColor,
                    background,
                    format,
                    align,
                    verticalAlign,
                    wrap,
                    null,
                    null,
                    null
            );
        }
    }

    /**
     * A resolved style at one cascade level. {@code header}/{@code data} are
     * overrides on top of the shared properties stored in this key itself.
     */
    private record StyleKey(
            String fontName,
            Integer fontSize,
            Boolean bold,
            Rgb fontColor,
            Rgb background,
            String format,
            Align align,
            VerticalAlign verticalAlign,
            Boolean wrap,
            Boolean border,
            StyleKey headerOverrides,
            StyleKey dataOverrides
    ) {
        StyleKey(StyleKey shared, StyleKey header, StyleKey data) {
            this(
                    shared.fontName,
                    shared.fontSize,
                    shared.bold,
                    shared.fontColor,
                    shared.background,
                    shared.format,
                    shared.align,
                    shared.verticalAlign,
                    shared.wrap,
                    shared.border,
                    header,
                    data
            );
        }

        StyleKey merge(StyleKey other) {
            if (other == null) {
                return this;
            }
            return new StyleKey(
                    pick(other.fontName, fontName),
                    pick(other.fontSize, fontSize),
                    pick(other.bold, bold),
                    pick(other.fontColor, fontColor),
                    pick(other.background, background),
                    pickText(other.format, format),
                    pick(other.align, align),
                    pick(other.verticalAlign, verticalAlign),
                    pick(other.wrap, wrap),
                    pick(other.border, border),
                    mergeOverride(headerOverrides, other.headerOverrides),
                    mergeOverride(dataOverrides, other.dataOverrides)
            );
        }

        StyleKey header() {
            return flatten(headerOverrides);
        }

        StyleKey data() {
            return flatten(dataOverrides);
        }

        StyleKey withFormat(String pattern) {
            return new StyleKey(
                    fontName,
                    fontSize,
                    bold,
                    fontColor,
                    background,
                    pattern,
                    align,
                    verticalAlign,
                    wrap,
                    border,
                    headerOverrides,
                    dataOverrides
            );
        }

        StyleKey withBorder(boolean bordered) {
            return new StyleKey(
                    fontName,
                    fontSize,
                    bold,
                    fontColor,
                    background,
                    format,
                    align,
                    verticalAlign,
                    wrap,
                    bordered,
                    headerOverrides,
                    dataOverrides
            );
        }

        boolean isEmpty() {
            return fontName == null
                    && fontSize == null
                    && bold == null
                    && fontColor == null
                    && background == null
                    && (format == null || format.isBlank())
                    && align == null
                    && verticalAlign == null
                    && wrap == null
                    && !Boolean.TRUE.equals(border);
        }

        boolean needsFont() {
            return fontName != null || fontSize != null || Boolean.TRUE.equals(bold) || fontColor != null;
        }

        private StyleKey flatten(StyleKey override) {
            if (override == null) {
                return this;
            }
            return new StyleKey(
                    pick(override.fontName, fontName),
                    pick(override.fontSize, fontSize),
                    pick(override.bold, bold),
                    pick(override.fontColor, fontColor),
                    pick(override.background, background),
                    pickText(override.format, format),
                    pick(override.align, align),
                    pick(override.verticalAlign, verticalAlign),
                    pick(override.wrap, wrap),
                    pick(override.border, border),
                    null,
                    null
            );
        }

        private static StyleKey mergeOverride(StyleKey left, StyleKey right) {
            if (left == null) {
                return right;
            }
            if (right == null) {
                return left;
            }
            return left.merge(right);
        }

        private static <T> T pick(T preferred, T fallback) {
            return preferred != null ? preferred : fallback;
        }

        private static String pickText(String preferred, String fallback) {
            if (preferred != null && !preferred.isBlank()) {
                return preferred;
            }
            if (fallback != null && !fallback.isBlank()) {
                return fallback;
            }
            return preferred != null ? preferred : fallback;
        }
    }
}
