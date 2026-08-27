package sprutxlsx;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertTrue;

import sprutxlsx.annotation.Agg;
import sprutxlsx.annotation.ChartType;
import sprutxlsx.spec.AggregateSpec;
import sprutxlsx.spec.ChartSpec;
import sprutxlsx.spec.ColumnSpec;
import sprutxlsx.spec.ReportSpec;
import sprutxlsx.spec.SheetSpec;
import sprutxlsx.spec.WorkbookSpec;
import sprutxlsx.style.Rgb;
import sprutxlsx.style.Styles;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.math.BigDecimal;
import java.nio.file.Path;
import java.time.LocalDate;
import java.util.Iterator;
import java.util.List;
import java.util.stream.Stream;

import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.xssf.usermodel.XSSFCellStyle;
import org.apache.poi.xssf.usermodel.XSSFColor;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

class ExcelTest {

    @Test
    void writesMatchingSheetFromList() throws Exception {
        List<QuarterlyReport.Revenue> revenues = List.of(
                new QuarterlyReport.Revenue("EU", LocalDate.of(2026, 1, 15), new BigDecimal("1200.50"))
        );

        try (XSSFWorkbook workbook = read(xlsx(QuarterlyReportExcel.builder().revenue(revenues).asStream()))) {
            assertEquals("q1.xlsx", QuarterlyReportExcel.FILE_NAME);
            assertEquals("Revenue", workbook.getSheetAt(0).getSheetName());
            assertNull(workbook.getSheet("Costs"));

            var revenue = workbook.getSheet("Revenue");
            assertEquals("Region", revenue.getRow(0).getCell(0).getStringCellValue());
            assertEquals("EU", revenue.getRow(1).getCell(0).getStringCellValue());
            assertEquals(LocalDate.of(2026, 1, 15), revenue.getRow(1).getCell(1).getLocalDateTimeCellValue().toLocalDate());
            assertEquals(1200.50, revenue.getRow(1).getCell(2).getNumericCellValue(), 0.001);
            assertTrue(revenue.getPaneInformation().isFreezePane());
        }
    }

    @Test
    void writesSeveralSheets() throws Exception {
        byte[] bytes = xlsx(QuarterlyReportExcel.builder()
                .revenue(List.of(new QuarterlyReport.Revenue("EU", LocalDate.of(2026, 1, 15), new BigDecimal("1200.50"))))
                .costs(List.of(new QuarterlyReport.Cost("Rent", new BigDecimal("400.00"))))
                .asStream());

        try (XSSFWorkbook workbook = read(bytes)) {
            assertEquals("Rent", workbook.getSheet("Costs").getRow(1).getCell(0).getStringCellValue());
            assertEquals(1, workbook.getSheet("Costs").getRow(0).getPhysicalNumberOfCells());
        }
    }

    @Test
    void omitsSheetsWithoutData() throws Exception {
        byte[] bytes = xlsx(QuarterlyReportExcel.builder()
                .costs(List.of(new QuarterlyReport.Cost("Rent", new BigDecimal("400.00"))))
                .asStream());

        try (XSSFWorkbook workbook = read(bytes)) {
            assertEquals("Costs", workbook.getSheetAt(0).getSheetName());
            assertNull(workbook.getSheet("Revenue"));
        }
    }

    @Test
    void buildsReportAndChartFromSourceSheet() throws Exception {
        List<QuarterlyReport.Revenue> revenues = List.of(
                new QuarterlyReport.Revenue("EU", LocalDate.of(2026, 1, 15), new BigDecimal("100")),
                new QuarterlyReport.Revenue("EU", LocalDate.of(2026, 2, 1), new BigDecimal("50")),
                new QuarterlyReport.Revenue("US", LocalDate.of(2026, 1, 20), new BigDecimal("20"))
        );

        try (XSSFWorkbook workbook = read(xlsx(QuarterlyReportExcel.builder().revenue(revenues).asStream()))) {
            var totals = workbook.getSheet("Totals");
            assertEquals("Region", totals.getRow(0).getCell(0).getStringCellValue());
            assertEquals("Total", totals.getRow(0).getCell(1).getStringCellValue());
            assertEquals("EU", totals.getRow(1).getCell(0).getStringCellValue());
            assertEquals(150.0, totals.getRow(1).getCell(1).getNumericCellValue(), 0.001);
            assertEquals("US", totals.getRow(2).getCell(0).getStringCellValue());
            assertEquals(20.0, totals.getRow(2).getCell(1).getNumericCellValue(), 0.001);

            XSSFSheet chart = workbook.getSheet("By region");
            assertEquals("Region", chart.getRow(0).getCell(0).getStringCellValue());
            assertEquals("Amount", chart.getRow(0).getCell(1).getStringCellValue());
            assertEquals("EU", chart.getRow(1).getCell(0).getStringCellValue());
            assertEquals(100.0, chart.getRow(1).getCell(1).getNumericCellValue(), 0.001);
            assertEquals("US", chart.getRow(3).getCell(0).getStringCellValue());
            assertEquals(20.0, chart.getRow(3).getCell(1).getNumericCellValue(), 0.001);
            assertEquals(BorderStyle.THIN, totals.getRow(0).getCell(0).getCellStyle().getBorderTop());
            assertEquals(BorderStyle.THIN, chart.getRow(1).getCell(1).getCellStyle().getBorderLeft());
            assertTrue(chart.getDrawingPatriarch().getCharts().size() >= 1);

            var grand = workbook.getSheet("Grand");
            assertEquals("All", grand.getRow(0).getCell(0).getStringCellValue());
            assertEquals(170.0, grand.getRow(1).getCell(0).getNumericCellValue(), 0.001);
        }
    }

    @Test
    void cascadesWorkbookSheetAndColumnStyles() throws Exception {
        List<StyledReport.Item> items = List.of(new StyledReport.Item("Pen", 12.5));

        try (XSSFWorkbook workbook = read(xlsx(StyledReportExcel.builder().items(items).asStream()))) {
            var sheet = workbook.getSheet("Items");
            Row header = sheet.getRow(0);
            Row data = sheet.getRow(1);

            XSSFCellStyle headerStyle = (XSSFCellStyle) header.getCell(0).getCellStyle();
            assertTrue(workbook.getFontAt(headerStyle.getFontIndex()).getBold());
            assertEquals(Rgb.NAVY, rgb(headerStyle.getFillForegroundColorColor()));
            assertEquals(FillPatternType.SOLID_FOREGROUND, headerStyle.getFillPattern());

            Cell amount = data.getCell(1);
            XSSFCellStyle amountStyle = (XSSFCellStyle) amount.getCellStyle();
            assertEquals(HorizontalAlignment.RIGHT, amountStyle.getAlignment());
            assertEquals("#,##0.00", amountStyle.getDataFormatString());
            assertEquals("Calibri", workbook.getFontAt(amountStyle.getFontIndex()).getFontName());
            assertEquals(11, workbook.getFontAt(amountStyle.getFontIndex()).getFontHeightInPoints());
        }
    }

    @Test
    void ignoresAnnotatedFields() throws Exception {
        List<SecretReport.Entry> rows = List.of(new SecretReport.Entry("visible", "hidden"));

        try (XSSFWorkbook workbook = read(xlsx(SecretReportExcel.builder().data(rows).asStream()))) {
            Row header = workbook.getSheet("Data").getRow(0);
            assertEquals(1, header.getPhysicalNumberOfCells());
            assertEquals("Name", header.getCell(0).getStringCellValue());
        }
    }

    @Test
    void writesFormulasWithColumnPlaceholders() throws Exception {
        List<Invoice.Line> lines = List.of(new Invoice.Line(2, 10.5, 0), new Invoice.Line(3, 4, 0));

        try (XSSFWorkbook workbook = read(xlsx(InvoiceExcel.builder().lines(lines).asStream()))) {
            var sheet = workbook.getSheet("Lines");
            assertEquals("A2*B2", sheet.getRow(1).getCell(2).getCellFormula());
            assertEquals("A3*B3", sheet.getRow(2).getCell(2).getCellFormula());

            workbook.getCreationHelper().createFormulaEvaluator().evaluateAll();
            assertEquals(21.0, sheet.getRow(1).getCell(2).getNumericCellValue(), 0.001);
            assertEquals(12.0, sheet.getRow(2).getCell(2).getNumericCellValue(), 0.001);
        }
    }

    @Test
    void appliesConditionalRowStyles() throws Exception {
        List<Striped.Item> items = List.of(new Striped.Item("a"), new Striped.Item("b"));

        try (XSSFWorkbook workbook = read(xlsx(StripedExcel.builder().items(items).asStream()))) {
            var sheet = workbook.getSheet("Items");
            XSSFCellStyle even = (XSSFCellStyle) sheet.getRow(1).getCell(0).getCellStyle();
            XSSFCellStyle odd = (XSSFCellStyle) sheet.getRow(2).getCell(0).getCellStyle();
            assertEquals(Rgb.GOLD, rgb(odd.getFillForegroundColorColor()));
            var evenFill = even.getFillForegroundColorColor();
            assertTrue(evenFill == null || !Rgb.GOLD.equals(rgb(evenFill)));
        }
    }

    @Test
    void readsWrittenRowsBack() throws Exception {
        List<QuarterlyReport.Revenue> original = List.of(
                new QuarterlyReport.Revenue("EU", LocalDate.of(2026, 1, 15), new BigDecimal("1200.5"))
        );
        byte[] bytes = xlsx(QuarterlyReportExcel.builder().revenue(original).asStream());

        List<QuarterlyReport.Revenue> read = QuarterlyReportExcel.read(bytes).revenue();
        assertEquals(1, read.size());
        assertEquals("EU", read.getFirst().region());
        assertEquals(LocalDate.of(2026, 1, 15), read.getFirst().date());
        assertEquals(1200.5, read.getFirst().amount().doubleValue(), 0.001);
    }

    @Test
    void readsEvaluatedFormulaColumn() throws Exception {
        byte[] bytes = xlsx(InvoiceExcel.builder().lines(List.of(new Invoice.Line(3, 4, 0))).asStream());
        Invoice.Line read = InvoiceExcel.read(bytes).lines().getFirst();
        assertEquals(3, read.qty());
        assertEquals(4.0, read.price(), 0.001);
        assertEquals(12.0, read.total(), 0.001);
    }

    @Test
    void readsBlankNumericCellAsZero() throws Exception {
        byte[] bytes = xlsx(InvoiceExcel.builder().lines(List.of(new Invoice.Line(3, 4, 0))).asStream());
        try (XSSFWorkbook workbook = read(bytes)) {
            workbook.getSheet("Lines").getRow(1).getCell(0).setBlank();
            ByteArrayOutputStream out = new ByteArrayOutputStream();
            workbook.write(out);
            bytes = out.toByteArray();
        }
        Invoice.Line read = InvoiceExcel.read(bytes).lines().getFirst();
        assertEquals(0, read.qty());
        assertEquals(4.0, read.price(), 0.001);
    }

    @Test
    void skipsChartWhenSourceHasNoRows() throws Exception {
        byte[] bytes = xlsx(QuarterlyReportExcel.builder().revenue(List.of()).asStream());
        try (XSSFWorkbook workbook = read(bytes)) {
            assertEquals("Revenue", workbook.getSheetAt(0).getSheetName());
            assertNull(workbook.getSheet("By region"));
        }
    }

    @Test
    void writesRowsFromStream() throws Exception {
        byte[] bytes = xlsx(InvoiceExcel.builder()
                .lines(Stream.of(new Invoice.Line(2, 3, 0), new Invoice.Line(4, 5, 0)))
                .asStream());
        List<Invoice.Line> lines = InvoiceExcel.read(bytes).lines();
        assertEquals(2, lines.size());
        assertEquals(2, lines.getFirst().qty());
        assertEquals(6.0, lines.getFirst().total(), 0.001);
        assertEquals(20.0, lines.get(1).total(), 0.001);
    }

    @Test
    void writesRowsFromPull() throws Exception {
        Iterator<Invoice.Line> rows = List.of(new Invoice.Line(1, 2.5, 0)).iterator();
        byte[] bytes = xlsx(InvoiceExcel.builder()
                .lines(RowFeed.of(() -> rows.hasNext() ? rows.next() : null))
                .asStream());
        Invoice.Line read = InvoiceExcel.read(bytes).lines().getFirst();
        assertEquals(1, read.qty());
        assertEquals(2.5, read.total(), 0.001);
    }

    @Test
    void aliasIsExcelTabAndNameIsCode() throws Exception {
        try (XSSFWorkbook workbook = read(xlsx(AliasedSheetExcel.builder()
                .info(List.of(new AliasedSheet.Info("A", 10), new AliasedSheet.Info("A", 5)))
                .asStream()))) {
            assertEquals("Информация о заявках", workbook.getSheetAt(0).getSheetName());
            assertNull(workbook.getSheet("info"));
            var totals = workbook.getSheet("Totals");
            assertEquals("A", totals.getRow(1).getCell(0).getStringCellValue());
            assertEquals(15.0, totals.getRow(1).getCell(1).getNumericCellValue(), 0.001);
        }
    }

    @Test
    void asStreamCanBeReadBack() throws Exception {
        try (InputStream in = InvoiceExcel.builder()
                .lines(List.of(new Invoice.Line(2, 3, 0)))
                .asStream()) {
            Invoice.Line read = InvoiceExcel.read(in.readAllBytes()).lines().getFirst();
            assertEquals(2, read.qty());
            assertEquals(6.0, read.total(), 0.001);
        }
    }

    @Test
    void saveWritesFile(@TempDir Path dir) throws Exception {
        Path path = dir.resolve("invoice.xlsx");
        InvoiceExcel.builder().lines(List.of(new Invoice.Line(1, 4, 0))).save(path);
        assertEquals(1, InvoiceExcel.read(path).lines().size());
        assertEquals(4.0, InvoiceExcel.read(path).lines().getFirst().total(), 0.001);
    }

    @Test
    void reportSumsFormulaColumnsAndChartCachesValues() throws Exception {
        record Line(int qty, double price, double amount, double total) {
        }
        List<Line> rows = List.of(new Line(2, 10.5, 0, 0), new Line(4, 5, 0, 0));
        List<ColumnSpec> columns = List.of(
                ColumnSpec.of("Qty", "qty", line -> ((Line) line).qty()),
                ColumnSpec.of("Price", "price", line -> ((Line) line).price()),
                ColumnSpec.of("Amount", "amount", -1, "", "{qty}*{price}", List.of(), line -> ((Line) line).amount()),
                ColumnSpec.of("Total", "total", -1, "", "{amount}+1", List.of(), line -> ((Line) line).total())
        );
        WorkbookSpec spec = new WorkbookSpec(
                "t.xlsx",
                List.of(),
                List.of(new SheetSpec("Lines", false, false, false, List.of(), List.of(), columns, rows)),
                List.of(new ReportSpec("Totals", "Lines", "", List.of(new AggregateSpec("Total", Agg.SUM, "Sum")))),
                List.of(new ChartSpec("Chart", "Lines", ChartType.COLUMN, "By qty", "Qty", List.of("Total")))
        );
        try (XSSFWorkbook workbook = read(xlsx(Excel.asStream(spec)))) {
            var totals = workbook.getSheet("Totals");
            assertEquals(43.0, totals.getRow(1).getCell(0).getNumericCellValue(), 0.001);
            assertEquals(BorderStyle.THIN, totals.getRow(0).getCell(0).getCellStyle().getBorderBottom());

            XSSFSheet chartSheet = workbook.getSheet("Chart");
            assertEquals("Qty", chartSheet.getRow(0).getCell(0).getStringCellValue());
            assertEquals("2", chartSheet.getRow(1).getCell(0).getStringCellValue());
            assertEquals(22.0, chartSheet.getRow(1).getCell(1).getNumericCellValue(), 0.001);

            var chart = chartSheet.getDrawingPatriarch().getCharts().getFirst();
            var plot = chart.getCTChart().getPlotArea();
            var numRef = plot.getBarChartArray(0).getSerArray(0).getVal().getNumRef();
            assertTrue(numRef.getF().contains("'Chart'!"));
            assertEquals("@", plot.getCatAxArray(0).getNumFmt().getFormatCode());
            assertEquals("clustered", plot.getBarChartArray(0).getGrouping().getVal().toString());
            assertEquals(123456, plot.getCatAxArray(0).getAxId().getVal());
            var frame = chartSheet.getDrawingPatriarch().getCTDrawing().getTwoCellAnchorArray(0).getGraphicFrame();
            assertEquals(2, frame.getNvGraphicFramePr().getCNvPr().getId());
            assertTrue(frame.getNvGraphicFramePr().getCNvGraphicFramePr().isSetGraphicFrameLocks());
            var cache = numRef.getNumCache();
            assertEquals(2, cache.getPtCount().getVal());
            assertEquals(22.0, Double.parseDouble(cache.getPtArray(0).getV()), 0.001);
            assertEquals(21.0, Double.parseDouble(cache.getPtArray(1).getV()), 0.001);
        }
    }

    @Test
    void reportShareAndChartPercentLabels() throws Exception {
        record Line(String day, int qty) {
        }
        List<Line> rows = List.of(new Line("Mon", 50), new Line("Tue", 30), new Line("Wed", 20));
        List<ColumnSpec> columns = List.of(
                ColumnSpec.of("Day", "day", line -> ((Line) line).day()),
                ColumnSpec.of("Qty", "qty", line -> ((Line) line).qty())
        );
        WorkbookSpec spec = new WorkbookSpec(
                "t.xlsx",
                List.of(),
                List.of(new SheetSpec("Sales", false, false, false, List.of(), List.of(), columns, rows)),
                List.of(new ReportSpec(
                        "By day",
                        "Sales",
                        "Day",
                        List.of(
                                new AggregateSpec("Qty", Agg.SUM, "Qty"),
                                new AggregateSpec("Qty", Agg.SHARE, "Share")
                        )
                )),
                List.of(new ChartSpec(
                        "Chart",
                        "By day",
                        ChartType.COLUMN,
                        "Qty by day",
                        "Day",
                        List.of("Qty"),
                        true
                ))
        );
        try (XSSFWorkbook workbook = read(xlsx(Excel.asStream(spec)))) {
            var byDay = workbook.getSheet("By day");
            assertEquals("Mon", byDay.getRow(1).getCell(0).getStringCellValue());
            assertEquals(50.0, byDay.getRow(1).getCell(1).getNumericCellValue(), 0.001);
            assertEquals(0.5, byDay.getRow(1).getCell(2).getNumericCellValue(), 0.001);
            assertEquals(0.3, byDay.getRow(2).getCell(2).getNumericCellValue(), 0.001);
            assertEquals(0.2, byDay.getRow(3).getCell(2).getNumericCellValue(), 0.001);
            assertTrue(byDay.getRow(1).getCell(2).getCellStyle().getDataFormatString().contains("%"));

            XSSFSheet chartSheet = workbook.getSheet("Chart");
            assertEquals("Qty %", chartSheet.getRow(0).getCell(2).getStringCellValue());
            assertEquals(0.5, chartSheet.getRow(1).getCell(2).getNumericCellValue(), 0.001);
            assertEquals(0.3, chartSheet.getRow(2).getCell(2).getNumericCellValue(), 0.001);
            var labels = chartSheet.getDrawingPatriarch().getCharts().getFirst()
                    .getCTChart().getPlotArea().getBarChartArray(0).getSerArray(0).getDLbls();
            assertTrue(labels.getShowPercent().getVal());
            assertTrue(labels.getShowVal().getVal());
        }
    }

    @Test
    void designConstructorWritesThemeReportAndPercentChart() throws Exception {
        record Sale(String day, int qty) {
        }
        List<Sale> sales = List.of(new Sale("Mon", 50), new Sale("Tue", 30), new Sale("Wed", 20));
        try (XSSFWorkbook workbook = read(xlsx(Excel.design("preview.xlsx")
                .style(new Styles.Corporate())
                .sheet(
                        "Sales",
                        sales,
                        ColumnSpec.of("Day", "day", Sale::day),
                        ColumnSpec.of("Qty", "qty", Sale::qty)
                )
                .freezeHeader()
                .border()
                .report(
                        "By day",
                        "Sales",
                        "Day",
                        new AggregateSpec("Qty", Agg.SUM, "Qty"),
                        new AggregateSpec("Qty", Agg.SHARE, "Share")
                )
                .chart("Chart", "By day", ChartType.COLUMN, "Day", "Qty")
                .percent()
                .asStream()))) {
            var salesSheet = workbook.getSheet("Sales");
            assertTrue(salesSheet.getPaneInformation().isFreezePane());
            assertEquals(BorderStyle.THIN, salesSheet.getRow(0).getCell(0).getCellStyle().getBorderTop());
            assertEquals(Rgb.NAVY, rgb((XSSFColor) salesSheet.getRow(0).getCell(0).getCellStyle().getFillForegroundColorColor()));

            var byDay = workbook.getSheet("By day");
            assertEquals(0.5, byDay.getRow(1).getCell(2).getNumericCellValue(), 0.001);

            var chart = workbook.getSheet("Chart");
            assertEquals("Qty %", chart.getRow(0).getCell(2).getStringCellValue());
            assertEquals(0.5, chart.getRow(1).getCell(2).getNumericCellValue(), 0.001);
        }
    }

    @Test
    void sheetBorderDrawsThinGrid() throws Exception {
        WorkbookSpec spec = new WorkbookSpec(
                "t.xlsx",
                List.of(),
                List.of(new SheetSpec(
                        "Items",
                        false,
                        false,
                        true,
                        List.of(),
                        List.of(),
                        List.of(ColumnSpec.of("Name", "name", row -> row)),
                        List.of("Alpha")
                )),
                List.of(),
                List.of()
        );
        try (XSSFWorkbook workbook = read(xlsx(Excel.asStream(spec)))) {
            var header = workbook.getSheet("Items").getRow(0).getCell(0).getCellStyle();
            var data = workbook.getSheet("Items").getRow(1).getCell(0).getCellStyle();
            assertEquals(BorderStyle.THIN, header.getBorderTop());
            assertEquals(BorderStyle.THIN, header.getBorderLeft());
            assertEquals(BorderStyle.THIN, data.getBorderBottom());
            assertEquals(BorderStyle.THIN, data.getBorderRight());
        }
    }

    private static byte[] xlsx(InputStream in) throws IOException {
        try (in) {
            return in.readAllBytes();
        }
    }

    private static XSSFWorkbook read(byte[] bytes) throws Exception {
        return new XSSFWorkbook(new ByteArrayInputStream(bytes));
    }

    private static Rgb rgb(XSSFColor color) {
        byte[] rgb = color.getRGB();
        return new Rgb(rgb[0] & 0xFF, rgb[1] & 0xFF, rgb[2] & 0xFF);
    }
}
