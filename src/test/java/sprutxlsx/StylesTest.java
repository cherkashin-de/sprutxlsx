package sprutxlsx;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertTrue;

import sprutxlsx.spec.ColumnSpec;
import sprutxlsx.spec.SheetSpec;
import sprutxlsx.spec.WorkbookSpec;
import sprutxlsx.style.ExcelStyle;
import sprutxlsx.style.Rgb;
import sprutxlsx.style.Styles;

import java.io.ByteArrayInputStream;
import java.io.InputStream;
import java.util.List;

import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.VerticalAlignment;
import org.apache.poi.xssf.usermodel.XSSFCellStyle;
import org.apache.poi.xssf.usermodel.XSSFColor;
import org.apache.poi.xssf.usermodel.XSSFFont;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

class StylesTest {

    @Test
    void midnightPaintsGoldHeaderOnIvoryRows() throws Exception {
        assertTheme(new Styles.Midnight(), Rgb.MIDNIGHT, Rgb.GOLD_INK, Rgb.IVORY);
    }

    @Test
    void emberPaintsTerracottaHeaderOnCreamRows() throws Exception {
        assertTheme(new Styles.Ember(), Rgb.TERRACOTTA, Rgb.WHITE, Rgb.CREAM);
    }

    @Test
    void tidePaintsOceanHeaderOnFoamRows() throws Exception {
        assertTheme(new Styles.Tide(), Rgb.OCEAN, Rgb.WHITE, Rgb.FOAM);
    }

    private static void assertTheme(ExcelStyle theme, Rgb headerFill, Rgb headerFont, Rgb dataFill) throws Exception {
        WorkbookSpec spec = new WorkbookSpec(
                "theme.xlsx",
                List.of(theme),
                List.of(new SheetSpec(
                        "Items",
                        false,
                        false,
                        false,
                        List.of(),
                        List.of(),
                        List.of(ColumnSpec.of("Name", "name", row -> row)),
                        List.of("Alpha")
                )),
                List.of(),
                List.of()
        );
        try (InputStream in = Excel.asStream(spec);
             XSSFWorkbook workbook = new XSSFWorkbook(new ByteArrayInputStream(in.readAllBytes()))) {
            XSSFCellStyle header = (XSSFCellStyle) workbook.getSheet("Items").getRow(0).getCell(0).getCellStyle();
            XSSFCellStyle data = (XSSFCellStyle) workbook.getSheet("Items").getRow(1).getCell(0).getCellStyle();
            XSSFFont font = workbook.getFontAt(header.getFontIndex());

            assertEquals(FillPatternType.SOLID_FOREGROUND, header.getFillPattern());
            assertEquals(headerFill, rgb(header.getFillForegroundColorColor()));
            assertEquals(headerFont, rgb(font.getXSSFColor()));
            assertTrue(font.getBold());
            assertEquals(12, font.getFontHeightInPoints());
            assertEquals(HorizontalAlignment.CENTER, header.getAlignment());
            assertEquals(VerticalAlignment.CENTER, header.getVerticalAlignment());

            assertEquals(FillPatternType.SOLID_FOREGROUND, data.getFillPattern());
            assertEquals(dataFill, rgb(data.getFillForegroundColorColor()));
            assertEquals(VerticalAlignment.CENTER, data.getVerticalAlignment());
        }
    }

    private static Rgb rgb(XSSFColor color) {
        byte[] rgb = color.getRGB();
        return new Rgb(rgb[0] & 0xFF, rgb[1] & 0xFF, rgb[2] & 0xFF);
    }
}
