package sprutxlsx;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.math.BigDecimal;
import java.nio.file.Files;
import java.nio.file.Path;
import java.time.LocalDate;
import java.util.List;

import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Пример: схема {@link QuarterlyReport} компилируется в {@code QuarterlyReportExcel}. */
class DemoTest {

    @Test
    void writesAndReadsQuarterlyReport(@TempDir Path dir) throws Exception {
        Path path = dir.resolve("q1.xlsx");
        QuarterlyReportExcel.builder()
                .revenue(List.of(
                        new QuarterlyReport.Revenue("POLSKA", LocalDate.of(2026, 1, 15), BigDecimal.valueOf(5)),
                        new QuarterlyReport.Revenue("KAZAHSTAN", LocalDate.of(2026, 1, 15), BigDecimal.valueOf(15))
                ))
                .costs(List.of(
                        new QuarterlyReport.Cost("Rent", BigDecimal.valueOf(400))
                ))
                .save(path);

        assertTrue(Files.size(path) > 0);

        QuarterlyReportExcel read = QuarterlyReportExcel.read(path);
        assertEquals(2, read.revenue().size());
        assertEquals("POLSKA", read.revenue().getFirst().region());
        assertEquals("KAZAHSTAN", read.revenue().get(1).region());
        assertEquals(1, read.costs().size());
        assertEquals("Rent", read.costs().getFirst().title());
    }
}
