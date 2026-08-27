package sprutxlsx;

import java.math.BigDecimal;
import java.time.LocalDate;

import sprutxlsx.annotation.Agg;
import sprutxlsx.annotation.Aggregate;
import sprutxlsx.annotation.Chart;
import sprutxlsx.annotation.Column;
import sprutxlsx.annotation.Ignore;
import sprutxlsx.annotation.Report;
import sprutxlsx.annotation.Sheet;
import sprutxlsx.annotation.Workbook;

@Workbook(fileName = "q1.xlsx")
@Chart(name = "By region", source = "Revenue", category = "Region", series = "Amount")
@Report(name = "Grand", source = "Totals", aggregates = @Aggregate(column = "Total", function = Agg.SUM, header = "All"))
@Report(
        name = "Totals",
        source = "Revenue",
        groupBy = "Region",
        aggregates = @Aggregate(column = "Amount", function = Agg.SUM, header = "Total")
)
public class QuarterlyReport {

    @Sheet(name = "Revenue", freezeHeader = true)
    public record Revenue(
            @Column(header = "Region") String region,
            @Column(header = "Date") LocalDate date,
            @Column(header = "Amount") BigDecimal amount
    ) {
    }

    @Sheet(name = "Costs")
    public record Cost(
            @Column(header = "Title") String title,
            @Ignore BigDecimal amount
    ) {
    }
}
