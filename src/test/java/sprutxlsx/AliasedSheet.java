package sprutxlsx;

import sprutxlsx.annotation.Agg;
import sprutxlsx.annotation.Aggregate;
import sprutxlsx.annotation.Column;
import sprutxlsx.annotation.Report;
import sprutxlsx.annotation.Sheet;
import sprutxlsx.annotation.Workbook;

@Workbook(fileName = "aliased.xlsx")
@Report(
        name = "Totals",
        source = "info",
        groupBy = "Name",
        aggregates = @Aggregate(column = "Amount", function = Agg.SUM, header = "Total")
)
class AliasedSheet {

    @Sheet(name = "info", alias = "Информация о заявках", freezeHeader = true)
    record Info(
            @Column(header = "Name") String name,
            @Column(header = "Amount") int amount
    ) {
    }
}
