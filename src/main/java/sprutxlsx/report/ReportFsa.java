package sprutxlsx.report;

import sprutxlsx.annotation.Column;
import sprutxlsx.annotation.Sheet;
import sprutxlsx.annotation.Workbook;
import sprutxlsx.style.Styles;

@Workbook(fileName = "workBook.xlsx", style = Styles.Tide.class)
public class ReportFsa {

    @Sheet(name = "info", alias = "Информация о заявках", freezeHeader = true)
    public record Info(
            @Column(header = "Hierarchy") String hierarchy,
            @Column(header = "Owner") String owner,
            @Column(header = "Сумма") Integer sum
    ) {
    }

    @Sheet(name = "sales", alias = "Продажи по заявкам", freezeHeader = true)
    public record Sales(
            @Column(header = "Hierarchy") String hierarchy,
            @Column(header = "Owner") String owner,
            @Column(header = "Сумма") Integer sum
    ) {
    }

}
