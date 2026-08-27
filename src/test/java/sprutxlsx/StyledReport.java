package sprutxlsx;

import sprutxlsx.annotation.Column;
import sprutxlsx.annotation.Sheet;
import sprutxlsx.annotation.Workbook;
import sprutxlsx.style.Styles;

@Workbook(style = Styles.Corporate.class)
public class StyledReport {

    @Sheet(name = "Items")
    public record Item(
            @Column(header = "Name") String name,
            @Column(header = "Price", style = Styles.Currency.class) double price
    ) {
    }
}
