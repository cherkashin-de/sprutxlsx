package sprutxlsx;

import sprutxlsx.annotation.Column;
import sprutxlsx.annotation.Formula;
import sprutxlsx.annotation.Sheet;
import sprutxlsx.annotation.Workbook;

@Workbook
public class Invoice {

    @Sheet(name = "Lines")
    public record Line(
            @Column(header = "Qty") int qty,
            @Column(header = "Price") double price,
            @Column(header = "Total") @Formula("{Qty}*{Price}") double total
    ) {
    }
}
