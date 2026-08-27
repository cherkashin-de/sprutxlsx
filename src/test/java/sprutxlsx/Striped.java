package sprutxlsx;

import sprutxlsx.annotation.Column;
import sprutxlsx.annotation.RowStyle;
import sprutxlsx.annotation.Sheet;
import sprutxlsx.annotation.Workbook;
import sprutxlsx.style.Rows;
import sprutxlsx.style.Styles;

@Workbook
@RowStyle(when = Rows.Odd.class, style = Styles.Highlight.class)
public class Striped {

    @Sheet(name = "Items")
    public record Item(@Column(header = "Name") String name) {
    }
}
