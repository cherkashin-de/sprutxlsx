package sprutxlsx;

import sprutxlsx.annotation.Column;
import sprutxlsx.annotation.Ignore;
import sprutxlsx.annotation.Sheet;
import sprutxlsx.annotation.Workbook;

@Workbook
public class SecretReport {

    @Sheet(name = "Data")
    public record Entry(@Column(header = "Name") String name, @Ignore String secret) {
    }
}
