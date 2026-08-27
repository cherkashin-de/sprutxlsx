package sprutxlsx.spec;

import sprutxlsx.annotation.Agg;

public record AggregateSpec(String column, Agg function, String header) {
    public AggregateSpec {
        column = column == null ? "" : column;
        header = header == null ? "" : header;
        if (function == null) {
            function = Agg.SUM;
        }
    }
}
