package sprutxlsx.spec;

import java.util.List;

public record ReportSpec(
        String name,
        String source,
        String groupBy,
        List<AggregateSpec> aggregates,
        boolean border
) {
    public ReportSpec {
        aggregates = aggregates == null ? List.of() : List.copyOf(aggregates);
    }

    public ReportSpec(String name, String source, String groupBy, List<AggregateSpec> aggregates) {
        this(name, source, groupBy, aggregates, true);
    }
}
