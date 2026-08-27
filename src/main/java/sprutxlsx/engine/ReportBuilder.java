package sprutxlsx.engine;

import sprutxlsx.annotation.Agg;
import sprutxlsx.spec.AggregateSpec;
import sprutxlsx.spec.ColumnSpec;
import sprutxlsx.spec.ReportSpec;
import sprutxlsx.spec.SheetSpec;
import sprutxlsx.style.ExcelStyle;
import java.util.ArrayList;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;

public final class ReportBuilder {

    private ReportBuilder() {
    }

    public static SheetSpec build(ReportSpec report, SheetSpec source) {
        Accumulator accumulator = accumulator(report, source.columns());
        for (Object row : source.rows()) {
            accumulator.add(row);
        }
        return accumulator.finish();
    }

    public static Accumulator accumulator(ReportSpec report, List<ColumnSpec> sourceColumns) {
        return new Accumulator(report, sourceColumns);
    }

    public static int columnIndex(List<ColumnSpec> columns, String ref) {
        for (int i = 0; i < columns.size(); i++) {
            if (columns.get(i).header().equalsIgnoreCase(ref) || columns.get(i).fieldName().equals(ref)) {
                return i;
            }
        }
        throw new IllegalArgumentException("No column \"" + ref + "\" in sheet");
    }

    public static final class Accumulator {
        private final ReportSpec report;
        private final List<ColumnSpec> sourceColumns;
        private final ColumnSpec groupColumn;
        private final List<ResolvedAggregate> aggregates;
        private final List<ColumnSpec> columns;
        private final Map<Object, GroupState> groups = new LinkedHashMap<>();

        private Accumulator(ReportSpec report, List<ColumnSpec> sourceColumns) {
            this.report = report;
            this.sourceColumns = sourceColumns;
            this.groupColumn = report.groupBy().isBlank() ? null : findColumn(sourceColumns, report.groupBy());
            List<ResolvedAggregate> resolved = resolveAggregates(report, sourceColumns);
            this.aggregates = resolved.isEmpty()
                    ? List.of(new ResolvedAggregate("Count", Agg.COUNT, null))
                    : resolved;
            List<ColumnSpec> cols = new ArrayList<>();
            if (groupColumn != null) {
                cols.add(mapColumn(
                        groupColumn.header(),
                        groupColumn.fieldName(),
                        groupColumn.width(),
                        groupColumn.format(),
                        groupColumn.styles()
                ));
            }
            for (ResolvedAggregate aggregate : aggregates) {
                boolean share = aggregate.function() == Agg.SHARE;
                cols.add(mapColumn(
                        aggregate.header(),
                        aggregate.header(),
                        -1,
                        share ? "0.00%" : "",
                        List.of()
                ));
            }
            this.columns = List.copyOf(cols);
        }

        public void add(Object row) {
            if (groupColumn != null && row == null) {
                return;
            }
            Object key = groupColumn == null ? "Total" : groupColumn.value(row);
            GroupState state = groups.computeIfAbsent(key, unused -> new GroupState(aggregates.size()));
            state.countAll++;
            if (row == null) {
                return;
            }
            for (int i = 0; i < aggregates.size(); i++) {
                state.consume(i, aggregates.get(i), row, sourceColumns);
            }
        }

        public SheetSpec finish() {
            if (groupColumn == null && groups.isEmpty()) {
                groups.put("Total", new GroupState(aggregates.size()));
            }
            int totalRows = 0;
            double[] totalSums = new double[aggregates.size()];
            for (GroupState state : groups.values()) {
                totalRows += state.countAll;
                for (int i = 0; i < aggregates.size(); i++) {
                    totalSums[i] += state.sums[i];
                }
            }
            List<Object> rows = new ArrayList<>();
            for (Map.Entry<Object, GroupState> group : groups.entrySet()) {
                Map<String, Object> row = new LinkedHashMap<>();
                if (groupColumn != null) {
                    row.put(groupColumn.header(), group.getKey());
                }
                GroupState state = group.getValue();
                for (int i = 0; i < aggregates.size(); i++) {
                    row.put(aggregates.get(i).header(), state.value(aggregates.get(i), i, totalRows, totalSums[i]));
                }
                rows.add(row);
            }
            return new SheetSpec(report.name(), false, false, report.border(), List.of(), List.of(), columns, List.copyOf(rows));
        }
    }

    private static List<ResolvedAggregate> resolveAggregates(ReportSpec report, List<ColumnSpec> sourceColumns) {
        List<ResolvedAggregate> aggregates = new ArrayList<>();
        for (AggregateSpec aggregate : report.aggregates()) {
            ColumnSpec column = aggregate.column().isBlank() ? null : findColumn(sourceColumns, aggregate.column());
            String header = aggregate.header().isBlank()
                    ? defaultHeader(aggregate.function(), column)
                    : aggregate.header();
            aggregates.add(new ResolvedAggregate(header, aggregate.function(), column));
        }
        return aggregates;
    }

    private static String defaultHeader(Agg function, ColumnSpec column) {
        String name = function.name().charAt(0) + function.name().substring(1).toLowerCase();
        return column == null ? name : name + " " + column.header();
    }

    private static ColumnSpec findColumn(List<ColumnSpec> columns, String ref) {
        for (ColumnSpec column : columns) {
            if (column.header().equalsIgnoreCase(ref) || column.fieldName().equals(ref)) {
                return column;
            }
        }
        throw new IllegalArgumentException("No column \"" + ref + "\" in sheet");
    }

    private static ColumnSpec mapColumn(
            String header,
            String fieldName,
            int width,
            String format,
            List<ExcelStyle> styles
    ) {
        return new ColumnSpec(header, fieldName, width, format, "", styles, row -> {
            if (row instanceof Map<?, ?> map) {
                return map.get(header);
            }
            return null;
        });
    }

    private record ResolvedAggregate(String header, Agg function, ColumnSpec column) {
    }

    private static final class GroupState {
        private int countAll;
        private final int[] counts;
        private final double[] sums;
        private final Double[] mins;
        private final Double[] maxes;

        private GroupState(int aggregates) {
            this.counts = new int[aggregates];
            this.sums = new double[aggregates];
            this.mins = new Double[aggregates];
            this.maxes = new Double[aggregates];
        }

        private void consume(int index, ResolvedAggregate aggregate, Object row, List<ColumnSpec> columns) {
            Double number = number(aggregate, row, columns);
            if (aggregate.function() == Agg.COUNT && aggregate.column() == null) {
                return;
            }
            if (number == null) {
                return;
            }
            counts[index]++;
            sums[index] += number;
            mins[index] = mins[index] == null ? number : Math.min(mins[index], number);
            maxes[index] = maxes[index] == null ? number : Math.max(maxes[index], number);
        }

        private Object value(ResolvedAggregate aggregate, int index, int totalRows, double totalSum) {
            return switch (aggregate.function()) {
                case COUNT -> aggregate.column() == null ? countAll : counts[index];
                case SUM -> sums[index];
                case AVG -> counts[index] == 0 ? null : sums[index] / counts[index];
                case MIN -> mins[index];
                case MAX -> maxes[index];
                case SHARE -> {
                    if (aggregate.column() == null) {
                        yield totalRows == 0 ? null : countAll / (double) totalRows;
                    }
                    yield totalSum == 0 ? 0.0 : sums[index] / totalSum;
                }
            };
        }

        private static Double number(ResolvedAggregate aggregate, Object row, List<ColumnSpec> columns) {
            if (aggregate.column() == null) {
                return null;
            }
            return FormulaValues.numeric(aggregate.column(), columns, row);
        }
    }
}
