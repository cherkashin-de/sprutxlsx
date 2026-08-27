package sprutxlsx.style;

/**
 * Ready-made styles. Hang them on {@code @Workbook}, {@code @Sheet} or {@code @Column}.
 * Unset properties stay transparent and come from the parent level.
 */
public final class Styles {

    private Styles() {
    }

    /** Calibri 11, navy header, white bold text. */
    public static final class Corporate implements ExcelStyle {
        @Override
        public void apply(StyleBuilder style) {
            style.font("Calibri", 11)
                    .header(header -> header.bold().background(Rgb.NAVY).fontColor(Rgb.WHITE));
        }
    }

    /** Calibri 11, light-gray header, black bold text. */
    public static final class Light implements ExcelStyle {
        @Override
        public void apply(StyleBuilder style) {
            style.font("Calibri", 11)
                    .header(header -> header.bold().background(Rgb.LIGHT_GRAY).fontColor(Rgb.BLACK));
        }
    }

    /** Calibri 11, forest-green header, white bold text. */
    public static final class Forest implements ExcelStyle {
        @Override
        public void apply(StyleBuilder style) {
            style.font("Calibri", 11)
                    .header(header -> header.bold().background(Rgb.FOREST).fontColor(Rgb.WHITE));
        }
    }

    /** Calibri 11, slate header, white bold text. */
    public static final class Slate implements ExcelStyle {
        @Override
        public void apply(StyleBuilder style) {
            style.font("Calibri", 11)
                    .header(header -> header.bold().background(Rgb.SLATE).fontColor(Rgb.WHITE));
        }
    }

    /** Ink header, gold title, warm ivory rows. */
    public static final class Midnight implements ExcelStyle {
        @Override
        public void apply(StyleBuilder style) {
            style.font("Calibri", 11)
                    .fontColor(Rgb.INK)
                    .data(data -> data.background(Rgb.IVORY).verticalAlign(VerticalAlign.MIDDLE))
                    .header(header -> header
                            .bold()
                            .fontSize(12)
                            .background(Rgb.MIDNIGHT)
                            .fontColor(Rgb.GOLD_INK)
                            .align(Align.CENTER)
                            .verticalAlign(VerticalAlign.MIDDLE));
        }
    }

    /** Terracotta header, cream paper rows, umber text. */
    public static final class Ember implements ExcelStyle {
        @Override
        public void apply(StyleBuilder style) {
            style.font("Calibri", 11)
                    .fontColor(Rgb.UMBER)
                    .data(data -> data.background(Rgb.CREAM).verticalAlign(VerticalAlign.MIDDLE))
                    .header(header -> header
                            .bold()
                            .fontSize(12)
                            .background(Rgb.TERRACOTTA)
                            .fontColor(Rgb.WHITE)
                            .align(Align.CENTER)
                            .verticalAlign(VerticalAlign.MIDDLE));
        }
    }

    /** Ocean header, foam rows, deep teal text. */
    public static final class Tide implements ExcelStyle {
        @Override
        public void apply(StyleBuilder style) {
            style.font("Calibri", 11)
                    .fontColor(Rgb.DEPTH)
                    .data(data -> data.background(Rgb.FOAM).verticalAlign(VerticalAlign.MIDDLE))
                    .header(header -> header
                            .bold()
                            .fontSize(12)
                            .background(Rgb.OCEAN)
                            .fontColor(Rgb.WHITE)
                            .align(Align.CENTER)
                            .verticalAlign(VerticalAlign.MIDDLE));
        }
    }

    /** Smaller font. Mix with a theme: {@code styles = {Corporate.class, Compact.class}}. */
    public static final class Compact implements ExcelStyle {
        @Override
        public void apply(StyleBuilder style) {
            style.fontSize(9);
        }
    }

    /** {@code #,##0.00}, right-aligned. */
    public static final class Currency implements ExcelStyle {
        @Override
        public void apply(StyleBuilder style) {
            style.data(data -> data.format("#,##0.00").align(Align.RIGHT));
        }
    }

    /** {@code #,##0}, right-aligned. */
    public static final class WholeNumber implements ExcelStyle {
        @Override
        public void apply(StyleBuilder style) {
            style.data(data -> data.format("#,##0").align(Align.RIGHT));
        }
    }

    /** {@code 0.00%}, right-aligned. */
    public static final class Percent implements ExcelStyle {
        @Override
        public void apply(StyleBuilder style) {
            style.data(data -> data.format("0.00%").align(Align.RIGHT));
        }
    }

    /** {@code yyyy-mm-dd}, centered. */
    public static final class Date implements ExcelStyle {
        @Override
        public void apply(StyleBuilder style) {
            style.data(data -> data.format("yyyy-mm-dd").align(Align.CENTER));
        }
    }

    /** {@code yyyy-mm-dd hh:mm}, centered. */
    public static final class DateTime implements ExcelStyle {
        @Override
        public void apply(StyleBuilder style) {
            style.data(data -> data.format("yyyy-mm-dd hh:mm").align(Align.CENTER));
        }
    }

    /** Left-aligned wrapping text. */
    public static final class Text implements ExcelStyle {
        @Override
        public void apply(StyleBuilder style) {
            style.data(data -> data.align(Align.LEFT).wrap());
        }
    }

    /** Yellow data cells. */
    public static final class Highlight implements ExcelStyle {
        @Override
        public void apply(StyleBuilder style) {
            style.data(data -> data.background(Rgb.GOLD));
        }
    }

    /** Bold data cells, for totals rows you fill yourself. */
    public static final class Emphasis implements ExcelStyle {
        @Override
        public void apply(StyleBuilder style) {
            style.data(data -> data.bold());
        }
    }
}
