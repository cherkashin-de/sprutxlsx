package sprutxlsx.style;

import java.util.function.Consumer;

public interface StyleBuilder {

    /**
     * Properties applied to both header and data cells unless overridden.
     */
    StyleBuilder font(String name);

    StyleBuilder font(String name, int size);

    StyleBuilder fontSize(int size);

    StyleBuilder bold();

    StyleBuilder bold(boolean bold);

    StyleBuilder fontColor(Rgb color);

    StyleBuilder background(Rgb color);

    StyleBuilder format(String pattern);

    StyleBuilder align(Align align);

    StyleBuilder verticalAlign(VerticalAlign align);

    StyleBuilder wrap();

    StyleBuilder wrap(boolean wrap);

    StyleBuilder header(Consumer<StyleBuilder> configure);

    StyleBuilder data(Consumer<StyleBuilder> configure);
}
