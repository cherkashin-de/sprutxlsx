package sprutxlsx.style;

public record Rgb(int red, int green, int blue) {

    public static final Rgb WHITE = new Rgb(255, 255, 255);
    public static final Rgb BLACK = new Rgb(0, 0, 0);
    public static final Rgb NAVY = new Rgb(0, 51, 102);
    public static final Rgb LIGHT_GRAY = new Rgb(242, 242, 242);
    public static final Rgb FOREST = new Rgb(46, 125, 50);
    public static final Rgb SLATE = new Rgb(55, 71, 79);
    public static final Rgb GOLD = new Rgb(255, 242, 204);
    public static final Rgb MIDNIGHT = hex("0F172A");
    public static final Rgb GOLD_INK = hex("E8B86D");
    public static final Rgb IVORY = hex("F7F1E8");
    public static final Rgb INK = hex("1C1917");
    public static final Rgb TERRACOTTA = hex("C2410C");
    public static final Rgb CREAM = hex("FFF7ED");
    public static final Rgb UMBER = hex("7C2D12");
    public static final Rgb OCEAN = hex("0E7490");
    public static final Rgb FOAM = hex("ECFEFF");
    public static final Rgb DEPTH = hex("164E63");

    public Rgb {
        requireByte(red, "red");
        requireByte(green, "green");
        requireByte(blue, "blue");
    }

    public static Rgb of(int red, int green, int blue) {
        return new Rgb(red, green, blue);
    }

    public static Rgb hex(String hex) {
        String value = hex.startsWith("#") ? hex.substring(1) : hex;
        if (value.length() != 6) {
            throw new IllegalArgumentException("Expected RRGGBB: " + hex);
        }
        int rgb = Integer.parseInt(value, 16);
        return new Rgb((rgb >> 16) & 0xFF, (rgb >> 8) & 0xFF, rgb & 0xFF);
    }

    public byte[] bytes() {
        return new byte[]{(byte) red, (byte) green, (byte) blue};
    }

    private static void requireByte(int value, String name) {
        if (value < 0 || value > 255) {
            throw new IllegalArgumentException(name + " must be 0..255: " + value);
        }
    }
}
