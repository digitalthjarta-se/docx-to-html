namespace DocxToHtml;

/// <summary>Applies Word theme tint and shade to an RGB color through HSL lightness.</summary>
internal static class ColorTransform
{
    public static string Apply(string rgb, double tintFactor, double shadeFactor)
    {
        var bytes = Convert.FromHexString(rgb);
        double red = bytes[0] / 255.0, green = bytes[1] / 255.0, blue = bytes[2] / 255.0;
        double max = Math.Max(red, Math.Max(green, blue)), min = Math.Min(red, Math.Min(green, blue));
        double delta = max - min, lightness = (max + min) / 2;
        double saturation = delta == 0 ? 0 : delta / (1 - Math.Abs(2 * lightness - 1));
        double hue = Hue(red, green, blue);
        lightness = lightness * shadeFactor * tintFactor + (1 - tintFactor);
        return Convert.ToHexString(FromHsl(hue, saturation, lightness));
    }

    private static double Hue(double red, double green, double blue)
    {
        double max = Math.Max(red, Math.Max(green, blue));
        double delta = max - Math.Min(red, Math.Min(green, blue));
        if (delta == 0) return 0;
        if (max == red) return ((green - blue) / delta + 6) % 6;
        return max == green ? (blue - red) / delta + 2 : (red - green) / delta + 4;
    }

    private static byte[] FromHsl(double hue, double saturation, double lightness)
    {
        double chroma = (1 - Math.Abs(2 * lightness - 1)) * saturation;
        double x = chroma * (1 - Math.Abs(hue % 2 - 1));
        var (r, g, b) = Sector(hue, chroma, x);
        double offset = lightness - chroma / 2;
        return [ToByte(r + offset), ToByte(g + offset), ToByte(b + offset)];
    }

    private static (double R, double G, double B) Sector(double hue, double chroma, double x) => hue switch
    {
        < 1 => (chroma, x, 0d),
        < 2 => (x, chroma, 0d),
        < 3 => (0d, chroma, x),
        < 4 => (0d, x, chroma),
        < 5 => (x, 0d, chroma),
        _ => (chroma, 0d, x)
    };

    private static byte ToByte(double component) =>
        (byte)Math.Clamp((int)Math.Round(component * 255, MidpointRounding.AwayFromZero), 0, 255);
}
