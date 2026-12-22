using System;
using System.Drawing.Imaging;

namespace PhotoFileViewer
{
    internal enum Enhancement { Brightness, Contrast, Saturation, Warmth, Tint }

    // The enhancement values of a photo, each from -100 to 100 with 0 meaning unchanged. Never modified:
    // With returns a changed copy, so old values can be kept for undo.
    internal sealed class Enhancements
    {
        public const int Limit = 100;
        public static readonly Enhancements None = new Enhancements(new int[Enum.GetValues(typeof(Enhancement)).Length]);

        // How much each color contributes to perceived brightness (Rec. 709)
        private static readonly double[] Luminance = { 0.2126, 0.7152, 0.0722 };

        private readonly int[] values;

        private Enhancements(int[] values)
        {
            this.values = values;
        }

        public int this[Enhancement kind] => values[(int)kind];

        public bool IsNone => Array.TrueForAll(values, value => value == 0);

        public Enhancements With(Enhancement kind, int value)
        {
            var copy = (int[])values.Clone();
            copy[(int)kind] = Math.Max(-Limit, Math.Min(Limit, value));
            return new Enhancements(copy);
        }

        // Drawing options that apply the enhancements, or null when there are none, so that an
        // unenhanced photo is drawn exactly as it is
        public ImageAttributes CreateImageAttributes()
        {
            if (IsNone) return null;
            var attributes = new ImageAttributes();
            attributes.SetColorMatrix(CreateColorMatrix());
            return attributes;
        }

        // Combines all enhancements into one step, so colors are only clipped and rounded once.
        // In order: warmth and tint, brightness, saturation, contrast.
        private ColorMatrix CreateColorMatrix()
        {
            double warmth = 0.25 * this[Enhancement.Warmth] / Limit;
            double tint = 0.2 * this[Enhancement.Tint] / Limit;
            double brightness = Math.Pow(2, this[Enhancement.Brightness] / (double)Limit); // half to double
            double saturation = 1 + this[Enhancement.Saturation] / (double)Limit; // black and white to double
            double contrast = Math.Pow(2, this[Enhancement.Contrast] / (double)Limit); // half to double

            // Warmth trades blue for red, and tint trades green for magenta, keeping the overall brightness
            double[] gain = { 1 + warmth, 1 - tint, 1 - warmth };
            double balance = gain[0] * Luminance[0] + gain[1] * Luminance[1] + gain[2] * Luminance[2];

            // Rows are the input colors and columns the output colors; the last row is added to the output
            var matrix = new ColorMatrix();
            for (int from = 0; from < 3; from++)
            {
                for (int to = 0; to < 3; to++)
                {
                    double mix = (1 - saturation) * Luminance[from] + (from == to ? saturation : 0);
                    matrix[from, to] = (float)(gain[from] / balance * brightness * mix * contrast);
                }
            }
            for (int to = 0; to < 3; to++) matrix[4, to] = (float)(0.5 * (1 - contrast)); // pivot on mid-gray
            return matrix;
        }
    }
}
