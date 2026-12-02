using RemarkableSync.document;
using System;
using System.IO;
using System.Windows.Ink;
using System.Windows.Input;
using MediaColor = System.Windows.Media.Color;

namespace RemarkableSync.OnenoteAddin
{
    /**
     * Converts reMarkable strokes into Ink Serialized Format (ISF), the payload OneNote
     * expects in a one:InkDrawing element. Uses WPF's StrokeCollection, which ships with
     * .NET Framework on every Windows machine that runs OneNote desktop.
     */
    internal static class InkSerializer
    {
        // WPF ink coordinates are device-independent pixels (1/96 inch); StrokeCollection.Save
        // converts them to HIMETRIC for ISF. OneNote positions and sizes are in points (1/72 inch).
        private const double DipPerPoint = 96.0 / 72.0;
        private const double MinWidthDip = 0.5;

        internal class InkDrawingData
        {
            public byte[] Isf;
            /** Offset of the drawing's top-left from the page ink origin, in points. */
            public double X;
            public double Y;
            /** Drawing size in points. */
            public double Width;
            public double Height;
            public int StrokeCount;
        }

        /**
         * pointsPerPixel: OneNote points per reMarkable pixel (the import's zoom setting).
         * Returns null when the page has no visible strokes.
         */
        public static InkDrawingData Build(PageInk ink, double pointsPerPixel)
        {
            if (ink == null || ink.Strokes.Count == 0)
            {
                return null;
            }

            // Bounding box in reMarkable pixels, padded by half the stroke width so thick
            // strokes are not clipped at the edges of the drawing.
            double minX = double.MaxValue, minY = double.MaxValue, maxX = double.MinValue, maxY = double.MinValue;
            foreach (InkStroke stroke in ink.Strokes)
            {
                double pad = stroke.AverageWidth / 2.0;
                foreach (InkPoint p in stroke.Points)
                {
                    minX = Math.Min(minX, p.X - pad);
                    minY = Math.Min(minY, p.Y - pad);
                    maxX = Math.Max(maxX, p.X + pad);
                    maxY = Math.Max(maxY, p.Y + pad);
                }
            }
            if (minX > maxX || minY > maxY)
            {
                return null;
            }

            double scale = pointsPerPixel * DipPerPoint; // reMarkable px -> DIP
            var strokes = new StrokeCollection();
            foreach (InkStroke stroke in ink.Strokes)
            {
                if (stroke.Points.Count == 0)
                {
                    continue;
                }

                var points = new StylusPointCollection();
                foreach (InkPoint p in stroke.Points)
                {
                    float pressure = Math.Max(0.0f, Math.Min(1.0f, p.Pressure));
                    points.Add(new StylusPoint((p.X - minX) * scale, (p.Y - minY) * scale, pressure));
                }

                double width = Math.Max(stroke.AverageWidth * scale, MinWidthDip);
                bool highlight = stroke.IsHighlighter || stroke.IsShader;
                var attributes = new DrawingAttributes
                {
                    Color = ToMediaColor(stroke.ResolveArgb(), highlight),
                    Width = width,
                    Height = width,
                    StylusTip = StylusTip.Ellipse,
                    IgnorePressure = true,   // widths already come from the tablet
                    FitToCurve = false,      // points are dense; smoothing just bloats the ISF
                    IsHighlighter = highlight
                };

                strokes.Add(new Stroke(points, attributes));
            }

            if (strokes.Count == 0)
            {
                return null;
            }

            using (var stream = new MemoryStream())
            {
                strokes.Save(stream, true);
                return new InkDrawingData
                {
                    Isf = stream.ToArray(),
                    X = minX * pointsPerPixel,
                    Y = minY * pointsPerPixel,
                    Width = (maxX - minX) * pointsPerPixel,
                    Height = (maxY - minY) * pointsPerPixel,
                    StrokeCount = strokes.Count
                };
            }
        }

        /**
         * Pens are drawn opaque. Translucent colours (the shader tool stores alpha around
         * 25-50%) are pre-blended onto white so they keep their lightness once WPF's own
         * highlighter transparency is applied.
         */
        private static MediaColor ToMediaColor(uint argb, bool highlight)
        {
            byte a = (byte)((argb >> 24) & 0xFF);
            byte r = (byte)((argb >> 16) & 0xFF);
            byte g = (byte)((argb >> 8) & 0xFF);
            byte b = (byte)(argb & 0xFF);
            if (highlight && a < 255)
            {
                double alpha = a / 255.0;
                r = (byte)Math.Round(r * alpha + 255 * (1 - alpha));
                g = (byte)Math.Round(g * alpha + 255 * (1 - alpha));
                b = (byte)Math.Round(b * alpha + 255 * (1 - alpha));
            }
            return MediaColor.FromArgb(255, r, g, b);
        }
    }
}
