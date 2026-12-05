using RemarkableSync.document.v6.SceneItems;
using System.Collections.Generic;
using System.Linq;

namespace RemarkableSync.document
{
    /**
     * Drawing-library-neutral view of a page's handwriting, used to build native
     * OneNote ink. Coordinates are reMarkable pixels (226 dpi) with x already shifted
     * so the page's left edge is 0.
     */
    public class PageInk
    {
        public const double Dpi = 226.0;

        public double Width { get; set; }
        public double Height { get; set; }
        public List<InkStroke> Strokes { get; } = new List<InkStroke>();
    }

    public class InkStroke
    {
        public RmPen Pen { get; set; }
        public RmPenColor Color { get; set; }
        /** Explicit 0xAARRGGBB colour from newer firmware, if present. */
        public uint? Argb { get; set; }
        public double ThicknessScale { get; set; }
        public List<InkPoint> Points { get; } = new List<InkPoint>();

        public bool IsHighlighter
        {
            get { return Pen == RmPen.HIGHLIGHTER_1 || Pen == RmPen.HIGHLIGHTER_2 || Color == RmPenColor.HIGHLIGHT; }
        }

        public bool IsShader
        {
            get { return Pen == RmPen.SHADER; }
        }

        /** Average drawn width in reMarkable pixels. */
        public double AverageWidth
        {
            get
            {
                var widths = Points.Where(p => p.Width > 0).Select(p => (double)p.Width).ToList();
                return widths.Count > 0 ? widths.Average() : 2.0 * (ThicknessScale > 0 ? ThicknessScale : 1.0);
            }
        }

        /** Colour as 0xAARRGGBB, preferring the explicit colour when the file has one. */
        public uint ResolveArgb()
        {
            if (Argb.HasValue && (Argb.Value & 0xFF000000) != 0)
            {
                return Argb.Value;
            }
            return InkPalette.ToArgb(Color, IsHighlighter);
        }

        public static bool IsHighlighterPen(RmPen pen)
        {
            return pen == RmPen.HIGHLIGHTER_1 || pen == RmPen.HIGHLIGHTER_2 || pen == RmPen.SHADER;
        }

        /** True for tools that leave no visible mark (erasers, selection). */
        public static bool IsDrawingTool(RmPen pen)
        {
            switch (pen)
            {
                case RmPen.ERASER:
                case RmPen.ERASER_AREA:
                case RmPen.ERASER_ALL:
                case RmPen.SELECTION_BRUSH_1:
                case RmPen.SELECTION_BRUSH_2:
                    return false;
                default:
                    return true;
            }
        }
    }

    public struct InkPoint
    {
        public float X;
        public float Y;
        /** Drawn width in reMarkable pixels. */
        public float Width;
        /** 0..1 */
        public float Pressure;

        public InkPoint(float x, float y, float width, float pressure)
        {
            X = x;
            Y = y;
            Width = width;
            Pressure = pressure;
        }
    }

    public static class InkPalette
    {
        public static uint ToArgb(RmPenColor color, bool highlighter = false)
        {
            switch (color)
            {
                case RmPenColor.BLACK: return 0xFF000000;
                case RmPenColor.GREY: return 0xFF7F7F7F;
                case RmPenColor.WHITE: return 0xFFFFFFFF;
                case RmPenColor.YELLOW: return highlighter ? 0xFFFFED75 : 0xFFF2C500;
                case RmPenColor.GREEN: return 0xFF00A651;
                case RmPenColor.PINK: return 0xFFFF5FB4;
                case RmPenColor.BLUE: return 0xFF2E5BDB;
                case RmPenColor.RED: return 0xFFD92B2B;
                case RmPenColor.GRAY_OVERLAP: return 0xFF7F7F7F;
                case RmPenColor.HIGHLIGHT: return 0xFFFFED75;
                case RmPenColor.GREEN_2: return 0xFFA9FA5C;
                case RmPenColor.CYAN: return 0xFF3DD5F0;
                case RmPenColor.MAGENTA: return 0xFFE15BF0;
                case RmPenColor.YELLOW_2: return 0xFFFFF27A;
                default: return 0xFF000000;
            }
        }
    }

    /**
     * Typed text on a page (Type Folio / on-screen keyboard). Position is in the same
     * shifted reMarkable pixel space as PageInk.
     */
    public class PageText
    {
        public double X { get; set; }
        public double Y { get; set; }
        public double Width { get; set; }
        public List<TextParagraph> Paragraphs { get; } = new List<TextParagraph>();

        public bool IsEmpty
        {
            get { return Paragraphs.All(p => string.IsNullOrWhiteSpace(p.PlainText)); }
        }
    }

    public class TextParagraph
    {
        public ParagraphStyle Style { get; set; } = ParagraphStyle.PLAIN;
        public List<TextSpan> Spans { get; } = new List<TextSpan>();

        public string PlainText
        {
            get { return string.Concat(Spans.Select(s => s.Text)); }
        }
    }

    public class TextSpan
    {
        public string Text { get; set; } = "";
        public bool Bold { get; set; }
        public bool Italic { get; set; }
    }
}
