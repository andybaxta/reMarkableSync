using RemarkableSync.document;
using RemarkableSync.MyScript;
using System;
using System.Drawing;

namespace RemarkableSync
{
    public interface IRmPageBinary
    {
        Bitmap GetBitmap();

        Tuple<StrokeGroup, BoundingBox> GetMyScriptFormat();

        /** Handwriting as vector strokes, for native OneNote ink. */
        PageInk GetInk();

        /** Typed text on the page, or null if there is none. */
        PageText GetTypedText();
    }
}
