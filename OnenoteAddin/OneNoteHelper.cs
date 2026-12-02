using Microsoft.Office.Interop.OneNote;
using RemarkableSync.document;
using RemarkableSync.document.v6.SceneItems;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net;
using System.Text;
using System.Xml.Linq;

namespace RemarkableSync.OnenoteAddin
{
    public class OneNoteHelper
    {
        static readonly List<string> PageObjectNames = new List<string>()
        {
            "Outline",
            "Image",
            "InkDrawing",
            "InsertedFile",
            "MediaFile",
            "FutureObject"
        };

        static private int PageXOffset = 36;
        static private int PageYOffset = 86;
        static private int ImageGap = 50;
        static private string PositionElementName = "Position";
        static private string SizeElementName = "Size";

        private Application _application;
        private XNamespace _ns;
        private static readonly NLog.Logger Logger = NLog.LogManager.GetCurrentClassLogger();

        public OneNoteHelper(Application application)
        {
            _application = application;
            GetNamespace();
        }

        public string GetCurrentNotebookId()
        {
            try
            {
                string id = _application.Windows.CurrentWindow?.CurrentNotebookId;
                if (!string.IsNullOrEmpty(id))
                {
                    return id;
                }
            }
            catch (Exception err)
            {
                Logger.Debug($"Current window notebook lookup failed: {err.Message}");
            }

            string xmlHierarchy;
            _application.GetHierarchy(null, HierarchyScope.hsNotebooks, out xmlHierarchy, XMLSchema.xs2013);
            XDocument hierachyDocument = XDocument.Parse(xmlHierarchy);
            XNamespace ns = hierachyDocument.Root.Name.Namespace;
            var current = hierachyDocument.Descendants(ns + "Notebook")
                .FirstOrDefault(n => n.Attribute("isCurrentlyViewed")?.Value == "true");
            if (current == null)
            {
                Logger.Debug("No notebook found as current");
            }
            return current?.Attribute("ID")?.Value;
        }

        /**
         * The section the user is looking at. Asks the active OneNote window first (reliable),
         * then the hierarchy's isCurrentlyViewed flag, and finally falls back to the Quick Notes
         * (unfiled notes) section so an import never fails just because nothing is "current".
         */
        public string GetCurrentSectionId()
        {
            try
            {
                string id = _application.Windows.CurrentWindow?.CurrentSectionId;
                if (!string.IsNullOrEmpty(id))
                {
                    Logger.Debug("Using section from current OneNote window");
                    return id;
                }
            }
            catch (Exception err)
            {
                Logger.Debug($"Current window section lookup failed: {err.Message}");
            }

            try
            {
                string xmlHierarchy;
                _application.GetHierarchy(null, HierarchyScope.hsSections, out xmlHierarchy, XMLSchema.xs2013);
                XDocument hierachyDocument = XDocument.Parse(xmlHierarchy);
                XNamespace ns = hierachyDocument.Root.Name.Namespace;
                var current = hierachyDocument.Descendants(ns + "Section")
                    .FirstOrDefault(s => s.Attribute("isCurrentlyViewed")?.Value == "true");
                if (current != null)
                {
                    Logger.Debug("Using section flagged as currently viewed");
                    return current.Attribute("ID")?.Value;
                }
            }
            catch (Exception err)
            {
                Logger.Debug($"Hierarchy section lookup failed: {err.Message}");
            }

            try
            {
                string unfiledPath;
                _application.GetSpecialLocation(SpecialLocation.slUnfiledNotesSection, out unfiledPath);
                string unfiledId;
                _application.OpenHierarchy(unfiledPath, null, out unfiledId, CreateFileType.cftSection);
                Logger.Debug("No current section; using Quick Notes");
                return unfiledId;
            }
            catch (Exception err)
            {
                Logger.Error($"Could not find any section to import into: {err.Message}");
                return null;
            }
        }

        public string CreatePage(string sectionId, string pageName)
        {
            // Create the new page
            string pageId;
            _application.CreateNewPage(sectionId, out pageId, NewPageStyle.npsBlankPageWithTitle);

            string xml;
            _application.GetPageContent(pageId, out xml, PageInfo.piAll, XMLSchema.xs2013);
            var doc = XDocument.Parse(xml);
            var title = doc.Descendants(doc.Root.Name.Namespace + "T").First();
            title.Value = pageName;

            // Update the page
            _application.UpdatePageContent(doc.ToString(), DateTime.MinValue, XMLSchema.xs2013);
            return pageId;
        }

        public void AddPageContent(string pageId, string content)
        {
            string xml;
            _application.GetPageContent(pageId, out xml, PageInfo.piAll, XMLSchema.xs2013);
            var doc = XDocument.Parse(xml);
            var ns = doc.Root.Name.Namespace;

            var contentLines = content.Split('\n').ToList();
            XElement newOutline = new XElement(ns + "Outline");
            XElement oeChildren = new XElement(ns + "OEChildren");

            foreach (string contentLine in contentLines)
            {
                XElement oe = new XElement(ns + "OE");
                XElement t = new XElement(ns + "T");
                t.Add(new XCData(contentLine));
                oe.Add(t);
                oeChildren.Add(oe);
            }

            newOutline.Add(oeChildren);
            doc.Root.Add(newOutline);

            // Update the page
            _application.UpdatePageContent(doc.ToString(), DateTime.MinValue, XMLSchema.xs2013);
        }

        public void AppendPageImages(string pageId, List<Bitmap> images, double zoom = 1.0)
        {
            string xml;
            _application.GetPageContent(pageId, out xml, PageInfo.piAll, XMLSchema.xs2013);
            var pageDoc = XDocument.Parse(xml);

            int yPos = GetBottomContentYPos(pageDoc);

            foreach (var image in images)
            {
                yPos = AppendImage(pageDoc, image, zoom, yPos) + ImageGap;
            }

            _application.UpdatePageContent(pageDoc.ToString(), DateTime.MinValue, XMLSchema.xs2013);
        }

        public void AppendPageImage(string pageId, Bitmap image, double zoom = 1.0)
        {
            string xml;
            _application.GetPageContent(pageId, out xml, PageInfo.piAll, XMLSchema.xs2013);
            var pageDoc = XDocument.Parse(xml);

            int yPos = GetBottomContentYPos(pageDoc);
            AppendImage(pageDoc, image, zoom, yPos);

            _application.UpdatePageContent(pageDoc.ToString(), DateTime.MinValue, XMLSchema.xs2013);
        }

        /**
         * Adds one reMarkable page as native OneNote ink, with any typed text placed where it
         * sits on the tablet. Strokes and text share one coordinate space, so they line up.
         * If OneNote refuses the ink, the page is added as an image instead so nothing is lost.
         *
         * zoom: OneNote points per reMarkable pixel.
         * Returns false if the ink was rejected and the image fallback was used.
         */
        public bool AppendPageInk(string pageId, PageInk ink, PageText text, double zoom, Func<Bitmap> fallbackImage)
        {
            string xml;
            _application.GetPageContent(pageId, out xml, PageInfo.piAll, XMLSchema.xs2013);
            var pageDoc = XDocument.Parse(xml);
            var ns = pageDoc.Root.Name.Namespace;
            int yOrigin = GetBottomContentYPos(pageDoc);
            if (yOrigin > PageYOffset)
            {
                yOrigin += ImageGap; // separate successive reMarkable pages
            }

            var added = new List<XElement>();
            double bottom = yOrigin;
            bool hasText = text != null && !text.IsEmpty;
            InkSerializer.InkDrawingData drawing = InkSerializer.Build(ink, zoom);

            // Ink and text share the tablet's coordinates, which can go negative (writing above
            // the top edge, or left of it on wide pages). Shift both by the same amount so the
            // topmost/leftmost item starts at the origin and the layout is preserved.
            double minX = 0, minY = 0;
            if (drawing != null)
            {
                minX = Math.Min(minX, drawing.X);
                minY = Math.Min(minY, drawing.Y);
            }
            if (hasText)
            {
                minX = Math.Min(minX, text.X * zoom);
                minY = Math.Min(minY, text.Y * zoom);
            }
            double originX = PageXOffset - minX;
            double originY = yOrigin - minY;

            if (hasText)
            {
                double width = Math.Max(text.Width * zoom, 200);
                double x = originX + text.X * zoom;
                double y = originY + text.Y * zoom;
                added.Add(BuildTextOutline(ns, text, x, y, width));
                bottom = Math.Max(bottom, y + EstimateTextHeight(text, width));
            }

            if (drawing != null)
            {
                XElement inkEl = new XElement(ns + "InkDrawing",
                    new XElement(ns + "Position",
                        new XAttribute("x", Fmt(originX + drawing.X)),
                        new XAttribute("y", Fmt(originY + drawing.Y))),
                    new XElement(ns + "Size",
                        new XAttribute("width", Fmt(drawing.Width)),
                        new XAttribute("height", Fmt(drawing.Height))),
                    new XElement(ns + "Data", Convert.ToBase64String(drawing.Isf)));
                added.Add(inkEl);
                bottom = Math.Max(bottom, originY + drawing.Y + drawing.Height);
                Logger.Debug($"Ink drawing: {drawing.StrokeCount} strokes, {drawing.Isf.Length} bytes ISF, {drawing.Width:F0}x{drawing.Height:F0}pt");
            }

            if (added.Count == 0)
            {
                return true;
            }

            foreach (var el in added)
            {
                pageDoc.Root.Add(el);
            }

            try
            {
                _application.UpdatePageContent(pageDoc.ToString(), DateTime.MinValue, XMLSchema.xs2013);
                return true;
            }
            catch (Exception err)
            {
                if (drawing == null || fallbackImage == null)
                {
                    throw;
                }
                Logger.Error($"OneNote rejected the ink drawing ({err.Message}); falling back to an image.");
            }

            // Fallback: same page content, image instead of ink
            _application.GetPageContent(pageId, out xml, PageInfo.piAll, XMLSchema.xs2013);
            pageDoc = XDocument.Parse(xml);
            int yPos = GetBottomContentYPos(pageDoc);
            if (text != null && !text.IsEmpty)
            {
                pageDoc.Root.Add(BuildTextOutline(ns, text, PageXOffset, yPos, Math.Max(text.Width * zoom, 200)));
                yPos += (int)Math.Ceiling(EstimateTextHeight(text, Math.Max(text.Width * zoom, 200))) + ImageGap;
            }
            using (Bitmap image = fallbackImage())
            {
                AppendImage(pageDoc, image, zoom, yPos);
            }
            _application.UpdatePageContent(pageDoc.ToString(), DateTime.MinValue, XMLSchema.xs2013);
            return false;
        }

        /**
         * Appends typed text below the existing page content (used by the text and image modes,
         * where there is no ink to line it up with).
         */
        public void AppendTypedText(string pageId, PageText text)
        {
            if (text == null || text.IsEmpty)
            {
                return;
            }
            string xml;
            _application.GetPageContent(pageId, out xml, PageInfo.piAll, XMLSchema.xs2013);
            var pageDoc = XDocument.Parse(xml);
            var ns = pageDoc.Root.Name.Namespace;
            // If everything on the page so far is auto-placed (MyScript text outlines), let
            // OneNote flow this outline too; otherwise put it below the positioned content.
            bool anyPositioned = pageDoc.Root.Elements()
                .Where(el => PageObjectNames.Contains(el.Name.LocalName))
                .Any(el => el.Element(ns + PositionElementName) != null);
            XElement outline = BuildTextOutline(ns, text, PageXOffset, GetBottomContentYPos(pageDoc) + 10, 480);
            if (!anyPositioned)
            {
                outline.Element(ns + PositionElementName)?.Remove();
                outline.Element(ns + SizeElementName)?.Remove();
            }
            pageDoc.Root.Add(outline);
            _application.UpdatePageContent(pageDoc.ToString(), DateTime.MinValue, XMLSchema.xs2013);
        }

        private const double BodyFontSize = 11.0;
        private const double HeadingFontSize = 16.0;

        private XElement BuildTextOutline(XNamespace ns, PageText text, double x, double y, double width)
        {
            XElement oeChildren = new XElement(ns + "OEChildren");
            XElement lastTopLevel = null;

            foreach (TextParagraph paragraph in text.Paragraphs)
            {
                XElement oe = new XElement(ns + "OE");
                bool bullet = paragraph.Style == ParagraphStyle.BULLET || paragraph.Style == ParagraphStyle.BULLET2;
                if (bullet)
                {
                    // List must precede T in the OE content model
                    oe.Add(new XElement(ns + "List",
                        new XElement(ns + "Bullet",
                            new XAttribute("bullet", paragraph.Style == ParagraphStyle.BULLET2 ? "3" : "2"),
                            new XAttribute("fontSize", Fmt(BodyFontSize)))));
                }
                oe.Add(new XElement(ns + "T", new XCData(ParagraphHtml(paragraph))));

                if (paragraph.Style == ParagraphStyle.BULLET2 && lastTopLevel != null)
                {
                    XElement children = lastTopLevel.Element(ns + "OEChildren");
                    if (children == null)
                    {
                        children = new XElement(ns + "OEChildren");
                        lastTopLevel.Add(children);
                    }
                    children.Add(oe);
                }
                else
                {
                    oeChildren.Add(oe);
                    lastTopLevel = oe;
                }
            }

            return new XElement(ns + "Outline",
                new XElement(ns + "Position", new XAttribute("x", Fmt(x)), new XAttribute("y", Fmt(y))),
                new XElement(ns + "Size",
                    new XAttribute("width", Fmt(width)),
                    new XAttribute("height", Fmt(EstimateTextHeight(text, width))),
                    new XAttribute("isSetByUser", "true")),
                oeChildren);
        }

        private static string ParagraphHtml(TextParagraph paragraph)
        {
            var sb = new StringBuilder();
            switch (paragraph.Style)
            {
                case ParagraphStyle.CHECKBOX:
                    sb.Append("\u2610 ");
                    break;
                case ParagraphStyle.CHECKBOX_CHECKED:
                    sb.Append("\u2611 ");
                    break;
            }

            bool heading = paragraph.Style == ParagraphStyle.HEADING;
            bool boldLine = paragraph.Style == ParagraphStyle.BOLD;
            foreach (TextSpan span in paragraph.Spans)
            {
                var styles = new List<string>();
                if (span.Bold || heading || boldLine) styles.Add("font-weight:bold");
                if (span.Italic) styles.Add("font-style:italic");
                if (heading) styles.Add($"font-size:{Fmt(HeadingFontSize)}pt");
                string encoded = WebUtility.HtmlEncode(span.Text);
                if (styles.Count > 0)
                {
                    sb.Append($"<span style='{string.Join(";", styles)}'>{encoded}</span>");
                }
                else
                {
                    sb.Append(encoded);
                }
            }
            return sb.ToString();
        }

        private static double EstimateTextHeight(PageText text, double width)
        {
            double height = 0;
            foreach (TextParagraph paragraph in text.Paragraphs)
            {
                double size = paragraph.Style == ParagraphStyle.HEADING ? HeadingFontSize : BodyFontSize;
                double charsPerLine = Math.Max(10, width / (size * 0.5));
                int lines = Math.Max(1, (int)Math.Ceiling(paragraph.PlainText.Length / charsPerLine));
                height += lines * size * 1.4;
            }
            return Math.Max(height, BodyFontSize * 1.4);
        }

        private static string Fmt(double value)
        {
            return value.ToString("0.##", CultureInfo.InvariantCulture);
        }

        private int AppendImage(XDocument pageDoc, Bitmap bitmap, double zoom, int yPos)
        {
            int height = (int)Math.Round(bitmap.Height * zoom);
            int width = (int)Math.Round(bitmap.Width * zoom);

            var ns = pageDoc.Root.Name.Namespace;
            XElement imageEl = new XElement(ns + "Image");

            XElement positionEl = new XElement(ns + "Position");
            positionEl.Add(new XAttribute("x", PageXOffset));
            positionEl.Add(new XAttribute("y", yPos));

            XElement sizeEl = new XElement(ns + "Size");
            sizeEl.Add(new XAttribute("width", width));
            sizeEl.Add(new XAttribute("height", height));

            XElement dataEl = new XElement(ns + "Data");
            MemoryStream stream = new MemoryStream();
            bitmap.Save(stream, ImageFormat.Png);
            dataEl.Value = Convert.ToBase64String(stream.ToArray());

            imageEl.Add(positionEl);
            imageEl.Add(sizeEl);
            imageEl.Add(dataEl);

            pageDoc.Root.Add(imageEl);
            return (yPos + height);
        }

        // ------------------------------------------------------------------
        // Sync support
        // ------------------------------------------------------------------

        public class SectionInfo
        {
            public string Id { get; set; }
            public string Name { get; set; }
            /** "Notebook › Group › Section" */
            public string Path { get; set; }
            public override string ToString() { return Path; }
        }

        public string GetCurrentPageId()
        {
            try
            {
                return _application.Windows.CurrentWindow?.CurrentPageId;
            }
            catch (Exception err)
            {
                Logger.Debug($"Current page lookup failed: {err.Message}");
                return null;
            }
        }

        public bool PageExists(string pageId)
        {
            if (string.IsNullOrEmpty(pageId))
            {
                return false;
            }
            try
            {
                string xml;
                _application.GetPageContent(pageId, out xml, PageInfo.piBasic, XMLSchema.xs2013);
                var doc = XDocument.Parse(xml);
                return doc.Root.Attribute("isInRecycleBin")?.Value != "true";
            }
            catch (Exception)
            {
                return false;
            }
        }

        /** objectIDs of the page-level objects (outlines, images, ink) currently on the page. */
        public HashSet<string> GetPageObjectIds(string pageId)
        {
            string xml;
            _application.GetPageContent(pageId, out xml, PageInfo.piBasic, XMLSchema.xs2013);
            var doc = XDocument.Parse(xml);
            return new HashSet<string>(doc.Root.Elements()
                .Where(el => PageObjectNames.Contains(el.Name.LocalName))
                .Select(el => el.Attribute("objectID")?.Value)
                .Where(id => !string.IsNullOrEmpty(id)));
        }

        public void DeletePageObjects(string pageId, IEnumerable<string> objectIds)
        {
            foreach (string objectId in objectIds)
            {
                try
                {
                    _application.DeletePageContent(pageId, objectId);
                }
                catch (Exception err)
                {
                    // Already removed by the user: nothing to do.
                    Logger.Debug($"Could not delete object {objectId}: {err.Message}");
                }
            }
        }

        public string GetPageTitle(string pageId)
        {
            string xml;
            _application.GetPageContent(pageId, out xml, PageInfo.piBasic, XMLSchema.xs2013);
            var doc = XDocument.Parse(xml);
            return doc.Root.Attribute("name")?.Value ?? "";
        }

        public void SetPageTitle(string pageId, string title)
        {
            string xml;
            _application.GetPageContent(pageId, out xml, PageInfo.piBasic, XMLSchema.xs2013);
            var doc = XDocument.Parse(xml);
            var t = doc.Descendants(doc.Root.Name.Namespace + "T").FirstOrDefault();
            if (t == null || t.Value == title)
            {
                return;
            }
            t.ReplaceNodes(new XCData(title));
            _application.UpdatePageContent(doc.ToString(), DateTime.MinValue, XMLSchema.xs2013);
        }

        /** Every section in every open notebook (excluding recycle bins), with a readable path. */
        public List<SectionInfo> GetSections()
        {
            string xml;
            _application.GetHierarchy(null, HierarchyScope.hsSections, out xml, XMLSchema.xs2013);
            var doc = XDocument.Parse(xml);
            var ns = doc.Root.Name.Namespace;
            var result = new List<SectionInfo>();

            void Walk(XElement node, string prefix)
            {
                foreach (var child in node.Elements())
                {
                    string name = child.Attribute("name")?.Value ?? "";
                    if (child.Name == ns + "SectionGroup")
                    {
                        if (child.Attribute("isRecycleBin")?.Value == "true")
                        {
                            continue;
                        }
                        Walk(child, prefix + name + " › ");
                    }
                    else if (child.Name == ns + "Section")
                    {
                        if (child.Attribute("isInRecycleBin")?.Value == "true" || child.Attribute("locked")?.Value == "true")
                        {
                            continue;
                        }
                        result.Add(new SectionInfo { Id = child.Attribute("ID")?.Value, Name = name, Path = prefix + name });
                    }
                }
            }

            foreach (var notebook in doc.Root.Elements(ns + "Notebook"))
            {
                Walk(notebook, (notebook.Attribute("nickname")?.Value ?? notebook.Attribute("name")?.Value ?? "") + " › ");
            }
            return result;
        }

        /** Exports a page or section to PDF. */
        public void PublishPdf(string hierarchyId, string targetPath)
        {
            if (File.Exists(targetPath))
            {
                File.Delete(targetPath);
            }
            _application.Publish(hierarchyId, targetPath, PublishFormat.pfPDF, "");
        }

        public void NavigateTo(string pageId)
        {
            try
            {
                _application.NavigateTo(pageId);
            }
            catch (Exception err)
            {
                Logger.Debug($"NavigateTo failed: {err.Message}");
            }
        }

        private void GetNamespace()
        {
            string xml;
            _application.GetHierarchy(null, HierarchyScope.hsNotebooks, out xml);

            var doc = XDocument.Parse(xml);
            _ns = doc.Root.Name.Namespace;
        }

        private int GetBottomContentYPos(XDocument pageDoc)
        {
            var ns = pageDoc.Root.Name.Namespace;
            int lowestYPos = PageYOffset;

            foreach (var child in pageDoc.Root.Elements())
            {
                var posEl = child.Element(ns + PositionElementName);
                var sizeEl = child.Element(ns + SizeElementName);
                if (posEl == null || sizeEl == null)
                {
                    continue;
                }

                try
                {
                    int yPos = 0;
                    int height = 0;
                    string yAttribValue = posEl.Attribute("y")?.Value;
                    if (yAttribValue != null)
                    {
                        yPos = (int)double.Parse(yAttribValue, CultureInfo.InvariantCulture);
                    }
                    string heightAttribValue = sizeEl.Attribute("height")?.Value;
                    if (heightAttribValue != null)
                    {
                        height = (int)double.Parse(heightAttribValue, CultureInfo.InvariantCulture);
                    }

                    lowestYPos = Math.Max(lowestYPos, (yPos + height));
                }
                catch (Exception err)
                {
                    Logger.Error($"error: {err.Message}");
                    continue;
                }
            }
            return lowestYPos;
        }
    }
}
