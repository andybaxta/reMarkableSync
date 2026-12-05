using RemarkableSync.document.v6.SceneItems;
using System.Collections.Generic;
using System.Linq;

namespace RemarkableSync.document.v6
{
    /**
     * Turns a v6 RootText CRDT into ordered paragraphs with bold/italic spans.
     * Port of rmscene text.TextDocument.from_scene_item.
     */
    internal static class TextDocumentBuilder
    {
        private const int FormatBoldOn = 1;
        private const int FormatBoldOff = 2;
        private const int FormatItalicOn = 3;
        private const int FormatItalicOff = 4;

        public static PageText Build(RmText text, double xShift, double yShift)
        {
            var page = new PageText
            {
                X = text.pos_x + xShift,
                Y = text.pos_y + yShift,
                Width = text.width
            };

            var charItems = new CrdtSequence<RmTextValue>(ExpandItems(text.items.GetSequenceItems()));
            var keys = new Queue<CrdtId>(charItems.GetKeys());

            bool bold = false;
            bool italic = false;

            while (keys.Count > 0)
            {
                CrdtId startId = CrdtId.EndMarker;
                var first = charItems.GetItem(keys.Peek());
                if (!first.Format.HasValue && first.Text == "\n")
                {
                    startId = keys.Dequeue();
                }

                var paragraph = new TextParagraph();
                if (text.styles.TryGetValue(startId, out var style))
                {
                    paragraph.Style = style.value;
                }

                while (keys.Count > 0)
                {
                    var value = charItems.GetItem(keys.Peek());
                    if (value.Format.HasValue)
                    {
                        switch (value.Format.Value)
                        {
                            case FormatBoldOn: bold = true; break;
                            case FormatBoldOff: bold = false; break;
                            case FormatItalicOn: italic = true; break;
                            case FormatItalicOff: italic = false; break;
                        }
                    }
                    else if (value.Text == "\n")
                    {
                        break; // end of paragraph; the newline starts the next one
                    }
                    else if (value.Text.Length > 0)
                    {
                        var last = paragraph.Spans.LastOrDefault();
                        if (last == null || last.Bold != bold || last.Italic != italic)
                        {
                            last = new TextSpan { Bold = bold, Italic = italic };
                            paragraph.Spans.Add(last);
                        }
                        last.Text += value.Text;
                    }
                    keys.Dequeue();
                }

                page.Paragraphs.Add(paragraph);
            }

            return page;
        }

        /**
         * Text items carry a run of characters under the id of the first one; later
         * characters have implicit sequential ids. Expand to one item per character so
         * the CRDT ordering and paragraph-style lookups line up.
         */
        private static IEnumerable<CrdtSequenceItem<RmTextValue>> ExpandItems(IEnumerable<CrdtSequenceItem<RmTextValue>> items)
        {
            foreach (var item in items)
            {
                List<string> chars;
                int deletedLength;
                if (item.deleted_length > 0)
                {
                    chars = Enumerable.Repeat("", item.deleted_length).ToList();
                    deletedLength = 1;
                }
                else if (item.value != null && item.value.Format.HasValue)
                {
                    yield return item;
                    continue;
                }
                else
                {
                    chars = SplitCodePoints(item.value?.Text ?? "");
                    deletedLength = 0;
                }

                if (chars.Count == 0)
                {
                    continue;
                }

                CrdtId itemId = item.item_id;
                CrdtId leftId = item.left_id;
                for (int i = 0; i < chars.Count - 1; i++)
                {
                    var rightId = new CrdtId(itemId.part1, itemId.part2 + 1);
                    yield return new CrdtSequenceItem<RmTextValue>(itemId, leftId, rightId, deletedLength, new RmTextValue { Text = chars[i] });
                    leftId = itemId;
                    itemId = rightId;
                }
                yield return new CrdtSequenceItem<RmTextValue>(itemId, leftId, item.right_id, deletedLength, new RmTextValue { Text = chars[chars.Count - 1] });
            }
        }

        // Character ids count Unicode code points, so keep surrogate pairs together.
        private static List<string> SplitCodePoints(string s)
        {
            var result = new List<string>(s.Length);
            for (int i = 0; i < s.Length; i++)
            {
                if (char.IsHighSurrogate(s[i]) && i + 1 < s.Length && char.IsLowSurrogate(s[i + 1]))
                {
                    result.Add(s.Substring(i, 2));
                    i++;
                }
                else
                {
                    result.Add(s[i].ToString());
                }
            }
            return result;
        }
    }
}
