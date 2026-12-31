using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;

namespace TrioBridge
{
// The whole document through Word's object model. What is done is worked out by the page
// (src/agent/doc): here each step is only carried out, as offline/mac/document-mac.js does it.
//
// Word counts places in characters from the beginning of the text. The end of a cell is one of
// them, though it reads as two. What a tracked change deletes is still there, and the code of a
// field takes room that nobody sees. So the text of a paragraph and the places of its characters
// are worked out together, and a step is only done where both are certain.
internal partial class Office
{
    const string NoDocument = "请先在 Word 中打开一个文档。";
    const string OtherDocument = "当前是另一个文档，没有改动。请回到原来的文档再试。";
    const string ParagraphChanged = "这段文字已经变了，没有改动。";
    const string HasObjects = "这些文字中间有脚注、图片或域，没有改动。";
    const string DocumentLocked = "文档不能编辑。请先允许编辑，再试一次。";
    const string WordRefused = "Word 没有接受这项改动。";
    const string WordBusy = "Word 里开着一个对话框。请先关闭它，再试一次。";

    static object WholeDocument(dynamic app, Dictionary<string, object> q, string op, bool inside)
    {
        try
        {
            if (I(app.Documents.Count) == 0)
            {
                bool isProtected = false;
                try { isProtected = I(app.ProtectedViewWindows.Count) > 0; }
                catch (Exception) { }
                Check(false, isProtected ? DocumentLocked : NoDocument);
            }
            dynamic doc = app.ActiveDocument;
            string key = S(doc.FullName);
            int seconds = inside ? SecondsInside : SecondsOutside;
            if (op == "document")
            {
                var open = new List<string>();
                foreach (dynamic one in app.Documents) open.Add(S(one.FullName));
                var read = new WordPage(app, doc, false, seconds).Read(I(Get(q, "from") ?? 0));
                read["guard"] = key;
                read["open"] = open;
                return read;
            }
            if (S(q["guard"]) != key) return new { replies = new object[0], failed = OtherDocument };
            return new WordPage(app, doc, (bool)q["track"], seconds).CarryOut(A(q["steps"]).Select(D).ToList());
        }
        catch (COMException error)
        {
            throw new InvalidOperationException(DocumentRefusal(error));
        }
    }
    static string DocumentRefusal(Exception error)
    {
        if (error is InvalidOperationException && !(error is Microsoft.CSharp.RuntimeBinder.RuntimeBinderException))
            return error.Message;
        var com = error as COMException;
        if (com != null && ((uint)com.ErrorCode == 0x80010001 || (uint)com.ErrorCode == 0x8001010A)) return WordBusy;
        return WordRefused;
    }

    // From one place to another.
    class Place
    {
        public int Start, End;
        public Place(int start, int end)
        {
            Start = start;
            End = end;
        }
        public bool Has(int place)
        {
            return place >= Start && place < End;
        }
        public bool Meets(Place other)
        {
            return Start < other.End && End > other.Start;
        }
    }
    class WordChange : Place
    {
        public string Kind;
        public WordChange(string kind, int start, int end) : base(start, end)
        {
            Kind = kind;
        }
    }
    class WordCell : Place
    {
        public WordTable Table;
        public int Row, Column;
        public WordCell(int row, int column, int start, int end) : base(start, end)
        {
            Row = row;
            Column = column;
        }
    }
    class WordTable : Place
    {
        // By which number Word has it, and the number and the rows it is seen with.
        public int Index, Number, Columns;
        public List<WordCell> Cells = new List<WordCell>();
        public List<int> Rows = new List<int>();
        public HashSet<int> Gone = new HashSet<int>();
        public WordTable(int index, int start, int end) : base(start, end)
        {
            Index = index;
        }
    }
    class WordParagraph : Place
    {
        public int Index;
        public string Raw, Text = "";
        public bool Known = true, Gone, Hidden, EndsRow, Stale;
        public WordCell Cell;
        // Where its characters are, unless they follow each other from its start.
        public List<int> Places;
        public List<int> Objects = new List<int>();
        public WordParagraph(int index, int start, int end, string raw) : base(start, end)
        {
            Index = index;
            Raw = raw;
        }
        public int At(int offset)
        {
            return Places == null ? Start + offset : Places[offset];
        }
    }
    class WordText
    {
        public List<WordParagraph> List = new List<WordParagraph>(), Seen = new List<WordParagraph>();
        public List<WordTable> Tables = new List<WordTable>(), Shown = new List<WordTable>();
        public List<WordChange> Changes = new List<WordChange>();
    }
    // Where something new is written.
    class WordSpot
    {
        public int Start;
        public bool IsBefore, IsEmpty, IsEnd;
    }
    class WordNote
    {
        public string Id, On, Text, Author;
        public int At;
        public bool Resolved;
        public List<object> Replies = new List<object>();
        public dynamic Comment;
    }

    // One request to Word, with what is known of the text by now.
    class WordPage
    {
        // What Word says is dynamic, so these are looked for when they are called, and there .NET
        // Framework only looks in this class itself.
        static int I(object value) { return Office.I(value); }
        static string S(object value) { return Office.S(value); }
        static object[] A(object value) { return Office.A(value); }
        static Dictionary<string, object> D(object value) { return Office.D(value); }
        static void Check(bool ok, string message) { Office.Check(ok, message); }
        const int Mixed = 9999999;
        const int Main = 1;
        static readonly Dictionary<string, int> Styles = NamedStyles();
        static Dictionary<string, int> NamedStyles()
        {
            var all = new Dictionary<string, int> {
                { "normal", -1 }, { "title", -63 }, { "subtitle", -75 }, { "quote", -181 },
                { "caption", -35 }, { "list bullet", -49 }, { "list number", -50 }
            };
            for (int level = 1; level <= 9; level++) all["heading " + level] = -1 - level;
            return all;
        }
        static readonly string[] Reads = { "tracked", "select" };
        static readonly int[] Added = { 1, 15, 16 }, Deleted = { 2, 14, 17 };
        static readonly string[] Lights = {
            "none", "none", "blue", "turquoise", "green", "pink", "red", "yellow", "none",
            "blue", "turquoise", "green", "pink", "red", "yellow", "gray", "gray"
        };
        static readonly Dictionary<string, int> Pens = new Dictionary<string, int> {
            { "none", 0 }, { "blue", 2 }, { "turquoise", 3 }, { "green", 4 }, { "pink", 5 },
            { "red", 6 }, { "yellow", 7 }, { "gray", 16 }
        };
        static readonly string[] Aligns = { "left", "center", "right", "justify" };

        readonly dynamic app, doc;
        readonly bool track;
        readonly int seconds;
        readonly Stopwatch clock = Stopwatch.StartNew();
        WordText text;
        Dictionary<string, string> styles;

        public WordPage(dynamic app, dynamic doc, bool track, int seconds)
        {
            this.app = app;
            this.doc = doc;
            this.track = track;
            this.seconds = seconds;
        }
        static T Try<T>(Func<T> read, T otherwise)
        {
            try
            {
                return read();
            }
            catch (Exception)
            {
                return otherwise;
            }
        }
        static void Try(Action act)
        {
            try
            {
                act();
            }
            catch (Exception) { }
        }
        static T Refuse<T>(string why)
        {
            throw new InvalidOperationException(why);
        }
        dynamic Range(int start, int end)
        {
            return doc.Range(start, end);
        }

        // Carries steps out, one after the other, until one can't be, or its time is over.
        public object CarryOut(List<Dictionary<string, object>> steps)
        {
            var replies = new List<object>();
            string failed = null;
            bool writes = steps.Any(step => !Reads.Contains(S(step["do"])));
            if (writes && IsLocked()) return new { replies, failed = DocumentLocked };
            bool tracking = doc.TrackRevisions, updating = Try(() => (bool)app.ScreenUpdating, true);
            // Word takes blanks away beside what is deleted, where it is told to.
            bool smart = Try(() => (bool)app.Options.SmartCutPaste, false), undo = false;
            Try(() => { app.ScreenUpdating = false; });
            if (writes)
            {
                if (smart) Try(() => { app.Options.SmartCutPaste = false; });
                // All of it is one entry in Word's own Undo.
                undo = Try(() => { app.UndoRecord.StartCustomRecord("TrioBridge AI"); return true; }, false);
                if (tracking != track) doc.TrackRevisions = track;
            }
            try
            {
                foreach (var step in steps)
                {
                    if (replies.Count > 0 && clock.Elapsed.TotalSeconds > seconds) break;
                    try
                    {
                        replies.Add(Carry(step) ?? new Dictionary<string, object>());
                    }
                    catch (Exception error)
                    {
                        failed = DocumentRefusal(error);
                        break;
                    }
                }
            }
            finally
            {
                if (writes && tracking != track) Try(() => { doc.TrackRevisions = tracking; });
                if (undo) Try(() => { app.UndoRecord.EndCustomRecord(); });
                if (writes && smart) Try(() => { app.Options.SmartCutPaste = true; });
                Try(() => { app.ScreenUpdating = updating; });
            }
            return new { replies, failed };
        }
        bool IsLocked()
        {
            int protection = Try(() => I(doc.ProtectionType), -1);
            return Try(() => (bool)doc.ReadOnly, false) || (protection != -1 && protection != 0);
        }

        // What there is.

        static string KindOf(int type)
        {
            return Added.Contains(type) ? "added" : Deleted.Contains(type) ? "deleted" : "looks";
        }
        // The tracked changes in a range, in order.
        static List<WordChange> ChangesIn(dynamic range)
        {
            var found = new List<WordChange>();
            foreach (dynamic one in range.Revisions)
                // Some, such as another look of a style, are nowhere in the text.
                Try(() =>
                {
                    dynamic own = one.Range;
                    found.Add(new WordChange(KindOf(I(one.Type)), I(own.Start), I(own.End)));
                });
            return found;
        }
        static List<Place> DeletedOf(IEnumerable<WordChange> changes)
        {
            return changes.Where(one => one.Kind == "deleted").Cast<Place>().ToList();
        }
        static bool IsIn(int place, List<Place> all)
        {
            return all.Any(one => one.Has(place));
        }
        // What nobody sees and has places all the same: the code of a field with the signs around it,
        // and the two ends of a content control.
        static List<Place> CodesIn(dynamic range)
        {
            var hidden = new List<Place>();
            foreach (dynamic one in range.Fields)
                Try(() =>
                {
                    dynamic code = one.Code;
                    int start = I(code.Start) - 1, end = I(code.End);
                    try
                    {
                        dynamic result = one.Result;
                        int from = I(result.Start), to = I(result.End);
                        hidden.Add(new Place(start, from));
                        hidden.Add(new Place(to, to + 1));
                    }
                    catch (Exception)
                    {
                        // Some, such as the entries of an index, have nothing to show.
                        hidden.Add(new Place(start, end + 1));
                    }
                });
            Try(() =>
            {
                foreach (dynamic one in range.ContentControls)
                {
                    dynamic own = one.Range;
                    int start = I(own.Start), end = I(own.End);
                    hidden.Add(new Place(start - 1, start));
                    hidden.Add(new Place(end, end + 1));
                }
            });
            return hidden;
        }
        // A picture in a line reads as a sign that anybody could have typed.
        static HashSet<int> PicturesIn(dynamic range)
        {
            var places = new HashSet<int>();
            Try(() =>
            {
                foreach (dynamic one in range.InlineShapes) places.Add(I(one.Range.Start));
            });
            return places;
        }
        // Signs that stand for a footnote, a break and the like, and the one that ends a comment.
        static bool IsSign(char one)
        {
            return one < 9 || one == 12 || (one > 13 && one < 32) || one == 0xfffc;
        }
        const char CommentSign = (char)5;

        // Works out what a paragraph reads and where each of its characters is.
        static void Settle(WordParagraph own, List<Place> gone, Func<List<Place>> codes, HashSet<int> pictures)
        {
            string said = Regex.Replace(own.Raw, "(?:\r\a|[\r\a\f])$", "");
            int start = own.Start, last = own.End - 1;
            own.Gone = IsIn(last, gone);
            own.Objects = new List<int>();
            own.Places = null;
            own.Known = true;
            bool isDeleted = gone.Any(own.Meets), hasPicture = pictures.Any(own.Has);
            if (said.Length == last - start && !isDeleted && !hasPicture && !said.Any(IsSign))
            {
                own.Text = said;
                return;
            }
            var all = Enumerable.Range(start, Math.Max(0, last - start)).ToList();
            var hidden = said.Length == all.Count ? new List<Place>() : codes();
            Func<List<int>, List<Place>, List<int>> without = (some, others) =>
                some.Where(place => !IsIn(place, others)).ToList();
            // Word may leave out what is deleted, or have it in the text.
            var places = new[] { all, without(all, gone), without(all, hidden), without(without(all, hidden), gone) }
                             .FirstOrDefault(some => some.Count == said.Length);
            if (places == null)
            {
                // Nobody can tell where its characters are: it can be read, and goes or stays as a whole.
                own.Known = false;
                own.Text = new string(said.Where(one => !IsSign(one)).ToArray());
                return;
            }
            var seen = new StringBuilder();
            own.Places = new List<int>();
            for (int i = 0; i < places.Count; i++)
            {
                if (IsIn(places[i], gone)) continue;
                if (IsSign(said[i]) || pictures.Contains(places[i]))
                {
                    if (said[i] != CommentSign) own.Objects.Add(places[i]);
                    continue;
                }
                own.Places.Add(places[i]);
                seen.Append(said[i]);
            }
            own.Objects.AddRange(all.Where(place => IsIn(place, hidden) && !IsIn(place, gone)));
            own.Text = seen.ToString();
        }

        // All paragraphs with one question, where every sign of the text has a place of its own.
        List<WordParagraph> AtOnce(Func<List<Place>> codes)
        {
            dynamic content = doc.Content;
            int end = I(content.End);
            string raw = S(content.Text);
            // The end of a cell reads as two signs.
            string signs = raw.Replace("\r\a", "\a");
            if (signs.Length == 0 || I(content.Start) != 0) return null;
            List<int> places = null;
            if (signs.Length != end)
            {
                var hidden = new bool[end + 1];
                foreach (var code in codes())
                    for (int place = Math.Max(0, code.Start); place < Math.Min(end, code.End); place++) hidden[place] = true;
                places = Enumerable.Range(0, end).Where(place => !hidden[place]).ToList();
                if (places.Count != signs.Length) return null;
            }
            var list = new List<WordParagraph>();
            int start = 0, from = 0;
            for (int i = 0; i < signs.Length; i++)
            {
                char sign = signs[i];
                if (sign != '\r' && sign != '\a' && sign != '\f') continue;
                int place = places == null ? i : places[i];
                // A break of a page is in a paragraph, and that of a section ends one.
                if (sign == '\f' && I(Range(place, place).Paragraphs[1].Range.End) != place + 1) continue;
                string own = signs.Substring(from, i - from) + (sign == '\a' ? "\r\a" : sign.ToString());
                list.Add(new WordParagraph(list.Count, start, place + 1, own));
                start = place + 1;
                from = i + 1;
            }
            return from == signs.Length && start == end ? list : null;
        }
        List<WordParagraph> OneByOne()
        {
            var list = new List<WordParagraph>();
            foreach (dynamic one in doc.Paragraphs)
            {
                dynamic own = one.Range;
                list.Add(new WordParagraph(list.Count, I(own.Start), I(own.End), S(own.Text) ?? ""));
            }
            return list;
        }
        // The cells of a table. One within a cell belongs to that cell.
        static void FindCells(WordTable table, dynamic own, List<WordParagraph> inside)
        {
            // Where no cells are merged, each row has as many ends as there are columns, and its own.
            var ends = inside.Where(one => one.Raw.EndsWith("\a")).Select(one => one.End).ToList();
            int rows = Try(() => I(own.Rows.Count), 0), columns = Try(() => I(own.Columns.Count), 0);
            if (Try(() => (bool)own.Uniform, false) && columns > 0 && ends.Count == rows * (columns + 1))
            {
                int start = table.Start;
                for (int i = 0; i < ends.Count; i++)
                {
                    int column = i % (columns + 1) + 1;
                    if (column <= columns) table.Cells.Add(new WordCell(i / (columns + 1) + 1, column, start, ends[i]));
                    start = ends[i];
                }
            }
            else
            {
                var all = new List<WordCell>();
                foreach (dynamic one in own.Range.Cells)
                {
                    dynamic range = one.Range;
                    all.Add(new WordCell(I(one.RowIndex), I(one.ColumnIndex), I(range.Start), I(range.End)));
                }
                table.Cells = all.Where(one => !all.Any(other => other != one && other.Start <= one.Start &&
                                                                 other.End >= one.End)).ToList();
            }
            foreach (var cell in table.Cells) cell.Table = table;
        }
        // The main text as it is by now: its paragraphs, in tables as well, and what of it is seen.
        WordText Now()
        {
            if (text != null) return text;
            var own = new WordText { Changes = ChangesIn(doc.Content) };
            var gone = DeletedOf(own.Changes);
            List<Place> known = null;
            Func<List<Place>> codes = () => known ?? (known = CodesIn(doc.Content));
            own.List = Try(() => AtOnce(codes), null) ?? OneByOne();
            HashSet<int> pictures = PicturesIn(doc.Content);
            foreach (var one in own.List) Settle(one, gone, codes, pictures);
            int index = 0;
            foreach (dynamic table in doc.Tables)
            {
                dynamic range = table.Range;
                var found = new WordTable(++index, I(range.Start), I(range.End));
                var inside = own.List.Where(one => found.Has(one.Start)).ToList();
                FindCells(found, table, inside);
                int next = 0;
                found.Cells.Sort((one, other) => one.Start.CompareTo(other.Start));
                foreach (var one in inside)
                {
                    while (next < found.Cells.Count && found.Cells[next].End <= one.Start) next++;
                    one.Cell = next < found.Cells.Count && found.Cells[next].Has(one.Start) ? found.Cells[next] : null;
                    one.EndsRow = one.Cell == null;
                }
                // A row is there as long as its end is, whatever is deleted in its cells.
                foreach (var row in found.Cells.GroupBy(cell => cell.Row))
                    // Its own mark comes right behind the last cell.
                    if (IsIn(row.Max(cell => cell.End), gone) || row.All(cell => IsIn(cell.End - 1, gone)))
                        found.Gone.Add(row.Key);
                own.Tables.Add(found);
            }
            foreach (var one in own.List)
                one.Hidden = one.EndsRow || (one.Cell != null && one.Cell.Table.Gone.Contains(one.Cell.Row)) ||
                             (one.Gone && one.Text.Length == 0);
            HideLast(own, gone);
            own.Seen = own.List.Where(one => !one.Hidden).ToList();
            Count(own);
            return text = own;
        }
        // The very last mark can't be deleted. Without words of its own it ends the paragraph before it
        // when the mark of that one is.
        static void HideLast(WordText own, List<Place> gone)
        {
            var last = own.List.LastOrDefault();
            if (last == null || last.Text.Length > 0 || last.Cell != null) return;
            var before = own.List.LastOrDefault(one => one != last && !one.Hidden);
            // Behind a table there is always a paragraph: its words are gone, and that is all that can be.
            bool isBehindTable = before != null && own.List.Skip(before.Index).Take(last.Index - before.Index)
                                                       .Any(one => one.EndsRow || one.Cell != null);
            bool isCut = gone.Any(new Place(last.Start, last.End - 1).Meets) && last.End - 1 > last.Start;
            last.Hidden = before != null && (isBehindTable ? isCut : before.Gone);
        }
        // Tables and rows as they are seen: one that is deleted isn't counted.
        static void Count(WordText own)
        {
            own.Shown = own.Tables.Where(table => table.Cells.Any(cell => !table.Gone.Contains(cell.Row))).ToList();
            int number = 0;
            foreach (var table in own.Shown)
            {
                table.Number = ++number;
                table.Rows = table.Cells.Select(cell => cell.Row).Distinct()
                                 .Where(row => !table.Gone.Contains(row)).ToList();
                table.Columns = table.Cells.Max(cell => cell.Column);
            }
        }
        void Forget()
        {
            text = null;
        }

        // What styles are called in the language of this Word.
        string KeyOf(string name)
        {
            if (styles == null)
            {
                styles = new Dictionary<string, string>();
                foreach (var one in Styles)
                {
                    string own = Try(() => S(doc.Styles[one.Value].NameLocal), "");
                    if (!string.IsNullOrEmpty(own)) styles[own] = one.Key;
                }
                for (int level = 1; level <= 9; level++)
                {
                    string own = Try(() => S(doc.Styles[-19 - level].NameLocal), "");
                    if (!string.IsNullOrEmpty(own)) styles[own] = "contents";
                }
            }
            string key;
            if (styles.TryGetValue(name, out key)) return key;
            return Regex.IsMatch(name, "^(?:TOC Heading|TOC 标题)$") ? "contents" : null;
        }
        // Word's styles for lists: List Bullet 2 is for the items below those of List Bullet.
        static readonly Regex Listed = new Regex("^(List (?:Bullet|Number)|列表项目符号|列表编号)(?: ?([2-5]))?$");
        static Match ListStyleOf(dynamic range)
        {
            return Listed.Match(Try(() => S(range.Paragraphs[1].Style.NameLocal), "") ?? "");
        }
        static Dictionary<string, object> ItemOf(dynamic range)
        {
            dynamic list = range.ListFormat;
            int type = Try(() => I(list.ListType), 0);
            // None, or a number within the words.
            if (type == 0 || type == 1) return null;
            string sign = Regex.Replace(Try(() => S(list.ListString), "") ?? "", "[\ue000-\uf8ff]", "•");
            bool isBullet = type == 2 || type == 6 || sign == "o" || !sign.Any(char.IsLetterOrDigit);
            int level = Math.Max(1, Try(() => I(list.ListLevelNumber), 1));
            Match style = level > 1 ? Match.Empty : ListStyleOf(range);
            if (style.Groups[2].Success) level = int.Parse(style.Groups[2].Value, CultureInfo.InvariantCulture);
            return new Dictionary<string, object> {
                { "depth", level - 1 }, { "ordered", !isBullet }, { "sign", sign.Length > 0 ? sign : "•" }
            };
        }
        static double Rounded(double value)
        {
            return Math.Round(value * 100) / 100;
        }
        static string Hex(int color)
        {
            return string.Format(CultureInfo.InvariantCulture, "#{0:X2}{1:X2}{2:X2}", color & 255, color >> 8 & 255,
                                 color >> 16 & 255);
        }
        static string ColorOf(dynamic font)
        {
            int color = I(font.Color);
            // Automatic is black on white. One of a theme says what it is in another place.
            if (color == -16777216) return "#000000";
            if (color >= 0 && color <= 0xffffff && color != Mixed) return Hex(color);
            if (color == Mixed) return null;
            int own = I(font.TextColor.RGB);
            return own >= 0 && own <= 0xffffff ? Hex(own) : null;
        }
        // What isn't the same for all of its words is left out.
        static Dictionary<string, object> LookOf(dynamic range, string text)
        {
            var look = new Dictionary<string, object>();
            dynamic font = range.Font, format = range.ParagraphFormat;
            Action<string, Func<int>> yes = (key, read) => Try(() =>
            {
                int value = read();
                if (value != Mixed) look[key] = value != 0;
            });
            yes("bold", () => I(font.Bold));
            yes("italic", () => I(font.Italic));
            yes("underline", () => I(font.Underline));
            yes("strike", () => I(font.StrikeThrough));
            string color = Try(() => ColorOf(font), null);
            if (color != null) look["color"] = color;
            Try(() =>
            {
                int light = I(range.HighlightColorIndex);
                if (light != Mixed) look["highlight"] = light > 0 && light < Lights.Length ? Lights[light] : "none";
            });
            Try(() =>
            {
                double size = Convert.ToDouble(font.Size, CultureInfo.InvariantCulture);
                if (size > 0 && size < Mixed) look["size"] = Rounded(size);
            });
            bool isHan = text.Count(IsHan) * 3 > text.Length;
            string name = isHan ? Try(() => S(font.NameFarEast), "") : "";
            if (string.IsNullOrEmpty(name)) name = Try(() => S(font.Name), "");
            if (!string.IsNullOrEmpty(name)) look["font"] = name;
            Try(() =>
            {
                int align = I(format.Alignment);
                if (align >= 0 && align < Aligns.Length) look["align"] = Aligns[align];
            });
            Action<string, Func<object>, double> points = (key, read, by) => Try(() =>
            {
                double value = Convert.ToDouble(read(), CultureInfo.InvariantCulture);
                if (Math.Abs(value) < Mixed) look[key] = Rounded(value / by);
            });
            points("before", () => format.SpaceBefore, 1);
            points("after", () => format.SpaceAfter, 1);
            // Twelve points are a single line.
            points("line", () => format.LineSpacing, 12);
            points("left", () => format.LeftIndent, 1);
            points("first", () => format.FirstLineIndent, 1);
            return look;
        }
        static bool IsHan(char one)
        {
            return one >= 0x3400 && one <= 0x9fff;
        }

        // The document from a paragraph on, as far as it gets, and where the next one begins.
        public Dictionary<string, object> Read(int from)
        {
            var own = Now();
            var paragraphs = new List<object>();
            int next = from;
            while (next < own.Seen.Count && (next == from || clock.Elapsed.TotalSeconds < seconds))
                paragraphs.Add(Told(own.Seen[next++], own));
            var info = from == 0 ? Besides(own) : new Dictionary<string, object>();
            info["paragraphs"] = paragraphs;
            return new Dictionary<string, object> {
                { "info", info }, { "next", next < own.Seen.Count ? (object)next : null }
            };
        }
        object Told(WordParagraph own, WordText all)
        {
            var told = new Dictionary<string, object>();
            // Without its end, which may look different.
            dynamic range = Range(own.Start, Math.Max(own.Start, own.End - 1)), paragraph = range.Paragraphs[1];
            string style = Try(() => S(paragraph.Style.NameLocal), "") ?? "";
            string key = KeyOf(style);
            told["text"] = own.Text;
            told["style"] = style;
            if (key != null) told["key"] = key;
            int level = key != null && key.StartsWith("heading ") ? I(key.Substring(8))
                        : key != null ? 0 : Try(() => I(paragraph.OutlineLevel), 10);
            if (level >= 1 && level <= 9) told["level"] = level;
            var item = ItemOf(range);
            if (item != null) told["item"] = item;
            if (own.Cell != null)
                told["cell"] = new { table = own.Cell.Table.Number, row = own.Cell.Table.Rows.IndexOf(own.Cell.Row) + 1,
                                     column = own.Cell.Column };
            told["look"] = LookOf(range, own.Text);
            if (all.Changes.Any(own.Meets)) told["tracked"] = true;
            return told;
        }
        Dictionary<string, object> Besides(WordText own)
        {
            var info = new Dictionary<string, object>();
            info["name"] = S(doc.Name);
            info["tables"] = own.Shown.Select(table => (object)new {
                rows = table.Rows.Count, columns = table.Columns,
                header = Try(() => I(doc.Tables[table.Index].Rows[1].HeadingFormat) == -1, false) ? (object)true : null
            }).ToList();
            info["comments"] = Notes().Select(one => (object)new {
                id = one.Id, at = one.At, on = one.On, text = one.Text, author = one.Author, replies = one.Replies,
                resolved = one.Resolved ? (object)true : null
            }).ToList();
            info["selected"] = Selected(own);
            info["tracking"] = (bool)doc.TrackRevisions;
            info["tracked"] = own.Changes.Count;
            if (IsLocked()) info["locked"] = true;
            var others = new Dictionary<string, object>();
            if (HasMargin()) others["headers"] = true;
            Action<string, Func<int>> some = (key, read) =>
            {
                int count = Try(read, 0);
                if (count > 0) others[key] = count;
            };
            some("notes", () => I(doc.Footnotes.Count) + I(doc.Endnotes.Count));
            some("pictures", () => I(doc.InlineShapes.Count));
            some("boxes", () => I(doc.Shapes.Count));
            if (others.Count > 0) info["besides"] = others;
            if (!HasAnswers()) info["plainComments"] = true;
            return info;
        }
        bool HasMargin()
        {
            return Try(() =>
            {
                dynamic section = doc.Sections[1];
                string own = S(section.Headers[1].Range.Text) + S(section.Footers[1].Range.Text);
                return own.Any(one => one > 32 && !IsSign(one));
            }, false);
        }
        // Comments can be answered and closed since Word 2013.
        bool HasAnswers()
        {
            double version;
            return double.TryParse(Try(() => S(app.Version), ""), NumberStyles.Float, CultureInfo.InvariantCulture,
                                   out version) && version >= 15;
        }
        object Selected(WordText own)
        {
            return Try<object>(() =>
            {
                dynamic selection = app.Selection;
                if (own.Seen.Count == 0 || I(selection.StoryType) != Main) return null;
                return new { from = SpotOf(own, I(selection.Start)), to = SpotOf(own, I(selection.End)) };
            }, null);
        }
        // A place in the text as a paragraph that is seen, and how many of its characters are before it.
        static object SpotOf(WordText own, int place)
        {
            int at = own.Seen.Count - 1;
            while (at > 0 && own.Seen[at].Start > place) at--;
            var one = own.Seen[at];
            int before = one.Places != null ? one.Places.Count(other => other < place)
                                            : Math.Min(Math.Max(0, place - one.Start), one.Text.Length);
            return new { at = at + 1, offset = place >= one.End ? one.Text.Length : before };
        }

        // Where something is.

        static string Plain(string words)
        {
            return new string(words.Where(one => !IsSign(one)).ToArray()).TrimEnd('\r', '\n');
        }
        // Asks how a paragraph is by now.
        void Renew(WordParagraph own)
        {
            dynamic range = Range(own.Start, own.Start).Paragraphs[1].Range;
            own.Start = I(range.Start);
            own.End = I(range.End);
            own.Raw = S(range.Text) ?? "";
            own.Stale = false;
            List<WordChange> changes = ChangesIn(range);
            HashSet<int> pictures = PicturesIn(range);
            Settle(own, DeletedOf(changes), () => CodesIn(range), pictures);
        }
        // The paragraph with this number, if it still reads as it was to.
        WordParagraph At(int number, string was)
        {
            for (int tries = 0; ; tries++)
            {
                var seen = Now().Seen;
                var own = number >= 1 && number <= seen.Count ? seen[number - 1] : null;
                if (own != null && own.Stale) Renew(own);
                // The person may be writing somewhere before it: then everything has moved.
                bool isThere = own != null && Try(() =>
                {
                    dynamic range = Range(own.Start, own.Start).Paragraphs[1].Range;
                    return I(range.Start) == own.Start && (S(range.Text) ?? "") == own.Raw;
                }, false);
                if (isThere && (was == null || own.Text == Plain(was))) return own;
                if (tries > 0 || own == null || isThere) return Refuse<WordParagraph>(ParagraphChanged);
                Forget();
            }
        }
        // Paragraphs that follow each other.
        List<WordParagraph> Several(int at, object was)
        {
            return A(was).Select((words, i) => At(at + i, S(words))).ToList();
        }
        // Where some characters of a paragraph are, or the place between two.
        static Place Span(WordParagraph own, int from, int to)
        {
            Check(own.Known, HasObjects);
            if (from == to)
            {
                int place = from > 0 ? own.At(from - 1) + 1 : own.Text.Length > 0 ? own.At(0) : own.End - 1;
                return new Place(place, place);
            }
            var span = new Place(own.At(from), own.At(to - 1) + 1);
            Check(!own.Objects.Any(span.Has), HasObjects);
            return span;
        }

        // Steps.

        object Carry(Dictionary<string, object> step)
        {
            switch (S(step["do"]))
            {
                case "words": return Words(step);
                case "add": return Add(step);
                case "remove": return Remove(Several(I(step["at"]), step["was"]));
                case "move": return Move(step);
                case "dress": return Dress(step);
                case "addTable": return AddTable(step);
                case "removeTable":
                    TableOf(step).Delete();
                    Forget();
                    return null;
                case "addRows": return AddRows(step);
                case "removeRows": return RemoveRows(step);
                case "addColumn": return AddColumn(step);
                case "removeColumn":
                    TableOf(step).Columns[I(step["at"])].Delete();
                    Forget();
                    return null;
                case "comment": return Comment(step);
                case "uncomment":
                    Delete(NoteOf(step).Comment);
                    Forget();
                    return null;
                case "reply": return Reply(step);
                case "resolve":
                    NoteOf(step).Comment.Done = (bool)step["on"];
                    return null;
                case "tracked":
                    return new { tracked = Tracked(step).Select(one => (object)new {
                        kind = one.Kind, text = one.Text, author = one.Author }).ToList() };
                case "settle": return SettleChanges(step);
                case "select": return Select(step);
                default: return Refuse<object>(WordRefused);
            }
        }
        // A line break within a paragraph has a sign of its own.
        static string Written(string words)
        {
            return words.Replace('\n', '\v');
        }
        object Words(Dictionary<string, object> step)
        {
            var own = At(I(step["at"]), S(step["was"]));
            var edits = A(step["edits"]).Select(D).ToList();
            var spans = edits.Select(edit => Span(own, I(edit["from"]), I(edit["to"]))).ToList();
            // From the last to the first: what comes before stays where it is.
            for (int i = edits.Count - 1; i >= 0; i--)
                Write(spans[i].Start, spans[i].End, Written(S(edits[i]["text"])));
            int end = own.End;
            own.Stale = true;
            Shift(own.Index, end, I(Range(own.Start, own.Start).Paragraphs[1].Range.End) - end);
            return null;
        }
        void Write(int start, int end, string words)
        {
            dynamic range = Range(start, end);
            if (words.Length > 0) range.Text = words;
            else if (end > start) range.Delete();
        }
        // What comes after a paragraph has moved, and what it is in has another end.
        void Shift(int index, int last, int by)
        {
            if (by == 0) return;
            foreach (var one in text.Tables.SelectMany(table => new Place[] { table }.Concat(table.Cells)))
            {
                if (one.Start >= last) one.Start += by;
                if (one.End >= last) one.End += by;
            }
            foreach (var one in text.List.Skip(index + 1))
            {
                one.Start += by;
                one.End += by;
                if (one.Places != null) one.Places = one.Places.Select(place => place + by).ToList();
                one.Objects = one.Objects.Select(place => place + by).ToList();
            }
        }

        // Where a new paragraph can be written: right before another one, or, at the end of a text,
        // behind the words of the one before it.
        WordSpot SpotFor(WordParagraph own, string side)
        {
            var list = Now().List;
            var table = own.Cell == null ? null : own.Cell.Table;
            bool isAfter = side == "after";
            Func<WordParagraph, bool> inside = one => table != null && table.Has(one.Start);
            var next = isAfter ? list.Skip(own.Index + 1).FirstOrDefault(one => !inside(one))
                               : table != null ? list.FirstOrDefault(inside) : own;
            // Behind a mark that is deleted something new would go on with the words before it.
            bool isOpen = isAfter && table == null && own.Gone;
            if (next == null || isOpen) return new WordSpot { Start = own.End - 1, IsEnd = true };
            if (next.Cell == null) return new WordSpot { Start = next.Start, IsBefore = true };
            var before = next.Index > 0 ? list[next.Index - 1] : null;
            if (before != null && before.Hidden && before.Cell == null && !before.EndsRow)
                return new WordSpot { Start = before.Start, IsBefore = true };
            // A table that is split at its first row has an empty paragraph before it. The mark of the
            // one that is there stays what it was.
            int start = next.Start, index = next.Index;
            Try(() => { doc.Tables[next.Cell.Table.Index].Split(1); });
            Forget();
            var empty = Now().List[index];
            if (empty.Start == start && empty.Cell == null && empty.Text.Length == 0)
                return new WordSpot { Start = start, IsEmpty = true };
            if (before == null || before.Cell != null || before.EndsRow) return Refuse<WordSpot>(WordRefused);
            return new WordSpot { Start = before.End - 1 };
        }
        object Add(Dictionary<string, object> step)
        {
            var spot = SpotFor(At(I(step["at"]), S(step["was"])), S(step["side"]));
            var paragraphs = A(step["paragraphs"]).Select(D).ToList();
            var texts = paragraphs.Select(TextOf).ToList();
            string words = string.Join("\r", texts.Select(Written));
            Write(spot.Start, spot.Start, spot.IsEmpty ? words : spot.IsBefore ? words + "\r" : "\r" + words);
            Forget();
            int place = spot.IsBefore || spot.IsEmpty ? spot.Start : spot.Start + 1;
            var spans = new List<Place>();
            foreach (string own in texts)
            {
                spans.Add(new Place(place, place + own.Length + 1));
                place += own.Length + 1;
            }
            // Those that look alike in one go.
            for (int i = 0, last; i < spans.Count; i = last + 1)
            {
                last = i;
                while (last + 1 < spans.Count && KindOf(paragraphs[last + 1]) == KindOf(paragraphs[i])) last++;
                DressNew(new Place(spans[i].Start, spans[last].End), paragraphs.GetRange(i, last + 1 - i),
                         spans.GetRange(i, last + 1 - i));
            }
            // Links last, and the last one first: each makes room for the code that nobody sees.
            var links = new List<KeyValuePair<Place, string>>();
            for (int i = 0; i < spans.Count; i++)
            {
                int from = spans[i].Start;
                foreach (var part in A(paragraphs[i]["parts"]).Select(D))
                {
                    string own = S(part["text"]);
                    var span = new Place(from, from + own.Length);
                    from = span.End;
                    if (own.Length == 0) continue;
                    var look = Get(part, "look") as Dictionary<string, object>;
                    if (look != null) SetLetters(Range(span.Start, span.End), look, own);
                    string link = S(Get(part, "link"));
                    if (!string.IsNullOrEmpty(link)) links.Add(new KeyValuePair<Place, string>(span, link));
                }
            }
            links.Reverse();
            foreach (var link in links) doc.Hyperlinks.Add(Range(link.Key.Start, link.Key.End), link.Value);
            return null;
        }
        static string TextOf(Dictionary<string, object> paragraph)
        {
            return string.Concat(A(paragraph["parts"]).Select(part => S(D(part)["text"])));
        }
        static string KindOf(Dictionary<string, object> paragraph)
        {
            var item = Get(paragraph, "item") as Dictionary<string, object>;
            return Json.Serialize(new { style = Get(paragraph, "style"), look = Get(paragraph, "look"),
                                        ordered = item == null ? null : item["ordered"] });
        }
        // What doesn't come from the paragraph beside which something new was written.
        static readonly Dictionary<string, object> Bare = new Dictionary<string, object> {
            { "bold", false }, { "italic", false }, { "underline", false }, { "strike", false }, { "highlight", "none" }
        };
        void DressNew(Place own, List<Dictionary<string, object>> paragraphs, List<Place> spans)
        {
            var first = paragraphs[0];
            var style = D(first["style"]);
            var look = Get(first, "look") as Dictionary<string, object> ?? new Dictionary<string, object>();
            dynamic range = Range(own.Start, own.End);
            SetStyle(range, style);
            string key = S(Get(style, "key")) ?? "";
            var item = Get(first, "item") as Dictionary<string, object>;
            if (item == null && key.StartsWith("list "))
                item = new Dictionary<string, object> { { "depth", 0 }, { "ordered", key == "list number" } };
            if (item != null)
            {
                var above = new Dictionary<string, object>(item);
                above["depth"] = 0;
                SetItem(own, above);
                for (int i = 0; i < paragraphs.Count; i++)
                    SetDepth(spans[i], I((Get(paragraphs[i], "item") as Dictionary<string, object> ?? item)["depth"]));
            }
            else if (ItemOf(range) != null) range.ListFormat.RemoveNumbers();
            string words = string.Concat(paragraphs.Select(TextOf));
            range = Range(own.Start, own.End);
            if (key == "normal" || key.StartsWith("list "))
                SetLetters(range, Bare.Where(one => !look.ContainsKey(one.Key)).ToDictionary(one => one.Key, one => one.Value),
                           words);
            SetLetters(range, look, words);
            SetFormat(range.ParagraphFormat, look);
        }

        // How it looks.

        void SetStyle(dynamic range, Dictionary<string, object> style)
        {
            string key = S(Get(style, "key"));
            if (string.IsNullOrEmpty(key)) range.Style = S(style["name"]);
            else range.Style = Styles[key];
        }
        static void SetLetters(dynamic range, Dictionary<string, object> look, string words)
        {
            dynamic font = range.Font;
            foreach (var one in look)
                switch (one.Key)
                {
                    case "bold": font.Bold = (bool)one.Value ? -1 : 0; break;
                    case "italic": font.Italic = (bool)one.Value ? -1 : 0; break;
                    case "underline": font.Underline = (bool)one.Value ? 1 : 0; break;
                    case "strike": font.StrikeThrough = (bool)one.Value ? -1 : 0; break;
                    case "color":
                        int color = int.Parse(S(one.Value).Substring(1), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
                        font.Color = (color & 255) << 16 | (color & 0xff00) | color >> 16;
                        break;
                    case "highlight": range.HighlightColorIndex = Pens[S(one.Value)]; break;
                    case "size": font.Size = Convert.ToSingle(one.Value, CultureInfo.InvariantCulture); break;
                    case "font":
                        string name = S(one.Value);
                        font.Name = name;
                        // Chinese has a font of its own.
                        if ((words + name).Any(IsHan)) font.NameFarEast = name;
                        break;
                }
        }
        static void SetFormat(dynamic format, Dictionary<string, object> look)
        {
            foreach (var one in look)
            {
                if (one.Key == "align")
                {
                    format.Alignment = Array.IndexOf(Aligns, S(one.Value));
                    continue;
                }
                if (!new[] { "before", "after", "line", "left", "first" }.Contains(one.Key)) continue;
                float points = Convert.ToSingle(one.Value, CultureInfo.InvariantCulture);
                switch (one.Key)
                {
                    case "before": format.SpaceBefore = points; break;
                    case "after": format.SpaceAfter = points; break;
                    case "line":
                        format.LineSpacingRule = 5;
                        format.LineSpacing = points * 12;
                        break;
                    case "left": format.LeftIndent = points; break;
                    case "first": format.FirstLineIndent = points; break;
                }
            }
        }
        void SetDepth(Place own, int depth)
        {
            dynamic range = Range(own.Start, own.End), list = range.ListFormat;
            Match style = ListStyleOf(range);
            if (style.Success && !Try(() => (bool)list.ListTemplate.OutlineNumbered, true))
            {
                range.Style = style.Groups[1].Value + (depth > 0 ? " " + Math.Min(5, depth + 1) : "");
                return;
            }
            if (I(list.ListLevelNumber) == depth + 1) return;
            list.ListLevelNumber = depth + 1;
            // A list may have no other level.
            Check(I(Range(own.Start, own.End).ListFormat.ListLevelNumber) == depth + 1, WordRefused);
        }
        // Puts paragraphs into a list: that of the one before them, unless they are the first of theirs.
        void SetItem(Place own, Dictionary<string, object> item)
        {
            bool ordered = (bool)item["ordered"], isFirst = Get(item, "first") as bool? == true;
            // As its buttons make them: else a list has one level. Given to a whole list, it begins at one again.
            const int withLevels = 2, toThese = 2;
            dynamic range = Range(own.Start, own.End), list = range.ListFormat;
            var now = ItemOf(range);
            bool isSame = now != null && (bool)now["ordered"] == ordered;
            if (now != null && !isSame) list.RemoveNumbers();
            if (!isSame)
            {
                dynamic before = own.Start > 0 ? Range(own.Start - 1, own.Start) : null;
                var above = before == null ? null : ItemOf(before);
                if (above != null && (bool)above["ordered"] == ordered)
                    list.ApplyListTemplate(before.ListFormat.ListTemplate, !isFirst, toThese);
                else if (ordered) list.ApplyNumberDefault(withLevels);
                else list.ApplyBulletDefault(withLevels);
            }
            else if (isFirst && ordered && I(list.ListValue) != 1) list.ApplyListTemplate(list.ListTemplate, false, toThese);
            SetDepth(own, I(item["depth"]));
        }
        object Dress(Dictionary<string, object> step)
        {
            var own = At(I(step["at"]), S(step["was"]));
            var look = Get(step, "look") as Dictionary<string, object> ?? new Dictionary<string, object>();
            var part = Get(step, "part") as Dictionary<string, object>;
            if (part != null)
            {
                var span = Span(own, I(part["from"]), I(part["to"]));
                SetLetters(Range(span.Start, span.End), look, own.Text);
                return null;
            }
            dynamic range = Range(own.Start, own.End);
            var style = Get(step, "style") as Dictionary<string, object>;
            if (style != null) SetStyle(range, style);
            if (step.ContainsKey("item"))
            {
                var item = step["item"] as Dictionary<string, object>;
                if (item != null) SetItem(own, item);
                else if (ItemOf(range) != null) range.ListFormat.RemoveNumbers();
            }
            SetLetters(range, look, own.Text);
            SetFormat(range.ParagraphFormat, look);
            // Tracked, a change of looks is one more tracked change, and the places stay.
            return null;
        }

        // What goes and what moves.

        // Makes the last paragraph, whose end can't be deleted, look like another one.
        void LikeOther(WordParagraph last, WordParagraph other)
        {
            dynamic to = Range(last.Start, last.End), from = Range(other.Start, other.End);
            // Its list goes with it, and counts on.
            Try(() => { to.ParagraphFormat = from.ParagraphFormat; });
            Dictionary<string, object> whole = LookOf(from, other.Text);
            var look = whole.Where(one => !(one.Value is bool)).ToDictionary(one => one.Key, one => one.Value);
            string name = Try(() => S(from.Paragraphs[1].Style.NameLocal), "");
            if (name != "" && name != Try(() => S(to.Paragraphs[1].Style.NameLocal), "")) to.Style = name;
            SetFormat(to.ParagraphFormat, look);
            var item = ItemOf(from);
            if (item == null)
            {
                if (ItemOf(to) != null) to.ListFormat.RemoveNumbers();
                return;
            }
            var now = ItemOf(to);
            if (now == null || !Equals(now["ordered"], item["ordered"]))
                to.ListFormat.ApplyListTemplate(from.ListFormat.ListTemplate, true, 2);
            SetDepth(new Place(last.Start, last.End), I(item["depth"]));
        }
        object Remove(List<WordParagraph> own)
        {
            Check(own.All(one => one.Cell == null), WordRefused);
            Cut(own[0].Start, own[own.Count - 1].End);
            return null;
        }
        // Deletes whole paragraphs, from one place to another.
        void Cut(int start, int end)
        {
            // Behind it there may only be what a tracked change has deleted.
            var after = Now().List.Where(one => one.Start >= end).ToList();
            bool isEnd = track ? after.All(one => one.Hidden) : after.Count == 0;
            if (isEnd && !after.Any(one => one.Cell != null || one.EndsRow)) CutEnd(start);
            else Range(start, end).Delete();
            Forget();
        }
        // Deletes what a text ends with, from a paragraph on. Its very last mark stays.
        void CutEnd(int start)
        {
            var list = Now().List;
            var last = list[list.Count - 1];
            int first = list.FindIndex(one => one.Start >= start);
            // What a tracked change has deleted may be in between.
            var before = list.Take(first).Skip(track ? 0 : Math.Max(0, first - 1))
                             .LastOrDefault(one => !one.Hidden || one.EndsRow);
            if (before != null && before.Cell == null && !before.EndsRow)
            {
                // That mark takes the place of the one before, and has to look like it.
                LikeOther(last, before);
                Range(before.End - 1, last.End - 1).Delete();
            }
            else if (last.End - 1 > start) Range(start, last.End - 1).Delete();
            Forget();
        }
        class Source : Place
        {
            public List<WordParagraph> Text;
            public Source(int start, int end) : base(start, end) { }
        }
        int Length()
        {
            return I(doc.Content.End);
        }
        object Move(Dictionary<string, object> step)
        {
            var own = Several(I(step["at"]), step["was"]);
            var target = At(I(step["to"]), S(step["beside"]));
            Check(!own.Contains(target), WordRefused);
            // What is deleted among them stays where it is.
            var groups = new List<List<WordParagraph>> { new List<WordParagraph>() };
            foreach (var one in Now().List.Skip(own[0].Index).Take(own[own.Count - 1].Index + 1 - own[0].Index))
                if (one.Hidden && one.Cell == null && !one.EndsRow) groups.Add(new List<WordParagraph>());
                else groups[groups.Count - 1].Add(one);
            // A table goes with the ends of its rows.
            var sources = groups.Where(group => group.Count > 0).Select(group =>
            {
                var last = group[group.Count - 1];
                return new Source(group[0].Start, last.Cell != null ? last.Cell.Table.End : last.End) {
                    Text = group.Where(one => !one.Hidden).ToList()
                };
            }).ToList();
            int first = Length();
            var place = SpotFor(target, S(step["side"]));
            int spot = place.Start;
            // Where something is by now that was there before.
            Func<int, int> now = one => one + (one >= place.Start ? Length() - first : 0);
            // An empty paragraph to put them before, for as long as it takes.
            bool isExtra = !place.IsBefore;
            if (isExtra && !place.IsEmpty)
            {
                Range(spot, spot).Text = "\r";
                spot++;
            }
            foreach (var source in sources)
            {
                int from = now(source.Start), size = source.End - source.Start, length = Length();
                Range(spot, spot).FormattedText = Range(from, from + size).FormattedText;
                // What was deleted in it by a tracked change may have come along.
                if (Length() - length == size) LeaveOut(source, spot);
                spot += Length() - length;
            }
            if (isExtra && place.IsEnd) EndWith(spot);
            else if (isExtra) Range(spot, spot + 1).Delete();
            var ends = sources.Select(source => new Place(now(source.Start), now(source.Start) + source.End - source.Start)).ToList();
            ends.Reverse();
            foreach (var one in ends)
            {
                Forget();
                Cut(one.Start, one.End);
            }
            Forget();
            return null;
        }
        // Takes out of a copy what a tracked change had deleted: words, and rows of tables.
        void LeaveOut(Source source, int spot)
        {
            var tables = source.Text.Where(one => one.Cell != null).Select(one => one.Cell.Table).Distinct().ToList();
            foreach (var table in Enumerable.Reverse(tables).Where(one => one.Gone.Count > 0))
            {
                int start = spot + table.Start - source.Start;
                foreach (dynamic copy in doc.Tables)
                {
                    if (I(copy.Range.Start) != start) continue;
                    foreach (int row in table.Gone.OrderByDescending(one => one)) copy.Rows[row].Delete();
                    break;
                }
            }
            // The rows that are gone by now were all before or behind these words, or none.
            var gone = tables.SelectMany(table => table.Cells.Where(cell => table.Gone.Contains(cell.Row))).ToList();
            foreach (var left in Enumerable.Reverse(LeftOut(source)))
            {
                var by = gone.Where(cell => cell.End <= source.Start + left.Start).ToList();
                int less = by.Sum(cell => cell.End - cell.Start) +
                           by.Select(cell => new { cell.Table, cell.Row }).Distinct().Count();
                Range(spot + left.Start - less, spot + left.End - less).Delete();
            }
        }
        // What a source has besides the words that are seen: where that is, from its beginning.
        static List<Place> LeftOut(Source source)
        {
            var left = new List<Place>();
            foreach (var own in source.Text.Where(one => one.Places != null))
            {
                var kept = new HashSet<int>(own.Places.Concat(own.Objects));
                for (int place = own.Start; place < own.End - 1; place++)
                {
                    if (kept.Contains(place)) continue;
                    int at = place - source.Start;
                    if (left.Count > 0 && left[left.Count - 1].End == at) left[left.Count - 1].End++;
                    else left.Add(new Place(at, at + 1));
                }
            }
            return left;
        }
        // Ends the paragraph before an empty one with the mark of that. Behind a table it stays.
        void EndWith(int start)
        {
            Forget();
            var list = Now().List;
            var empty = list.FirstOrDefault(one => one.Start == start);
            var before = empty == null || empty.Index == 0 ? null : list[empty.Index - 1];
            if (before != null && before.Cell == null && !before.EndsRow)
            {
                LikeOther(empty, before);
                Range(before.End - 1, before.End).Delete();
            }
            Forget();
        }

        // Tables.

        // A table by the number it is seen with.
        WordTable Seen(Dictionary<string, object> step)
        {
            int number = I(step["table"]);
            var shown = Now().Shown;
            return number >= 1 && number <= shown.Count ? shown[number - 1] : Refuse<WordTable>(ParagraphChanged);
        }
        dynamic TableOf(Dictionary<string, object> step)
        {
            return doc.Tables[Seen(step).Index];
        }
        static void Fill(dynamic table, int row, int column, string words)
        {
            if (!string.IsNullOrEmpty(words)) table.Cell(row, column).Range.Text = Written(words);
        }
        object AddTable(Dictionary<string, object> step)
        {
            var own = At(I(step["at"]), S(step["was"]));
            var rows = A(step["rows"]).Select(row => A(row).Select(S).ToList()).ToList();
            var spot = SpotFor(own, S(step["side"]));
            var list = Now().List;
            // Two tables that touch are one: a paragraph has to be between them, and one behind the last.
            var next = spot.IsBefore ? list.FirstOrDefault(one => one.Start == spot.Start) : null;
            bool isBehindTable = next != null && next.Index > 0 && list[next.Index - 1].EndsRow;
            int start = spot.Start;
            if (!spot.IsEmpty && (!spot.IsBefore || isBehindTable))
            {
                Range(start, start).Text = "\r";
                start++;
            }
            string style = Now().Tables.Select(one => Try(() => S(doc.Tables[one.Index].Style.NameLocal), "")).FirstOrDefault();
            // That one has no lines.
            if (style == "Table Normal" || style == "普通表格") style = null;
            dynamic table = doc.Tables.Add(Range(start, start), rows.Count, rows[0].Count);
            Forget();
            // Its cells have the style of the paragraph where it was made.
            Try(() => { table.Range.Style = Styles["normal"]; });
            // From the last cell to the first: what comes before stays where it is.
            for (int row = rows.Count; row > 0; row--)
                for (int column = rows[0].Count; column > 0; column--) Fill(table, row, column, rows[row - 1][column - 1]);
            if (!Try(() => { if (string.IsNullOrEmpty(style)) return false; table.Style = style; return true; }, false))
                Try(() => { table.Borders.Enable = 1; });
            Try(() => { table.Rows[1].HeadingFormat = -1; });
            Try(() => { table.Rows[1].Range.Font.Bold = -1; });
            return null;
        }
        object AddRows(Dictionary<string, object> step)
        {
            var own = Seen(step);
            dynamic table = doc.Tables[own.Index];
            var rows = A(step["rows"]).Select(row => A(row).Select(S).ToList()).ToList();
            int at = I(step["at"]);
            Check(at >= 1 && at <= own.Rows.Count, ParagraphChanged);
            int first = own.Rows[at - 1] + (S(step["side"]) == "after" ? 1 : 0);
            for (int i = 0; i < rows.Count; i++)
                if (first > I(table.Rows.Count)) table.Rows.Add();
                else table.Rows.Add(table.Rows[first]);
            for (int i = rows.Count - 1; i >= 0; i--)
                for (int column = rows[i].Count; column > 0; column--) Fill(table, first + i, column, rows[i][column - 1]);
            Forget();
            return null;
        }
        object RemoveRows(Dictionary<string, object> step)
        {
            var own = Seen(step);
            dynamic table = doc.Tables[own.Index];
            int at = I(step["at"]), count = I(step["count"]);
            Check(at >= 1 && at - 1 + count <= own.Rows.Count, ParagraphChanged);
            foreach (int row in Enumerable.Reverse(own.Rows.GetRange(at - 1, count))) table.Rows[row].Delete();
            Forget();
            return null;
        }
        object AddColumn(Dictionary<string, object> step)
        {
            var own = Seen(step);
            dynamic table = doc.Tables[own.Index];
            var cells = A(step["cells"]).Select(S).ToList();
            int column = I(step["at"]) + (S(step["side"]) == "after" ? 1 : 0);
            if (column > I(table.Columns.Count)) table.Columns.Add();
            else table.Columns.Add(table.Columns[column]);
            // A row that is deleted, but still there, has a cell as well.
            for (int i = own.Rows.Count - 1; i >= 0; i--)
                Fill(table, own.Rows[i], column, i < cells.Count ? cells[i] : "");
            // It would go beyond the page.
            Try(() =>
            {
                table.PreferredWidthType = 2;
                table.PreferredWidth = 100;
            });
            Forget();
            return null;
        }

        // Comments and tracked changes.

        // A name for a comment, which has none: by who wrote it when, and what.
        static string NameOf(string words)
        {
            uint one = 0x811c9dc5, other = 0x1505;
            unchecked
            {
                foreach (char sign in words)
                {
                    one = (one ^ sign) * 0x01000193;
                    other = other * 33 + sign;
                }
            }
            return "c" + one.ToString("x8", CultureInfo.InvariantCulture) + other.ToString("x8", CultureInfo.InvariantCulture);
        }
        static string Said(dynamic comment)
        {
            return (S(comment.Range.Text) ?? "").Replace("\u0005", "").Replace("\r", "\n").Trim();
        }
        // The comments in the main text, each with its answers.
        List<WordNote> Notes()
        {
            var seen = Now().Seen;
            var notes = new List<WordNote>();
            var names = new Dictionary<string, int>();
            bool hasAnswers = HasAnswers();
            foreach (dynamic one in doc.Comments)
            {
                if (hasAnswers && Try(() => (object)one.Ancestor != null, false)) continue;
                dynamic scope = one.Scope;
                if (Try(() => I(scope.StoryType), Main) != Main) continue;
                int start = I(scope.Start), end = I(scope.End);
                int at = seen.FindIndex(own => start >= own.Start && start < own.End);
                if (at < 0) continue;
                var note = new WordNote { At = at + 1, Text = Said(one), Author = S(one.Author) ?? "", Comment = one };
                string date = Try(() => S(((DateTime)one.Date).Ticks), "");
                string name = NameOf(string.Join("\n", note.Author, date, note.Text));
                int count;
                names[name] = names.TryGetValue(name, out count) ? count + 1 : 1;
                note.Id = names[name] > 1 ? name + "-" + names[name] : name;
                var paragraph = seen[at];
                note.On = new string(paragraph.Text.Where((_, i) => paragraph.At(i) >= start && paragraph.At(i) < end).ToArray());
                if (hasAnswers)
                {
                    note.Resolved = Try(() => (bool)one.Done, false);
                    Try(() =>
                    {
                        foreach (dynamic answer in one.Replies)
                            note.Replies.Add(new { author = S(answer.Author) ?? "", text = Said(answer) });
                    });
                }
                notes.Add(note);
            }
            return notes;
        }
        WordNote NoteOf(Dictionary<string, object> step)
        {
            string id = S(step["id"]);
            return Notes().FirstOrDefault(one => one.Id == id) ?? Refuse<WordNote>(WordRefused);
        }
        static void Delete(dynamic comment)
        {
            // Its answers go with it.
            if (!Try(() => { comment.DeleteRecursively(); return true; }, false)) comment.Delete();
        }
        object Comment(Dictionary<string, object> step)
        {
            var own = At(I(step["at"]), S(step["was"]));
            var part = Get(step, "part") as Dictionary<string, object>;
            var span = part != null ? Span(own, I(part["from"]), I(part["to"]))
                                    : new Place(own.Start, Math.Max(own.End - 1, own.Start));
            var before = new HashSet<string>(Notes().Select(one => one.Id));
            doc.Comments.Add(Range(span.Start, span.End), S(step["text"]));
            Forget();
            var added = Notes().FirstOrDefault(one => !before.Contains(one.Id));
            return added == null ? null : new { id = added.Id };
        }
        object Reply(Dictionary<string, object> step)
        {
            dynamic comment = NoteOf(step).Comment;
            string words = S(step["text"]);
            int count = I(comment.Replies.Count);
            if (!Try(() => { comment.Replies.Add(comment.Range, words); return true; }, false))
                comment.Replies.Add(comment.Scope, words);
            Check(I(comment.Replies.Count) > count, WordRefused);
            Forget();
            return null;
        }
        class TrackedChange : WordChange
        {
            public string Text, Author;
            public dynamic Revision;
            public TrackedChange(string kind, int start, int end) : base(kind, start, end) { }
        }
        // From where to where some paragraphs are, or, with a count of 0, what is right before one.
        Place Stretch(Dictionary<string, object> step)
        {
            int at = I(step["at"]), count = I(step["count"]);
            if (Now().Seen.Any(one => one.Stale)) Forget();
            var own = Now();
            Func<int, WordParagraph> seen = number =>
                number >= 1 && number <= own.Seen.Count ? own.Seen[number - 1] : null;
            if (count > 0)
            {
                WordParagraph first = seen(at), last = seen(at + count - 1);
                Check(first != null && last != null, ParagraphChanged);
                // A row goes with its end.
                return new Place(first.Start, last.Cell != null ? RowEnd(own, last) : last.End);
            }
            Check(at == 1 || seen(at - 1) != null, ParagraphChanged);
            int start = at > 1 ? RowEnd(own, seen(at - 1)) : 0;
            var next = seen(at);
            return new Place(start, next != null ? next.Start : own.List[own.List.Count - 1].End);
        }
        // Where a paragraph ends, or the row it is the last one of.
        static int RowEnd(WordText all, WordParagraph own)
        {
            var next = own.Index + 1 < all.List.Count ? all.List[own.Index + 1] : null;
            return next != null && next.EndsRow ? next.End : own.End;
        }
        // The tracked changes in a stretch, with what they are about.
        List<TrackedChange> Tracked(Dictionary<string, object> step)
        {
            var place = Stretch(step);
            var found = new List<TrackedChange>();
            if (place.End <= place.Start) return found;
            foreach (dynamic one in Range(place.Start, place.End).Revisions)
                Try(() =>
                {
                    dynamic range = one.Range;
                    var own = new TrackedChange(KindOf(I(one.Type)), I(range.Start), I(range.End)) { Revision = one };
                    if (!own.Meets(place)) return;
                    string words = Regex.Replace(S(range.Text) ?? "", "\r\a?", "\n").TrimEnd('\n');
                    own.Text = own.Kind == "looks" ? "" : Plain(words);
                    own.Author = S(one.Author) ?? "";
                    found.Add(own);
                });
            return found;
        }
        object SettleChanges(Dictionary<string, object> step)
        {
            var kept = (Get(step, "keep") as object[] ?? new object[0]).Select(D).ToList();
            var all = Tracked(step).Where(one =>
            {
                int at = kept.FindIndex(other => S(other["kind"]) == one.Kind && S(other["text"]) == one.Text);
                if (at >= 0) kept.RemoveAt(at);
                return at < 0;
            }).ToList();
            bool accept = S(step["how"]) == "accept";
            // The last one first: those before it keep their places.
            all.Reverse();
            foreach (var one in all)
                if (accept) one.Revision.Accept();
                else one.Revision.Reject();
            Forget();
            return null;
        }
        object Select(Dictionary<string, object> step)
        {
            WordParagraph first = At(I(step["at"]), null), last = At(I(step["to"]), null);
            dynamic range = Range(first.Start, Math.Max(first.Start, last.End - 1));
            range.Select();
            Try(() => { app.ActiveWindow.ScrollIntoView(range, true); });
            return null;
        }
    }
}
}
