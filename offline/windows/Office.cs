using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Web.Script.Serialization;

namespace TrioBridge
{
internal partial class Office
{
    static readonly JavaScriptSerializer Json =
        new JavaScriptSerializer { MaxJsonLength = int.MaxValue, RecursionLimit = 80 };
    static object[] A(object value)
    {
        return ((IEnumerable)value).Cast<object>().ToArray();
    }
    static Dictionary<string, object> D(object v)
    {
        return (Dictionary<string, object>)v;
    }
    static string S(object v)
    {
        return Convert.ToString(v, CultureInfo.InvariantCulture);
    }
    static int I(object v)
    {
        return Convert.ToInt32(v, CultureInfo.InvariantCulture);
    }
    static object Get(Dictionary<string, object> d, string k)
    {
        return d.ContainsKey(k) ? d[k] : null;
    }
    static void Check(bool ok, string message)
    {
        if (!ok)
            throw new InvalidOperationException(message);
    }
    static bool Equivalent(object left, object right)
    {
        if (left == null || right == null)
            return left == right;
        var data = left as IDictionary<string, object>;
        if (data != null)
        {
            var other = right as IDictionary<string, object>;
            return other != null && data.Count == other.Count &&
                   data.All(kv => other.ContainsKey(kv.Key) && Equivalent(kv.Value, other[kv.Key]));
        }
        var items = left as object[];
        if (items != null)
        {
            var other = right as object[];
            return other != null && items.Length == other.Length &&
                   items.Zip(other, Equivalent).All(same => same);
        }
        if (left is string || left is bool || right is string || right is bool)
            return left.Equals(right);
        return Convert.ToDouble(left, CultureInfo.InvariantCulture)
            .Equals(Convert.ToDouble(right, CultureInfo.InvariantCulture));
    }
    // The request box's wording, where Send reads the selection again. Word and Excel are written
    // only from the box, and so are PowerPoint's outline slides. The default is More tools'
    // wording: it reads slides before Apply and insert, which it shares with the box, and the box
    // rewords them.
    const string BoxChanged = "文档、选区或内容已变化。请重新选中内容后再发送。";
    static void Same(object a, object b, string message = "文档、选区或内容已变化，请重新读取。")
    {
        // Normalize Office values before comparing. JSON key order and the numeric spelling may change in
        // IPC.
        Check(
            Equivalent(Json.DeserializeObject(Json.Serialize(a)), Json.DeserializeObject(Json.Serialize(b))),
            message);
    }
    static string Bound(string s)
    {
        Check(s.Length <= 48000, "选区过大，请缩小范围。");
        return s;
    }
    static object Guard(dynamic doc, dynamic window)
    {
        return new { name = S(doc.FullName), window = S(window.HWND) };
    }
    static object WordGuard(dynamic doc, dynamic window, dynamic range)
    {
        return new { doc = Guard(doc, window), start = (int)range.Start,
                     end = (int)range.End, story = (int)range.StoryType,
                     text = Bound(S(range.Text)) };
    }
    static bool PlainWordRange(dynamic range, string text)
    {
        return range.Tables.Count == 0 && range.Fields.Count == 0 && range.InlineShapes.Count == 0 &&
               range.ContentControls.Count == 0 && range.OMaths.Count == 0 &&
               range.Hyperlinks.Count == 0 && range.Footnotes.Count == 0 &&
               range.Endnotes.Count == 0 && !text.Contains("\a");
    }
    static void WordRichText(dynamic app, dynamic doc, dynamic window, dynamic range,
                             Dictionary<string, object> q, string kind)
    {
        string file = S(q["file"]);
        Check(File.Exists(file), "格式化内容文件已失效，请重新生成。");
        dynamic destination = range.Duplicate;
        if (kind == "insert")
            destination.Collapse(0);
        string expectedDestination = kind == "insert" ? "" : S(range.Text);
        bool block = Get(q, "block") is bool && (bool)q["block"];
        dynamic prefixMark = null;
        if (block)
        {
            dynamic paragraph = destination.Paragraphs[1].Range;
            if ((int)destination.Start > (int)paragraph.Start)
            {
                prefixMark = paragraph.Duplicate;
                prefixMark.SetRange((int)prefixMark.End - 1, (int)prefixMark.End);
                Check(S(prefixMark.Text) == "\r", "请在普通文字段落中插入格式化内容。");
            }
            // The imported final paragraph carries the generated paragraph style.
            // Replace an immediately adjacent ordinary paragraph mark with it,
            // instead of leaving a second, empty paragraph after the result.
            dynamic endpoint = destination.Duplicate;
            endpoint.SetRange((int)destination.End, (int)destination.End);
            dynamic ending = endpoint.Paragraphs[1].Range;
            if (!(kind == "replace" && S(range.Text).EndsWith("\r")) &&
                (int)destination.End == (int)ending.End - 1 &&
                S(ending.Text).EndsWith("\r") && ending.Tables.Count == 0)
            {
                dynamic mark = ending.Duplicate;
                mark.SetRange((int)destination.End, (int)destination.End + 1);
                if (S(mark.Text) == "\r")
                {
                    destination.SetRange((int)destination.Start, (int)destination.End + 1);
                    expectedDestination += "\r";
                }
            }
        }
        dynamic source = null;
        try
        {
            // Parse the generated file before changing the destination. The temporary
            // document owns all preparatory paragraph changes and is never saved.
            source = app.Documents.Open(FileName: file, ConfirmConversions: false,
                                        ReadOnly: false, AddToRecentFiles: false, Visible: false);
            if (prefixMark != null)
            {
                source.Content.InsertBefore("\r");
                dynamic leading = source.Range(0, 1);
                leading.FormattedText = prefixMark.FormattedText;
            }
            dynamic content = source.Content.Duplicate;
            bool selectedParagraphEnd = kind == "replace" && S(range.Text).EndsWith("\r");
            if (!block && !selectedParagraphEnd)
            {
                Check(S(content.Text).EndsWith("\r"), "无法确认格式化内容的段落边界。");
                content.SetRange((int)content.Start, (int)content.End - 1);
            }
            Check((int)content.End > (int)content.Start, "格式化内容为空，请重新生成。");
            string activeName = S(app.ActiveDocument.FullName);
            Check(activeName == S(doc.FullName) || activeName == S(source.FullName),
                  "目标文档已改变。请重新选中内容后再发送。");
            if (activeName != S(doc.FullName))
                window.Activate();
            dynamic current = app.Selection.Range;
            Same(q["guard"], WordGuard(app.ActiveDocument, app.ActiveWindow, current), BoxChanged);
            Check(!doc.ReadOnly, "文档为只读，请打开可编辑副本。");
            if (kind == "replace")
                Check(PlainWordRange(current, S(current.Text)), "请只选择普通文字。");
            Check(S(destination.Text) == expectedDestination,
                  "写入位置的段落边界已改变。请重新选中内容后再发送。");
            // One formatted assignment replaces/inserts the range. Never clear the
            // original selection before opening or converting the generated file.
            destination.FormattedText = content.FormattedText;
        }
        finally
        {
            if (source != null)
                source.Close(false);
        }
    }
    static object Word(dynamic app, Dictionary<string, object> q, string op, string kind)
    {
        dynamic doc = app.ActiveDocument, window = app.ActiveWindow, range = app.Selection.Range;
        string text = Bound(S(range.Text));
        object guard = WordGuard(doc, window, range);
        bool normal = PlainWordRange(range, text);
        if (op == "selection")
        {
            Check(text.Trim().Length > 0, "请在 Word 中先选中文字。");
            return new { guard, text, label = "Word · 当前选区", writable = normal,
                         warning = normal ? null : "选区包含文档对象，可保留原文并在选区后插入结果。" };
        }
        if (op == "target")
            return new { guard, text, label = "Word · 在当前选区后插入", writable = true };
        Same(q["guard"], guard, BoxChanged);
        Check(!doc.ReadOnly, "文档为只读，请打开可编辑副本。");
        if (kind == "replace")
        {
            Check(normal, "请只选择普通文字。");
            if (q.ContainsKey("file"))
                WordRichText(app, doc, window, range, q, kind);
            else
                range.Text = S(q["value"]);
            return null;
        }
        if (kind == "insert" && q.ContainsKey("file"))
        {
            WordRichText(app, doc, window, range, q, kind);
            return null;
        }
        range.Collapse(0);
        if (kind == "insert")
            range.InsertAfter(S(q["value"]));
        else if (kind == "document")
            range.InsertFile(S(q["file"]), Type.Missing, false, false, false);
        else
            throw new InvalidOperationException("未知 Word 操作。");
        return null;
    }
    static object ToMatrix(object value)
    {
        var a = value as Array;
        if (a == null || a.Rank != 2)
            return value;
        var rows = new List<object[]>();
        for (int i = a.GetLowerBound(0); i <= a.GetUpperBound(0); i++)
        {
            var row = new List<object>();
            for (int j = a.GetLowerBound(1); j <= a.GetUpperBound(1); j++)
                row.Add(a.GetValue(i, j));
            rows.Add(row.ToArray());
        }
        return rows;
    }
    static object Excel(dynamic app, Dictionary<string, object> q, string op, string kind)
    {
        dynamic book = app.ActiveWorkbook, sheet = app.ActiveSheet;
        object key = Guard(book, app);
        if (kind == "table")
        {
            var names = new List<string>();
            foreach (dynamic item in book.Sheets)
                names.Add(S(item.Name));
            var guard = new { doc = key, sheets = names };
            if (op == "target")
                return new { guard, text = "新建工作表，保留已有数据", label = "Excel · 新建数据表",
                             writable = true };
            Same(q["guard"], guard, BoxChanged);
            Check(!book.ReadOnly, "工作簿为只读。");
            var t = D(q["value"]);
            var rows = A(t["matrix"]);
            var formats = A(t["formats"]);
            int cols = formats.Length;
            Check(rows.Length > 1 && rows.Length <= 1001 && cols > 0 && cols <= 40, "数据表尺寸无效。");
            var tableValues = new object[rows.Length, cols];
            for (int i = 0; i < rows.Length; i++)
            {
                var row = A(rows[i]);
                Check(row.Length == cols, "数据表的列数不一致。");
                for (int j = 0; j < cols; j++)
                    tableValues[i, j] = row[j];
            }
            string seed = S(t["name"]);
            foreach (char c in ":\\/?*[]")
                seed = seed.Replace(c, ' ');
            seed = seed.Trim().Trim('\'');
            if (seed.Length > 24)
                seed = seed.Substring(0, 24);
            if (seed.Length == 0)
                seed = "AI 数据";
            string name = seed;
            int suffix = 2;
            while (names.Contains(name, StringComparer.OrdinalIgnoreCase))
                name = seed + " " + suffix++;
            dynamic added = book.Worksheets.Add(After: book.Sheets[book.Sheets.Count]);
            try
            {
                added.Name = name;
                dynamic at = added.Range["A1"].Resize[rows.Length, cols];
                at.Formula = tableValues;
                for (int j = 0; j < cols; j++)
                    added.Cells[2, j + 1].Resize[rows.Length - 1, 1].NumberFormat = S(formats[j]);
                added.ListObjects.Add(1, at, Type.Missing, 1);
                at.Columns.AutoFit();
            }
            catch
            {
                bool alerts = app.DisplayAlerts;
                try
                {
                    app.DisplayAlerts = false;
                    added.Delete();
                }
                finally
                {
                    app.DisplayAlerts = alerts;
                }
                throw;
            }
            return null;
        }
        dynamic range = kind == "formula" ? app.ActiveCell : app.Selection;
        Check(Convert.ToDouble(range.CountLarge) <= 2000 && range.Areas.Count == 1,
              "请选择不超过 2,000 个单元格的一块连续区域。");
        object values = ToMatrix(range.Value2), formula = ToMatrix(range.Formula);
        string address = S(range.Address);
        object anchor = new { doc = key, sheet = S(sheet.Name), address, values, formula };
        string text = Bound(Json.Serialize(values) + (Json.Serialize(values) == Json.Serialize(formula)
                                                          ? ""
                                                          : "\n公式\n" + Json.Serialize(formula)));
        if (op == "selection" || op == "target")
            return new { guard = anchor, text, label = "Excel · " + sheet.Name + "!" + address,
                         writable = kind == "formula" };
        Same(q["guard"], anchor, BoxChanged);
        Check(kind == "formula" && range.Count == 1 && !book.ReadOnly && !range.MergeCells && !range.HasArray,
              "请选择可编辑的普通单元格。");
        range.Formula = S(q["value"]);
        return null;
    }
    static int Rgb(string hex)
    {
        return Convert.ToInt32(hex.Substring(1, 2), 16) | (Convert.ToInt32(hex.Substring(3, 2), 16) << 8) |
               (Convert.ToInt32(hex.Substring(5, 2), 16) << 16);
    }
    static string Hex(int n)
    {
        return "#" + (n & 255).ToString("X2") + ((n >> 8) & 255).ToString("X2") +
               ((n >> 16) & 255).ToString("X2");
    }
    static Dictionary<string, object> Background(dynamic slide)
    {
        var result = new Dictionary<string, object>();
        if (I(slide.FollowMasterBackground) == -1) { result["kind"] = "master"; return result; }
        dynamic f = slide.Background.Fill;
        if (I(f.Type) == 1 && (double)f.Transparency == 0)
        {
            result["kind"] = "solid"; result["color"] = Hex(I(f.ForeColor.RGB));
        }
        else if (I(f.Type) == 3 && I(f.GradientColorType) == 2 && I(f.GradientStyle) == 2 && I(f.GradientVariant) == 1)
        {
            result["kind"] = "gradient"; result["from"] = Hex(I(f.ForeColor.RGB)); result["to"] = Hex(I(f.BackColor.RGB));
        }
        else { result["kind"] = "other"; result["label"] = "PowerPoint fill " + S(f.Type); }
        return result;
    }
    static void SetBackground(dynamic slide, Dictionary<string, object> fill)
    {
        string kind = S(fill["kind"]);
        if (kind == "master") { slide.FollowMasterBackground = -1; return; }
        Check(kind == "solid" || kind == "gradient", "请在 PPTX 工作副本中应用此背景。");
        slide.FollowMasterBackground = 0;
        dynamic f = slide.Background.Fill;
        if (kind == "solid") { f.Solid(); f.ForeColor.RGB = Rgb(S(fill["color"])); f.Transparency = 0; }
        else { f.TwoColorGradient(2, 1); f.ForeColor.RGB = Rgb(S(fill["from"])); f.BackColor.RGB = Rgb(S(fill["to"])); }
    }
    // PowerPoint gives a slide from a file what the slides here have behind them. It gets its own
    // again, where it lost it.
    static void KeepBackground(dynamic slide, object background)
    {
        if (background != null && S(D(background)["kind"]) != "master" && I(slide.FollowMasterBackground) == -1)
            SetBackground(slide, D(background));
    }
    static List<string> SelectedSlideIds(dynamic win)
    {
        var ids = new List<string>();
        try
        {
            dynamic selection = win.Selection;
            int type = I(selection.Type);
            if (type < 1 || type > 3) return ids;
            try { foreach (dynamic slide in selection.SlideRange) ids.Add(S(slide.SlideID)); }
            catch (COMException) { ids.Clear(); }
            if (ids.Count == 0 && (type == 2 || type == 3)) ids.Add(S(win.View.Slide.SlideID));
        }
        catch (COMException) { ids.Clear(); }
        return ids;
    }
    // What Apply says when the slides a proposal was made from changed or were deleted. Office.js
    // says the same, and neither names the selection: Apply does not read it.
    const string SlidesChanged = "页面或内容已变化，尚未应用改动。请重新读取并生成方案。";
    const string SlideDeleted = "目标页面已经删除，请重新读取。";
    const string ObjectsChanged = "对象已经变化，没有删除。请再试一次。";
    // What has a fill of its own (shapes, callouts, freeforms, placeholders and text boxes), and what
    // has only a line (lines, linked and embedded pictures). The parts of a table, a chart or a group
    // have theirs.
    static readonly int[] Filled = { 1, 2, 5, 14, 17 }, LineOnly = { 9, 11, 13 };
    // What is fully transparent can't be seen, so it counts as none.
    static bool Clear(dynamic paint)
    {
        try { return Convert.ToDouble(paint.Transparency) >= 0.999; }
        catch (Exception) { return false; }
    }
    // A color, "none", or null for a gradient, a picture or several colors.
    static object PaintColor(dynamic paint, bool solid)
    {
        int visible = I(paint.Visible);
        if (visible == 0 || visible == -1 && Clear(paint)) return "none";
        return visible == -1 && solid ? Hex(I(paint.ForeColor.RGB)) : null;
    }
    static void ReadColors(dynamic sh, Dictionary<string, object> shape)
    {
        int type = I(sh.Type);
        bool fills = Filled.Contains(type);
        if (!fills && !LineOnly.Contains(type)) return;
        try
        {
            shape["line"] = PaintColor(sh.Line, true);
            if (fills && I(sh.Connector) == 0)
                shape["fill"] = PaintColor(sh.Fill, I(sh.Fill.Type) == 1);
        }
        catch (Exception) { }
    }
    static void SetPaint(dynamic paint, string color, bool fill, Stack<Action> undo)
    {
        int visible = I(paint.Visible), old = I(paint.ForeColor.RGB);
        bool solid = !fill || I(paint.Type) == 1, clear = Clear(paint);
        undo.Push(() => { paint.Visible = visible; });
        if (color == "none") { paint.Visible = 0; return; }
        paint.Visible = -1;
        if (solid) undo.Push(() => { paint.ForeColor.RGB = old; });
        else paint.Solid();
        if (clear)
        {
            undo.Push(() => { paint.Transparency = 1f; });
            paint.Transparency = 0f;
        }
        paint.ForeColor.RGB = Rgb(color);
    }
    // How many objects are read in one go. More, over several slides, are asked for by slide: the
    // process has 95 seconds.
    const int OneRead = 350;
    static int CountShapes(dynamic slide)
    {
        int count = 0;
        foreach (object shape in slide.Shapes)
            count++;
        return count;
    }
    // The slides as they are, or for too many of them, only `sizes`: how many objects each has.
    static Dictionary<string, object> Snapshot(dynamic app, string scope, List<string> reviewed = null)
    {
        dynamic doc = app.ActivePresentation, win = app.ActiveWindow;
        var ids = new List<string>();
        foreach (dynamic slide in doc.Slides)
            ids.Add(S(slide.SlideID));
        Check(ids.Count <= 500, "演示稿超过 500 页。");
        var chosen = new List<string>();
        if (reviewed != null)
        {
            // Apply reads the slides the proposal was made from, by ID, whatever is selected now.
            Check(reviewed.All(id => ids.Contains(id)), SlideDeleted);
            chosen.AddRange(reviewed);
        }
        else if (scope == "all")
            chosen.AddRange(ids);
        else
        {
            chosen = SelectedSlideIds(win);
            Check(chosen.Count > 0 && chosen.All(id => ids.Contains(id)), "无法识别选中页，请在 PowerPoint 的缩略图中选择目标页。");
        }
        var size = new { width = (double)doc.PageSetup.SlideWidth, height = (double)doc.PageSetup.SlideHeight };
        if (reviewed == null && chosen.Count > 1)
        {
            var sizes = new List<object>();
            int all = 0;
            foreach (string id in chosen)
            {
                int objects = CountShapes(doc.Slides.FindBySlideID(I(id)));
                all += objects + 2;
                sizes.Add(new { id, objects });
            }
            if (all > OneRead)
                return new Dictionary<string, object> { { "scope", scope }, { "slideIds", ids },
                    { "selectedShapeIds", new List<string>() }, { "size", size }, { "sizes", sizes } };
        }
        var selected = new List<string>();
        bool typing = false;
        if (reviewed == null && scope == "selected" && chosen.Count == 1 &&
            (win.Selection.Type == 2 || win.Selection.Type == 3))
        {
            try
            {
                foreach (dynamic sh in win.Selection.ShapeRange)
                    selected.Add(S(sh.Id));
                // A cursor in a text selects its box as well.
                typing = win.Selection.Type == 3 && selected.Count == 1;
            }
            catch (COMException)
            {
            }
        }
        var slides = new List<object>();
        int skipped = 0;
        foreach (string id in chosen)
        {
            dynamic sl = doc.Slides.FindBySlideID(I(id));
            var shapes = new List<object>();
            string title = null, first = null;
            foreach (dynamic sh in sl.Shapes)
            {
                var shape = new Dictionary<string, object> { { "id", S(sh.Id) },
                                                             { "name", S(sh.Name) },
                                                             { "type", S(sh.Type) },
                                                             { "left", (double)sh.Left },
                                                             { "top", (double)sh.Top },
                                                             { "width", (double)sh.Width },
                                                             { "height", (double)sh.Height } };
                ReadColors(sh, shape);
                if (sh.HasTextFrame == -1)
                {
                    dynamic r = sh.TextFrame.TextRange;
                    string text = Bound(S(r.Text));
                    bool isTitle =
                        sh.Type == 14 && (sh.PlaceholderFormat.Type == 1 || sh.PlaceholderFormat.Type == 3);
                    shape["role"] = isTitle || S(sh.Name).EndsWith("Title") ? "title" : S(sh.Name).EndsWith("Footer") ? "footer" : "body";
                    shape["text"] = text;
                    dynamic f = r.Font;
                    int align = I(r.ParagraphFormat.Alignment);
                    shape["font"] = new { name = S(f.Name), size = (double)f.Size,
                                          color = Hex(I(f.Color.RGB)), bold = I(f.Bold) == -1 };
                    shape["alignment"] = align == 1   ? "Left"
                                         : align == 2 ? "Center"
                                         : align == 3 ? "Right"
                                                      : null;
                    if (first == null && text.Length > 0)
                        first = text;
                    if (isTitle)
                        title = text;
                }
                else
                    skipped++;
                shapes.Add(shape);
            }
            slides.Add(new { id, index = ids.IndexOf(id),
                             title = title ?? first ?? ("第 " + sl.SlideIndex + " 页"), shapes, background = Background(sl) });
        }
        var read = new Dictionary<string, object> { { "scope", scope },
                                                { "slides", slides },
                                                { "slideIds", ids },
                                                { "selectedShapeIds", selected },
                                                { "skipped", skipped },
                                                { "size", size } };
        if (typing) read["typing"] = true;
        return read;
    }
    static object PresentationTarget(dynamic app, dynamic doc, bool selected)
    {
        var slideIds = new List<string>();
        foreach (dynamic slide in doc.Slides)
            slideIds.Add(S(slide.SlideID));
        Check(slideIds.Count <= 500, "演示稿超过 500 页。");
        var target = new Dictionary<string, object> { { "slideIds", slideIds },
            { "size", new { width = (double)doc.PageSetup.SlideWidth, height = (double)doc.PageSetup.SlideHeight } } };
        if (selected)
        {
            Check(slideIds.Count > 0, "当前演示稿没有页面。可选择「插入当前演示稿末尾」。");
            List<string> selectedIds = SelectedSlideIds(app.ActiveWindow);
            Check(selectedIds.Count == 1 && slideIds.Contains(selectedIds[0]),
                  "请在 PowerPoint 的缩略图中只选中一页，再插入。");
            target["afterSlideId"] = selectedIds[0];
        }
        return target;
    }
    // What the snapshot leaves out, for slides that are made again: their tables' cells and the
    // theme's colours. What PowerPoint won't say is left out, and nothing is changed.
    static List<object> TableCells(dynamic table)
    {
        int rows = I(table.Rows.Count), columns = I(table.Columns.Count);
        if (rows > 40 || columns > 12)
            return null;
        var cells = new List<object>();
        for (int r = 1; r <= rows; r++)
        {
            var row = new List<string>();
            for (int c = 1; c <= columns; c++)
                row.Add(S(table.Cell(r, c).Shape.TextFrame.TextRange.Text));
            cells.Add(row);
        }
        return cells;
    }
    // What is said with a slide, for one that is made again: it goes on with the new slide.
    static string Notes(dynamic slide)
    {
        if (I(slide.HasNotesPage) != -1)
            return "";
        foreach (dynamic box in slide.NotesPage.Shapes.Placeholders)
            if (I(box.PlaceholderFormat.Type) == 2)
                return S(box.TextFrame.TextRange.Text);
        return "";
    }
    static object Details(dynamic doc, List<string> ids, bool notes)
    {
        var slides = new List<string>();
        foreach (dynamic slide in doc.Slides)
            slides.Add(S(slide.SlideID));
        Check(ids.All(id => slides.Contains(id)), SlideDeleted);
        if (notes)
        {
            var spoken = new Dictionary<string, object>();
            foreach (string id in ids)
            {
                string text = Notes(doc.Slides.FindBySlideID(I(id)));
                if (text.Length > 0)
                    spoken[id] = text;
            }
            return new { notes = spoken };
        }
        var tables = new List<object>();
        foreach (string id in ids)
        {
            foreach (dynamic shape in doc.Slides.FindBySlideID(I(id)).Shapes)
            {
                try
                {
                    if (I(shape.HasTable) != -1)
                        continue;
                    List<object> rows = TableCells(shape.Table);
                    if (rows != null)
                        tables.Add(new { slideId = id, shapeId = S(shape.Id), rows });
                }
                catch (Exception)
                {
                    // The card says that this table wasn't carried over.
                }
            }
        }
        try
        {
            // In the order of the color scheme: two darks and lights by turns, then the six accents.
            dynamic scheme = doc.Slides.FindBySlideID(I(ids[0])).ThemeColorScheme;
            var accents = new List<string>();
            for (int i = 5; i <= 10; i++)
                accents.Add(Hex(I(scheme.Colors(i).RGB)));
            string light = Hex(I(scheme.Colors(2).RGB)), dark = Hex(I(scheme.Colors(1).RGB));
            return new { tables, colors = new { accents, light, dark } };
        }
        catch (Exception)
        {
            return new { tables };
        }
    }
    static object PowerPoint(dynamic app, Dictionary<string, object> q, string op, string kind)
    {
        if (op == "openDeck")
        {
            app.Presentations.Open(S(q["file"]));
            return null;
        }
        dynamic doc = app.ActivePresentation;
        // PowerPoint.DocumentWindow has no HWND property (unlike Word/Excel windows).
        // Use its documented, read-only caption together with the presentation path.
        object guard = new { name = S(doc.FullName), window = S(app.ActiveWindow.Caption) };
        if (op == "presentationCopy") { doc.SaveCopyAs(S(q["file"]), 24); return null; }
        if (op == "presentationTarget")
            return new { guard, target = PresentationTarget(app, doc, S(Get(q, "position")) == "selected") };
        if (op == "presentation")
        {
            List<string> only = q.ContainsKey("ids") ? A(q["ids"]).Select(S).ToList() : null;
            if (q.ContainsKey("guard"))
                Same(q["guard"], guard);
            Dictionary<string, object> read = Snapshot(app, S(q["scope"]), only);
            if (!read.ContainsKey("sizes"))
                return new { guard, snapshot = read };
            object sizes = read["sizes"];
            read.Remove("sizes");
            return new { guard, sizes, snapshot = read };
        }
        if (op == "selection")
        {
            Dictionary<string, object> snap = Snapshot(app, "selected");
            Check(!snap.ContainsKey("sizes"), "选中的对象过多，请缩小范围。");
            var canonical = D(Json.DeserializeObject(Json.Serialize(snap)));
            var texts = from sl in A(canonical["slides"]) from sh in A(D(sl)["shapes"])
                where D(sh).ContainsKey("text") select S(D(sh)["text"]);
            string text = Bound(string.Join("\n", texts));
            Check(text.Trim().Length > 0, "所选页面没有可读取的文字。");
            return new { guard, text, label = "PowerPoint · 所选页面", writable = false };
        }
        if (op == "target" || op == "write")
        {
            var ids = new List<string>();
            foreach (dynamic s in doc.Slides)
                ids.Add(S(s.SlideID));
            var anchor = new { doc = guard, ids };
            if (op == "target")
                return new { guard = anchor, text = "保留现有页面", label = "PowerPoint · 在末尾添加页面",
                             writable = true };
            Same(q["guard"], anchor, BoxChanged);
            int before = doc.Slides.Count;
            try
            {
                foreach (object v in A(q["value"]))
                {
                    var spec = D(v);
                    dynamic sl = doc.Slides.Add(doc.Slides.Count + 1, 2);
                    sl.Shapes.Title.TextFrame.TextRange.Text = S(spec["title"]);
                    sl.Shapes.Placeholders[2].TextFrame.TextRange.Text =
                        string.Join("\r", A(spec["bullets"]).Select(S));
                }
            }
            catch
            {
                while (doc.Slides.Count > before)
                    doc.Slides[doc.Slides.Count].Delete();
                throw;
            }
            return null;
        }
        Same(q["guard"], guard);
        if (op == "presentationDetails")
            return Details(doc, A(q["ids"]).Select(S).ToList(), q.ContainsKey("notes"));
        if (op == "duplicate")
        {
            CopySlide(app, doc, S(q["id"]), q["after"] == null ? null : S(q["after"]));
            return null;
        }
        if (op == "writeTexts")
        {
            WriteTexts(app, doc, A(q["boxes"]).Select(D).ToList());
            return null;
        }
        if (op == "eraseShapes")
        {
            EraseShapes(app, doc, A(q["objects"]).Select(D).ToList());
            return null;
        }
        if (op == "remove")
            return Remove(app, doc, A(q["ids"]).Select(S).ToList(), S(Get(q, "folder")));
        if (op == "restore")
            return Restore(app, doc, A(q["slides"]).Select(D).ToList(), S(q["folder"]));
        if (op == "append")
        {
            var prepared = D(q["target"]);
            Same(prepared, PresentationTarget(app, doc, prepared.ContainsKey("afterSlideId")));
            if (prepared.ContainsKey("afterSlideId"))
                Check(S(Get(q, "afterSlideId")) == S(prepared["afterSlideId"]), "选中页已变化，请重新选择插入位置。");
            int before = doc.Slides.Count;
            // null is the front.
            int position = !q.ContainsKey("afterSlideId") ? before
                : q["afterSlideId"] == null ? 0 : I(doc.Slides.FindBySlideID(I(q["afterSlideId"])).SlideIndex);
            var originals = A(D(q["target"])["slideIds"]).Select(S).ToArray();
            var added = new List<int>();
            try
            {
                int n = doc.Slides.InsertFromFile(S(q["file"]), position);
                Check(n > 0 && doc.Slides.Count == before+n, "导入页数与预览不一致。");
                for (int i=0;i<originals.Length;i++)
                    Check(S(doc.Slides[i < position ? i+1 : i+n+1].SlideID) == originals[i], "插入位置与预览不一致。");
                for (int i = 1; i <= n; i++)
                    added.Add(I(doc.Slides[position+i].SlideID));
                Check(n == I(q["count"]), "导入页数与预览不一致。");
                object[] backgrounds = A(Get(q, "backgrounds") ?? new object[0]);
                for (int i = 0; i < backgrounds.Length; i++)
                {
                    // Without it the slides are still what was asked for.
                    try { KeepBackground(doc.Slides[position + i + 1], backgrounds[i]); }
                    catch (Exception) { }
                }
            }
            catch
            {
                // Only remove positively identified results of this import.
                foreach (int id in added) doc.Slides.FindBySlideID(id).Delete();
                Check(doc.Slides.Count == before, "可能已插入部分页面，请检查插入位置后再试。");
                throw;
            }
            return null;
        }
        Check(op == "edit", "未知 PowerPoint 操作。");
        var snapshot = D(q["snapshot"]);
        // The guard above checked the presentation. The slides the proposal was made from are read by
        // ID. What is selected now does not matter, nor does anything else that changed since, except
        // the words the proposal would overwrite.
        var reviewed = A(snapshot["slides"]).Select(D).ToList();
        var reviewedIds = reviewed.Select(slide => S(slide["id"])).ToList();
        Dictionary<string, object> now = Snapshot(app, S(snapshot["scope"]), reviewedIds);
        Same(snapshot["size"], now["size"], SlidesChanged);
        var proposal = D(q["proposal"]);
        bool reorders = proposal.ContainsKey("slideOrder");
        if (reorders)
            Same(snapshot["slideIds"], now["slideIds"], SlidesChanged);
        var fills = new List<KeyValuePair<string, Dictionary<string, object>>>();
        foreach (object item in A(Get(proposal, "actions") ?? new object[0]))
        {
            var a = D(item);
            Check(S(a["kind"]) == "background", "在 PPTX 工作副本中使用此操作。");
            Check(reviewedIds.Contains(S(a["slideId"])), "目标页不在选区内。");
            var fill = D(a["fill"]);
            if (S(fill["kind"]) == "reference")
            {
                string source = S(fill["sourceId"]);
                var reference = reviewed.FirstOrDefault(slide => S(slide["id"]) == source);
                Check(reference != null, "参考页不在选区内。");
                fill = D(reference["background"]);
            }
            Dictionary<string, object> old = Background(doc.Slides.FindBySlideID(I(a["slideId"])));
            Check(S(old["kind"]) != "other" && new[] { "master", "solid", "gradient" }.Contains(S(fill["kind"])), "请在 PPTX 工作副本中处理模板或图片背景。");
            fills.Add(new KeyValuePair<string, Dictionary<string, object>>(S(a["slideId"]), fill));
        }
        var left = new List<object>();
        var ready = new List<KeyValuePair<object, Dictionary<string, object>>>();
        foreach (object item in A(proposal["changes"]))
        {
            var change = D(item);
            object shape = FindShape(doc, change);
            string why = shape == null ? "deleted" : Overwrites(shape, reviewed, change) ? "changed" : null;
            if (why == null)
                ready.Add(new KeyValuePair<object, Dictionary<string, object>>(shape, change));
            else
                left.Add(LeftOut(change, why));
        }
        Check(left.Count == 0 || ready.Count > 0 || fills.Count > 0 || reorders, SlidesChanged);
        app.StartNewUndoEntry();
        // The order goes first: if it can't be changed, nothing else has been written.
        if (reorders)
        {
            var previous = A(snapshot["slideIds"]).Select(S).ToArray();
            var scoped = A(proposal["slideOrder"]).Select(S).ToList();
            int at = 0;
            var order = previous.Select(id => scoped.Contains(id) ? scoped[at++] : id).ToArray();
            try
            {
                Reorder(doc, order);
            }
            catch (Exception)
            {
                try { Reorder(doc, previous); }
                catch (Exception) { throw new InvalidOperationException("请在 PowerPoint 中撤销部分改动并检查目标页面。"); }
                throw;
            }
        }
        foreach (var task in fills)
        {
            dynamic target = doc.Slides.FindBySlideID(I(task.Key));
            Dictionary<string, object> old = Background(target);
            try
            {
                SetBackground(target, task.Value);
                Same(task.Value, Background(target));
            }
            catch (Exception)
            {
                try { SetBackground(target, old); }
                catch (Exception) { }
                left.Add(new { slideId = task.Key, why = "refused" });
            }
        }
        foreach (var task in ready)
        {
            var undo = new Stack<Action>();
            try
            {
                ChangeShape(task.Key, task.Value, undo);
            }
            catch (Exception)
            {
                // This object is put back and left out. The others go on.
                while (undo.Count > 0)
                {
                    try { undo.Pop()(); }
                    catch (Exception) { }
                }
                left.Add(LeftOut(task.Value, "refused"));
            }
        }
        return new { left };
    }
    static List<string> SlideIds(dynamic doc)
    {
        var ids = new List<string>();
        foreach (dynamic slide in doc.Slides)
            ids.Add(S(slide.SlideID));
        return ids;
    }
    // An exact copy of a slide, after another one or at the front.
    static void CopySlide(dynamic app, dynamic doc, string id, string after)
    {
        List<string> order = SlideIds(doc);
        Check(order.Contains(id) && (after == null || order.Contains(after)), SlideDeleted);
        app.StartNewUndoEntry();
        string made = S(doc.Slides.FindBySlideID(I(id)).Duplicate().SlideID);
        order.Insert(after == null ? 0 : order.IndexOf(after) + 1, made);
        doc.Slides.FindBySlideID(I(made)).MoveTo(order.IndexOf(made) + 1);
        Same(order, SlideIds(doc), "插入后的页数或位置核对未通过。");
    }
    // Text boxes on top of what is there. The place is set again with the looks: PowerPoint may fit
    // a box to its text while that is written.
    static void WriteTexts(dynamic app, dynamic doc, List<Dictionary<string, object>> boxes)
    {
        List<string> order = SlideIds(doc);
        Check(boxes.All(one => order.Contains(S(one["slideId"]))), SlideDeleted);
        app.StartNewUndoEntry();
        foreach (var one in boxes)
        {
            var box = D(one["box"]);
            dynamic shapes = doc.Slides.FindBySlideID(I(one["slideId"])).Shapes;
            dynamic shape = shapes.AddTextbox(1, Convert.ToSingle(box["left"]), Convert.ToSingle(box["top"]),
                                              Convert.ToSingle(box["width"]), Convert.ToSingle(box["height"]));
            shape.Name = S(box["name"]);
            shape.TextFrame.WordWrap = -1;
            shape.TextFrame.AutoSize = 0;
            ChangeShape(shape, box, new Stack<Action>());
        }
    }
    // All of the objects or none.
    static void EraseShapes(dynamic app, dynamic doc, List<Dictionary<string, object>> objects)
    {
        List<string> order = SlideIds(doc);
        var found = new List<object>();
        foreach (var one in objects)
        {
            Check(order.Contains(S(one["slideId"])), ObjectsChanged);
            object shape = null;
            foreach (dynamic each in doc.Slides.FindBySlideID(I(one["slideId"])).Shapes)
                if (S(each.Id) == S(one["shapeId"]) && S(each.Name) == S(one["name"]))
                    shape = each;
            Check(shape != null, ObjectsChanged);
            found.Add(shape);
        }
        app.StartNewUndoEntry();
        foreach (dynamic shape in found) shape.Delete();
    }
    // Takes slides out. First a copy of the presentation is kept, so that Undo can bring them back:
    // without one, nothing is deleted. Those that were made here needn't come back, and there is no
    // folder.
    static object Remove(dynamic app, dynamic doc, List<string> ids, string folder)
    {
        List<string> order = SlideIds(doc);
        Check(ids.Count > 0 && ids.All(id => order.Contains(id)), SlideDeleted);
        var gone = order.Where(id => ids.Contains(id)).ToList();
        List<object> kept = folder == "" ? null : Keep(doc, order, gone, folder);
        app.StartNewUndoEntry();
        foreach (dynamic one in kept ?? new List<object>())
            if (one.held) doc.Slides.FindBySlideID(I(one.id)).Design.Preserved = -1;
        for (int i = gone.Count - 1; i >= 0; i--)
            doc.Slides.FindBySlideID(I(gone[i])).Delete();
        Same(order.Where(id => !gone.Contains(id)).ToList(), SlideIds(doc), "没有删除全部页面。请在 PowerPoint 中撤销后再试。");
        return kept == null ? null : new { order, kept };
    }
    static List<object> Keep(dynamic doc, List<string> order, List<string> gone, string folder)
    {
        string copy = Path.Combine(folder, KeptDeck);
        doc.SaveCopyAs(copy, 24);
        Check(File.Exists(copy), "PowerPoint 没有交出可以留底的页面，没有删除。");
        var kept = new List<object>();
        var designs = new Dictionary<string, string>();
        foreach (string id in order)
            designs[id] = S(doc.Slides.FindBySlideID(I(id)).Design.Name);
        foreach (string id in gone)
        {
            dynamic slide = doc.Slides.FindBySlideID(I(id));
            Dictionary<string, object> background = Background(slide);
            // What couldn't be put back as it was stays.
            Check(S(background["kind"]) != "other" || KeepsBackground(doc, copy, I(slide.SlideIndex)), SlideLooks);
            // A design goes with the last slide that has it, unless it is to stay.
            string design = designs[id];
            bool last = designs.Values.Distinct().Count() > 1 && !order.Any(one => designs[one] == design && !gone.Contains(one));
            kept.Add(new { id, number = I(slide.SlideIndex), design, held = last && I(slide.Design.Preserved) != -1, layout = I(slide.CustomLayout.Index),
                           background, drawings = I(slide.DisplayMasterShapes) != 0 });
        }
        return kept;
    }
    // A picture or a pattern behind a slide can't be set again here. This tries whether PowerPoint
    // brings it along by itself.
    static bool KeepsBackground(dynamic doc, string copy, int number)
    {
        int last = doc.Slides.Count;
        doc.Slides.InsertFromFile(copy, last, number, number);
        dynamic made = doc.Slides[last + 1];
        bool keeps = I(made.FollowMasterBackground) != -1;
        made.Delete();
        return keeps;
    }
    const string KeptDeck = "deck.pptx";
    const string SlideLooks = "没法原样恢复这一页的背景，所以没有删除它。请直接在 PowerPoint 中操作。";
    // Puts them back, each after the nearest slide before it that is still there: all of them or
    // none, so that it can be tried again. Says which IDs they have now.
    static object Restore(dynamic app, dynamic doc, List<Dictionary<string, object>> slides, string folder)
    {
        string copy = Path.Combine(folder, KeptDeck);
        Check(File.Exists(copy), "无法读取留底的页面。可以用 PowerPoint 的撤销。");
        var ids = new Dictionary<string, string>();
        app.StartNewUndoEntry();
        try
        {
            foreach (var slide in slides)
            {
                List<string> order = SlideIds(doc);
                string anchor = A(slide["after"]).Select(S).Select(id => ids.ContainsKey(id) ? ids[id] : id)
                                                 .FirstOrDefault(id => order.Contains(id));
                int position = anchor == null ? 0 : order.IndexOf(anchor) + 1, number = I(slide["number"]);
                int added = doc.Slides.InsertFromFile(copy, position, number, number);
                Check(added == 1 && doc.Slides.Count == order.Count + 1, "可能只放回了部分页面，请检查后再试。");
                dynamic made = doc.Slides[position + 1];
                ids[S(slide["id"])] = S(made.SlideID);
                // An inserted slide takes the design of the one beside it. Of several, it gets its own.
                foreach (dynamic design in doc.Designs)
                {
                    if (S(design.Name) != S(slide["design"])) continue;
                    if (S(made.Design.Name) != S(design.Name) || I(made.CustomLayout.Index) != I(slide["layout"]))
                        made.CustomLayout = design.SlideMaster.CustomLayouts[I(slide["layout"])];
                    if ((bool)slide["held"]) design.Preserved = 0;
                    break;
                }
                KeepBackground(made, slide["background"]);
                if (!(bool)slide["drawings"]) made.DisplayMasterShapes = 0;
            }
        }
        catch (Exception)
        {
            foreach (string id in ids.Values) doc.Slides.FindBySlideID(I(id)).Delete();
            throw;
        }
        return new { ids };
    }
    static void Reorder(dynamic doc, string[] ids)
    {
        for (int i = 0; i < ids.Length; i++)
            doc.Slides.FindBySlideID(I(ids[i])).MoveTo(i + 1);
    }
    static object LeftOut(Dictionary<string, object> change, string why)
    {
        return new { slideId = S(change["slideId"]), shapeId = S(change["shapeId"]), why };
    }
    static object FindShape(dynamic doc, Dictionary<string, object> change)
    {
        string id = S(change["shapeId"]);
        foreach (dynamic candidate in doc.Slides.FindBySlideID(I(change["slideId"])).Shapes)
            if (S(candidate.Id) == id)
                return candidate;
        return null;
    }
    // A model writes \n. PowerPoint has \r between paragraphs and \v within one.
    static string Lines(object text)
    {
        return S(text).Replace("\r\n", "\n").Replace('\r', '\n').Replace('\v', '\n');
    }
    // Words edited since are never overwritten, unless they are the ones asked for.
    static bool Overwrites(dynamic shape, List<Dictionary<string, object>> reviewed, Dictionary<string, object> change)
    {
        if (!change.ContainsKey("text") || shape.HasTextFrame != -1)
            return false;
        string slideId = S(change["slideId"]), shapeId = S(change["shapeId"]);
        var before = A(reviewed.First(slide => S(slide["id"]) == slideId)["shapes"]).Select(D)
                         .First(known => S(known["id"]) == shapeId);
        string words = Lines(shape.TextFrame.TextRange.Text);
        return words != Lines(Get(before, "text")) && words != Lines(change["text"]);
    }
    static void ChangeShape(dynamic shape, Dictionary<string, object> p, Stack<Action> undo)
    {
        dynamic r = shape.HasTextFrame == -1 ? shape.TextFrame.TextRange : null;
        if (p.ContainsKey("text"))
        {
            string old = S(r.Text);
            r.Text = S(p["text"]);
            undo.Push(() => { r.Text = old; });
        }
        if (p.ContainsKey("fontName"))
        {
            string old = S(r.Font.Name);
            r.Font.Name = S(p["fontName"]);
            undo.Push(() => { r.Font.Name = old; });
        }
        if (p.ContainsKey("fontSize"))
        {
            float old = r.Font.Size;
            r.Font.Size = Convert.ToSingle(p["fontSize"]);
            undo.Push(() => { r.Font.Size = old; });
        }
        if (p.ContainsKey("fontColor"))
        {
            int old = r.Font.Color.RGB;
            r.Font.Color.RGB = Rgb(S(p["fontColor"]));
            undo.Push(() => { r.Font.Color.RGB = old; });
        }
        if (p.ContainsKey("bold"))
        {
            int old = r.Font.Bold;
            r.Font.Bold = (bool)p["bold"] ? -1 : 0;
            undo.Push(() => { r.Font.Bold = old; });
        }
        if (p.ContainsKey("alignment"))
        {
            int old = r.ParagraphFormat.Alignment;
            string v = S(p["alignment"]);
            r.ParagraphFormat.Alignment = v == "Left" ? 1 : v == "Center" ? 2 : 3;
            undo.Push(() => { r.ParagraphFormat.Alignment = old; });
        }
        if (p.ContainsKey("left"))
        {
            float old = shape.Left;
            shape.Left = Convert.ToSingle(p["left"]);
            undo.Push(() => { shape.Left = old; });
        }
        if (p.ContainsKey("top"))
        {
            float old = shape.Top;
            shape.Top = Convert.ToSingle(p["top"]);
            undo.Push(() => { shape.Top = old; });
        }
        if (p.ContainsKey("width"))
        {
            float old = shape.Width;
            shape.Width = Convert.ToSingle(p["width"]);
            undo.Push(() => { shape.Width = old; });
        }
        if (p.ContainsKey("height"))
        {
            float old = shape.Height;
            shape.Height = Convert.ToSingle(p["height"]);
            undo.Push(() => { shape.Height = old; });
        }
        // Last: a gradient or a picture that gave way to a color can't be put back from here.
        if (p.ContainsKey("lineColor")) SetPaint(shape.Line, S(p["lineColor"]), false, undo);
        if (p.ContainsKey("fillColor")) SetPaint(shape.Fill, S(p["fillColor"]), true, undo);
    }
    internal static bool SameInstance(object left, object right)
    {
        if (ReferenceEquals(left, right))
            return left != null;
        if (left == null || right == null || !Marshal.IsComObject(left) || !Marshal.IsComObject(right))
            return false;
        IntPtr a = IntPtr.Zero, b = IntPtr.Zero;
        try
        {
            a = Marshal.GetIUnknownForObject(left);
            b = Marshal.GetIUnknownForObject(right);
            return a == b;
        }
        finally
        {
            if (a != IntPtr.Zero) Marshal.Release(a);
            if (b != IntPtr.Zero) Marshal.Release(b);
        }
    }
    internal static void CheckWindow(object application, object window)
    {
        Check(application != null && window != null, "Office 窗口已关闭，请重新打开侧边栏。");
        dynamic app = application;
        Check(SameInstance((object)app.ActiveWindow, window),
              "当前 Office 窗口与此侧边栏不一致，请回到原窗口后重试。");
    }
    // Which file is in front, by its place, and nothing of what is in it.
    static string OpenFile(dynamic app, string host)
    {
        dynamic doc = host == "word" ? app.ActiveDocument : host == "excel" ? app.ActiveWorkbook : app.ActivePresentation;
        return doc == null ? null : S(doc.FullName);
    }
    // The embedded control invokes this on its Office UI thread, using the exact
    // application/window supplied by the ribbon. The standalone helper keeps its
    // existing active-application behavior by passing no bound window.
    internal static object Dispatch(object application, object window, string host,
                                    Dictionary<string, object> q)
    {
        Check(host == "word" || host == "excel" || host == "powerpoint", "未知 Office 应用。");
        Check(S(Get(q, "host")) == host, "Office 应用与侧边栏不一致。");
        if (window != null) CheckWindow(application, window);
        string op = S(Get(q, "op")), kind = S(Get(q, "kind"));
        dynamic app = application;
        if (op == "file") return OpenFile(app, host);
        bool isWhole = op == "document" || op == "documentRun";
        return host == "word" ? isWhole ? WholeDocument(app, q, op, window != null) : Word(app, q, op, kind)
               : host != "excel" ? PowerPoint(app, q, op, kind)
               : op == "workbook" || op == "workbookRun" ? Workbook(app, q, op, window != null)
               : Excel(app, q, op, kind);
    }
    [STAThread]
    static void Main()
    {
        Console.InputEncoding = new UTF8Encoding(false);
        Console.OutputEncoding = new UTF8Encoding(false);
        try
        {
            var q = D(Json.DeserializeObject(Console.In.ReadToEnd()));
            string h = S(q["host"]);
            string id = h == "word"         ? "Word.Application"
                        : h == "excel"      ? "Excel.Application"
                        : h == "powerpoint" ? "PowerPoint.Application"
                                            : null;
            Check(id != null, "未知 Office 应用。");
            dynamic app = Marshal.GetActiveObject(id);
            object result = Dispatch((object)app, null, h, q);
            Console.Write(Json.Serialize(new { ok = true, value = result }));
        }
        catch (Exception e)
        {
            Console.Write(Json.Serialize(
                new { ok = false,
                      message = e is InvalidOperationException
                                    ? e.Message
                                    : "无法完成 Office 操作。请打开可编辑文档，检查当前选区，然后重试。" }));
        }
    }
}
}
