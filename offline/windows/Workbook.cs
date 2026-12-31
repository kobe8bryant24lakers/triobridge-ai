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
// The whole workbook through Excel's object model. What is done is worked out by the page
// (src/agent/book): here each step is only carried out, and says what was there before.
internal partial class Office
{
    const int XlNone = -4142;
    const string OtherBook = "当前是另一个工作簿，没有改动。请回到原来的工作簿再试。";
    const string CellEditing = "有单元格正在编辑，请先按回车或 Esc，再试一次。";
    const string NotAccepted = "Excel 没有接受这项改动。";
    const string OtherValidation = "这些单元格已有其他的数据验证，没有改动。";
    static readonly Dictionary<string, int> ChartKinds = new Dictionary<string, int> {
        { "column", 51 }, { "bar", 57 }, { "line", 4 }, { "area", 1 }, { "pie", 5 },
        { "doughnut", -4120 }, { "scatter", -4169 }, { "stacked column", 52 }, { "stacked bar", 58 }
    };
    static readonly Dictionary<int, string> CellErrors = new Dictionary<int, string> {
        { 2000, "#NULL!" }, { 2007, "#DIV/0!" }, { 2015, "#VALUE!" }, { 2023, "#REF!" },
        { 2029, "#NAME?" }, { 2036, "#NUM!" }, { 2042, "#N/A" }, { 2043, "#GETTING_DATA" },
        { 2045, "#SPILL!" }, { 2049, "#FIELD!" }, { 2050, "#CALC!" }
    };

    // A helper outside Excel has 95 seconds and may say six million characters, and nothing in the
    // window can be pressed while the pane is at work. So it stops in time, and is asked for the rest.
    const int MostSaid = 1500000, MostOfOne = 4000000;
    internal static int SecondsOutside = 40, SecondsInside = 2;

    static object Workbook(dynamic app, Dictionary<string, object> q, string op, bool inside)
    {
        try
        {
            dynamic book = app.ActiveWorkbook;
            Check((object)book != null, "请先在 Excel 中打开一个工作簿。");
            string key = S(book.FullName);
            if (op == "workbook")
            {
                var open = new List<string>();
                foreach (dynamic one in app.Workbooks) open.Add(S(one.FullName));
                return new { guard = key, open, info = BookInfo(app, book) };
            }
            Same(q["guard"], key, OtherBook);
            spills = Spills(book);
            return CarryOut(app, book, A(q["steps"]).Select(D).ToList(), inside ? SecondsInside : SecondsOutside);
        }
        catch (COMException error)
        {
            throw new InvalidOperationException(Refusal(error));
        }
    }
    static object CarryOut(dynamic app, dynamic book, List<Dictionary<string, object>> steps, int seconds)
    {
        Check(steps.All(step => Reads.Contains(S(step["do"]))) || !(bool)book.ReadOnly, "工作簿为只读。");
        var replies = new List<object>();
        string failed = null;
        int said = 0;
        var clock = Stopwatch.StartNew();
        bool updating = app.ScreenUpdating;
        app.ScreenUpdating = false;
        // Excel lets a table grow over what is written next to it, and fills a formula down its
        // column. The steps say all of it themselves.
        dynamic habits = app.AutoCorrect;
        bool expands = habits.AutoExpandListRange, fills = habits.AutoFillFormulasInLists;
        if (expands) habits.AutoExpandListRange = false;
        if (fills) habits.AutoFillFormulasInLists = false;
        try
        {
            foreach (var step in steps)
            {
                if (replies.Count > 0 && (clock.Elapsed.TotalSeconds > seconds || said > MostSaid)) break;
                try
                {
                    object reply = Carry(app, book, step, (Func<bool>)(() => clock.Elapsed.TotalSeconds < seconds));
                    int length = Reads.Contains(S(step["do"])) ? Encoding.UTF8.GetByteCount(Json.Serialize(reply)) : 0;
                    if (length > MostOfOne)
                    {
                        replies.Add(new Dictionary<string, object> { { "long", true } });
                        break;
                    }
                    said += length;
                    replies.Add(reply);
                }
                catch (Exception error)
                {
                    failed = Refusal(error);
                    break;
                }
            }
        }
        finally
        {
            if (expands) habits.AutoExpandListRange = true;
            if (fills) habits.AutoFillFormulasInLists = true;
            app.ScreenUpdating = updating;
        }
        return new { replies, failed };
    }
    static readonly string[] Reads = { "cells", "looks", "select" };
    // In the older way, that of an Excel before 2021, no formula fills several cells: =UNIQUE(A2:A9)
    // would become =@UNIQUE(A2:A9), and give one value.
    static bool spills;
    static bool Spills(dynamic book)
    {
        try
        {
            object formula = book.Worksheets[1].Range["A1"].Formula2;
            return true;
        }
        catch (Exception)
        {
            return false;
        }
    }
    static void Put(dynamic range, object entries)
    {
        if (spills) range.Formula2 = entries;
        else range.Formula = entries;
    }
    static string Refusal(Exception error)
    {
        if (error is InvalidOperationException && !(error is Microsoft.CSharp.RuntimeBinder.RuntimeBinderException))
            return error.Message;
        var com = error as COMException;
        // Excel is busy with a cell that somebody is typing into, or with a dialog.
        if (com != null && ((uint)com.ErrorCode == 0x800AC472 || (uint)com.ErrorCode == 0x80010001))
            return CellEditing;
        return NotAccepted;
    }
    static string Plain(object address)
    {
        return S(address).Replace("$", "");
    }

    static object BookInfo(dynamic app, dynamic book)
    {
        string front = S(book.ActiveSheet.Name);
        var sheets = new List<object>();
        var names = new List<string>();
        foreach (dynamic sheet in book.Worksheets)
        {
            string name = S(sheet.Name);
            names.Add(name);
            sheets.Add(SheetInfo(app, sheet, name == front));
        }
        string[] selected = { };
        try
        {
            selected = Plain(app.ActiveWindow.RangeSelection.Address).Split(',');
        }
        catch (Exception) { }
        var known = new List<object>();
        foreach (dynamic one in book.Names)
        {
            if (known.Count >= 100) break;
            try
            {
                if ((bool)one.Visible) known.Add(new { name = S(one.Name), refers = S(one.RefersTo) });
            }
            catch (Exception) { }
        }
        return new { name = S(book.Name), sheets, active = names.Contains(front) ? front : names[0], selected,
                     names = known, manual = I(app.Calculation) == -4135, since1904 = (bool)book.Date1904,
                     currency = S(app.International[25]) };
    }
    // A number format with the sign that is shown: Excel says $ for the currency of the computer.
    static object Code(dynamic range)
    {
        object code = range.NumberFormat;
        var text = code as string;
        if (text == null || !text.Contains("$")) return code;
        string sign = S(range.Application.International[25]);
        if (sign == "" || sign == "$") return code;
        return Regex.Replace(text, "\"[^\"]*\"|\\\\.|\\[[^\\]]*\\]|\\$", (MatchEvaluator)(part =>
            part.Value == "$" || part.Value == "\"$\"" ? "\"" + sign + "\"" : part.Value));
    }
    static object SheetInfo(dynamic app, dynamic sheet, bool inFront)
    {
        var info = new Dictionary<string, object>();
        info["name"] = S(sheet.Name);
        string used = UsedCells(app, sheet);
        if (used != null) info["used"] = used;
        if (I(sheet.Visible) != -1) info["hidden"] = true;
        if ((bool)sheet.ProtectContents) info["locked"] = true;
        var tables = new List<object>();
        foreach (dynamic table in sheet.ListObjects)
            tables.Add(new { name = S(table.Name), range = Plain(table.Range.Address), totals = (bool)table.ShowTotals });
        info["tables"] = tables;
        var charts = new List<object>();
        foreach (dynamic holder in sheet.ChartObjects())
        {
            dynamic chart = holder.Chart;
            charts.Add(new { name = S(holder.Name), title = ChartTitle(chart), type = ChartKind(chart) });
        }
        info["charts"] = charts;
        var pivots = new List<string>();
        foreach (dynamic pivot in sheet.PivotTables())
            pivots.Add(Plain(pivot.TableRange2.Address));
        if (pivots.Count > 0) info["pivots"] = pivots;
        // Only the window knows what is frozen, and only of the sheet it shows.
        if (inFront) try
        {
            dynamic window = app.ActiveWindow;
            if ((bool)window.FreezePanes)
                info["frozen"] = new { rows = I(window.SplitRow), columns = I(window.SplitColumn) };
        }
        catch (Exception) { }
        if ((bool)sheet.AutoFilterMode)
            info["filter"] = new { range = Plain(sheet.AutoFilter.Range.Address), hides = (bool)sheet.FilterMode };
        return info;
    }
    // The cells with something in them. Excel counts those that only look like something as well,
    // which can be a whole column.
    static string UsedCells(dynamic app, dynamic sheet)
    {
        dynamic used = sheet.UsedRange;
        if (Convert.ToDouble(app.WorksheetFunction.CountA(used)) == 0) return null;
        dynamic lastRow = used.Find("*", Type.Missing, -4123, 2, 1, 2, false);
        dynamic lastColumn = used.Find("*", Type.Missing, -4123, 2, 2, 2, false);
        if ((object)lastRow == null || (object)lastColumn == null) return Plain(used.Address);
        return Plain(sheet.Range[used.Cells[1, 1], sheet.Cells[I(lastRow.Row), I(lastColumn.Column)]].Address);
    }
    static string ChartTitle(dynamic chart)
    {
        try
        {
            return (bool)chart.HasTitle ? S(chart.ChartTitle.Text) : "";
        }
        catch (Exception)
        {
            return "";
        }
    }
    static string ChartKind(dynamic chart)
    {
        try
        {
            int kind = I(chart.ChartType);
            if (kind == 65) return "line";
            return ChartKinds.Where(one => one.Value == kind).Select(one => one.Key).FirstOrDefault();
        }
        catch (Exception)
        {
            // Several kinds in one chart.
            return null;
        }
    }

    static object Carry(dynamic app, dynamic book, Dictionary<string, object> step, Func<bool> goOn)
    {
        string what = S(step["do"]);
        if (what == "addSheet") return AddSheet(app, book, step);
        if (what == "removeSheet")
        {
            bool alerts = app.DisplayAlerts;
            app.DisplayAlerts = false;
            try
            {
                book.Worksheets[S(step["name"])].Delete();
            }
            finally
            {
                app.DisplayAlerts = alerts;
            }
            return new { };
        }
        if (what == "renameSheet")
        {
            book.Worksheets[S(step["name"])].Name = S(step["to"]);
            return new { };
        }
        dynamic sheet = book.Worksheets[S(step["sheet"])];
        dynamic range = Get(step, "range") == null ? null : sheet.Range[S(step["range"])];
        switch (what)
        {
            case "cells":
                return ReadCells(range, goOn);
            case "looks":
                return ReadLooks(range, A(step["keys"]).Select(S).ToList(), goOn);
            case "write":
                WriteCells(range, A(step["cells"]).Select(A).ToList());
                return new { };
            case "style":
                Paint(range, D(step["look"]));
                return new { };
            case "likewise":
                Likewise(range, sheet.Range[S(step["from"])]);
                return new { };
            case "width":
                return Widths(range, step["to"]);
            case "insert":
                range.Insert(S(step["move"]) == "down" ? -4121 : -4161);
                return new { };
            case "delete":
                range.Delete(S(step["move"]) == "up" ? -4162 : -4159);
                return new { };
            case "sort":
                // Rows that are the same by one column keep their order, so the last column comes first.
                foreach (var by in A(step["by"]).Select(D).Reverse())
                    range.Sort(range.Columns[I(by["column"]) + 1], (bool)by["down"] ? 2 : 1, Type.Missing, Type.Missing,
                               Type.Missing, Type.Missing, Type.Missing, 2, 1, false, 1, 1, 0, 0, 0);
                return new { };
            case "addTable":
            {
                dynamic table = sheet.ListObjects.Add(1, range, Type.Missing, 1);
                try
                {
                    if (Get(step, "name") != null) table.Name = S(step["name"]);
                    table.TableStyle = Get(step, "style") == null ? "TableStyleMedium2" : S(step["style"]);
                    return new { name = S(table.Name) };
                }
                catch
                {
                    Unlist(table);
                    throw;
                }
            }
            case "removeTable":
                Unlist(sheet.ListObjects[S(step["name"])]);
                return new { };
            case "resizeTable":
                sheet.ListObjects[S(step["name"])].Resize(range);
                return new { };
            case "totals":
                sheet.ListObjects[S(step["name"])].ShowTotals = (bool)step["on"];
                return new { };
            case "addChart":
                return new { name = AddChart(book, sheet, D(step["chart"])) };
            case "removeChart":
                sheet.ChartObjects(S(step["name"])).Delete();
                return new { };
            case "changeChart":
                return ChangeChart(sheet.ChartObjects(S(step["name"])).Chart, step);
            case "addRule":
                return new { name = AddRule(app, range, D(step["rule"])) };
            case "removeRule":
                RemoveRule(range, S(step["id"]));
                return new { };
            case "options":
                return Dropdown(range, Get(step, "list"));
            case "freeze":
                return Freeze(app, book, sheet, I(step["rows"]), I(step["columns"]));
            case "filter":
                return Filter(sheet, range, Get(step, "by"));
            case "select":
                sheet.Activate();
                range.Select();
                return new { };
        }
        throw new InvalidOperationException("未知 Excel 操作。");
    }

    static void Unlist(dynamic table)
    {
        // Its looks would stay behind as those of the cells.
        table.TableStyle = "";
        table.Unlist();
    }
    static object AddSheet(dynamic app, dynamic book, Dictionary<string, object> step)
    {
        dynamic front = book.ActiveSheet;
        dynamic after = Get(step, "after") == null ? book.Worksheets[book.Worksheets.Count]
                                                   : book.Worksheets[S(step["after"])];
        dynamic added = book.Worksheets.Add(Type.Missing, after);
        try
        {
            added.Name = S(step["name"]);
        }
        catch
        {
            bool alerts = app.DisplayAlerts;
            app.DisplayAlerts = false;
            try { added.Delete(); }
            finally { app.DisplayAlerts = alerts; }
            throw;
        }
        front.Activate();
        return new { name = S(added.Name) };
    }

    static object CellValue(object value)
    {
        // A number is a double here: a whole number stands for an error.
        if (value is int)
        {
            string error;
            return CellErrors.TryGetValue((int)value & 0xFFFF, out error) ? error : "#VALUE!";
        }
        var text = value as string;
        return text != null && text.Length == 0 ? null : value;
    }
    static object[,] Matrix(object value)
    {
        var many = value as object[,];
        if (many != null) return many;
        // As Excel has them, from one on.
        var one = (object[,])Array.CreateInstance(typeof(object), new[] { 1, 1 }, new[] { 1, 1 });
        one[1, 1] = value;
        return one;
    }
    static object ReadCells(dynamic range, Func<bool> goOn)
    {
        object[,] values = Matrix(range.Value2), written = Matrix(spills ? range.Formula2 : range.Formula);
        int rows = values.GetLength(0), columns = values.GetLength(1);
        var all = new List<object[]>();
        var formulas = new List<object[]>();
        for (int r = 1; r <= rows; r++)
        {
            var row = new object[columns];
            for (int c = 1; c <= columns; c++)
            {
                row[c - 1] = CellValue(values[r, c]);
                var formula = written[r, c] as string;
                // A text that begins with = is no formula: it is its own value.
                if (formula != null && formula.StartsWith("=") && !formula.Equals(values[r, c]))
                    formulas.Add(new object[] { r - 1, c - 1, formula });
            }
            all.Add(row);
        }
        var formats = new List<object>();
        List<string> rest = Split(range, goOn, (Func<dynamic, bool>)(part => {
            object code = Code(part);
            if (!(code is string)) return false;
            formats.Add(new { range = Plain(part.Address), code });
            return true;
        }));
        return new { values = all, formulas, formats, rest };
    }
    // Cuts a range until `take` can say one thing of each part, columns first: they mostly look alike.
    // What there was no more time for is given back.
    static List<string> Split(dynamic range, Func<bool> goOn, Func<dynamic, bool> take)
    {
        var open = new Stack<object>();
        open.Push(range);
        while (open.Count > 0)
        {
            if (!goOn()) return open.Select(left => Plain(((dynamic)left).Address)).Cast<string>().ToList();
            dynamic part = open.Pop();
            if (take(part)) continue;
            int rows = I(part.Rows.Count), columns = I(part.Columns.Count);
            if (rows == 1 && columns == 1) continue;
            bool across = columns > 1;
            int half = (across ? columns : rows) / 2;
            dynamic first = part.Resize[across ? rows : half, across ? half : columns];
            dynamic rest = part.Offset[across ? 0 : half, across ? half : 0]
                               .Resize[across ? rows : rows - half, across ? columns - half : columns];
            open.Push(rest);
            open.Push(first);
        }
        return null;
    }

    static object ReadLooks(dynamic range, List<string> keys, Func<bool> goOn)
    {
        var blocks = new List<object>();
        List<string> rest = Split(range, goOn, (Func<dynamic, bool>)(part => {
            Dictionary<string, object> look = LookOf(part, keys);
            if (look == null) return false;
            blocks.Add(new { range = Plain(part.Address), look });
            return true;
        }));
        return new { blocks, rest };
    }
    static bool Mixed(object value)
    {
        return value == null || value is DBNull;
    }
    // How all cells of a part look, or nothing when they differ.
    static Dictionary<string, object> LookOf(dynamic part, List<string> keys)
    {
        var look = new Dictionary<string, object>();
        dynamic font = part.Font;
        foreach (string key in keys)
        {
            object value = null;
            switch (key)
            {
                case "number": value = Code(part); break;
                case "bold": value = font.Bold; break;
                case "italic": value = font.Italic; break;
                case "underline":
                    value = font.Underline;
                    if (!Mixed(value)) value = I(value) != XlNone;
                    break;
                case "color":
                    value = font.Color;
                    if (!Mixed(value)) value = Hex(I(value));
                    break;
                case "size":
                    value = font.Size;
                    if (!Mixed(value)) value = Convert.ToDouble(value, CultureInfo.InvariantCulture);
                    break;
                case "font": value = font.Name; break;
                case "fill": value = FillOf(part.Interior); break;
                case "align":
                    value = part.HorizontalAlignment;
                    if (!Mixed(value))
                        value = I(value) == -4131 ? "left" : I(value) == -4108 ? "center" : I(value) == -4152 ? "right" : "general";
                    break;
                case "wrap": value = part.WrapText; break;
                case "lines": value = LinesOf(part); break;
            }
            if (Mixed(value)) return null;
            look[key] = value;
        }
        return look;
    }
    static object FillOf(dynamic interior)
    {
        object pattern = interior.Pattern, index = interior.ColorIndex;
        if (Mixed(pattern) || Mixed(index)) return null;
        if (I(pattern) == XlNone) return "none";
        int color = I(interior.Color);
        // Several colors that are alike are told as black.
        return color == 0 && I(index) != 1 ? null : Hex(color);
    }
    static readonly Dictionary<string, int> Edges = new Dictionary<string, int> {
        { "top", 8 }, { "bottom", 9 }, { "left", 7 }, { "right", 10 }, { "rows", 12 }, { "columns", 11 }
    };
    static string LineOf(dynamic border)
    {
        object style = border.LineStyle;
        if (Mixed(style)) return null;
        if (I(style) == XlNone) return "none";
        object weight = border.Weight, color = border.Color;
        if (Mixed(weight) || Mixed(color)) return null;
        string kind = I(style) == -4119 ? "double" : I(weight) == 4 ? "thick" : I(weight) == -4138 ? "medium" : "thin";
        return kind + " " + Hex(I(color));
    }
    // The lines around cells and between them, or of each cell when they are all the same.
    static object LinesOf(dynamic part)
    {
        int rows = I(part.Rows.Count), columns = I(part.Columns.Count);
        string all = rows * columns > 1 ? LineOf(part.Borders) : null;
        var lines = new Dictionary<string, object>();
        foreach (var edge in Edges)
        {
            if (edge.Key == "rows" && (rows < 2 || all != null) || edge.Key == "columns" && (columns < 2 || all != null))
                continue;
            string line = all ?? LineOf(part.Borders[edge.Value]);
            if (line == null) return null;
            lines[edge.Key] = line;
        }
        return lines;
    }

    static void WriteCells(dynamic range, List<object[]> cells)
    {
        int rows = cells.Count, columns = cells[0].Length;
        if (cells.All(row => row.All(entry => entry != null)))
        {
            Put(range, Entries(cells, 0, rows, 0, columns));
            return;
        }
        // Nothing leaves a cell as it is, so only what is given is written, column by column.
        for (int c = 0; c < columns; c++)
            for (int r = 0; r < rows; r++)
            {
                if (cells[r][c] == null) continue;
                int end = r;
                while (end < rows && cells[end][c] != null) end++;
                Put(range.Cells[r + 1, c + 1].Resize[end - r, 1], Entries(cells, r, end, c, c + 1));
                r = end;
            }
    }
    static object[,] Entries(List<object[]> cells, int top, int bottom, int left, int right)
    {
        var some = new object[bottom - top, right - left];
        for (int r = top; r < bottom; r++)
            for (int c = left; c < right; c++)
            {
                object entry = cells[r][c];
                some[r - top, c - left] = entry is string || entry is bool ? entry : Convert.ToDouble(entry, CultureInfo.InvariantCulture);
            }
        return some;
    }

    static void Paint(dynamic range, Dictionary<string, object> look)
    {
        foreach (var one in look)
        {
            object value = one.Value;
            switch (one.Key)
            {
                case "number": range.NumberFormat = S(value); break;
                case "bold": range.Font.Bold = (bool)value; break;
                case "italic": range.Font.Italic = (bool)value; break;
                case "underline": range.Font.Underline = (bool)value ? 2 : XlNone; break;
                case "color": range.Font.Color = Rgb(S(value)); break;
                case "size": range.Font.Size = Convert.ToDouble(value, CultureInfo.InvariantCulture); break;
                case "font": range.Font.Name = S(value); break;
                case "fill":
                    if (S(value) == "none") range.Interior.Pattern = XlNone;
                    else range.Interior.Color = Rgb(S(value));
                    break;
                case "align":
                    string align = S(value);
                    range.HorizontalAlignment = align == "left" ? -4131 : align == "center" ? -4108 : align == "right" ? -4152 : 1;
                    break;
                case "wrap": range.WrapText = (bool)value; break;
                case "lines":
                    foreach (var line in D(value))
                    {
                        // There is nothing between the rows of a single one.
                        if (line.Key == "rows" && I(range.Rows.Count) < 2 || line.Key == "columns" && I(range.Columns.Count) < 2)
                            continue;
                        dynamic border = range.Borders[Edges[line.Key]];
                        string[] parts = S(line.Value).Split(' ');
                        if (parts[0] == "none") { border.LineStyle = XlNone; continue; }
                        border.LineStyle = parts[0] == "double" ? -4119 : 1;
                        if (parts[0] != "double") border.Weight = parts[0] == "thick" ? 4 : parts[0] == "medium" ? -4138 : 2;
                        border.Color = Rgb(parts[1]);
                    }
                    break;
            }
        }
    }
    static readonly List<string> AllLooks = new List<string> {
        "number", "bold", "italic", "underline", "color", "fill", "size", "font", "align", "wrap", "lines"
    };
    // Pasting the looks would take the clipboard from the person.
    static void Likewise(dynamic range, dynamic from)
    {
        int down = I(range.Row) - I(from.Row), right = I(range.Column) - I(from.Column);
        Split(from, (Func<bool>)(() => true), (Func<dynamic, bool>)(part => {
            Dictionary<string, object> look = LookOf(part, AllLooks);
            if (look == null) return false;
            var lines = D(look["lines"]);
            if (!lines.ContainsKey("rows")) lines["rows"] = lines["bottom"];
            if (!lines.ContainsKey("columns")) lines["columns"] = lines["right"];
            Paint(part.Offset[down, right], look);
            return true;
        }));
    }
    static object Widths(dynamic range, object to)
    {
        int columns = I(range.Columns.Count);
        var before = new List<double>();
        for (int c = 1; c <= columns; c++)
            before.Add(Convert.ToDouble(range.Columns[c].ColumnWidth));
        var given = to is string ? null : A(to);
        if (given == null) range.Columns.AutoFit();
        for (int c = 1; c <= columns; c++)
        {
            double width = given == null ? Math.Max(before[c - 1], Math.Min(60, Convert.ToDouble(range.Columns[c].ColumnWidth)))
                                         : Convert.ToDouble(given[c - 1], CultureInfo.InvariantCulture);
            range.Columns[c].ColumnWidth = width;
        }
        return new { widths = before };
    }

    static dynamic RangeOf(dynamic book, string address)
    {
        int at = address.LastIndexOf('!');
        string sheet = address.Substring(0, at);
        if (sheet.StartsWith("'")) sheet = sheet.Substring(1, sheet.Length - 2).Replace("''", "'");
        return book.Worksheets[sheet].Range[address.Substring(at + 1)];
    }
    static string AddChart(dynamic book, dynamic sheet, Dictionary<string, object> spec)
    {
        int kind = ChartKinds[S(spec["type"])];
        dynamic at = sheet.Range[S(spec["at"])];
        double left = Convert.ToDouble(at.Left), top = Convert.ToDouble(at.Top);
        double width = Convert.ToDouble(spec["width"], CultureInfo.InvariantCulture),
               height = Convert.ToDouble(spec["height"], CultureInfo.InvariantCulture);
        dynamic holder;
        try
        {
            holder = sheet.Shapes.AddChart2(-1, kind, left, top, width, height);
        }
        catch (Exception)
        {
            holder = sheet.Shapes.AddChart(kind, left, top, width, height);
        }
        dynamic chart = holder.Chart;
        try
        {
            // Excel begins with what is around the cursor.
            while (I(chart.SeriesCollection().Count) > 0)
                chart.SeriesCollection(1).Delete();
            var all = A(spec["series"]).Select(D).ToList();
            foreach (var one in all)
            {
                dynamic series = chart.SeriesCollection().NewSeries();
                series.Values = RangeOf(book, S(one["values"]));
                if (Get(spec, "labels") != null) series.XValues = RangeOf(book, S(spec["labels"]));
                if (Get(one, "nameAt") != null) series.Name = "=" + S(RangeOf(book, S(one["nameAt"])).Address[true, true, 1, true]);
                else if (Get(one, "name") != null) series.Name = S(one["name"]);
            }
            chart.ChartType = kind;
            chart.HasTitle = true;
            chart.ChartTitle.Text = S(spec["title"]);
            bool legend = all.Count > 1 || kind == 5 || kind == -4120;
            chart.HasLegend = legend;
            if (legend) chart.Legend.Position = -4107;
            return S(holder.Name);
        }
        catch
        {
            holder.Delete();
            throw;
        }
    }
    static object ChangeChart(dynamic chart, Dictionary<string, object> step)
    {
        var before = new { type = ChartKind(chart), title = ChartTitle(chart) };
        if (Get(step, "type") != null) chart.ChartType = ChartKinds[S(step["type"])];
        if (Get(step, "title") != null)
        {
            string title = S(step["title"]);
            chart.HasTitle = title.Length > 0;
            if (title.Length > 0) chart.ChartTitle.Text = title;
        }
        return new { chart = before };
    }

    static string AddRule(dynamic app, dynamic range, Dictionary<string, object> rule)
    {
        var when = D(rule["when"]);
        string kind = S(when["is"]);
        dynamic rules = range.FormatConditions, added;
        var operators = new Dictionary<string, int> {
            { "equal", 3 }, { "above", 5 }, { "below", 6 }, { "at least", 7 }, { "at most", 8 }
        };
        if (operators.ContainsKey(kind))
        {
            object value = when["value"];
            var text = value as string;
            added = rules.Add(1, operators[kind], text == null ? S(value) : "=\"" + text.Replace("\"", "\"\"") + "\"");
        }
        else if (kind == "between")
            added = rules.Add(1, 1, S(when["from"]), S(when["to"]));
        else if (kind == "containing")
            added = rules.Add(Type: 9, String: S(when["text"]), TextOperator: 0);
        else if (kind == "duplicate")
        {
            added = rules.AddUniqueValues();
            added.DupeUnique = 1;
        }
        else if (kind == "empty") added = rules.Add(10);
        else if (kind == "error") added = rules.Add(16);
        else if (kind == "largest" || kind == "smallest")
        {
            added = rules.AddTop10();
            added.TopBottom = kind == "largest" ? 1 : 0;
            added.Rank = I(when["count"]);
        }
        else
        {
            // Excel counts the cells of such a formula from the one with the cursor.
            string formula = S(when["formula"]);
            object there = app.ConvertFormula(formula, 1, -4150, Type.Missing, range.Cells[1, 1]);
            object here = app.ConvertFormula(there, -4150, 1, Type.Missing, app.ActiveCell);
            added = rules.Add(2, Type.Missing, S(here));
        }
        if (Get(rule, "color") != null) added.Font.Color = Rgb(S(rule["color"]));
        if (Get(rule, "bold") != null) added.Font.Bold = (bool)rule["bold"];
        if (Get(rule, "fill") != null) added.Interior.Color = Rgb(S(rule["fill"]));
        return "type " + S(added.Type);
    }
    // The latest rule of this kind for just these cells.
    static void RemoveRule(dynamic range, string id)
    {
        dynamic rules = range.FormatConditions;
        string address = S(range.Address);
        for (int i = I(rules.Count); i > 0; i--)
        {
            dynamic one = rules[i];
            if ("type " + S(one.Type) != id || S(one.AppliesTo.Address) != address) continue;
            one.Delete();
            return;
        }
    }
    static object Dropdown(dynamic range, object list)
    {
        dynamic validation = range.Validation;
        string[] before = null;
        object kind = null;
        try
        {
            kind = validation.Type;
        }
        catch (Exception)
        {
            // Cells without any say so by an error, and so do those that differ.
            Check(!SomeValidated(range), OtherValidation);
        }
        if (kind != null)
        {
            string source = I(kind) == 3 ? S(validation.Formula1) : "=";
            Check(!source.StartsWith("="), OtherValidation);
            before = source.Split(',').Select(one => one.Trim()).ToArray();
        }
        validation.Delete();
        if (list != null)
        {
            validation.Add(3, 1, 1, string.Join(",", A(list).Select(S)));
            validation.IgnoreBlank = true;
            validation.InCellDropdown = true;
        }
        return new { list = before };
    }
    static bool SomeValidated(dynamic range)
    {
        // Of a single cell Excel would look through the whole sheet.
        if (I(range.Rows.Count) == 1 && I(range.Columns.Count) == 1) return false;
        try
        {
            return (object)range.SpecialCells(-4174) != null;
        }
        catch (Exception)
        {
            return false;
        }
    }
    static object Freeze(dynamic app, dynamic book, dynamic sheet, int rows, int columns)
    {
        dynamic front = book.ActiveSheet, window = app.ActiveWindow;
        sheet.Activate();
        try
        {
            var before = new { rows = (bool)window.FreezePanes ? I(window.SplitRow) : 0,
                               columns = (bool)window.FreezePanes ? I(window.SplitColumn) : 0 };
            window.FreezePanes = false;
            window.ScrollRow = 1;
            window.ScrollColumn = 1;
            window.SplitRow = rows;
            window.SplitColumn = columns;
            if (rows > 0 || columns > 0) window.FreezePanes = true;
            return new { frozen = before };
        }
        finally
        {
            front.Activate();
        }
    }
    static object Filter(dynamic sheet, dynamic range, object by)
    {
        // A native table has a filter of its own.
        dynamic table = null;
        if (range != null) try { table = range.Cells[1, 1].ListObject; } catch (Exception) { }
        bool on = table != null ? (bool)table.ShowAutoFilter : (bool)sheet.AutoFilterMode;
        string before = !on ? null : Plain(table != null ? table.Range.Address : sheet.AutoFilter.Range.Address);
        if (table == null)
        {
            if (on) sheet.AutoFilterMode = false;
        }
        else if (on && (bool)table.AutoFilter.FilterMode) table.AutoFilter.ShowAllData();
        if (range == null) return new { range = before };
        if (table != null) table.ShowAutoFilter = true;
        else range.AutoFilter(1);
        if (by != null)
            foreach (var one in A(by).Select(D))
            {
                int field = I(one["column"]) + 1;
                if (Get(one, "values") != null)
                    range.AutoFilter(field, A(one["values"]).Select(value => S(value).Length == 0 ? "=" : S(value)).ToArray(), 7);
                else
                {
                    var meets = A(one["meets"]).Select(S).ToArray();
                    if (meets.Length > 1) range.AutoFilter(field, meets[0], 1, meets[1]);
                    else range.AutoFilter(field, meets[0]);
                }
            }
        return new { range = before };
    }
}
}
