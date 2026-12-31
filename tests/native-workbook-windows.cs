using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;

namespace TrioBridge
{
// An Excel of cells in memory, as far as the workbook's steps go: with arrays from one on, numbers
// for errors, DBNull where cells differ, and a value alone for a single cell.
public class XlCell
{
    public object Value;
    public string Formula, Number = "General", Font = "Aptos";
    public bool Bold, Italic, Wrap;
    public int Underline = -4142, Color, Fill = -1, Align = 1;
    public double Size = 11;
    public string[] Lines = { "none", "none", "none", "none" };
    public object Written { get { return Formula ?? Value ?? ""; } }
}
public class XlApp
{
    public XlBook ActiveWorkbook;
    public List<XlBook> Workbooks = new List<XlBook>();
    public XlWindow ActiveWindow = new XlWindow();
    public bool ScreenUpdating = true, DisplayAlerts = true;
    public int Calculation = -4105, HWND = 7;
    public XlFunctions WorksheetFunction = new XlFunctions();
    public XlHabits AutoCorrect = new XlHabits();
    public XlSigns International = new XlSigns();
    public bool Old;
    public XlRange ActiveCell;
    public string Converted = "";
    public object ConvertFormula(object formula, int from, int to, object absolute, object at)
    {
        Converted += from + ">" + to + "@" + ((XlRange)at).Address + " ";
        return to == 1 ? "=$D9>0" : "=RC4>0";
    }
}
// The sign of the currency of the computer is the 25th.
public class XlSigns { public string Currency = "$"; public object this[int at] { get { return at == 25 ? Currency : "?"; } } }
public class XlHabits { public bool AutoExpandListRange = true, AutoFillFormulasInLists = true; }
public class XlFunctions { public double CountA(XlRange range) { return range.All.Count(cell => cell.Written.ToString() != ""); } }
public class XlWindow
{
    public XlRange RangeSelection;
    public bool FreezePanes;
    public int SplitRow, SplitColumn, ScrollRow, ScrollColumn;
}
public class XlBook
{
    public string FullName = "C:\\Shop.xlsx", Name = "Shop.xlsx";
    public bool ReadOnly, Date1904;
    public XlSheets Worksheets;
    public XlSheet ActiveSheet;
    public XlName[] Names = { };
    public XlApp App;
}
public class XlName { public string Name, RefersTo; public bool Visible = true; }
public class XlSheets : IEnumerable
{
    public XlBook Book;
    public readonly List<XlSheet> Items = new List<XlSheet>();
    public IEnumerator GetEnumerator() { return Items.ToList().GetEnumerator(); }
    public int Count { get { return Items.Count; } }
    public XlSheet this[object key]
    {
        get
        {
            XlSheet found = key is int ? Items[(int)key - 1] : Items.FirstOrDefault(one => one.Name == (string)key);
            if (found == null) throw new COMException("No such sheet");
            return found;
        }
    }
    public XlSheet Add(object before, object after)
    {
        var sheet = new XlSheet(Book, "New");
        Items.Insert(Items.IndexOf((XlSheet)after) + 1, sheet);
        Book.ActiveSheet = sheet;
        return sheet;
    }
}
public class XlRanges
{
    public XlSheet Sheet;
    static int Column(string letters) { return letters.Aggregate(0, (sum, one) => sum * 26 + one - 64); }
    public XlRange this[string address]
    {
        get
        {
            var ends = address.Split(':').Select(end => new {
                row = new string(end.Where(char.IsDigit).ToArray()), column = new string(end.Where(char.IsLetter).ToArray()) }).ToArray();
            var last = ends[ends.Length - 1];
            return new XlRange(Sheet, ends[0].row == "" ? 1 : int.Parse(ends[0].row), ends[0].column == "" ? 1 : Column(ends[0].column),
                               last.row == "" ? XlSheet.Rows : int.Parse(last.row), last.column == "" ? XlSheet.Columns : Column(last.column));
        }
    }
    public XlRange this[object from, object to]
    {
        get { var a = (XlRange)from; var b = (XlRange)to; return new XlRange(Sheet, a.Row, a.Column, b.Bottom, b.Right); }
    }
}
public class XlSheet
{
    public const int Rows = 40, Columns = 12;
    public readonly XlBook Book;
    public string Name;
    public int Visible = -1;
    public bool ProtectContents, AutoFilterMode, FilterMode;
    public XlCell[,] Grid = new XlCell[Rows + 1, Columns + 1];
    public readonly double[] Widths = Enumerable.Repeat(8.43, Columns + 1).ToArray();
    public readonly List<string> Log = new List<string>();
    public XlTables ListObjects;
    public XlFilter AutoFilter;
    public readonly List<XlHolder> Charts = new List<XlHolder>();
    public readonly List<XlRule> Rules = new List<XlRule>();
    public string Options;
    public bool Validated;
    public XlShapes Shapes;
    public XlSheet(XlBook book, string name)
    {
        Book = book; Name = name;
        ListObjects = new XlTables { Sheet = this };
        Shapes = new XlShapes { Sheet = this };
        for (int r = 0; r <= Rows; r++) for (int c = 0; c <= Columns; c++) Grid[r, c] = new XlCell();
    }
    public XlRanges Range { get { return new XlRanges { Sheet = this }; } }
    public XlCells Cells { get { return new XlCells { Of = new XlRange(this, 1, 1, Rows, Columns) }; } }
    public XlRange UsedRange
    {
        get
        {
            // Excel counts cells that only look like something, too.
            int bottom = 1, right = 1;
            for (int r = 1; r <= Rows; r++) for (int c = 1; c <= Columns; c++)
                if (Grid[r, c].Written.ToString() != "" || Grid[r, c].Bold) { bottom = Math.Max(bottom, r); right = Math.Max(right, c); }
            return new XlRange(this, 1, 1, bottom, right);
        }
    }
    public List<XlHolder> ChartObjects() { return Charts.ToList(); }
    public XlHolder ChartObjects(string name)
    {
        var found = Charts.FirstOrDefault(one => one.Name == name);
        if (found == null) throw new COMException("No such chart");
        return found;
    }
    public XlPivot[] Pivots = { };
    public XlPivot[] PivotTables() { return Pivots; }
    public void Activate() { Book.ActiveSheet = this; }
    public void Delete() { Book.Worksheets.Items.Remove(this); }
}
public class XlPivot { public XlRange TableRange2; }
public class XlFilter { public XlRange Range; public bool FilterMode; public void ShowAllData() { FilterMode = false; } }
public class XlTables : IEnumerable
{
    public XlSheet Sheet;
    public readonly List<XlTable> Items = new List<XlTable>();
    public IEnumerator GetEnumerator() { return Items.ToList().GetEnumerator(); }
    public XlTable this[string name] { get { return Items.First(one => one.Name == name); } }
    public XlTable Add(int source, object range, object linked, int headers)
    {
        var table = new XlTable { Name = "Table" + (Items.Count + 1), Range = (XlRange)range, Owner = this };
        Items.Add(table);
        return table;
    }
}
public class XlTable
{
    string name;
    public string Name { get { return name; } set { if (value == "Taken") throw new COMException("Name taken"); name = value; } }
    public string TableStyle = "TableStyleLight1";
    public XlRange Range;
    public bool ShowTotals, ShowAutoFilter = true;
    public XlTables Owner;
    public XlFilter AutoFilter = new XlFilter();
    public void Unlist() { if (TableStyle != "") throw new Exception("Its looks would stay."); Owner.Items.Remove(this); }
    public void Resize(XlRange range) { Range = range; }
}
public class XlResize
{
    public XlRange Of; public bool Moves;
    public XlRange this[int a, int b]
    {
        get
        {
            return Moves ? new XlRange(Of.Sheet, Of.Row + a, Of.Column + b, Of.Bottom + a, Of.Right + b)
                         : new XlRange(Of.Sheet, Of.Row, Of.Column, Of.Row + a - 1, Of.Column + b - 1);
        }
    }
}
public class XlParts
{
    public XlRange Of; public bool Across;
    public int Count { get { return Across ? Of.Right - Of.Column + 1 : Of.Bottom - Of.Row + 1; } }
    public XlRange this[int at] { get { return new XlRange(Of.Sheet, Of.Row, Of.Column + at - 1, Of.Bottom, Of.Column + at - 1); } }
    public void AutoFit() { for (int c = Of.Column; c <= Of.Right; c++) Of.Sheet.Widths[c] = c == 1 ? 5 : 90; }
}
public class XlCells
{
    public XlRange Of;
    public XlRange this[int row, int column]
    {
        get { return new XlRange(Of.Sheet, Of.Row + row - 1, Of.Column + column - 1, Of.Row + row - 1, Of.Column + column - 1); }
    }
}
public class XlRange
{
    public readonly XlSheet Sheet;
    public readonly int Row, Column, Bottom, Right;
    public XlRange(XlSheet sheet, int row, int column, int bottom, int right) { Sheet = sheet; Row = row; Column = column; Bottom = bottom; Right = right; }
    public IEnumerable<XlCell> All
    {
        get { for (int r = Row; r <= Bottom; r++) for (int c = Column; c <= Right; c++) yield return Sheet.Grid[r, c]; }
    }
    static string At(int row, int column) { return "$" + (char)(64 + column) + "$" + row; }
    public string AddressText { get { return Row == Bottom && Column == Right ? At(Row, Column) : At(Row, Column) + ":" + At(Bottom, Right); } }
    public XlAddress Address { get { return new XlAddress { Of = this }; } }
    public XlParts Rows { get { return new XlParts { Of = this }; } }
    public XlParts Columns { get { return new XlParts { Of = this, Across = true }; } }
    public XlCells Cells { get { return new XlCells { Of = this }; } }
    public XlResize Resize { get { return new XlResize { Of = this }; } }
    public XlResize Offset { get { return new XlResize { Of = this, Moves = true }; } }
    public double Left { get { return (Column - 1) * 48; } }
    public double Top { get { return (Row - 1) * 15; } }
    object Matrix(Func<XlCell, object> of)
    {
        if (Row == Bottom && Column == Right) return of(Sheet.Grid[Row, Column]);
        var all = (object[,])Array.CreateInstance(typeof(object), new[] { Bottom - Row + 1, Right - Column + 1 }, new[] { 1, 1 });
        for (int r = Row; r <= Bottom; r++) for (int c = Column; c <= Right; c++) all[r - Row + 1, c - Column + 1] = of(Sheet.Grid[r, c]);
        return all;
    }
    public object Value2 { get { return Matrix(cell => cell.Value); } }
    // An older Excel only has the older way, in which no formula fills several cells.
    public object Formula2
    {
        get { if (Sheet.Book.App != null && Sheet.Book.App.Old) throw new COMException("Unknown name"); return Matrix(cell => cell.Written); }
        set { if (Sheet.Book.App != null && Sheet.Book.App.Old) throw new COMException("Unknown name"); Enter(value); }
    }
    public object Formula
    {
        get { if (!Sheet.Book.App.Old) throw new Exception("The older way"); return Matrix(cell => cell.Written); }
        set { if (!Sheet.Book.App.Old) throw new Exception("The older way"); Enter(value); }
    }
    void Enter(object value)
    {
        var all = value as object[,];
        for (int r = Row; r <= Bottom; r++) for (int c = Column; c <= Right; c++)
        {
            object entry = all[r - Row, c - Column];
            var text = entry as string;
            XlCell cell = Sheet.Grid[r, c];
            if (text != null && text.StartsWith("=BAD")) throw new COMException("Unable to set the Formula property of the Range class");
            cell.Formula = text != null && text.StartsWith("=") ? text : null;
            cell.Value = cell.Formula != null ? 1d : text == "" ? null : text != null && text.StartsWith("'") ? text.Substring(1) : entry;
        }
        Sheet.Log.Add("write " + AddressText);
        // Excel lets a table grow over what is written right below it.
        if (Sheet.Book.App != null && Sheet.Book.App.AutoCorrect.AutoExpandListRange)
            foreach (XlTable table in Sheet.ListObjects.Items)
                if (Row == table.Range.Bottom + 1 && Column <= table.Range.Right && Right >= table.Range.Column)
                    table.Range = new XlRange(Sheet, table.Range.Row, table.Range.Column, Bottom, table.Range.Right);
    }
    public object Same(Func<XlCell, object> of)
    {
        object first = of(All.First());
        return All.All(cell => Equals(of(cell), first)) ? first : DBNull.Value;
    }
    public void Each(Action<XlCell> act) { foreach (XlCell cell in All) act(cell); }
    public XlApp Application { get { return Sheet.Book.App; } }
    public object NumberFormat { get { return Same(cell => cell.Number); } set { Each(cell => cell.Number = (string)value); } }
    public object WrapText { get { return Same(cell => cell.Wrap); } set { Each(cell => cell.Wrap = (bool)value); } }
    public object HorizontalAlignment { get { return Same(cell => cell.Align); } set { Each(cell => cell.Align = (int)value); } }
    public XlFont Font { get { return new XlFont { Of = this }; } }
    public XlInterior Interior { get { return new XlInterior { Of = this }; } }
    public XlBorders Borders { get { return new XlBorders { Of = this }; } }
    public double ColumnWidth { get { return Sheet.Widths[Column]; } set { Sheet.Widths[Column] = value; } }
    public object Insert(int shift) { Sheet.Log.Add("insert " + AddressText + " " + shift); return null; }
    public object Delete(int shift) { Sheet.Log.Add("delete " + AddressText + " " + shift); return null; }
    public object Sort(object key1, int order1, object key2, object type, object order2, object key3, object order3, int header,
                       int custom, bool matchCase, int orientation, int method, int option1, int option2, int option3)
    {
        Sheet.Log.Add("sort " + AddressText + " by " + ((XlRange)key1).AddressText + " " + order1 + " " + header);
        return null;
    }
    public void Select() { Sheet.Log.Add("select " + AddressText); }
    // The last cell with something in it, by rows (1) or by columns (2).
    public XlRange Find(string what, object after, int lookIn, int lookAt, int order, int direction, bool matchCase)
    {
        if (what != "*" || lookIn != -4123 || lookAt != 2 || direction != 2) throw new COMException("Another search");
        XlRange last = null;
        for (int r = Row; r <= Bottom; r++) for (int c = Column; c <= Right; c++)
            if (Sheet.Grid[r, c].Written.ToString() != "" && (last == null || order == 1 || c >= last.Column)) last = new XlRange(Sheet, r, c, r, c);
        return last;
    }
    public XlTable ListObject { get { return null; } }
    public XlRules FormatConditions { get { return new XlRules { Of = this }; } }
    public XlValidation Validation { get { return new XlValidation { Sheet = Sheet }; } }
    public XlRange SpecialCells(int kind)
    {
        if (kind != -4174 || !Sheet.Validated) throw new COMException("No cells were found.");
        return this;
    }
    public object AutoFilter(int field) { return Filter("filter " + field); }
    public object AutoFilter(int field, object criteria) { return Filter("filter " + field + " " + criteria); }
    public object AutoFilter(int field, object criteria, int how) { return Filter("filter " + field + " " + string.Join("|", (string[])criteria) + " " + how); }
    public object AutoFilter(int field, object one, int how, object other) { return Filter("filter " + field + " " + one + " " + how + " " + other); }
    object Filter(string words)
    {
        Sheet.AutoFilterMode = true;
        Sheet.AutoFilter = new XlFilter { Range = this };
        Sheet.Log.Add(words);
        return null;
    }
}
// An address is asked for as it is, or with how it should be written.
public class XlAddress
{
    public XlRange Of;
    public string this[bool rows, bool columns, int style, bool external] { get { return "[Shop.xlsx]" + Of.Sheet.Name + "!" + Of.AddressText; } }
    public static implicit operator string(XlAddress address) { return address.Of.AddressText; }
    public override string ToString() { return Of.AddressText; }
}
public class XlFont
{
    public XlRange Of;
    public object Bold { get { return Of.Same(cell => cell.Bold); } set { Of.Each(cell => cell.Bold = (bool)value); } }
    public object Italic { get { return Of.Same(cell => cell.Italic); } set { Of.Each(cell => cell.Italic = (bool)value); } }
    public object Underline { get { return Of.Same(cell => cell.Underline); } set { Of.Each(cell => cell.Underline = (int)value); } }
    public object Color { get { return Of.Same(cell => (double)cell.Color); } set { Of.Each(cell => cell.Color = (int)value); } }
    public object Size { get { return Of.Same(cell => cell.Size); } set { Of.Each(cell => cell.Size = (double)value); } }
    public object Name { get { return Of.Same(cell => cell.Font); } set { Of.Each(cell => cell.Font = (string)value); } }
}
public class XlInterior
{
    public XlRange Of;
    public object Pattern
    {
        get { return Of.Same(cell => cell.Fill < 0 ? -4142 : 1); }
        set { Of.Each(cell => cell.Fill = -1); }
    }
    // Colors that are alike have the same number in the palette.
    public object ColorIndex { get { return Of.Same(cell => cell.Fill < 0 ? -4142 : cell.Fill == 0 ? 1 : 5); } }
    public object Color
    {
        get { object same = Of.Same(cell => (double)Math.Max(cell.Fill, 0)); return same is DBNull ? 0d : same; }
        set { Of.Each(cell => cell.Fill = (int)value); }
    }
}
public class XlBorders
{
    public XlRange Of;
    public int Edge;
    public XlBorders this[int edge] { get { return new XlBorders { Of = Of, Edge = edge }; } }
    // The line of each cell at this edge, by the place it has there: top, bottom, left, right.
    IEnumerable<Tuple<XlCell, int>> Lines()
    {
        for (int r = Of.Row; r <= Of.Bottom; r++) for (int c = Of.Column; c <= Of.Right; c++)
        {
            XlCell cell = Of.Sheet.Grid[r, c];
            if (Edge == 0 || Edge == 8 && r == Of.Row || Edge == 12 && r > Of.Row) yield return Tuple.Create(cell, 0);
            if (Edge == 0 || Edge == 9 && r == Of.Bottom || Edge == 12 && r < Of.Bottom) yield return Tuple.Create(cell, 1);
            if (Edge == 0 || Edge == 7 && c == Of.Column || Edge == 11 && c > Of.Column) yield return Tuple.Create(cell, 2);
            if (Edge == 0 || Edge == 10 && c == Of.Right || Edge == 11 && c < Of.Right) yield return Tuple.Create(cell, 3);
        }
    }
    object Same(Func<string, object> of)
    {
        var all = Lines().Select(line => of(line.Item1.Lines[line.Item2])).ToList();
        return all.All(one => Equals(one, all[0])) ? all[0] : DBNull.Value;
    }
    void Set(Func<string, string> next) { foreach (var line in Lines()) line.Item1.Lines[line.Item2] = next(line.Item1.Lines[line.Item2]); }
    public object LineStyle
    {
        get { return Same(line => line == "none" ? -4142 : 1); }
        set { Set(line => (int)value == -4142 ? "none" : line == "none" ? "2 0" : line); }
    }
    public object Weight { get { return Same(line => int.Parse(line.Split(' ')[0])); } set { Set(line => (int)value + " " + line.Split(' ')[1]); } }
    public object Color { get { return Same(line => double.Parse(line.Split(' ')[1])); } set { Set(line => line.Split(' ')[0] + " " + (int)value); } }
}
public class XlRule
{
    public int Type, Rank, DupeUnique, TopBottom;
    public string Words;
    public XlRange AppliesTo;
    public XlPaint Font = new XlPaint(), Interior = new XlPaint();
    public void Delete() { AppliesTo.Sheet.Rules.Remove(this); }
}
public class XlPaint { public object Color, Bold; }
public class XlRules
{
    public XlRange Of;
    public int Count { get { return Of.Sheet.Rules.Count; } }
    public XlRule this[int at] { get { return Of.Sheet.Rules[at - 1]; } }
    XlRule Put(int type, string words)
    {
        var rule = new XlRule { Type = type, Words = words, AppliesTo = Of };
        Of.Sheet.Rules.Add(rule);
        return rule;
    }
    public XlRule Add(object Type, object Operator = null, object Formula1 = null, object Formula2 = null, object String = null, object TextOperator = null)
    {
        return Put((int)Type, string.Join(" ", new[] { Operator, Formula1, Formula2, String, TextOperator }.Where(one => one != null && !(one is System.Reflection.Missing))));
    }
    public XlRule AddUniqueValues() { return Put(8, "unique"); }
    public XlRule AddTop10() { return Put(5, "top"); }
}
public class XlValidation
{
    public XlSheet Sheet;
    public int Type { get { if (Sheet.Options == null) throw new COMException("None"); return 3; } }
    public string Formula1 { get { return Sheet.Options; } }
    public bool IgnoreBlank, InCellDropdown;
    public void Delete() { Sheet.Options = null; }
    public void Add(int type, int alert, int how, string list) { Sheet.Options = list; }
}
public class XlShapes
{
    public XlSheet Sheet;
    public XlHolder AddChart2(int style, int kind, double left, double top, double width, double height)
    {
        var holder = new XlHolder { Name = "Chart " + (Sheet.Charts.Count + 1), Sheet = Sheet, Place = left + "," + top + " " + width + "x" + height };
        // Excel begins with what is around the cursor.
        holder.Chart.All.Add(new XlSeries { Name = "Unasked", Owner = holder.Chart });
        Sheet.Charts.Add(holder);
        return holder;
    }
}
public class XlHolder
{
    public string Name, Place;
    public XlSheet Sheet;
    public XlChart Chart = new XlChart();
    public void Delete() { Sheet.Charts.Remove(this); }
}
public class XlChart
{
    public int ChartType;
    public bool HasTitle, HasLegend;
    public XlTitle ChartTitle = new XlTitle();
    public XlLegend Legend = new XlLegend();
    public readonly List<XlSeries> All = new List<XlSeries>();
    public XlSeriesList SeriesCollection() { return new XlSeriesList { Owner = this }; }
    public XlSeries SeriesCollection(int at) { return All[at - 1]; }
}
public class XlTitle { public string Text = ""; }
public class XlLegend { public int Position; }
public class XlSeriesList
{
    public XlChart Owner;
    public int Count { get { return Owner.All.Count; } }
    public XlSeries NewSeries() { var one = new XlSeries { Owner = Owner }; Owner.All.Add(one); return one; }
}
public class XlSeries
{
    public XlChart Owner;
    public string Name;
    public object Values, XValues;
    public void Delete() { Owner.All.Remove(this); }
}

public static class WindowsWorkbookTests
{
    static readonly JavaScriptSerializer Json = new JavaScriptSerializer();
    static int scenarios;
    static void Check(bool ok, string message) { if (!ok) throw new Exception(message); scenarios++; }
    static XlApp App()
    {
        var book = new XlBook();
        book.Worksheets = new XlSheets { Book = book };
        foreach (string name in new[] { "Shops", "My notes" }) book.Worksheets.Items.Add(new XlSheet(book, name));
        XlSheet shops = book.Worksheets.Items[0];
        book.ActiveSheet = shops;
        shops.Range["A1:C3"].Formula2 = new object[,] { { "Shop", "Sales", "Share" }, { "Mitte", 1200d, "=B2/B4" }, { "Nord", "'0123", "" } };
        shops.Grid[2, 3].Value = -2146826281;
        shops.Log.Clear();
        shops.Range["B2:B3"].NumberFormat = "#,##0";
        var app = new XlApp { ActiveWorkbook = book, ActiveCell = shops.Range["B9"] };
        book.App = app;
        app.Workbooks.Add(book);
        app.Workbooks.Add(new XlBook { FullName = "C:\\Other.xlsx" });
        app.ActiveWindow.RangeSelection = shops.Range["A1:B2"];
        return app;
    }
    static Dictionary<string, object> Ask(XlApp app, object request)
    {
        // As it comes over from the page, and goes back.
        var q = (Dictionary<string, object>)Json.DeserializeObject(Json.Serialize(request));
        return (Dictionary<string, object>)Json.DeserializeObject(Json.Serialize(Office.Dispatch(app, null, "excel", q)));
    }
    static Dictionary<string, object> D(object value) { return (Dictionary<string, object>)value; }
    static object GuardOf(XlApp app) { return Ask(app, new { host = "excel", op = "workbook" })["guard"]; }
    static object[] Run(XlApp app, params object[] steps)
    {
        var done = Ask(app, new { host = "excel", op = "workbookRun", guard = GuardOf(app), steps });
        if (done["failed"] != null) throw new Exception((string)done["failed"]);
        return (object[])done["replies"];
    }
    // Every serializer has its own way with signs, so they are told as they are, and all quotes alike.
    static string Text(object value)
    {
        return Regex.Replace(Json.Serialize(value), @"\\u([0-9a-fA-F]{4})", found => ((char)Convert.ToInt32(found.Groups[1].Value, 16)).ToString())
                    .Replace("\\\"", "'").Replace("\"", "'");
    }
    static void Is(object value, string expected, string message)
    {
        Check(Text(value) == expected, message + "\n  is       " + Text(value) + "\n  expected " + expected);
    }

    public static void Scenarios()
    {
        Dictionary<string, object> refused;
        XlApp app = App();
        XlSheet shops = app.ActiveWorkbook.Worksheets.Items[0];
        shops.ListObjects.Add(1, shops.Range["A1:C3"], null, 1);
        app.ActiveWorkbook.Worksheets.Items[1].ProtectContents = true;
        app.ActiveWindow.FreezePanes = true;
        app.ActiveWindow.SplitRow = 1;
        Is(Ask(app, new { host = "excel", op = "workbook" })["info"],
           "{'name':'Shop.xlsx','sheets':[{'name':'Shops','used':'A1:C3','tables':[{'name':'Table1','range':'A1:C3','totals':false}],'charts':[],'frozen':{'rows':1,'columns':0}}," +
           "{'name':'My notes','locked':true,'tables':[],'charts':[]}],'active':'Shops','selected':['A1:B2'],'names':[],'manual':false,'since1904':false,'currency':'$'}",
           "The overview tells what is in the workbook.");

        Is(Ask(app, new { host = "excel", op = "workbook" })["open"], "['C:\\\\Shop.xlsx','C:\\\\Other.xlsx']", "And which others are open.");
        shops.Grid[9, 6].Bold = true;
        Check(Text(Ask(app, new { host = "excel", op = "workbook" })["info"]).Contains("'used':'A1:C3'"), "Cells that only look like something aren't contents.");

        app = App();
        shops = app.ActiveWorkbook.Worksheets.Items[0];
        app.Old = true;
        Run(app, new { @do = "write", sheet = "Shops", range = "E1", cells = new object[][] { new object[] { "=UNIQUE(A2:A9)" } } });
        Is(D(Run(app, new { @do = "cells", sheet = "Shops", range = "E1" })[0])["formulas"], "[[0,0,'=UNIQUE(A2:A9)']]", "An older Excel gets its formulas in the older way.");
        app = App();
        shops = app.ActiveWorkbook.Worksheets.Items[0];
        app.International.Currency = "¥";
        shops.Grid[2, 1].Number = "$#,##0;[Red]-\"$\"#,##0"; shops.Grid[2, 2].Number = "[$$-409]0 \"US$\"";
        Is(((object[])D(Run(app, new { @do = "cells", sheet = "Shops", range = "A2:B2" })[0])["formats"]).Select(one => D(one)["code"]),
           "[''¥'#,##0;[Red]-'¥'#,##0','[$$-409]0 'US$'']", "The sign of a currency is the one that is shown.");
        app = App();
        shops = app.ActiveWorkbook.Worksheets.Items[0];
        Is(Run(app, new { @do = "cells", sheet = "Shops", range = "A1:C3" })[0],
           "{'values':[['Shop','Sales','Share'],['Mitte',1200,'#DIV/0!'],['Nord','0123',null]],'formulas':[[1,2,'=B2/B4']]," +
           "'formats':[{'range':'A1:A3','code':'General'},{'range':'B1','code':'General'},{'range':'B2:B3','code':'#,##0'},{'range':'C1:C3','code':'General'}],'rest':null}",
           "Cells come with their formulas, errors and formats.");
        Is(Run(app, new { @do = "cells", sheet = "Shops", range = "B2" })[0],
           "{'values':[[1200]],'formulas':[],'formats':[{'range':'B2','code':'#,##0'}],'rest':null}", "One cell is a table of one.");

        Run(app, new { @do = "write", sheet = "Shops", range = "A2:B4", cells = new object[] {
            new object[] { null, 5 }, new object[] { null, null }, new object[] { "=B2", "x" } } });
        Is(shops.Log, "['write $A$4','write $B$2','write $B$4']", "Nothing leaves a cell as it is.");
        Check((string)shops.Grid[2, 1].Value == "Mitte" && shops.Grid[2, 2].Value is double, "Numbers are written as such.");

        Run(app, new { @do = "style", sheet = "Shops", range = "A1:C1", look = new {
            number = "@", bold = true, underline = true, color = "#C00000", fill = "#E9EEF8", size = 12, align = "center",
            lines = new { bottom = "medium #2447A8", rows = "thin #000000" } } });
        Is(Run(app, new { @do = "looks", sheet = "Shops", range = "A1:C2", keys = new[] { "bold", "color", "fill", "align" } })[0],
           "{'blocks':[{'range':'A1','look':{'bold':true,'color':'#C00000','fill':'#E9EEF8','align':'center'}},{'range':'A2','look':{'bold':false,'color':'#000000','fill':'none','align':'general'}}," +
           "{'range':'B1','look':{'bold':true,'color':'#C00000','fill':'#E9EEF8','align':'center'}},{'range':'B2','look':{'bold':false,'color':'#000000','fill':'none','align':'general'}}," +
           "{'range':'C1','look':{'bold':true,'color':'#C00000','fill':'#E9EEF8','align':'center'}},{'range':'C2','look':{'bold':false,'color':'#000000','fill':'none','align':'general'}}],'rest':null}",
           "Looks are told block by block.");
        Is(Run(app, new { @do = "looks", sheet = "Shops", range = "A1:A1", keys = new[] { "lines" } })[0],
           "{'blocks':[{'range':'A1','look':{'lines':{'top':'none','bottom':'medium #2447A8','left':'none','right':'none'}}}],'rest':null}", "Each cell has its lines.");
        Run(app, new { @do = "style", sheet = "Shops", range = "E2:F4", look = new {
            lines = new { top = "medium #000000", bottom = "medium #000000", left = "medium #000000", right = "medium #000000", rows = "thin #BFBFBF" } } });
        Is(Run(app, new { @do = "looks", sheet = "Shops", range = "E2:F4", keys = new[] { "lines" } })[0],
           "{'blocks':[{'range':'E2:F4','look':{'lines':{'top':'medium #000000','bottom':'medium #000000','left':'medium #000000','right':'medium #000000','rows':'thin #BFBFBF','columns':'none'}}}],'rest':null}",
           "An outline is told as one.");
        Run(app, new { @do = "likewise", sheet = "Shops", range = "H6:I8", from = "E2:F4" });
        Is(new[] { shops.Grid[6, 8], shops.Grid[7, 9] }.Select(cell => cell.Lines), "[['-4138 0','2 12566463','-4138 0','none'],['2 12566463','2 12566463','none','-4138 0']]", "And taken over as one.");
        Office.SecondsOutside = 0;
        Is(Run(app, new { @do = "looks", sheet = "Shops", range = "A1:C2", keys = new[] { "bold" } })[0], "{'blocks':[],'rest':['A1:C2']}", "What there is no time for is given back.");
        Is(D(Run(app, new { @do = "cells", sheet = "Shops", range = "A1:C2" })[0])["rest"], "['A1:C2']", "And so are the formats of cells.");
        Office.SecondsOutside = 40;
        shops.Grid[5, 1].Fill = 100; shops.Grid[5, 2].Fill = 101;
        Is(((object[])D(Run(app, new { @do = "looks", sheet = "Shops", range = "A5:B5", keys = new[] { "fill" } })[0])["blocks"]).Length, "2",
           "Colors that are alike are two.");
        Run(app, new { @do = "likewise", sheet = "Shops", range = "A9:C9", from = "A1:C1" });
        Check(shops.Grid[9, 3].Bold && shops.Grid[9, 3].Number == "@" && shops.Grid[9, 2].Lines[1] == "-4138 11028260" && shops.Grid[9, 1].Value == null,
              "Looks are taken over without the contents.");

        Is(Run(app, new { @do = "width", sheet = "Shops", range = "A1:B9", to = "fit" })[0], "{'widths':[8.43,8.43]}", "Widths before are told.");
        Check(shops.Widths[1] == 8.43 && shops.Widths[2] == 60, "No column gets narrower, or as wide as the window.");
        Run(app, new { @do = "width", sheet = "Shops", range = "B1", to = new[] { 8.43 } });
        Check(shops.Widths[2] == 8.43, "Widths go back.");

        shops.Log.Clear();
        Run(app, new { @do = "insert", sheet = "Shops", range = "3:4", move = "down" }, new { @do = "delete", sheet = "Shops", range = "B:B", move = "left" },
            new { @do = "sort", sheet = "Shops", range = "A2:C9", by = new[] { new { column = 0, down = false }, new { column = 1, down = true } } });
        Is(shops.Log, "['insert $A$3:$L$4 -4121','delete $B$1:$B$40 -4159','sort $A$2:$C$9 by $B$2:$B$9 2 2','sort $A$2:$C$9 by $A$2:$A$9 1 2']",
           "Lines and rows move, by the last column first.");

        Is(Run(app, new { @do = "addTable", sheet = "Shops", range = "A1:C3", name = "Sales" }, new { @do = "resizeTable", sheet = "Shops", name = "Sales", range = "A1:D3" })[0],
           "{'name':'Sales'}", "A table has a name.");
        Check(shops.ListObjects["Sales"].Range.AddressText == "$A$1:$D$3", "A table grows.");
        Run(app, new { @do = "write", sheet = "Shops", range = "A4", cells = new object[][] { new object[] { "Note" } } });
        Ask(app, new { host = "excel", op = "workbookRun", guard = GuardOf(app), steps = new[] { new { @do = "write", sheet = "Shops", range = "A4", cells = new object[][] { new object[] { "=BAD(" } } } } });
        Check(shops.ListObjects["Sales"].Range.AddressText == "$A$1:$D$3" && app.AutoCorrect.AutoExpandListRange && app.AutoCorrect.AutoFillFormulasInLists,
              "It doesn't grow over what is written next to it, and Excel's habits stay as they were.");
        Run(app, new { @do = "totals", sheet = "Shops", name = "Sales", on = true });
        Check(shops.ListObjects["Sales"].ShowTotals, "A table gets its total row.");
        Run(app, new { @do = "totals", sheet = "Shops", name = "Sales", on = false });
        Check(!shops.ListObjects["Sales"].ShowTotals, "And loses it.");
        Run(app, new { @do = "removeTable", sheet = "Shops", name = "Sales" });
        Check(shops.ListObjects.Items.Count == 0, "A table goes without its looks.");
        refused = Ask(app, new { host = "excel", op = "workbookRun", guard = GuardOf(app), steps = new[] { new { @do = "addTable", sheet = "Shops", range = "A1:C3", name = "Taken" } } });
        Check(refused["failed"] != null && shops.ListObjects.Items.Count == 0, "One that can't have its name isn't left behind.");

        Is(Run(app, new { @do = "addRule", sheet = "Shops", range = "B2:B9", rule = new { when = new { @is = "below", value = 0 }, color = "#C00000" } },
                    new { @do = "addRule", sheet = "Shops", range = "B2:B9", rule = new { when = new { @is = "equal", value = "a\"b" }, bold = true } },
                    new { @do = "addRule", sheet = "Shops", range = "B2:B9", rule = new { when = new { @is = "containing", text = "late" }, fill = "#FFF2CC" } },
                    new { @do = "addRule", sheet = "Shops", range = "B2:B9", rule = new { when = new { @is = "smallest", count = 3 }, bold = true } },
                    new { @do = "addRule", sheet = "Shops", range = "A2:B9", rule = new { when = new { @is = "formula", formula = "=$D2>0" }, bold = true } }),
           "[{'name':'type 1'},{'name':'type 1'},{'name':'type 9'},{'name':'type 5'},{'name':'type 2'}]", "Rules have names to be taken away by.");
        Is(shops.Rules.Select(rule => rule.Words), "['6 0','3 ='a''b'','late 0','top','=$D9>0']", "Rules say when.");
        Check(app.Converted == "1>-4150@$A$2 -4150>1@$B$9 ", "The cells of a formula are counted from the cursor.");
        Run(app, new { @do = "removeRule", sheet = "Shops", range = "B2:B9", id = "type 1" });
        Check(shops.Rules.Count == 4 && shops.Rules[0].Words == "6 0", "The latest one goes.");

        shops.Options = "a, b";
        Is(Run(app, new { @do = "options", sheet = "Shops", range = "C2:C9", list = new[] { "x", "y" } })[0], "{'list':['a','b']}", "A dropdown says what it offered.");
        Check(shops.Options == "x,y", "A dropdown offers something else.");
        shops.Options = "=Lists!A1:A9";
        refused = Ask(app, new { host = "excel", op = "workbookRun", guard = GuardOf(app), steps = new[] { new { @do = "options", sheet = "Shops", range = "C2:C9", list = new[] { "x" } } } });
        Check(((string)refused["failed"]).Contains("数据验证") && shops.Options == "=Lists!A1:A9", "What can't be had back stays.");

        shops.Options = null;
        shops.Validated = true;
        refused = Ask(app, new { host = "excel", op = "workbookRun", guard = GuardOf(app), steps = new[] { new { @do = "options", sheet = "Shops", range = "C2:C9", list = new[] { "x" } } } });
        Check(((string)refused["failed"]).Contains("数据验证") && shops.Options == null, "Cells that differ aren't taken for cells without any.");

        app.ActiveWindow.FreezePanes = true; app.ActiveWindow.SplitRow = 2;
        Is(Run(app, new { @do = "freeze", sheet = "My notes", rows = 0, columns = 1 })[0], "{'frozen':{'rows':2,'columns':0}}", "What was frozen is told.");
        Check(app.ActiveWindow.SplitColumn == 1 && app.ActiveWindow.FreezePanes && app.ActiveWorkbook.ActiveSheet == shops, "The sheet in front stays there.");

        shops.Log.Clear();
        Is(Run(app, new { @do = "filter", sheet = "Shops", range = "A1:C9", by = new object[] {
                        new { column = 0, values = new[] { "Mitte", "" } }, new { column = 1, meets = new[] { ">=1", "<9" } } } },
                    new { @do = "filter", sheet = "Shops", range = (string)null }), "[{'range':null},{'range':'A1:C9'}]", "A filter goes on and off.");
        Is(shops.Log, "['filter 1','filter 1 Mitte|= 7','filter 2 >=1 1 <9']", "A filter shows some rows.");
        Check(!shops.AutoFilterMode, "A filter goes.");

        Is(Run(app, new { @do = "addChart", sheet = "Shops", chart = new { type = "line", title = "Sales", labels = "Shops!A2:A3", at = "E2", width = 480, height = 288,
                          series = new object[] { new { nameAt = "Shops!B1", values = "Shops!B2:B3" }, new { name = "Notes", values = "'My notes'!B2:B3" } } } })[0],
           "{'name':'Chart 1'}", "A chart has a name.");
        XlChart chart = shops.Charts[0].Chart;
        Check(shops.Charts[0].Place == "192,15 480x288" && chart.All.Count == 2 && chart.All[0].Name == "=[Shop.xlsx]Shops!$B$1" && chart.All[1].Name == "Notes" &&
              ((XlRange)chart.All[1].Values).Sheet.Name == "My notes" && chart.HasLegend && chart.ChartTitle.Text == "Sales", "A chart shows its ranges and nothing else.");
        Is(Run(app, new { @do = "changeChart", sheet = "Shops", name = "Chart 1", type = "bar" })[0], "{'chart':{'type':'line','title':'Sales'}}", "A chart says what it was.");
        Check(chart.ChartType == 57 && chart.ChartTitle.Text == "Sales", "A chart gets another kind.");
        Run(app, new { @do = "removeChart", sheet = "Shops", name = "Chart 1" });
        Check(shops.Charts.Count == 0, "A chart goes.");

        Run(app, new { @do = "addSheet", name = "Budget", after = "Shops" }, new { @do = "renameSheet", name = "My notes", to = "Notes" });
        Is(app.ActiveWorkbook.Worksheets.Items.Select(sheet => sheet.Name), "['Shops','Budget','Notes']", "A sheet comes after another one.");
        Check(app.ActiveWorkbook.ActiveSheet == shops, "And not to the front.");
        Run(app, new { @do = "removeSheet", name = "Budget" });
        Check(app.ActiveWorkbook.Worksheets.Count == 2 && app.DisplayAlerts, "A sheet goes without a question.");

        shops.Log.Clear();
        object[] steps;
        object guard = GuardOf(app);
        var part = Ask(app, new { host = "excel", op = "workbookRun", guard, steps = new object[] {
            new { @do = "write", sheet = "Shops", range = "D1", cells = new[] { new[] { 1 } } },
            new { @do = "write", sheet = "Shops", range = "D2", cells = new[] { new[] { "=BAD(" } } },
            new { @do = "write", sheet = "Shops", range = "D3", cells = new[] { new[] { 1 } } } } });
        Check(((object[])part["replies"]).Length == 1 && (string)part["failed"] == "Excel 没有接受这项改动。" && shops.Log.Count == 1 && app.ScreenUpdating,
              "It stops at what Excel refuses.");
        shops.Grid[1, 1].Value = new string('字', 600000);
        steps = Enumerable.Repeat((object)new { @do = "cells", sheet = "Shops", range = "A1" }, 3).ToArray();
        part = Ask(app, new { host = "excel", op = "workbookRun", guard, steps });
        Check(((object[])part["replies"]).Length == 1 && part["failed"] == null, "It says no more than fits, and is asked for the rest.");
        shops.Grid[1, 1].Value = new string('字', 1400000);
        Is(Ask(app, new { host = "excel", op = "workbookRun", guard, steps })["replies"], "[{'long':true}]", "One that is too long is asked for in parts.");
        app.ActiveWorkbook.FullName = "C:\\Other.xlsx";
        try
        {
            Ask(app, new { host = "excel", op = "workbookRun", guard, steps = new object[0] });
            throw new Exception("Another workbook must not be changed.");
        }
        catch (InvalidOperationException error) { Check(error.Message.Contains("另一个工作簿"), "Another workbook is refused."); }
        app = App();
        app.ActiveWorkbook.ReadOnly = true;
        try
        {
            Run(app, new { @do = "removeSheet", name = "Shops" });
            throw new Exception("A read-only workbook must not be changed.");
        }
        catch (InvalidOperationException error) { Check(error.Message.Contains("只读"), "A read-only workbook is refused."); }
        Check(Run(app, new { @do = "cells", sheet = "Shops", range = "A1" }).Length == 1, "And read all the same.");
        Console.WriteLine("Windows Excel workbook: " + scenarios + " checks passed.");
    }
}
}
