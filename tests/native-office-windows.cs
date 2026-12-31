using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Web.Script.Serialization;

namespace TrioBridge
{
public class TestSlide
{
    public int SlideID { get; set; }
    public string Text { get; set; }
    public int FollowMasterBackground { get; set; }
    // PowerPoint shows the drawings of the master, unless a slide hides them.
    public int DisplayMasterShapes = -1;
    public TestBackground Background = new TestBackground();
    public int SlideIndex { get { return Owner.Items.IndexOf(this) + 1; } }
    public TestSlides Owner { get; set; }
    public object[] ThemeShapes;
    public TestShapes Objects;
    public string Notes;
    public int HasNotesPage;
    public TestNotesPage NotesPage;
    public TestColorScheme ThemeColorScheme;
    public TestDesign Design;
    TestLayout layout;
    // A layout brings the design that it belongs to.
    public TestLayout CustomLayout
    {
        get { return layout; }
        set { layout = value; if (value != null && value.Design != null) Design = value.Design; }
    }
    public object Shapes { get { if (Objects != null) return Objects; if (ThemeShapes == null) throw new Exception("Insertion must not read slide objects."); return ThemeShapes; } }
    public void Delete() { Owner.Items.Remove(this); }
    public TestSlide Duplicate() { return Owner.Copy(this); }
    public void MoveTo(int place) { Owner.MoveTo(this, place); }
}
// Objects that can be added and deleted.
public class TestShapes : IEnumerable
{
    public readonly List<TestThemeShape> Items = new List<TestThemeShape>();
    public IEnumerator GetEnumerator() { return Items.ToList().GetEnumerator(); }
    public TestThemeShape Add(string name)
    {
        var shape = new TestThemeShape { Id = Items.Count + 7, Name = name, Owner = this };
        Items.Add(shape);
        return shape;
    }
    public TestThemeShape AddTextbox(int orientation, float left, float top, float width, float height)
    {
        if (orientation != 1) throw new Exception("The text must be horizontal.");
        var shape = Add("TextBox");
        shape.HasTextFrame = -1;
        shape.TextFrame = new TestFrame();
        shape.Left = left; shape.Top = top; shape.Width = width; shape.Height = 99;
        return shape;
    }
}
public class TestNotesPage { public TestNotesShapes Shapes; }
public class TestNotesShapes { public object[] Placeholders; }
public class TestNotesBox
{
    public int Type;
    public string Text;
    public TestNotesBox PlaceholderFormat { get { return this; } }
    public TestNotesBox TextFrame { get { if (Text == null) throw new Exception("No text frame."); return this; } }
    public TestNotesBox TextRange { get { return this; } }
}
public class TestLayout { public int Index; public TestDesign Design; }
public class TestMaster { public TestLayout[] Layouts; public TestLayouts CustomLayouts { get { return new TestLayouts { Items = Layouts }; } } }
public class TestLayouts { public TestLayout[] Items; public TestLayout this[int index] { get { return Items[index - 1]; } } }
public class TestDesign { public int Index, Preserved; public string Name; public TestMaster SlideMaster; }
public class TestDesigns : IEnumerable { public TestDesign[] Items; public IEnumerator GetEnumerator() { return Items.GetEnumerator(); } }
public class TestColor
{
    public bool Locked;
    int rgb;
    public int RGB { get { return rgb; } set { if (Locked) throw new Exception("PowerPoint refused the color."); rgb = value; } }
}
public class TestThemeShape
{
    public int Id, Type, HasTextFrame;
    // Single, as PowerPoint has them.
    public float Left, Top, Width = 600, Height = 40;
    public string Name;
    public TestFrame TextFrame;
    public int[] ChartValues;
    // Only what has colors of its own has these.
    public TestShapeFill Fill;
    public TestShapeLine Line;
    public int Connector;
    public TestShapes Owner;
    public void Delete() { Owner.Items.Remove(this); }
}
public class TestShapeFill
{
    public int Visible, Type = 1;
    public double Transparency;
    public TestColor ForeColor = new TestColor();
    public void Solid() { Type = 1; }
}
public class TestShapeLine
{
    public int Visible;
    public double Transparency;
    public TestColor ForeColor = new TestColor();
}
// What only slides that are made again read: a table's cells, by row and column from one.
public class TestTableShape
{
    public int Id, Type = 19, HasTextFrame, HasTable = -1;
    public double Left, Top, Width = 600, Height = 40;
    public string Name = "Table";
    public TestTable Table;
}
public class TestTable
{
    public string[][] Texts;
    public TestWordCount Rows { get { return new TestWordCount { Count = Texts.Length }; } }
    public TestWordCount Columns { get { return new TestWordCount { Count = Texts[0].Length }; } }
    public TestCell Cell(int row, int column)
    {
        if (Texts[row - 1][column - 1] == null) throw new Exception("Unavailable cell.");
        return new TestCell { Shape = new TestThemeShape {
            TextFrame = new TestFrame { TextRange = new TestTextRange { Text = Texts[row - 1][column - 1] } } } };
    }
}
public class TestCell { public TestThemeShape Shape; }
public class TestColorScheme
{
    public int[] Values;
    public TestColor Colors(int index) { return new TestColor { RGB = Values[index - 1] }; }
}
public class TestFrame { public int WordWrap, AutoSize = 1; public TestTextRange TextRange = new TestTextRange(); }
public class TestTextRange
{
    public string Text = "Original heading";
    public TestFont Font = new TestFont();
    public TestParagraph ParagraphFormat = new TestParagraph();
}
public class TestFont
{
    public string Name = "Arial";
    public bool Locked;
    float size = 20;
    public float Size
    {
        get { return size; }
        set { if (Locked) throw new Exception("PowerPoint refused the size."); size = value; }
    }
    public int Bold;
    public TestColor Color = new TestColor();
}
public class TestParagraph { public int Alignment = 1; }
public class TestBackground { public TestBackgroundFill Fill = new TestBackgroundFill(); }
public class TestBackgroundFill
{
    public int Type = 1, GradientColorType, GradientStyle, GradientVariant;
    public double Transparency;
    public TestColor ForeColor = new TestColor(), BackColor = new TestColor();
    public void Solid() { Type = 1; }
    public void TwoColorGradient(int style, int variant) { Type = 3; GradientColorType = 2; GradientStyle = style; GradientVariant = variant; }
}
public class TestSlides : IEnumerable
{
    public readonly List<TestSlide> Items = new List<TestSlide>();
    public int ImportCalls;
    public int ImportIndex;
    // Whether slides from a file bring along what is behind them.
    public bool KeepsBackgrounds;
    public int Count { get { return Items.Count; } }
    public TestSlide this[int index] { get { return Items[index - 1]; } }
    public IEnumerator GetEnumerator() { return Items.GetEnumerator(); }
    public TestSlide FindBySlideID(int id) { return Items.Single(s => s.SlideID == id); }
    public void Add(int id) { Items.Add(new TestSlide { SlideID = id, Owner = this }); }
    public int InsertFromFile(string file, int index)
    {
        if (file != "generated.pptx") throw new Exception("Unexpected input file.");
        ImportCalls++;
        ImportIndex = index;
        // PowerPoint gives them what this presentation has behind its slides.
        Items.Insert(index,new TestSlide {SlideID=900,Owner=this,FollowMasterBackground=-1});
        Items.Insert(index+1,new TestSlide {SlideID=901,Owner=this,FollowMasterBackground=-1});
        return 2;
    }
    // Copies of the presentation by file, and slides from them: PowerPoint gives one a new ID, the
    // design of the slide it goes after, and what that has behind it.
    public readonly Dictionary<string, TestSlide[]> Files = new Dictionary<string, TestSlide[]>();
    public int LastId = 500;
    public int InsertFromFile(string file, int index, int first, int last)
    {
        if (!File.Exists(file)) throw new Exception("There is no such file.");
        for (int n = first; n <= last; n++)
        {
            TestSlide from = Files[file][n - 1], beside = Items.Count == 0 ? from : Items[Math.Max(0, index - 1)];
            Items.Insert(index + n - first, new TestSlide { SlideID = ++LastId, Owner = this, Text = from.Text,
                                                            FollowMasterBackground = KeepsBackgrounds ? from.FollowMasterBackground : -1,
                                                            Background = KeepsBackgrounds ? from.Background : new TestBackground(),
                                                            Design = beside.Design, CustomLayout = beside.CustomLayout });
        }
        return last - first + 1;
    }
    public void MoveTo(TestSlide slide, int place) { Items.Remove(slide); Items.Insert(place - 1, slide); }
    // PowerPoint puts a copy right after its slide, and answers with a range of one.
    public TestSlide Copy(TestSlide from)
    {
        var made = new TestSlide { SlideID = ++LastId, Owner = this, Text = from.Text, Design = from.Design, CustomLayout = from.CustomLayout };
        Items.Insert(Items.IndexOf(from) + 1, made);
        return made;
    }
}
public class TestPageSetup
{
    public float SlideWidth { get; set; }
    public float SlideHeight { get; set; }
}
public class TestPresentation
{
    public string FullName { get; set; }
    public TestSlides Slides { get; set; }
    public TestPageSetup PageSetup { get; set; }
    public TestDesigns Designs;
    public bool NoCopies;
    public void SaveCopyAs(string file, int format)
    {
        if (format != 24) throw new Exception("A copy is a PPTX.");
        if (NoCopies) return;
        File.WriteAllText(file, "copy");
        Slides.Files[file] = Slides.Items.ToArray();
    }
}
public class TestWindow
{
    // PowerPoint.DocumentWindow does not expose Word/Excel's HWND property.
    public string Caption { get; set; }
    public TestSlideSelection Selected;
    public TestSlideSelection Selection { get { if (Selected == null) throw new Exception("End insertion must not read a selection."); return Selected; } }
}
public class TestSlideSelection
{
    public int Type = 1;
    public TestSlide[] SlideRange;
    public TestThemeShape[] ShapeRange = new TestThemeShape[0];
}
public class TestApplication
{
    public void StartNewUndoEntry() {}
    public TestPresentation ActivePresentation { get; set; }
    public TestWindow ActiveWindow { get; set; }
}
public class TestWordCount
{
    public int Count { get; set; }
}
public class TestWordWindow
{
    public int HWND { get; set; }
    public Action OnActivate;
    public int ActivateCalls;
    public void Activate() { ActivateCalls++; if (OnActivate != null) OnActivate(); }
}
public class TestWordSelection
{
    public TestWordRange Range { get; set; }
}
public class TestWordDocument
{
    public string FullName { get; set; }
    public bool ReadOnly { get; set; }
    public string Body { get; set; }
    public int Writes;
    public int PlainWrites;
    public int RichWrites;
    public int CloseCalls;
    public int TableCount;
    public readonly List<string> Operations = new List<string>();
    public TestWordRange Content { get { return new TestWordRange(this, 0, Body.Length); } }
    public TestWordRange Range(int start, int end) { return new TestWordRange(this, start, end); }
    public void Close(bool save)
    {
        if (save) throw new Exception("The imported temporary document must never be saved.");
        CloseCalls++;
    }
}
public class TestWordParagraph
{
    public TestWordRange Range { get; set; }
}
public class TestWordParagraphs
{
    readonly TestWordRange range;
    public TestWordParagraphs(TestWordRange value) { range = value; }
    public TestWordParagraph this[int index]
    {
        get
        {
            if (index < 1) throw new Exception("Word paragraph indexes are one-based.");
            string text = range.Owner.Body;
            int start = range.Start == 0 ? 0 : text.LastIndexOf('\r', range.Start - 1) + 1;
            for (int i = 1; i < index; i++)
            {
                int next = text.IndexOf('\r', start);
                if (next < 0) throw new Exception("Paragraph index exceeds the document.");
                start = next + 1;
            }
            int marker = text.IndexOf('\r', start);
            int end = marker < 0 ? text.Length : marker + 1;
            if (range.Owner.TableCount > 0 && end < text.Length && text[end] == '\a') end++;
            return new TestWordParagraph { Range = new TestWordRange(range.Owner, start, end) };
        }
    }
}
public class TestWordRange
{
    public TestWordDocument Owner;
    public int Start { get; set; }
    public int End { get; set; }
    public int StoryType { get; set; }
    public TestWordCount Tables = new TestWordCount();
    public TestWordCount Fields = new TestWordCount();
    public TestWordCount InlineShapes = new TestWordCount();
    public TestWordCount ContentControls = new TestWordCount();
    public TestWordCount OMaths = new TestWordCount();
    public TestWordCount Hyperlinks = new TestWordCount();
    public TestWordCount Footnotes = new TestWordCount();
    public TestWordCount Endnotes = new TestWordCount();
    public TestWordRange(TestWordDocument owner, int start, int end)
    {
        Owner = owner; Start = start; End = end; StoryType = 1;
        Tables.Count = owner.TableCount;
    }
    public TestWordRange Duplicate { get { return new TestWordRange(Owner, Start, End); } }
    public TestWordParagraphs Paragraphs { get { return new TestWordParagraphs(this); } }
    public string Text
    {
        get { return Owner.Body.Substring(Start, End - Start); }
        set { Owner.PlainWrites++; Write(value, "Text"); }
    }
    public object FormattedText
    {
        get { return this; }
        set
        {
            Owner.RichWrites++;
            Write(((TestWordRange)value).Text, "FormattedText");
        }
    }
    void Write(string value, string operation)
    {
        Owner.Writes++;
        Owner.Operations.Add(operation + ":" + Start + ":" + End);
        Owner.Body = Owner.Body.Substring(0, Start) + value + Owner.Body.Substring(End);
        End = Start + value.Length;
    }
    public void SetRange(int start, int end) { Start = start; End = end; }
    public void Collapse(int direction) { if (direction == 0) Start = End; else End = Start; }
    public void InsertAfter(string value) { Start = End; Write(value, "InsertAfter"); }
    public void InsertBefore(string value) { Write(value + Text, "InsertBefore"); }
}
public class TestWordDocuments
{
    public string ExpectedFile;
    public string ImportedText = "new text\r";
    public int OpenCalls;
    public bool FailOpen;
    public Action OnOpen;
    public TestWordDocument Imported;
    public TestWordDocument Open(string FileName, bool ConfirmConversions, bool ReadOnly,
                                 bool AddToRecentFiles, bool Visible)
    {
        if (FileName != ExpectedFile || ConfirmConversions || ReadOnly || AddToRecentFiles || Visible)
            throw new Exception("HTML must be opened privately without prompts or recent-file entries.");
        OpenCalls++;
        if (FailOpen) throw new InvalidOperationException("Synthetic import failure.");
        Imported = new TestWordDocument { FullName = FileName, Body = ImportedText };
        if (OnOpen != null) OnOpen();
        return Imported;
    }
}
public class TestWordApplication
{
    public TestWordDocument ActiveDocument { get; set; }
    public TestWordWindow ActiveWindow { get; set; }
    public TestWordSelection Selection { get; set; }
    public TestWordDocuments Documents = new TestWordDocuments();
}
internal class WindowsOfficeTests
{
    static readonly JavaScriptSerializer Json = new JavaScriptSerializer();
    static readonly MethodInfo InvokePowerPoint = typeof(Office).GetMethod(
        "PowerPoint", BindingFlags.Static | BindingFlags.NonPublic);
    static readonly MethodInfo InvokeWord = typeof(Office).GetMethod(
        "Word", BindingFlags.Static | BindingFlags.NonPublic);
    static void Check(bool value, string message)
    {
        if (!value) throw new Exception(message);
    }
    static TestApplication App(bool empty = false)
    {
        var slides = new TestSlides();
        if (!empty) { slides.Add(256); slides.Add(257); }
        return new TestApplication {
            ActivePresentation = new TestPresentation {
                FullName = "Synthetic.pptx", Slides = slides,
                PageSetup = new TestPageSetup { SlideWidth = 960, SlideHeight = 540 }
            },
            ActiveWindow = new TestWindow { Caption = "Synthetic.pptx" }
        };
    }
    static object Call(TestApplication app, string op, Dictionary<string, object> input)
    {
        try { return InvokePowerPoint.Invoke(null, new object[] { app, input, op, "" }); }
        catch (TargetInvocationException e) { throw e.InnerException; }
    }
    static Dictionary<string, object> Prepare(TestApplication app, bool selected = false)
    {
        // Round-trip the actual helper result through the IPC JSON representation.
        return (Dictionary<string, object>)Json.DeserializeObject(Json.Serialize(
            Call(app, "presentationTarget", selected ? new Dictionary<string, object> {{"position", "selected"}} : new Dictionary<string, object>())));
    }
    static void Append(TestApplication app, Dictionary<string, object> prepared, int count = 2)
    {
        var input = new Dictionary<string, object> {
            { "guard", prepared["guard"] }, { "target", prepared["target"] },
            { "file", "generated.pptx" }, { "count", count }
        };
        var target = (Dictionary<string, object>)prepared["target"];
        if (target.ContainsKey("afterSlideId")) input["afterSlideId"] = target["afterSlideId"];
        Call(app, "append", input);
    }
    static void RejectChangedTarget(Action<TestApplication> change, string description)
    {
        var app = App();
        var prepared = Prepare(app);
        change(app);
        bool rejected = false;
        try { Append(app, prepared); }
        catch (InvalidOperationException) { rejected = true; }
        Check(rejected, description + " must invalidate the insertion target.");
        Check(app.ActivePresentation.Slides.ImportCalls == 0,
              description + " must be rejected before insertion.");
    }
    static TestWordApplication WordApp(string text = "before selected after\r", int start = 7, int end = 15)
    {
        var doc = new TestWordDocument { FullName = "Synthetic.docx", Body = text };
        return new TestWordApplication {
            ActiveDocument = doc,
            ActiveWindow = new TestWordWindow { HWND = 123 },
            Selection = new TestWordSelection { Range = new TestWordRange(doc, start, end) }
        };
    }
    static object WordCall(TestWordApplication app, string op, string kind, Dictionary<string, object> input)
    {
        try { return InvokeWord.Invoke(null, new object[] { app, input, op, kind }); }
        catch (TargetInvocationException e) { throw e.InnerException; }
    }
    static Dictionary<string, object> WordPrepare(TestWordApplication app, string kind = "replace")
    {
        return (Dictionary<string, object>)Json.DeserializeObject(Json.Serialize(
            WordCall(app, kind == "replace" ? "selection" : "target", kind,
                     new Dictionary<string, object>())));
    }
    static void WordWrite(TestWordApplication app, Dictionary<string, object> prepared,
                          string kind, string value)
    {
        WordCall(app, "write", kind, new Dictionary<string, object> {
            { "guard", prepared["guard"] }, { "value", value }
        });
    }
    static void WordRichWrite(TestWordApplication app, Dictionary<string, object> prepared,
                              string kind, bool block)
    {
        string file = Path.GetTempFileName();
        try
        {
            app.Documents.ExpectedFile = file;
            WordCall(app, "write", kind, new Dictionary<string, object> {
                { "guard", prepared["guard"] }, { "file", file }, { "block", block }
            });
        }
        finally { File.Delete(file); }
    }
    static void CheckRichWrite(TestWordApplication app, string expected, string description)
    {
        Check(app.ActiveDocument.Body == expected, description + " must preserve exact text and paragraph boundaries.");
        Check(app.ActiveDocument.Writes == 1 && app.ActiveDocument.RichWrites == 1 &&
              app.ActiveDocument.PlainWrites == 0, description + " must use one formatted destination write.");
        Check(app.Documents.OpenCalls == 1 && app.Documents.Imported.CloseCalls == 1,
              description + " must open and close one private import document.");
    }
    static void RejectWordChange(Action<TestWordApplication> change, string description,
                                 string message = null)
    {
        var app = WordApp();
        var prepared = WordPrepare(app);
        change(app);
        string before = app.ActiveDocument.Body;
        bool rejected = false;
        try { WordWrite(app, prepared, "replace", "replacement"); }
        catch (InvalidOperationException e)
        {
            rejected = true;
            Check(message == null || e.Message == message,
                  description + " must say: " + message + " It said: " + e.Message);
        }
        Check(rejected, description + " must reject Word replacement.");
        Check(app.ActiveDocument.Body == before && app.ActiveDocument.Writes == 0,
              description + " must not mutate Word content.");
    }
    static void RejectWordDuringImport(Action<TestWordApplication> change, string description)
    {
        var app = WordApp();
        var original = app.ActiveDocument;
        var prepared = WordPrepare(app);
        app.Documents.OnOpen = () => change(app);
        bool rejected = false;
        try { WordRichWrite(app, prepared, "replace", true); }
        catch (InvalidOperationException) { rejected = true; }
        Check(rejected && original.Body == "before selected after\r" && original.Writes == 0,
              description + " during import must be checked before the single destination write.");
        Check(app.Documents.Imported.CloseCalls == 1,
              description + " during import must close the temporary document.");
    }
    static void WordScenarios()
    {
        var plain = WordApp();
        WordWrite(plain, WordPrepare(plain), "replace", "new text");
        Check(plain.ActiveDocument.Body == "before new text after\r" &&
              plain.ActiveDocument.Writes == 1 && plain.ActiveDocument.PlainWrites == 1,
              "Plain selection replacement must preserve surrounding text in one write.");
        // The request box reads the selection on Send, so a change sends the person back there.
        const string changed = "文档、选区或内容已变化。请重新选中内容后再发送。";
        RejectWordChange(a => a.ActiveDocument.FullName = "Other.docx", "Document change", changed);
        RejectWordChange(a => a.ActiveWindow.HWND = 456, "Window change", changed);
        RejectWordChange(a => a.Selection.Range.Start++, "Selection change", changed);
        RejectWordChange(a => a.ActiveDocument.Body = "before modified after\r", "Selected text change",
                         changed);
        RejectWordChange(a => a.ActiveDocument.ReadOnly = true, "Read-only document");
        RejectWordChange(a => a.Selection.Range.Tables.Count = 1, "Protected table selection");
        RejectWordChange(a => a.Selection.Range.Fields.Count = 1, "Protected field selection");

        var inline = WordApp();
        WordRichWrite(inline, WordPrepare(inline), "replace", false);
        CheckRichWrite(inline, "before new text after\r", "Inline selection replacement");

        var block = WordApp();
        block.Documents.ImportedText = "Heading\rBody\r";
        WordRichWrite(block, WordPrepare(block), "replace", true);
        CheckRichWrite(block, "before \rHeading\rBody\r after\r", "Block selection replacement");
        Check(block.Documents.Imported.Operations.Contains("InsertBefore:0:13") &&
              block.Documents.Imported.Operations.Contains("FormattedText:0:1"),
              "The leading paragraph boundary and inherited prefix formatting belong to the temporary document.");

        var insert = WordApp();
        WordRichWrite(insert, WordPrepare(insert, "insert"), "insert", false);
        CheckRichWrite(insert, "before selectednew text after\r", "Inline insertion at the exact selection end");
        Check(insert.ActiveDocument.Operations[0] == "FormattedText:15:15",
              "Insertion must not replace the selection or drift to its paragraph end.");

        var cursor = WordApp("prefixSUFFIX\r", 6, 6);
        WordRichWrite(cursor, WordPrepare(cursor, "insert"), "insert", false);
        CheckRichWrite(cursor, "prefixnew textSUFFIX\r", "Inline insertion at a collapsed cursor");

        var paragraphEnd = WordApp("picked\rNEXT\r", 0, 7);
        paragraphEnd.Documents.ImportedText = "Heading\rBody\r";
        WordRichWrite(paragraphEnd, WordPrepare(paragraphEnd, "insert"), "insert", true);
        CheckRichWrite(paragraphEnd, "picked\rHeading\rBody\rNEXT\r", "Block insertion after a selected paragraph marker");

        var wholeBlock = WordApp("before\rselected\rafter\r", 7, 16);
        wholeBlock.Documents.ImportedText = "Heading\rBody\r";
        WordRichWrite(wholeBlock, WordPrepare(wholeBlock), "replace", true);
        CheckRichWrite(wholeBlock, "before\rHeading\rBody\rafter\r", "Whole-paragraph block replacement");

        var textOnlyBlock = WordApp("before\rselected\rafter\r", 7, 15);
        textOnlyBlock.Documents.ImportedText = "Heading\rBody\r";
        WordRichWrite(textOnlyBlock, WordPrepare(textOnlyBlock), "replace", true);
        CheckRichWrite(textOnlyBlock, "before\rHeading\rBody\rafter\r",
                       "Block replacement ending just before the original paragraph marker");
        Check(textOnlyBlock.ActiveDocument.Operations[0] == "FormattedText:7:16",
              "The verified following paragraph marker must join the single formatted replacement.");

        var emptyParagraph = WordApp("before\r\rafter\r", 7, 7);
        emptyParagraph.Documents.ImportedText = "Heading\rBody\r";
        WordRichWrite(emptyParagraph, WordPrepare(emptyParagraph, "insert"), "insert", true);
        CheckRichWrite(emptyParagraph, "before\rHeading\rBody\rafter\r", "Block insertion into an empty paragraph");
        Check(emptyParagraph.ActiveDocument.Operations[0] == "FormattedText:7:8",
              "An empty destination paragraph must not leave an extra blank paragraph after import.");

        var paragraphTail = WordApp("prefix\rafter\r", 6, 6);
        paragraphTail.Documents.ImportedText = "Heading\rBody\r";
        WordRichWrite(paragraphTail, WordPrepare(paragraphTail, "insert"), "insert", true);
        CheckRichWrite(paragraphTail, "prefix\rHeading\rBody\rafter\r", "Block insertion at a paragraph text end");
        Check(paragraphTail.ActiveDocument.Operations[0] == "FormattedText:6:7",
              "Paragraph-end insertion must isolate the prefix without duplicating the existing final marker.");

        var followingBlank = WordApp("selected\r\rNEXT\r", 0, 9);
        followingBlank.Documents.ImportedText = "Heading\rBody\r";
        WordRichWrite(followingBlank, WordPrepare(followingBlank), "replace", true);
        CheckRichWrite(followingBlank, "Heading\rBody\r\rNEXT\r", "Block replacement before an unselected blank paragraph");
        Check(followingBlank.ActiveDocument.Operations[0] == "FormattedText:0:9",
              "A selection already containing its paragraph marker must not consume the following blank paragraph.");

        var cellEnd = WordApp("\r\aNEXT\r", 0, 0);
        cellEnd.ActiveDocument.TableCount = 1;
        cellEnd.Selection.Range.Tables.Count = 1;
        cellEnd.Documents.ImportedText = "Heading\rBody\r";
        WordRichWrite(cellEnd, WordPrepare(cellEnd, "insert"), "insert", true);
        CheckRichWrite(cellEnd, "Heading\rBody\r\r\aNEXT\r", "Block insertion preserves cell-end structure");
        Check(cellEnd.ActiveDocument.Operations[0] == "FormattedText:0:0",
              "Paragraph deduplication must not consume a table cell-end marker.");

        var wholeInline = WordApp("before\rselected\rafter\r", 7, 16);
        WordRichWrite(wholeInline, WordPrepare(wholeInline), "replace", false);
        CheckRichWrite(wholeInline, "before\rnew text\rafter\r", "Whole-paragraph inline replacement");

        var failedImport = WordApp();
        var failedGuard = WordPrepare(failedImport);
        failedImport.Documents.FailOpen = true;
        bool importRejected = false;
        try { WordRichWrite(failedImport, failedGuard, "replace", true); }
        catch (InvalidOperationException) { importRejected = true; }
        Check(importRejected && failedImport.ActiveDocument.Body == "before selected after\r" &&
              failedImport.ActiveDocument.Writes == 0,
              "An import failure must leave the original selection untouched.");

        var staleImport = WordApp();
        var staleGuard = WordPrepare(staleImport);
        staleImport.Documents.OnOpen = () => staleImport.ActiveDocument.Body = "before modified after\r";
        bool staleRejected = false;
        try { WordRichWrite(staleImport, staleGuard, "replace", true); }
        catch (InvalidOperationException) { staleRejected = true; }
        Check(staleRejected && staleImport.ActiveDocument.Body == "before modified after\r" &&
              staleImport.ActiveDocument.Writes == 0 && staleImport.Documents.Imported.CloseCalls == 1,
              "A changed selection during import must be rejected and the temporary document closed.");

        RejectWordDuringImport(a => a.Selection.Range = a.ActiveDocument.Range(0, 6), "A new selection object");
        RejectWordDuringImport(a => a.ActiveDocument = new TestWordDocument {
            FullName = "Other.docx", Body = "Other document\r"
        }, "Active document switch");
        RejectWordDuringImport(a => a.ActiveWindow = new TestWordWindow { HWND = 456 }, "Active window switch");
        RejectWordDuringImport(a => a.Selection.Range.Fields.Count = 1, "A newly protected selection");
        RejectWordDuringImport(a => a.ActiveDocument.ReadOnly = true, "New read-only protection");

        var focus = WordApp();
        var focusDoc = focus.ActiveDocument;
        var focusWindow = focus.ActiveWindow;
        var focusSelection = focus.Selection;
        focusWindow.OnActivate = () => {
            focus.ActiveDocument = focusDoc;
            focus.ActiveWindow = focusWindow;
            focus.Selection = focusSelection;
        };
        focus.Documents.OnOpen = () => {
            focus.ActiveDocument = focus.Documents.Imported;
            focus.ActiveWindow = new TestWordWindow { HWND = 999 };
            focus.Selection = new TestWordSelection { Range = focus.Documents.Imported.Content };
        };
        WordRichWrite(focus, WordPrepare(focus), "replace", false);
        CheckRichWrite(focus, "before new text after\r", "Temporary importer focus restoration");
        Check(focusWindow.ActivateCalls == 1, "Only the original destination window may be reactivated.");

        foreach (string property in new[] { "Tables", "Fields", "InlineShapes", "ContentControls",
                                          "OMaths", "Hyperlinks", "Footnotes", "Endnotes" })
        {
            var protectedApp = WordApp();
            var count = (TestWordCount)typeof(TestWordRange).GetField(property).GetValue(protectedApp.Selection.Range);
            count.Count = 1;
            var protectedGuard = WordPrepare(protectedApp);
            Check((bool)protectedGuard["writable"] == false, property + " must be reported as non-replaceable.");
            bool rejected = false;
            try { WordRichWrite(protectedApp, protectedGuard, "replace", true); }
            catch (InvalidOperationException) { rejected = true; }
            Check(rejected && protectedApp.ActiveDocument.Writes == 0 && protectedApp.Documents.OpenCalls == 0,
                  property + " must reject formatted replacement before even opening the import.");
        }

        foreach (string imported in new[] { "\r", "missing final paragraph marker" })
        {
            var invalid = WordApp();
            invalid.Documents.ImportedText = imported;
            bool rejected = false;
            try { WordRichWrite(invalid, WordPrepare(invalid), "replace", false); }
            catch (InvalidOperationException) { rejected = true; }
            Check(rejected && invalid.ActiveDocument.Body == "before selected after\r" &&
                  invalid.ActiveDocument.Writes == 0 && invalid.Documents.Imported.CloseCalls == 1,
                  "An empty or invalid inline import must not clear the selection.");
        }

        var protectedInsert = WordApp();
        protectedInsert.Selection.Range.Tables.Count = 1;
        WordRichWrite(protectedInsert, WordPrepare(protectedInsert, "insert"), "insert", false);
        CheckRichWrite(protectedInsert, "before selectednew text after\r", "Insertion preserves a protected selection");
        Console.WriteLine("Windows Word writing: 32 scenarios passed.");
    }
    static void RejectDispatch(Action action, string description)
    {
        bool rejected = false;
        try { action(); } catch (InvalidOperationException) { rejected = true; }
        Check(rejected, description);
    }
    static void PaneDispatchScenarios()
    {
        var word = WordApp();
        var request = new Dictionary<string, object> { { "host", "word" }, { "op", "selection" } };
        var result = (Dictionary<string, object>)Json.DeserializeObject(Json.Serialize(
            Office.Dispatch(word, word.ActiveWindow, "word", request)));
        Check(result.ContainsKey("guard") && !result.ContainsKey("ok"),
              "The embedded entry must return the raw native result, without a second envelope.");
        RejectDispatch(() => Office.Dispatch(word, new TestWordWindow { HWND = 123 }, "word", request),
                       "Matching HWND text must not replace exact COM window identity.");
        RejectDispatch(() => Office.Dispatch(WordApp(), word.ActiveWindow, "word", request),
                       "Another application instance must not inherit the pane's target window.");
        RejectDispatch(() => Office.Dispatch(word, word.ActiveWindow, "excel", request),
                       "Cross-host native requests must be rejected.");
        RejectDispatch(() => Office.CheckWindow(word, null), "Closed windows must fail closed.");
        var ppt = App();
        var target = new Dictionary<string, object> { { "host", "powerpoint" }, { "op", "presentationTarget" } };
        Check(Office.Dispatch(ppt, ppt.ActiveWindow, "powerpoint", target) != null,
              "PowerPoint panes must support the selection-independent insertion target.");
        RejectDispatch(() => Office.Dispatch(ppt, new TestWindow { Caption = ppt.ActiveWindow.Caption },
                                              "powerpoint", target),
                       "Matching PowerPoint captions must not replace exact window identity.");
        var original = word.ActiveWindow;
        word.ActiveWindow = new TestWordWindow { HWND = 456 };
        RejectDispatch(() => Office.Dispatch(word, original, "word", request),
                       "Switching active windows must invalidate pane operations before selection is read.");
        Check(word.ActiveDocument.Writes == 0, "Rejected pane dispatches must never write.");
        // Which file is in front is asked for when a page opens: nothing of what is in it is read.
        foreach (string host in new[] { "word", "powerpoint" })
        {
            object application = host == "word" ? (object)WordApp() : App();
            object file = Office.Dispatch(application, null, host,
                                          new Dictionary<string, object> { { "host", host }, { "op", "file" } });
            Check((file as string ?? "").StartsWith("Synthetic."), "The open file is told by its place: " + host);
        }
        Console.WriteLine("Windows pane dispatch: 10 scenarios passed.");
    }
    static void BackgroundScenarios()
    {
        var flags = BindingFlags.Static | BindingFlags.NonPublic;
        var write = typeof(Office).GetMethod("SetBackground", flags);
        var read = typeof(Office).GetMethod("Background", flags);
        var slide = new TestSlide();
        var solid = new Dictionary<string,object> { { "kind","solid" }, { "color","#17365D" } };
        write.Invoke(null,new object[]{slide, solid});
        var current = (Dictionary<string,object>)read.Invoke(null,new object[]{slide});
        Check(slide.FollowMasterBackground==0 && slide.Background.Fill.ForeColor.RGB==0x5D3617 && (string)current["color"]=="#17365D","Solid background channel order");
        var gradient = new Dictionary<string,object>{{"kind","gradient"},{"from","#F5F1E8"},{"to","#17365D"}};
        write.Invoke(null,new object[]{slide,gradient});
        current=(Dictionary<string,object>)read.Invoke(null,new object[]{slide});
        Check((string)current["from"]=="#F5F1E8" && (string)current["to"]=="#17365D", "Gradient stops");
        write.Invoke(null,new object[]{slide,new Dictionary<string,object>{{"kind","master"}}});
        current=(Dictionary<string,object>)read.Invoke(null,new object[]{slide});
        Check((string)current["kind"]=="master", "Master restore");
        var app=App();var prepared=Prepare(app);
        Call(app,"append", new Dictionary<string,object>{{"guard",prepared["guard"]},{"target",prepared["target"]},{"file","generated.pptx"},{"count",2},{"afterSlideId","256"}});
        Check(app.ActivePresentation.Slides.Items.Select(s=>s.SlideID).SequenceEqual(new[]{256,900,901,257}), "Targeted insertion order");
        Console.WriteLine("Windows PowerPoint backgrounds and anchored insertion: 4 scenarios passed.");
    }
    static void SelectedSlideScenarios()
    {
        var app = App();
        var slides = app.ActivePresentation.Slides;
        slides.Add(258); slides.Add(259); slides.Add(260);
        app.ActiveWindow.Selected = new TestSlideSelection { SlideRange = new[] { slides[2] } };
        var target = Prepare(app, true);
        app.ActiveWindow.Selected.SlideRange = new[] { slides[3] };
        bool rejected = false;
        try { Append(app, target); } catch (InvalidOperationException) { rejected = true; }
        Check(rejected && slides.ImportCalls == 0, "Changed selection must not append or insert.");
        foreach (var invalid in new[] { new TestSlide[0], new[] {slides[1],slides[2]} })
        {
            app.ActiveWindow.Selected.SlideRange = invalid;
            rejected = false;
            try { Prepare(app, true); } catch (InvalidOperationException) { rejected = true; }
            Check(rejected && slides.ImportCalls == 0, "An empty or ambiguous selection must not insert.");
        }
        app.ActiveWindow.Selected.SlideRange = new[] { slides[2] };
        Append(app, Prepare(app, true));
        Check(slides.Items.Select(s => s.SlideID).SequenceEqual(new[]{256,257,900,901,258,259,260}),
              "The two generated slides must be in source order after slide two.");
        Console.WriteLine("Windows PowerPoint selected insertion: 4 scenarios passed.");
    }
    static void ExistingThemeScenario()
    {
        var app = App();
        var slides = app.ActivePresentation.Slides;
        slides[1].ThemeShapes = new TestThemeShape[0];
        var title = new TestThemeShape { Id = 1, Type = 17, Name = "Main Title", HasTextFrame = -1, TextFrame = new TestFrame() };
        var chart = new TestThemeShape { Id = 2, Type = 3, Name = "Chart", ChartValues = new[] { 5, 9 } };
        slides[2].ThemeShapes = new[] { title, chart };
        slides[2].Notes = "Speaker notes";
        app.ActiveWindow.Selected = new TestSlideSelection { SlideRange = new[] { slides[2] } };
        var captured = (Dictionary<string,object>)Json.DeserializeObject(Json.Serialize(Call(app, "presentation",
            new Dictionary<string, object> {{"scope","selected"}})));
        captured["proposal"] = new {
            actions = new[] { new { kind = "background", slideId = "257", fill = new { kind = "solid", color = "#18262D" } } },
            changes = new[] { new { slideId = "257", shapeId = "1", fontName = "Georgia", fontColor = "#F2F5ED" } }
        };
        captured["proposal"] = Json.DeserializeObject(Json.Serialize(captured["proposal"]));
        Call(app,"edit",captured);
        Check(slides.Items.Select(s => s.SlideID).SequenceEqual(new[] {256,257}) && slides.ImportCalls == 0, "Styling must preserve slide order.");
        Check(slides[1].Background.Fill.ForeColor.RGB == 0 && slides[2].Background.Fill.ForeColor.RGB == 0x2D2618, "Only the confirmed slide gets a background.");
        Check(title.TextFrame.TextRange.Text == "Original heading" && title.TextFrame.TextRange.Font.Name == "Georgia" &&
              title.TextFrame.TextRange.Font.Color.RGB == 0xEDF5F2, "Existing heading should receive the style.");
        Check(slides[2].Notes == "Speaker notes" && slides[2].ThemeShapes[1] == chart &&
              chart.ChartValues.SequenceEqual(new[] {5,9}), "Notes and native chart must survive.");
        Console.WriteLine("Windows PowerPoint existing-slide theme passed.");
    }
    // Apply re-reads the slides the proposal was made from, by ID. What PowerPoint has selected
    // by then does not matter, nor what else changed. An edited text, another page size or a deleted
    // slide still refuses, and nothing is written.
    static void ReviewedSlideScenarios()
    {
        const string changed = "页面或内容已变化，尚未应用改动。请重新读取并生成方案。";
        const string deleted = "目标页面已经删除，请重新读取。";
        TestThemeShape title = null, other = null;
        Func<Action<TestApplication>, Action<TestApplication>, string> edit = (onSend, meanwhile) =>
        {
            var app = App();
            var slides = app.ActivePresentation.Slides;
            other = new TestThemeShape { Id = 1, Type = 17, Name = "Title 1", HasTextFrame = -1, TextFrame = new TestFrame() };
            title = new TestThemeShape { Id = 1, Type = 17, Name = "Title 1", HasTextFrame = -1, TextFrame = new TestFrame() };
            slides[1].ThemeShapes = new[] { other };
            slides[2].ThemeShapes = new[] { title };
            // Send reads slide two: its thumbnail is selected, or a shape on it.
            app.ActiveWindow.Selected = new TestSlideSelection { SlideRange = new[] { slides[2] } };
            onSend(app);
            var captured = (Dictionary<string, object>)Json.DeserializeObject(Json.Serialize(Call(app, "presentation",
                new Dictionary<string, object> {{"scope","selected"}})));
            captured["proposal"] = Json.DeserializeObject(Json.Serialize(new {
                changes = new[] { new { slideId = "257", shapeId = "1", text = "Shorter heading" } } }));
            meanwhile(app);
            try { Call(app, "edit", captured); return null; }
            catch (InvalidOperationException e) { return e.Message; }
        };
        Action<TestApplication> thumbnail = a => { };
        Action<TestApplication> heading = a => { a.ActiveWindow.Selected.Type = 2; a.ActiveWindow.Selected.ShapeRange = new[] { title }; };
        var applied = new Dictionary<string, Action<TestApplication>[]> {
            { "The thumbnail clicked after a shape", new Action<TestApplication>[] { heading, a => { a.ActiveWindow.Selected.Type = 1; a.ActiveWindow.Selected.ShapeRange = new TestThemeShape[0]; } } },
            { "Another slide selected", new Action<TestApplication>[] { thumbnail, a => { a.ActiveWindow.Selected.SlideRange = new[] { a.ActivePresentation.Slides[1] }; } } },
            { "Nothing selected", new Action<TestApplication>[] { thumbnail, a => { a.ActiveWindow.Selected.Type = 0; } } },
            // What the proposal doesn't overwrite may have changed.
            { "A heading moved by hand", new Action<TestApplication>[] { thumbnail, a => { title.Left = 90; title.TextFrame.TextRange.Font.Size = 18; } } },
            { "Reordered slides", new Action<TestApplication>[] { thumbnail, a => { a.ActivePresentation.Slides.Items.Reverse(); } } }
        };
        foreach (var moment in applied)
        {
            string error = edit(moment.Value[0], moment.Value[1]);
            Check(error == null, moment.Key + " must not block Apply: " + error);
            Check(title.TextFrame.TextRange.Text == "Shorter heading" && other.TextFrame.TextRange.Text == "Original heading",
                  moment.Key + ": Apply must write the reviewed slide only.");
        }
        var refused = new Dictionary<string, Action<TestApplication>> {
            { "An edited title", a => { title.TextFrame.TextRange.Text = "Edited by hand"; } },
            { "A new slide size", a => { a.ActivePresentation.PageSetup.SlideWidth = 720; } }
        };
        foreach (var change in refused)
        {
            string error = edit(thumbnail, change.Value);
            Check(error == changed, change.Key + " must refuse with the slides message, not: " + error);
            Check(title.TextFrame.TextRange.Text != "Shorter heading", change.Key + " must write nothing.");
        }
        string gone = edit(thumbnail, a => {
            a.ActivePresentation.Slides[2].Delete();
            a.ActiveWindow.Selected.SlideRange = new[] { a.ActivePresentation.Slides[1] };
        });
        Check(gone == deleted, "A deleted slide must refuse with the deleted message, not: " + gone);
        Check(other.TextFrame.TextRange.Text == "Original heading", "A deleted slide must write nothing.");
        Console.WriteLine("Windows PowerPoint edits on the reviewed slides: 8 scenarios passed.");
    }
    // Thirty changes to one crowded slide: what PowerPoint takes is made, and the rest is named.
    static void ManyChangeScenarios()
    {
        var app = App();
        var slides = app.ActivePresentation.Slides;
        var boxes = Enumerable.Range(1, 30).Select(i => new TestThemeShape {
            Id = i, Type = 17, Name = "TextBox " + i, HasTextFrame = -1, Left = 40,
            TextFrame = new TestFrame { TextRange = new TestTextRange { Text = "Point " + i + "\rDetail" } } }).ToArray();
        slides[1].ThemeShapes = new object[0];
        slides[2].ThemeShapes = boxes;
        app.ActiveWindow.Selected = new TestSlideSelection { SlideRange = new[] { slides[2] } };
        var captured = (Dictionary<string, object>)Json.DeserializeObject(Json.Serialize(Call(app, "presentation",
            new Dictionary<string, object> {{"scope","selected"}})));
        captured["proposal"] = Json.DeserializeObject(Json.Serialize(new {
            changes = boxes.Select(box => new { slideId = "257", shapeId = box.Id.ToString(),
                                                text = "Short " + box.Id + "\rDetail", fontSize = 14, left = 60 }).ToArray() }));
        // PowerPoint refuses one size; meanwhile one text is edited, one is already as asked for,
        // and one box is deleted.
        boxes[9].TextFrame.TextRange.Font.Locked = true;
        boxes[1].TextFrame.TextRange.Text = "Edited by hand";
        boxes[2].TextFrame.TextRange.Text = "Short 3\vDetail";
        slides[2].ThemeShapes = boxes.Where(box => box.Id != 30).ToArray();
        var result = (Dictionary<string, object>)Json.DeserializeObject(Json.Serialize(Call(app, "edit", captured)));
        var left = ((object[])result["left"]).Cast<Dictionary<string, object>>()
                       .Select(item => item["slideId"] + "/" + item["shapeId"] + " " + item["why"]).ToArray();
        Check(left.SequenceEqual(new[] { "257/2 changed", "257/30 deleted", "257/10 refused" }),
              "The changes left out must be named: " + string.Join(", ", left));
        Check(boxes[1].TextFrame.TextRange.Text == "Edited by hand" && boxes[1].Left == 40, "Words edited since must be kept.");
        Check(boxes[9].TextFrame.TextRange.Text == "Point 10\rDetail" && boxes[9].Left == 40, "A refused object must be put back.");
        Check(boxes.Where(box => box.Id != 2 && box.Id != 10 && box.Id != 30).All(box => box.Left == 60 &&
              box.TextFrame.TextRange.Text == "Short " + box.Id + "\rDetail" && box.TextFrame.TextRange.Font.Size == 14),
              "The other twenty-seven must be made.");
        // Afterwards they are read by ID, whatever is selected.
        app.ActiveWindow.Selected.SlideRange = new[] { slides[1] };
        var after = (Dictionary<string, object>)Json.DeserializeObject(Json.Serialize(Call(app, "presentation",
            new Dictionary<string, object> {{"scope","all"},{"ids",new object[] {"257"}}})));
        var read = (object[])((Dictionary<string, object>)after["snapshot"])["slides"];
        Check(read.Length == 1 && (string)((Dictionary<string, object>)read[0])["id"] == "257", "Slides must be read by ID.");
        Console.WriteLine("Windows PowerPoint thirty changes: 5 scenarios passed.");
    }
    // A deck that is too much for one read: it is said how large each slide is, and the slides are
    // asked for by ID. The same changes can be made to them more than once.
    static void LargeDeckScenarios()
    {
        var app = App();
        var slides = app.ActivePresentation.Slides;
        for (int id = 258; id < 266; id++) slides.Add(id);
        foreach (TestSlide slide in slides)
            slide.ThemeShapes = Enumerable.Range(1, 40).Select(i => new TestThemeShape {
                Id = i, Type = 17, Name = "TextBox " + i, HasTextFrame = -1, TextFrame = new TestFrame() }).ToArray();
        app.ActiveWindow.Selected = new TestSlideSelection { SlideRange = slides.Items.ToArray() };
        Func<string, Dictionary<string, object>, Dictionary<string, object>> call = (op, input) =>
            (Dictionary<string, object>)Json.DeserializeObject(Json.Serialize(Call(app, op, input)));
        foreach (string scope in new[] { "all", "selected" })
        {
            var large = call("presentation", new Dictionary<string, object> {{"scope",scope}});
            var sizes = ((object[])large["sizes"]).Cast<Dictionary<string, object>>().ToArray();
            Check(sizes.Length == 10 && (string)sizes[2]["id"] == "258" && (int)sizes[2]["objects"] == 40,
                  "Every slide's number of objects must be said.");
            var brief = (Dictionary<string, object>)large["snapshot"];
            Check(!brief.ContainsKey("slides") && !brief.ContainsKey("sizes") && ((object[])brief["slideIds"]).Length == 10,
                  "Nothing else is read for a deck that large.");
        }
        var part = call("presentation", new Dictionary<string, object> {{"scope","all"},{"ids",new object[] {"257","265"}},
            {"guard",new Dictionary<string, object> {{"name","Synthetic.pptx"},{"window","Synthetic.pptx"}}}});
        var read = ((object[])((Dictionary<string, object>)part["snapshot"])["slides"]).Cast<Dictionary<string, object>>().ToArray();
        Check(read.Length == 2 && (string)read[1]["id"] == "265" && ((object[])read[1]["shapes"]).Length == 40, "Slides must be read by ID.");
        bool refused = false;
        try { call("presentation", new Dictionary<string, object> {{"scope","all"},{"ids",new object[] {"257"}},
            {"guard",new Dictionary<string, object> {{"name","Other.pptx"},{"window","Other.pptx"}}}}); }
        catch (InvalidOperationException) { refused = true; }
        Check(refused, "Slides must not be read from another presentation.");
        part["proposal"] = Json.DeserializeObject(Json.Serialize(new {
            changes = new[] { new { slideId = "265", shapeId = "7", text = "Shorter", left = 60 } } }));
        var box = (TestThemeShape)slides[10].ThemeShapes[6];
        foreach (string time in new[] { "first", "again", "after an undo" })
        {
            if (time == "after an undo") { box.TextFrame.TextRange.Text = "Original heading"; box.Left = 0; }
            Check(((object[])call("edit", part)["left"]).Length == 0, "Nothing must be left out: " + time);
            Check(box.TextFrame.TextRange.Text == "Shorter" && box.Left == 60, "The change must be made: " + time);
        }
        slides[1].ThemeShapes = Enumerable.Range(1, 400).Select(i => new TestThemeShape { Id = i, Type = 1, Name = "Dot " + i }).ToArray();
        app.ActiveWindow.Selected.SlideRange = new[] { slides[1] };
        var one = (Dictionary<string, object>)call("presentation", new Dictionary<string, object> {{"scope","selected"}})["snapshot"];
        Check(((object[])((Dictionary<string, object>)((object[])one["slides"])[0])["shapes"]).Length == 400, "One slide is read whole.");
        Console.WriteLine("Windows PowerPoint large decks: 9 scenarios passed.");
    }
    // The colors objects are filled and outlined with, and which of them are selected.
    static void ColorScenarios()
    {
        var app = App();
        var slides = app.ActivePresentation.Slides;
        Func<int, int, TestShapeFill, TestShapeLine, TestThemeShape> make = (id, type, fill, line) =>
            new TestThemeShape { Id = id, Type = type, Name = "Object " + id, Fill = fill, Line = line };
        Func<int, TestShapeFill> filled = color => new TestShapeFill { Visible = -1, ForeColor = new TestColor { RGB = color } };
        Func<int, TestShapeLine> lined = color => new TestShapeLine { Visible = -1, ForeColor = new TestColor { RGB = color } };
        var shapes = new[] {
            make(1, 1, filled(0xA84724), lined(0x0000FF)),                     // a box
            make(2, 17, new TestShapeFill(), new TestShapeLine()),             // a text box
            make(3, 1, new TestShapeFill { Visible = -1, Type = 3 }, lined(0)),// a gradient
            make(4, 13, filled(0), new TestShapeLine()),                       // a picture
            make(5, 19, null, null),                                           // a table
            make(6, 1, filled(0), lined(0x112233)),                            // a connector
            make(7, 1, filled(0xA84724), lined(0)),                            // a box nobody can see
            make(8, 1, filled(0xA84724), lined(0))                             // one that lets the page through
        };
        shapes[5].Connector = -1;
        shapes[6].Fill.Transparency = shapes[6].Line.Transparency = 1;
        shapes[7].Fill.Transparency = shapes[7].Line.Transparency = 0.5;
        shapes[1].HasTextFrame = -1;
        shapes[1].TextFrame = new TestFrame();
        slides[1].ThemeShapes = new object[0];
        slides[2].ThemeShapes = shapes;
        app.ActiveWindow.Selected = new TestSlideSelection { Type = 2, SlideRange = new[] { slides[2] }, ShapeRange = new[] { shapes[0], shapes[1] } };
        Func<string, Dictionary<string, object>, Dictionary<string, object>> call = (op, input) =>
            (Dictionary<string, object>)Json.DeserializeObject(Json.Serialize(Call(app, op, input)));
        Func<Dictionary<string, object>> read = () => call("presentation", new Dictionary<string, object> {{"scope","selected"}});
        var captured = read();
        var snapshot = (Dictionary<string, object>)captured["snapshot"];
        Func<string, string> colors = key => string.Join(" ", ((object[])((Dictionary<string, object>)((object[])snapshot["slides"])[0])["shapes"])
            .Cast<Dictionary<string, object>>().Select(shape => shape.ContainsKey(key) ? (string)shape[key] ?? "null" : "-"));
        Check(colors("fill") == "#2447A8 none null - - - none #2447A8", "Fills must be read: " + colors("fill"));
        Check(colors("line") == "#FF0000 none #000000 none - #332211 none #000000", "Outlines must be read: " + colors("line"));
        Check(string.Join(" ", (object[])snapshot["selectedShapeIds"]) == "1 2" && !snapshot.ContainsKey("typing"), "Both selected objects must be read.");
        // A cursor in a text selects its box too, but someone was typing there.
        app.ActiveWindow.Selected.Type = 3;
        app.ActiveWindow.Selected.ShapeRange = new[] { shapes[1] };
        var typing = (Dictionary<string, object>)read()["snapshot"];
        Check((bool)typing["typing"] && string.Join(" ", (object[])typing["selectedShapeIds"]) == "2", "A cursor must be told from a selection.");
        captured["proposal"] = Json.DeserializeObject(Json.Serialize(new { changes = new object[] {
            new { slideId = "257", shapeId = "1", fillColor = "none", lineColor = "none" },
            new { slideId = "257", shapeId = "2", fontColor = "#FFFFFF", fillColor = "#2447A8", lineColor = "#112233" },
            new { slideId = "257", shapeId = "3", fillColor = "#2447A8" },
            new { slideId = "257", shapeId = "4", left = 50, lineColor = "#112233" },
            new { slideId = "257", shapeId = "6", lineColor = "#2447A8" },
            new { slideId = "257", shapeId = "7", fillColor = "#112233", lineColor = "#112233" },
            new { slideId = "257", shapeId = "8", fillColor = "#112233", lineColor = "#112233" } } }));
        shapes[3].Line.ForeColor.Locked = true;
        var left = ((object[])call("edit", captured)["left"]).Cast<Dictionary<string, object>>().Select(item => item["shapeId"] + " " + item["why"]);
        Check(string.Join(", ", left) == "4 refused", "Only what PowerPoint refused must be left out: " + string.Join(", ", left));
        Check(shapes[0].Fill.Visible == 0 && shapes[0].Line.Visible == 0, "Colors must be taken away.");
        Check(shapes[1].Fill.Visible == -1 && shapes[1].Fill.ForeColor.RGB == 0xA84724 && shapes[1].Line.Visible == -1 &&
              shapes[1].Line.ForeColor.RGB == 0x332211, "A text box must get both colors.");
        Check(shapes[2].Fill.Type == 1 && shapes[2].Fill.ForeColor.RGB == 0xA84724, "A gradient must give way to a color.");
        Check(shapes[3].Left == 0 && shapes[3].Line.Visible == 0, "A refused object must be put back, its outline too.");
        Check(shapes[5].Line.ForeColor.RGB == 0xA84724, "A connector must change its line.");
        Check(shapes[6].Fill.ForeColor.RGB == 0x332211 && shapes[6].Fill.Transparency == 0 && shapes[6].Line.Transparency == 0,
              "A color must be seen where there was none to see.");
        Check(shapes[7].Fill.ForeColor.RGB == 0x332211 && shapes[7].Fill.Transparency == 0.5 && shapes[7].Line.Transparency == 0.5,
              "What lets the page through must still do so.");
        Console.WriteLine("Windows PowerPoint colors and selection: 11 scenarios passed.");
    }
    static void DetailScenarios()
    {
        var app = App();
        var slides = app.ActivePresentation.Slides;
        slides[1].ThemeShapes = new object[0];
        slides[2].ThemeShapes = new object[] {
            new TestThemeShape { Id = 1, Type = 17, HasTextFrame = -1, TextFrame = new TestFrame() },
            new TestTableShape { Id = 2, Table = new TestTable { Texts = new[] { new[] { "Quarter", "Revenue" }, new[] { "Q1", "10" } } } },
            new TestTableShape { Id = 3, Table = new TestTable { Texts = new[] { new string[] { "Merged", null } } } }
        };
        slides[2].ThemeColorScheme = new TestColorScheme { Values = new[] {
            0x000000, 0xFFFFFF, 0x7E522E, 0xE6E6E6, 0xC47244, 0x317DED, 0xA5A5A5, 0x00C0FF, 0xD59B5B, 0x47AD70 } };
        app.ActiveWindow.Selected = new TestSlideSelection { SlideRange = new[] { slides[2] } };
        Func<string, Dictionary<string, object>> details = id => (Dictionary<string, object>)Json.DeserializeObject(Json.Serialize(
            Call(app, "presentationDetails", new Dictionary<string, object> {
                { "guard", Json.DeserializeObject(Json.Serialize(new { name = app.ActivePresentation.FullName, window = app.ActiveWindow.Caption })) },
                { "ids", new object[] { id } } })));
        var found = details("257");
        var tables = (object[])found["tables"];
        Check(tables.Length == 1, "A table that can't be read is left out, and the others are kept.");
        var table = (Dictionary<string, object>)tables[0];
        Check((string)table["slideId"] == "257" && (string)table["shapeId"] == "2" &&
              Json.Serialize(table["rows"]) == "[[\"Quarter\",\"Revenue\"],[\"Q1\",\"10\"]]", "Table cells in order");
        var colors = (Dictionary<string, object>)found["colors"];
        Check(Json.Serialize(colors["accents"]) == "[\"#4472C4\",\"#ED7D31\",\"#A5A5A5\",\"#FFC000\",\"#5B9BD5\",\"#70AD47\"]" &&
              (string)colors["light"] == "#FFFFFF" && (string)colors["dark"] == "#000000", "Theme colours in order");
        slides[2].ThemeColorScheme = null;
        Check(!details("257").ContainsKey("colors"), "Colours PowerPoint won't give are left out.");
        slides[2].HasNotesPage = -1;
        slides[2].NotesPage = new TestNotesPage { Shapes = new TestNotesShapes { Placeholders = new object[] {
            new TestNotesBox { Type = 16 }, new TestNotesBox { Type = 2, Text = "Pause here.\rThen go on." } } } };
        var guardNow = Json.DeserializeObject(Json.Serialize(new { name = app.ActivePresentation.FullName, window = app.ActiveWindow.Caption }));
        var spoken = (Dictionary<string, object>)Json.DeserializeObject(Json.Serialize(
            Call(app, "presentationDetails", new Dictionary<string, object> {
                { "guard", guardNow }, { "ids", new object[] { "256", "257" } }, { "notes", true } })));
        Check(Json.Serialize(spoken) == "{\"notes\":{\"257\":\"Pause here.\\rThen go on.\"}}",
              "Notes are the text of their box, and a slide without a notes page has none.");
        bool rejected = false;
        try { details("300"); } catch (InvalidOperationException) { rejected = true; }
        Check(rejected && slides.ImportCalls == 0 && slides.Count == 2, "A deleted slide must be refused.");
        app.ActiveWindow.Caption = "Other.pptx";
        var guard = Json.DeserializeObject("{\"name\":\"Synthetic.pptx\",\"window\":\"Synthetic.pptx\"}");
        rejected = false;
        try { Call(app, "presentationDetails", new Dictionary<string, object> { { "guard", guard }, { "ids", new object[] { "257" } } }); }
        catch (InvalidOperationException) { rejected = true; }
        Check(rejected, "Another presentation in front must be refused.");
        Console.WriteLine("Windows PowerPoint tables, theme colours and notes: 6 scenarios passed.");
    }
    // Only the request box adds outline slides, so a deck that changed since the box read it asks
    // for Send again. Insert is shared with More tools, which reads first, and keeps its wording.
    static void OutlineScenarios()
    {
        var app = App();
        var prepared = (Dictionary<string, object>)Json.DeserializeObject(Json.Serialize(
            Call(app, "target", new Dictionary<string, object> { { "kind", "slides" } })));
        app.ActivePresentation.Slides.Add(258);
        string error = null;
        try
        {
            Call(app, "write", new Dictionary<string, object> {
                { "guard", prepared["guard"] },
                { "value", Json.DeserializeObject("[{\"title\":\"New\",\"bullets\":[\"Point\"]}]") } });
        }
        catch (InvalidOperationException e) { error = e.Message; }
        Check(error == "文档、选区或内容已变化。请重新选中内容后再发送。",
              "Outline slides on a changed deck must ask for Send again, not: " + error);
        Check(app.ActivePresentation.Slides.Count == 3, "Refused outline slides must add nothing.");
        var shared = App();
        var target = Prepare(shared);
        shared.ActivePresentation.Slides.Add(258);
        error = null;
        try { Append(shared, target); }
        catch (InvalidOperationException e) { error = e.Message; }
        Check(error == "文档、选区或内容已变化，请重新读取。",
              "Insert must keep More tools' wording, not: " + error);
        Console.WriteLine("Windows PowerPoint outline and insert wording: 2 scenarios passed.");
    }
    // The assistant takes slides out only with a copy of the presentation at hand, and Undo brings
    // them back from it, to their place, their design and their layout.
    static void RemovalScenarios()
    {
        Func<TestApplication> deck = () => {
            var made = App();
            var designs = new[] { 1, 2 }.Select(index => new TestDesign { Index = index, Name = "Design " + index }).ToArray();
            foreach (var design in designs)
                design.SlideMaster = new TestMaster { Layouts = new[] { 1, 2 }.Select(index => new TestLayout { Index = index, Design = design }).ToArray() };
            made.ActivePresentation.Designs = new TestDesigns { Items = designs };
            made.ActivePresentation.Slides.Add(258);
            made.ActivePresentation.Slides.Add(259);
            foreach (TestSlide slide in made.ActivePresentation.Slides.Items)
            {
                slide.Text = "Slide " + slide.SlideID;
                int which = slide.SlideID == 257 ? 1 : 0;
                slide.CustomLayout = designs[which].SlideMaster.Layouts[which];
            }
            return made;
        };
        Func<TestApplication, string> order = a => string.Join(" ", a.ActivePresentation.Slides.Items.Select(s => s.Text.Replace("Slide ", "")));
        string folder = Path.Combine(Path.GetTempPath(), "triobridge-test-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try
        {
            var app = deck();
            var guard = Json.DeserializeObject("{\"name\":\"Synthetic.pptx\",\"window\":\"Synthetic.pptx\"}");
            Func<TestApplication, string, Dictionary<string, object>, Dictionary<string, object>> call = (a, op, q) => {
                q["guard"] = guard; q["folder"] = folder;
                return (Dictionary<string, object>)Json.DeserializeObject(Json.Serialize(Call(a, op, q)));
            };
            Func<object[], Dictionary<string, object>> ids = values => new Dictionary<string, object> { { "ids", values } };
            var gone = call(app, "remove", ids(new object[] { "258", "257" }));
            Check(order(app) == "256 259", "The slides must be gone, not: " + order(app));
            Check(Json.Serialize(gone["order"]) == "[\"256\",\"257\",\"258\",\"259\"]", "The order before must be said.");
            var kept = ((object[])gone["kept"]).Cast<Dictionary<string, object>>().ToArray();
            Check(string.Join(" ", kept.Select(k => k["id"])) == "257 258", "What is kept must be named in order.");
            kept[0]["after"] = new object[] { "256" };
            kept[1]["after"] = new object[] { "257", "256" };
            var back = call(app, "restore", new Dictionary<string, object> { { "slides", kept } });
            Check(order(app) == "256 257 258 259", "The slides must be back in place, not: " + order(app));
            Check(Json.Serialize(back["ids"]) == "{\"257\":\"501\",\"258\":\"502\"}", "Their new IDs must be said.");
            var second = app.ActivePresentation.Slides.Items[1];
            Check(second.CustomLayout.Index == 2, "A slide must have its own layout again.");

            // With nothing before it left, a slide goes back to the front.
            var front = deck();
            kept = ((object[])call(front, "remove", ids(new object[] { "256" }))["kept"]).Cast<Dictionary<string, object>>().ToArray();
            kept[0]["after"] = new object[0];
            call(front, "restore", new Dictionary<string, object> { { "slides", kept } });
            Check(order(front) == "256 257 258 259", "The first slide must be first again.");

            foreach (string file in Directory.GetFiles(folder)) File.Delete(file);
            var stubborn = deck();
            stubborn.ActivePresentation.NoCopies = true;
            string error = null;
            try { call(stubborn, "remove", ids(new object[] { "256" })); }
            catch (InvalidOperationException e) { error = e.Message; }
            Check(error == "PowerPoint 没有交出可以留底的页面，没有删除。" && order(stubborn) == "256 257 258 259",
                  "Without a copy nothing may go: " + error);
            error = null;
            try { call(app, "remove", ids(new object[] { "999" })); }
            catch (InvalidOperationException e) { error = e.Message; }
            Check(error == "目标页面已经删除，请重新读取。", "A slide that is gone must be said: " + error);
            app.ActivePresentation.FullName = "Other.pptx";
            error = null;
            try { call(app, "remove", ids(new object[] { "256" })); }
            catch (InvalidOperationException e) { error = e.Message; }
            Check(error != null && app.ActivePresentation.Slides.Count == 4, "Another presentation must be left alone.");
        }
        finally { Directory.Delete(folder, true); }
        Console.WriteLine("Windows PowerPoint removal: 6 scenarios passed.");
        BehindScenarios(deck, order);
        CopyScenarios(deck, order);
    }
    // What slides have behind them comes back with them, or they stay.
    static void BehindScenarios(Func<TestApplication> deck, Func<TestApplication, string> order)
    {
        var guard = Json.DeserializeObject("{\"name\":\"Synthetic.pptx\",\"window\":\"Synthetic.pptx\"}");
        string folder = Path.Combine(Path.GetTempPath(), "triobridge-test-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try
        {
            Func<TestApplication, string, string, object, Dictionary<string, object>> call = (a, op, key, value) =>
                (Dictionary<string, object>)Json.DeserializeObject(Json.Serialize(Call(a, op, new Dictionary<string, object> {
                    { "guard", guard }, { "folder", folder }, { key, value } })));
            var app = deck();
            var slides = app.ActivePresentation.Slides.Items;
            slides[0].FollowMasterBackground = -1;
            slides[1].Background.Fill.ForeColor.RGB = 0x2D2618;
            slides[1].DisplayMasterShapes = 0;
            slides[2].Background.Fill.TwoColorGradient(2, 1);
            slides[2].Background.Fill.ForeColor.RGB = 0x2D2618;
            slides[2].Background.Fill.BackColor.RGB = 0xA84724;
            var kept = ((object[])call(app, "remove", "ids", new object[] { "256", "257", "258" })["kept"])
                           .Cast<Dictionary<string, object>>().ToArray();
            // The last slide of a design takes that with it, unless it is told to stay until the slide is back.
            Func<string> held = () => string.Join(" ", app.ActivePresentation.Designs.Items.Select(one => one.Preserved));
            Check(held() == "0 -1", "A design that would go has to stay, and no other: " + held());
            for (int i = 0; i < kept.Length; i++)
                kept[i]["after"] = kept.Take(i).Select(one => one["id"]).Reverse().ToArray();
            call(app, "restore", "slides", kept);
            Check(order(app) == "256 257 258 259", "The slides must be back: " + order(app));
            Check(slides[1].Design.Name == "Design 2" && held() == "0 0", "In its own design, which is as it was: " + held());
            Check(slides[0].FollowMasterBackground == -1 && slides[0].DisplayMasterShapes == -1, "A slide like its master stays so.");
            Check(slides[1].FollowMasterBackground == 0 && slides[1].Background.Fill.ForeColor.RGB == 0x2D2618
                  && slides[1].DisplayMasterShapes == 0, "A slide must have its color again, and its master's drawings hidden.");
            Check(slides[2].Background.Fill.Type == 3 && slides[2].Background.Fill.BackColor.RGB == 0xA84724, "And its gradient.");

            // A picture can't be put back here, so nothing goes.
            slides[3].Background.Fill.Type = 6;
            string error = null;
            try { call(app, "remove", "ids", new object[] { slides[0].SlideID.ToString(), "259" }); }
            catch (InvalidOperationException e) { error = e.Message; }
            Check(error != null && error == "没法原样恢复这一页的背景，所以没有删除它。请直接在 PowerPoint 中操作。" && slides.Count == 4, "That must be said: " + error);

            Check(order(app) == "256 257 258 259", "And what was tried is gone: " + order(app));
            // It does go where PowerPoint brings the picture along by itself.
            app.ActivePresentation.Slides.KeepsBackgrounds = true;
            kept = ((object[])call(app, "remove", "ids", new object[] { "259" })["kept"]).Cast<Dictionary<string, object>>().ToArray();
            Check(order(app) == "256 257 258", "The slide must be gone: " + order(app));
            kept[0]["after"] = new object[] { slides[2].SlideID.ToString() };
            var back = call(app, "restore", "slides", kept);
            Check(order(app) == "256 257 258 259" && slides[3].Background.Fill.Type == 6, "And come back with its picture.");
            app.ActivePresentation.Slides.KeepsBackgrounds = false;
            // But for a slide that was made here and needn't come back.
            Call(app, "remove", new Dictionary<string, object> { { "guard", guard }, { "ids", new object[] { slides[3].SlideID.ToString() } } });
            Check(order(app) == "256 257 258", "That one goes, whatever it looks like.");

            // All of them come back or none, so that it can be tried again.
            kept = ((object[])call(app, "remove", "ids", new object[] { slides[0].SlideID.ToString(), slides[1].SlideID.ToString() })["kept"])
                       .Cast<Dictionary<string, object>>().ToArray();
            kept[0]["after"] = new object[0]; kept[1]["after"] = new object[] { kept[0]["id"] };
            object number = kept[1]["number"];
            kept[1]["number"] = 99;
            error = null;
            try { call(app, "restore", "slides", kept); }
            catch (Exception e) { error = e.Message; }
            Check(error != null && order(app) == "258", "What came back before an error must go again: " + order(app));
            kept[1]["number"] = number;
            call(app, "restore", "slides", kept);
            Check(order(app) == "256 257 258", "It must work the next time: " + order(app));
        }
        finally { Directory.Delete(folder, true); }

        // New slides get what their file says, unless PowerPoint left them their own.
        var target = App();
        var prepared = Prepare(target);
        Call(target, "append", new Dictionary<string, object> {
            { "guard", prepared["guard"] }, { "target", prepared["target"] }, { "file", "generated.pptx" }, { "count", 2 },
            { "backgrounds", Json.DeserializeObject("[{\"kind\":\"gradient\",\"from\":\"#18262D\",\"to\":\"#2447A8\"},null]") } });
        var made = target.ActivePresentation.Slides.Items;
        Check(made[2].Background.Fill.Type == 3 && made[2].Background.Fill.ForeColor.RGB == 0x2D2618
              && made[2].Background.Fill.BackColor.RGB == 0xA84724, "A new slide must have its own background.");
        Check(made[3].FollowMasterBackground == -1, "One without is like its master.");
        Console.WriteLine("Windows PowerPoint backgrounds of slides: 11 scenarios passed.");
    }
    static void CopyScenarios(Func<TestApplication> deck, Func<TestApplication, string> order)
    {
        var guard = Json.DeserializeObject("{\"name\":\"Synthetic.pptx\",\"window\":\"Synthetic.pptx\"}");
        Action<TestApplication, string, object> copy = (a, id, after) => Call(a, "duplicate",
            new Dictionary<string, object> { { "guard", guard }, { "id", id }, { "after", after } });
        var app = deck();
        copy(app, "257", "257");
        Check(order(app) == "256 257 257 258 259", "A copy goes right after its slide: " + order(app));
        Check(app.ActivePresentation.Slides.Items[2].SlideID == 501, "The second of the two is the copy.");
        copy(app, "256", "259");
        copy(app, "259", null);
        Check(order(app) == "259 256 257 257 258 259 256", "Copies go where they are to: " + order(app));
        foreach (var wrong in new[] { new[] { "999", null }, new[] { "256", "999" } })
        {
            string error = null;
            try { copy(app, wrong[0], wrong[1]); }
            catch (InvalidOperationException e) { error = e.Message; }
            Check(error == "目标页面已经删除，请重新读取。" && app.ActivePresentation.Slides.Count == 7,
                  "A slide that is gone must be said: " + error);
        }
        Console.WriteLine("Windows PowerPoint copies: 5 scenarios passed.");
    }
    static void ObjectScenarios()
    {
        var guard = Json.DeserializeObject("{\"name\":\"Synthetic.pptx\",\"window\":\"Synthetic.pptx\"}");
        var app = App();
        TestShapes first = new TestShapes(), second = new TestShapes();
        app.ActivePresentation.Slides.Items[0].Objects = first;
        app.ActivePresentation.Slides.Items[1].Objects = second;
        first.Add("Logo"); first.Add("Photo");
        Func<string, string, string, object> call = (op, key, json) => Call(app, op, new Dictionary<string, object> {
            { "guard", guard }, { key, Json.DeserializeObject(json) } });
        string look = "\"name\":\"TrioBridge ab12\",\"text\":\"Call 555\",\"left\":640,\"top\":500.5,\"width\":240,\"height\":24," +
                      "\"fontSize\":12,\"fontColor\":\"#C00000\",\"bold\":true,\"alignment\":\"Right\"";
        call("writeTexts", "boxes", "[{\"slideId\":\"257\",\"box\":{" + look + "}},{\"slideId\":\"256\",\"box\":{" + look +
                                    ",\"fontName\":\"Georgia\"}}]");
        TestThemeShape made = second.Items.Single(), other = first.Items.Last();
        var words = made.TextFrame.TextRange;
        Check(made.Name == "TrioBridge ab12" && words.Text == "Call 555" && words.Font.Size == 12 && words.Font.Bold == -1
              && words.Font.Color.RGB == 0x0000C0 && words.ParagraphFormat.Alignment == 3, "A new text must look as it was worked out.");
        Check(made.Left == 640 && made.Top == 500.5f && made.Width == 240 && made.Height == 24
              && made.TextFrame.AutoSize == 0 && made.TextFrame.WordWrap == -1, "A new text must have the place it was given.");
        Check(words.Font.Name == "Arial" && other.TextFrame.TextRange.Font.Name == "Georgia", "Its font is the deck's, unless one is named.");
        Func<string, string> refused = json =>
        {
            try { call("eraseShapes", "objects", json); return null; }
            catch (InvalidOperationException e) { return e.Message; }
        };
        string one = "{\"slideId\":\"256\",\"shapeId\":\"7\",\"name\":\"Logo\"}";
        foreach (string wrong in new[] { "{\"slideId\":\"256\",\"shapeId\":\"8\",\"name\":\"Chart\"}",
                                         "{\"slideId\":\"999\",\"shapeId\":\"7\",\"name\":\"Logo\"}" })
            Check(refused("[" + one + "," + wrong + "]") == "对象已经变化，没有删除。请再试一次。" && first.Items.Count == 3,
                  "All of the objects go or none.");
        Check(refused("[" + one + "]") == null && string.Join(" ", first.Items.Select(s => s.Name)) == "Photo TrioBridge ab12",
              "Only the object that is meant may go.");
        Console.WriteLine("Windows PowerPoint new texts and deleted objects: 6 scenarios passed.");
    }
    static void FrontScenario()
    {
        var app = App();
        var prepared = Prepare(app);
        Call(app, "append", new Dictionary<string, object> {
            { "guard", prepared["guard"] }, { "target", prepared["target"] },
            { "file", "generated.pptx" }, { "count", 2 }, { "afterSlideId", null } });
        Check(app.ActivePresentation.Slides.Items.Select(s => s.SlideID).SequenceEqual(new[] { 900, 901, 256, 257 }),
              "Slides for the front must go there.");
        Console.WriteLine("Windows PowerPoint insertion at the front passed.");
    }
    public static void Main()
    {
        var app = App();
        var prepared = Prepare(app);
        app.ActivePresentation.Slides.Items[0].Text = "Unrelated existing content changed";
        Append(app, prepared);
        Check(app.ActivePresentation.Slides.ImportIndex == 2, "Append must target the end.");
        Check(app.ActivePresentation.Slides.Items.Select(s => s.SlideID)
                  .SequenceEqual(new[] { 256, 257, 900, 901 }), "Existing slide order must remain.");

        var empty = App(true);
        Append(empty, Prepare(empty));
        Check(empty.ActivePresentation.Slides.ImportIndex == 0 &&
              empty.ActivePresentation.Slides.Count == 2, "Empty decks must accept slides.");

        RejectChangedTarget(a => a.ActivePresentation.FullName = "Other.pptx", "Document change");
        RejectChangedTarget(a => a.ActiveWindow.Caption = "Synthetic.pptx:2", "Window change");
        RejectChangedTarget(a => a.ActivePresentation.Slides.Items.Reverse(), "Slide reorder");
        RejectChangedTarget(a => a.ActivePresentation.Slides.Add(258), "Slide addition");
        RejectChangedTarget(a => a.ActivePresentation.PageSetup.SlideWidth = 720, "Width change");
        RejectChangedTarget(a => a.ActivePresentation.PageSetup.SlideHeight = 720, "Height change");

        var rollback = App();
        bool failed = false;
        try { Append(rollback, Prepare(rollback), 3); }
        catch (InvalidOperationException) { failed = true; }
        Check(failed && rollback.ActivePresentation.Slides.Items.Select(s => s.SlideID)
                  .SequenceEqual(new[] { 256, 257 }), "Count mismatch must roll back new slides.");
        Console.WriteLine("Windows PowerPoint insertion: 9 scenarios passed.");
        BackgroundScenarios();
        SelectedSlideScenarios();
        ExistingThemeScenario();
        ReviewedSlideScenarios();
        ManyChangeScenarios();
        LargeDeckScenarios();
        ColorScenarios();
        DetailScenarios();
        OutlineScenarios();
        RemovalScenarios();
        FrontScenario();
        ObjectScenarios();
        WordScenarios();
        PaneDispatchScenarios();
        WindowsWorkbookTests.Scenarios();
    }
}
}
