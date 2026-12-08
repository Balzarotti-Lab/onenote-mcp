using System.Xml.Linq;
using OneNoteMcp.Model;
using Xunit;

namespace OneNoteMcp.Tests;

public class TableCellEditorTests
{
    private const string Ns = "http://schemas.microsoft.com/office/onenote/2013/onenote";

    private static string Cell(string id, params string[] paragraphs) =>
        $"<one:Cell objectID=\"{id}\"><one:OEChildren>" +
        string.Join("", paragraphs.Select((p, i) => $"<one:OE objectID=\"{id}-p{i}\"><one:T><![CDATA[{p}]]></one:T></one:OE>")) +
        "</one:OEChildren></one:Cell>";

    private static string Row(string id, params string[] cells) => $"<one:Row objectID=\"{id}\">{string.Join("", cells)}</one:Row>";

    private static string Page(string tableRows, string extra = "") =>
        $"<one:Page xmlns:one=\"{Ns}\" ID=\"{{PAGE}}\"><one:Outline objectID=\"o1\"><one:OEChildren>{extra}" +
        $"<one:OE objectID=\"tbl\"><one:Table objectID=\"t1\" hasHeaderRow=\"true\"><one:Columns/>{tableRows}</one:Table></one:OE>" +
        "</one:OEChildren></one:Outline></one:Page>";

    private static readonly string Header = Row("r0", Cell("h0", "Week"), Cell("h1", "Backlog"), Cell("h2", "To do"), Cell("h3", "Doing/Done"));

    private static string Sample() => Page(
        Header +
        Row("r1", Cell("a0", "2026-11-30"), Cell("a1", "x"), Cell("a2", "old"), Cell("a3", "")) +
        Row("r2", Cell("b0", "2026-12-07", "Retreat"), Cell("b1", ""), Cell("b2", "", ""), Cell("b3", "done")) +
        Row("r3", Cell("c0", ""), Cell("c1", "cont"), Cell("c2", "cont2"), Cell("c3", "")));

    private static XElement TargetCell(CellAppendPlan p) =>
        XDocument.Parse(p.UpdateXml).Descendants().Where(e => e.Name.LocalName == "Row").ElementAt(p.RowIndex - 1).Elements().Where(e => e.Name.LocalName == "Cell").ElementAt(p.ColumnIndex - 1);

    private static List<string> NewTexts(CellAppendPlan p) => TableCellEditor.CellLines(TargetCell(p)).ToList();

    [Fact]
    public void AppendsToNonEmptyCell_AsNewParagraph()
    {
        var plan = TableCellEditor.Plan(Sample(), "2026-11-30", "To do", "new item");
        Assert.Equal(new[] { "old", "new item" }, NewTexts(plan));
        Assert.Equal((1, 2, 3), (plan.TableIndex, plan.RowIndex, plan.ColumnIndex));
        var oes = XDocument.Parse(plan.UpdateXml).Descendants().Where(e => e.Name.LocalName == "OE").ToList();
        Assert.Contains(oes, o => (string?)o.Attribute("objectID") == null); // new paragraph has no id
    }

    [Fact]
    public void LabelMatchesStartOfCellWithEventNameOnSecondLine_CaseInsensitive()
    {
        var plan = TableCellEditor.Plan(Sample(), "2026-12-07", "doing/done", "a");
        Assert.Equal(3, plan.RowIndex); Assert.Equal(4, plan.ColumnIndex);
    }

    [Fact]
    public void NewlinesBecomeSeparateParagraphs_AndTextIsHtmlEscaped()
    {
        var plan = TableCellEditor.Plan(Sample(), "2026-11-30", "Backlog", "a & b\n<c>\r\n\nd");
        Assert.Equal(new[] { "x", "a & b", "<c>", "d" }, NewTexts(plan));
        var oes = TargetCell(plan).Elements().First().Elements().ToList();
        Assert.Equal(5, oes.Count); // x + a&b + <c> + blank + d (trailing/leading blanks trimmed, inner blank kept)
        Assert.Contains("<![CDATA[a &amp; b]]>", plan.UpdateXml);
    }

    [Fact]
    public void EmptyCell_IsFilledInPlace_NoBlankFirstLine()
    {
        var plan = TableCellEditor.Plan(Sample(), "2026-11-30", "Doing/Done", "first\nsecond");
        var oes = TargetCell(plan).Elements().First().Elements().ToList();
        Assert.Equal("a3-p0", (string?)oes[0].Attribute("objectID")); // reuses the blank paragraph
        Assert.Equal(new[] { "first", "second" }, NewTexts(plan));
        Assert.Equal(2, oes.Count);
        Assert.Null(oes[1].Attribute("objectID"));
    }

    [Fact]
    public void CellWithSeveralBlankParagraphs_FillsFirstBlankOnly()
    {
        var plan = TableCellEditor.Plan(Sample(), "2026-12-07", "To do", "hello");
        var oes = TargetCell(plan).Elements().First().Elements().ToList();
        Assert.Equal(2, oes.Count); // filled first blank, second blank untouched
        Assert.Equal("b2-p0", (string?)oes[0].Attribute("objectID"));
        Assert.Equal(new[] { "hello" }, NewTexts(plan));
    }

    [Fact]
    public void ContinuationRows_AreNeverTargets()
    {
        // 'cont' belongs to a row with empty first cell: label can't match it, so a label of "" is rejected
        Assert.Throws<TableCellEditor.CellAppendException>(() => TableCellEditor.Plan(Sample(), "  ", "To do", "x"));
        var plan = TableCellEditor.Plan(Sample(), "2026-12-07", "Backlog", "x");
        Assert.Equal(3, plan.RowIndex);
    }

    [Fact]
    public void UpdateXml_ResendsWholeTable_OnlyTargetCellDiffers_RestoreXmlIsOriginal()
    {
        var plan = TableCellEditor.Plan(Sample(), "2026-11-30", "To do", "new");
        var x = XDocument.Parse(plan.UpdateXml);
        Assert.Equal(4, x.Descendants().Count(e => e.Name.LocalName == "Row"));
        Assert.Equal(16, x.Descendants().Count(e => e.Name.LocalName == "Cell"));
        Assert.Equal("{PAGE}", (string?)x.Root!.Attribute("ID"));
        var before = TableCellEditor.AllCellTexts(Sample());
        var after = TableCellEditor.AllCellTexts(plan.UpdateXml);
        Assert.Equal(1, Enumerable.Range(0, before.Count).Count(i => before[i] != after[i]));
        Assert.Equal(before, TableCellEditor.AllCellTexts(plan.RestoreXml));
        foreach (var id in new[] { "tbl", "t1", "r1", "a2", "c3" }) Assert.Contains($"objectID=\"{id}\"", plan.UpdateXml.Replace("objectID=\"t1\"", "objectID=\"t1\"") + "objectID=\"t1\"");
    }

    [Fact]
    public void UpdateXml_CarriesTagAndStyleDefinitions_ForTagsInsideTheTable()
    {
        var xml = Sample().Replace("<one:Outline", "<one:TagDef index=\"0\" type=\"0\" name=\"To Do\"/><one:QuickStyleDef index=\"0\" name=\"p\"/><one:Outline")
                          .Replace("<one:OE objectID=\"a2-p0\"><one:T>", "<one:OE objectID=\"a2-p0\"><one:Tag index=\"0\" completed=\"false\"/><one:T>");
        var plan = TableCellEditor.Plan(xml, "2026-11-30", "Backlog", "x");
        var root = XDocument.Parse(plan.UpdateXml).Root!;
        Assert.Contains(root.Elements(), e => e.Name.LocalName == "TagDef");
        Assert.Contains(root.Elements(), e => e.Name.LocalName == "QuickStyleDef");
        Assert.Contains(XDocument.Parse(plan.RestoreXml).Root!.Elements(), e => e.Name.LocalName == "TagDef");
        Assert.Contains("<one:Tag", xml); Assert.Contains("Tag ", plan.UpdateXml);
    }

    [Fact]
    public void TableWithImage_IsRefused()
    {
        var xml = Sample().Replace("<one:Cell objectID=\"a1\"><one:OEChildren>", "<one:Cell objectID=\"a1\"><one:OEChildren><one:OE><one:Image/></one:OE>");
        Assert.Contains("will not rewrite", Assert.Throws<TableCellEditor.CellAppendException>(() => TableCellEditor.Plan(xml, "2026-11-30", "To do", "x")).Message);
    }

    [Fact]
    public void NoTable_Throws()
    {
        var xml = $"<one:Page xmlns:one=\"{Ns}\" ID=\"p\"><one:Outline objectID=\"o\"/></one:Page>";
        var ex = Assert.Throws<TableCellEditor.CellAppendException>(() => TableCellEditor.Plan(xml, "a", "b", "c"));
        Assert.Contains("no table", ex.Message);
    }

    [Fact]
    public void MissingColumn_MissingRow_Throw()
    {
        Assert.Contains("header", Assert.Throws<TableCellEditor.CellAppendException>(() => TableCellEditor.Plan(Sample(), "2026-12-07", "Nope", "x")).Message);
        Assert.Contains("No row", Assert.Throws<TableCellEditor.CellAppendException>(() => TableCellEditor.Plan(Sample(), "2027", "To do", "x")).Message);
    }

    [Fact]
    public void AmbiguousRow_Throws()
    {
        var xml = Page(Header + Row("r1", Cell("a0", "2026-12-07 A"), Cell("a1", ""), Cell("a2", ""), Cell("a3", "")) +
                              Row("r2", Cell("b0", "2026-12-07 B"), Cell("b1", ""), Cell("b2", ""), Cell("b3", "")));
        Assert.Contains("matches 2 rows", Assert.Throws<TableCellEditor.CellAppendException>(() => TableCellEditor.Plan(xml, "2026-12-07", "To do", "x")).Message);
    }

    [Fact]
    public void AmbiguousColumn_Throws()
    {
        var hdr = Row("r0", Cell("h0", "Week"), Cell("h1", "To do"), Cell("h2", "To do"));
        var xml = Page(hdr + Row("r1", Cell("a0", "w1"), Cell("a1", ""), Cell("a2", "")));
        Assert.Contains("matches 2 columns", Assert.Throws<TableCellEditor.CellAppendException>(() => TableCellEditor.Plan(xml, "w1", "To do", "x")).Message);
    }

    [Fact]
    public void MissingObjectIds_Throws()
    {
        var xml = Sample().Replace("objectID=\"tbl\"", "");
        Assert.Contains("objectID", Assert.Throws<TableCellEditor.CellAppendException>(() => TableCellEditor.Plan(xml, "2026-12-07", "To do", "x")).Message);
    }

    [Fact]
    public void CellLines_IncludesNestedBulletsIndented()
    {
        var xml = Page(Header + Row("r1", Cell("a0", "w1"), "<one:Cell objectID=\"n\"><one:OEChildren><one:OE><one:List><one:Bullet bullet=\"2\"/></one:List><one:T><![CDATA[top]]></one:T>" +
            "<one:OEChildren><one:OE><one:T><![CDATA[child <span>x</span>]]></one:T></one:OE></one:OEChildren></one:OE></one:OEChildren></one:Cell>"));
        var cell = TableCellEditor.FindCell(xml, 1, 2, 2)!;
        Assert.Equal(new[] { "• top", "  child x" }, TableCellEditor.CellLines(cell));
    }
}
