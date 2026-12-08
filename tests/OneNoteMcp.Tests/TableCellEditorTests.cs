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

    private static List<string> NewTexts(CellAppendPlan p) =>
        XDocument.Parse(p.UpdateXml).Descendants().Where(e => e.Name.LocalName == "T").Select(t => t.Value).ToList();

    [Fact]
    public void AppendsToNonEmptyCell_AsNewParagraph()
    {
        var plan = TableCellEditor.Plan(Sample(), "2026-11-30", "To do", "new item");
        Assert.Equal(new[] { "new item" }, NewTexts(plan));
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
        Assert.Equal(new[] { "a &amp; b", "&lt;c&gt;", "", "d" }.Where(x => x != "").ToList(), NewTexts(plan).Where(x => x != "").ToList());
        // internal blank line is kept as an empty paragraph, trailing/leading blanks trimmed
        Assert.Equal(4, NewTexts(plan).Count);
    }

    [Fact]
    public void EmptyCell_IsFilledInPlace_NoBlankFirstLine()
    {
        var plan = TableCellEditor.Plan(Sample(), "2026-11-30", "Doing/Done", "first\nsecond");
        var oes = XDocument.Parse(plan.UpdateXml).Descendants().Where(e => e.Name.LocalName == "OE").Where(o => o.Parent!.Parent!.Name.LocalName == "Cell").ToList();
        Assert.Equal("a3-p0", (string?)oes[0].Attribute("objectID")); // reuses the blank paragraph
        Assert.Equal(2, oes.Count);
        Assert.Null(oes[1].Attribute("objectID"));
    }

    [Fact]
    public void CellWithSeveralBlankParagraphs_FillsFirstBlankOnly()
    {
        var plan = TableCellEditor.Plan(Sample(), "2026-12-07", "To do", "hello");
        var oes = XDocument.Parse(plan.UpdateXml).Descendants().Where(e => e.Name.LocalName == "OE").Where(o => o.Parent!.Parent!.Name.LocalName == "Cell").ToList();
        Assert.Single(oes);
        Assert.Equal("b2-p0", (string?)oes[0].Attribute("objectID"));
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
    public void UpdateXml_IsMinimal_OnlyIdsAndNewContent()
    {
        var plan = TableCellEditor.Plan(Sample(), "2026-11-30", "To do", "new");
        var x = XDocument.Parse(plan.UpdateXml);
        Assert.Single(x.Descendants().Where(e => e.Name.LocalName == "Row"));
        Assert.Single(x.Descendants().Where(e => e.Name.LocalName == "Cell"));
        Assert.DoesNotContain("old", plan.UpdateXml);
        Assert.Equal("{PAGE}", (string?)x.Root!.Attribute("ID"));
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
        var xml = Sample().Replace("objectID=\"b2\"", "");
        Assert.Contains("objectIDs", Assert.Throws<TableCellEditor.CellAppendException>(() => TableCellEditor.Plan(xml, "2026-12-07", "To do", "x")).Message);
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
