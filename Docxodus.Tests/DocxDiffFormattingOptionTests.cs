#nullable enable

using System.IO;
using System.Linq;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using Docxodus;
using Xunit;

namespace OxPt;

/// <summary>
/// Word Compare's "Formatting" comparison option (<see cref="DocxDiffSettings.CompareFormatting"/>) — the
/// umbrella over formatting comparison of document CONTENT. Off, no formatting difference is compared or
/// marked at either level: no run <c>w:rPrChange</c> and none of the block property-revision families.
/// </summary>
public class DocxDiffFormattingOptionTests
{
    private const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    private static readonly DocxDiffSettings Off = new() { CompareFormatting = false };

    /// <summary>One paragraph between unique anchors; bold and alignment are independently variable.</summary>
    private static WmlDocument Doc(bool bold = false, string alignment = "left", string text = "The quick brown fox.")
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.AddNewPart<StyleDefinitionsPart>().Styles = new Styles(new DocDefaults(
                new RunPropertiesDefault(new RunPropertiesBaseStyle(
                    new RunFonts { Ascii = "Calibri" }, new FontSize { Val = "22" }))));
            main.AddNewPart<DocumentSettingsPart>().Settings = new Settings();

            var runProps = bold ? "<w:rPr><w:b/></w:rPr>" : string.Empty;
            using var stream = main.GetStream(FileMode.Create, FileAccess.Write);
            using var writer = new StreamWriter(stream, new UTF8Encoding(false));
            writer.Write(
                $"<w:document xmlns:w=\"{W}\"><w:body>" +
                "<w:p><w:r><w:t>Alpha unique intro paragraph.</w:t></w:r></w:p>" +
                $"<w:p><w:pPr><w:jc w:val=\"{alignment}\"/></w:pPr>" +
                $"<w:r>{runProps}<w:t xml:space=\"preserve\">{text}</w:t></w:r></w:p>" +
                "<w:p><w:r><w:t>Omega unique closing paragraph.</w:t></w:r></w:p>" +
                "<w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/></w:sectPr></w:body></w:document>");
        }
        return new WmlDocument("formatting.docx", ms.ToArray());
    }

    /// <summary>A one-cell table whose cell shading is independently variable (the table-shell family).</summary>
    private static WmlDocument TableDoc(string shading) => TableDocCore(shading);

    private static WmlDocument TableDocCore(string shading)
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.AddNewPart<StyleDefinitionsPart>().Styles = new Styles(new DocDefaults(
                new RunPropertiesDefault(new RunPropertiesBaseStyle(
                    new RunFonts { Ascii = "Calibri" }, new FontSize { Val = "22" }))));
            main.AddNewPart<DocumentSettingsPart>().Settings = new Settings();
            using var stream = main.GetStream(FileMode.Create, FileAccess.Write);
            using var writer = new StreamWriter(stream, new UTF8Encoding(false));
            writer.Write(
                $"<w:document xmlns:w=\"{W}\"><w:body>" +
                "<w:p><w:r><w:t>Alpha unique intro paragraph.</w:t></w:r></w:p>" +
                "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr>" +
                "<w:tblGrid><w:gridCol w:w=\"2500\"/></w:tblGrid>" +
                "<w:tr><w:tc><w:tcPr><w:tcW w:w=\"2500\" w:type=\"dxa\"/>" +
                $"<w:shd w:val=\"clear\" w:fill=\"{shading}\"/></w:tcPr>" +
                "<w:p><w:r><w:t>cell text</w:t></w:r></w:p></w:tc></w:tr></w:tbl>" +
                "<w:p><w:r><w:t>Omega unique closing paragraph.</w:t></w:r></w:p>" +
                "<w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/></w:sectPr></w:body></w:document>");
        }
        return new WmlDocument("table-formatting.docx", ms.ToArray());
    }

    private static void AssertValid(WmlDocument doc)
    {
        using var ms = new MemoryStream(doc.DocumentByteArray.ToArray());
        using var wDoc = WordprocessingDocument.Open(ms, false);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2019).Validate(wDoc)
            .Select(e => $"{e.Id}: {e.Description}"));
    }

    private static string BodyXml(WmlDocument doc)
    {
        using var ms = new MemoryStream(doc.DocumentByteArray.ToArray());
        using var wDoc = WordprocessingDocument.Open(ms, false);
        return wDoc.MainDocumentPart!.Document.Body!.OuterXml;
    }

    private static string[] Paragraphs(WmlDocument doc)
    {
        using var ms = new MemoryStream(doc.DocumentByteArray.ToArray());
        using var wDoc = WordprocessingDocument.Open(ms, false);
        return wDoc.MainDocumentPart!.Document.Body!
            .Descendants<Paragraph>().Select(p => p.InnerText).ToArray();
    }

    private static string[] FormatScopes(WmlDocument left, WmlDocument right, DocxDiffSettings? settings) =>
        (settings is null ? DocxDiff.GetRevisions(left, right) : DocxDiff.GetRevisions(left, right, settings))
            .Where(r => r.Type == DocxDiffRevisionType.FormatChanged)
            .Select(r => r.FormatChange?.Scope.ToString() ?? "?")
            .Distinct().OrderBy(s => s).ToArray();

    // --- default ------------------------------------------------------------------------------------

    [Fact]
    public void CompareFormatting_defaults_to_true()
    {
        Assert.True(new DocxDiffSettings().CompareFormatting);
    }

    [Fact]
    public void Default_reports_a_run_format_change()
    {
        var left = Doc(bold: false);
        var right = Doc(bold: true);

        Assert.Equal(new[] { "Run" }, FormatScopes(left, right, null));
        Assert.Contains("rPrChange", BodyXml(DocxDiff.Compare(left, right)));
    }

    [Fact]
    public void Default_reports_a_paragraph_format_change()
    {
        var left = Doc(alignment: "left");
        var right = Doc(alignment: "center");

        Assert.Equal(new[] { "Paragraph" }, FormatScopes(left, right, null));
        Assert.Contains("pPrChange", BodyXml(DocxDiff.Compare(left, right)));
    }

    [Fact]
    public void Default_reports_a_table_shell_format_change()
    {
        var left = TableDoc("FFFFFF");
        var right = TableDoc("FF0000");

        Assert.NotEmpty(FormatScopes(left, right, null));
        Assert.Contains("tcPrChange", BodyXml(DocxDiff.Compare(left, right)));
    }

    // --- off: RUN level, the half TrackBlockFormatChanges could never reach ---------------------------

    [Fact]
    public void CompareFormatting_false_silences_a_run_format_change()
    {
        // The gap that motivated this setting: a bold-only change classifies FormatOnly at BLOCK level, so it
        // never reaches the token differ — TrackBlockFormatChanges=false left it reporting. Pinned below.
        var left = Doc(bold: false);
        var right = Doc(bold: true);

        Assert.Empty(DocxDiff.GetRevisions(left, right, Off));

        var compared = DocxDiff.Compare(left, right, Off);
        AssertValid(compared);
        Assert.DoesNotContain("rPrChange", BodyXml(compared));
    }

    [Fact]
    public void TrackBlockFormatChanges_alone_cannot_silence_a_run_format_change()
    {
        // Pins WHY CompareFormatting exists: the narrower block flag leaves the run half fully reported.
        var left = Doc(bold: false);
        var right = Doc(bold: true);

        var blockOnly = new DocxDiffSettings { TrackBlockFormatChanges = false };

        Assert.Equal(new[] { "Run" }, FormatScopes(left, right, blockOnly));
        Assert.Contains("rPrChange", BodyXml(DocxDiff.Compare(left, right, blockOnly)));
    }

    [Fact]
    public void CompareFormatting_false_silences_a_run_format_change_inside_a_modified_paragraph()
    {
        // Text changed too, so the pair is Modified and the run format difference arrives through the TOKEN
        // differ rather than the FormatOnly classification — the other half of the gate.
        var left = Doc(bold: false, text: "The quick brown fox.");
        var right = Doc(bold: true, text: "The quick brown cat.");

        Assert.Empty(FormatScopes(left, right, Off));
        Assert.DoesNotContain("rPrChange", BodyXml(DocxDiff.Compare(left, right, Off)));
    }

    // --- off: BLOCK families -------------------------------------------------------------------------

    [Fact]
    public void CompareFormatting_false_silences_a_paragraph_format_change()
    {
        var left = Doc(alignment: "left");
        var right = Doc(alignment: "center");

        Assert.Empty(DocxDiff.GetRevisions(left, right, Off));

        var compared = DocxDiff.Compare(left, right, Off);
        AssertValid(compared);
        Assert.DoesNotContain("pPrChange", BodyXml(compared));
        Assert.DoesNotContain("rPrChange", BodyXml(compared));
    }

    [Fact]
    public void CompareFormatting_false_silences_a_table_shell_format_change()
    {
        var left = TableDoc("FFFFFF");
        var right = TableDoc("FF0000");

        Assert.Empty(DocxDiff.GetRevisions(left, right, Off));

        var compared = DocxDiff.Compare(left, right, Off);
        AssertValid(compared);
        Assert.DoesNotContain("tcPrChange", BodyXml(compared));
    }

    [Fact]
    public void CompareFormatting_false_silences_run_and_block_changes_together()
    {
        var left = Doc(bold: false, alignment: "left");
        var right = Doc(bold: true, alignment: "center");

        Assert.Equal(new[] { "Paragraph", "Run" }, FormatScopes(left, right, null));
        Assert.Empty(DocxDiff.GetRevisions(left, right, Off));

        var compared = DocxDiff.Compare(left, right, Off);
        AssertValid(compared);
        Assert.DoesNotContain("PrChange", BodyXml(compared));
    }

    // --- what must NOT be silenced -------------------------------------------------------------------

    [Fact]
    public void CompareFormatting_false_still_reports_text_changes_at_full_fidelity()
    {
        var left = Doc(text: "The quick brown fox.");
        var right = Doc(text: "The quick brown cat.");

        Assert.Equal(
            DocxDiff.GetRevisions(left, right).Select(r => $"{r.Type}={r.Text}").ToArray(),
            DocxDiff.GetRevisions(left, right, Off).Select(r => $"{r.Type}={r.Text}").ToArray());
    }

    [Fact]
    public void CompareFormatting_false_reports_the_text_change_beside_an_uncompared_format_change()
    {
        var left = Doc(bold: false, alignment: "left", text: "The quick brown fox.");
        var right = Doc(bold: true, alignment: "center", text: "The quick brown cat.");

        var revisions = DocxDiff.GetRevisions(left, right, Off);
        Assert.Equal(new[] { "Deleted=fox", "Inserted=cat" },
            revisions.Select(r => $"{r.Type}={r.Text}").OrderBy(s => s).ToArray());

        var compared = DocxDiff.Compare(left, right, Off);
        AssertValid(compared);
        Assert.Equal(Paragraphs(right), Paragraphs(RevisionProcessor.AcceptRevisions(compared)));
        Assert.Equal(Paragraphs(left), Paragraphs(RevisionProcessor.RejectRevisions(compared)));
    }

    [Fact]
    public void CompareFormatting_false_is_a_no_op_on_identical_documents()
    {
        var left = Doc(bold: true, alignment: "center");
        var right = Doc(bold: true, alignment: "center");

        Assert.Empty(DocxDiff.GetRevisions(left, right, Off));
        Assert.Equal(BodyXml(DocxDiff.Compare(left, right)), BodyXml(DocxDiff.Compare(left, right, Off)));
    }

    [Fact]
    public void CompareFormatting_false_applies_the_right_formatting_untracked()
    {
        // An uncompared difference is not reversible: the right side's formatting wins with no history, so
        // accept matches the right exactly and reject keeps the right's formatting.
        var compared = DocxDiff.Compare(Doc(bold: false, alignment: "left"),
                                        Doc(bold: true, alignment: "center"), Off);

        AssertValid(compared);
        var body = BodyXml(compared);
        Assert.Contains("<w:jc w:val=\"center\" />", body);
        Assert.Contains("<w:b />", body);
    }

    // --- Consolidate ---------------------------------------------------------------------------------

    [Fact]
    public void Consolidate_honors_CompareFormatting()
    {
        // Consolidate turns the block slices ON independently (sub-project B), so the umbrella has to be
        // honored in both the merger and the composite revision renderer or the two would disagree.
        var baseDoc = Doc(bold: false, alignment: "left");
        var reviewers = new[]
        {
            new DocxDiffReviewer { Document = Doc(bold: true, alignment: "center"), Author = "Reviewer One" },
        };

        var merged = DocxDiff.Consolidate(baseDoc, reviewers);
        AssertValid(merged);
        Assert.Contains("PrChange", BodyXml(merged));

        var mergedOff = DocxDiff.Consolidate(baseDoc, reviewers,
            new DocxDiffConsolidateSettings { Diff = Off });
        AssertValid(mergedOff);
        Assert.DoesNotContain("PrChange", BodyXml(mergedOff));
        Assert.Empty(DocxDiff.GetConsolidatedRevisions(baseDoc, reviewers,
            new DocxDiffConsolidateSettings { Diff = Off }));
    }

    // --- wire ---------------------------------------------------------------------------------------

    [Fact]
    public void CompareFormatting_parses_from_the_settings_wire()
    {
        var left = Doc(bold: false).DocumentByteArray;
        var right = Doc(bold: true).DocumentByteArray;

        var tracked = Docxodus.Internal.DocxDiffOps.GetRevisionsJson(left, right, null);
        var untracked = Docxodus.Internal.DocxDiffOps.GetRevisionsJson(
            left, right, "{\"compareFormatting\":false}");

        Assert.Contains("FormatChanged", tracked);
        Assert.DoesNotContain("FormatChanged", untracked);
    }
}
