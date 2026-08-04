#nullable enable

using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Docxodus;
using Xunit;

namespace OxPt;

/// <summary>
/// A floating shape whose <c>mc:Fallback</c> is a content-less placeholder must survive the comparison.
/// <para><b>The bug.</b> <c>WmlComparer.PreProcessMarkup</c> flattens compatibility markup by opening the
/// package with <c>MarkupCompatibilityProcessMode.ProcessAllParts</c> targeting <c>Office2007</c>, so the SDK
/// rejects every <c>mc:Choice</c> requiring a post-2007 namespace and inlines the <c>mc:Fallback</c>. Some
/// producers write the Fallback as an empty placeholder — a bare <c>v:shape</c> with no
/// <c>w:txbxContent</c> — keeping the real content only in the Choice. Flattening those discarded the shape's
/// entire content before comparison: the fixtures here (whose ONLY body content is one anchored textbox)
/// compared to an empty paragraph, with no graphics anywhere in the output.</para>
/// </summary>
public class WmlComparerTextboxFallbackTests
{
    private static readonly XNamespace WNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace ANs = "http://schemas.openxmlformats.org/drawingml/2006/main";

    /// <summary>A WC-corpus fixture (TestFiles/WC/), used for the complete-fallback boundary cases.</summary>
    private static WmlDocument WcFixture(string name) =>
        new WmlDocument(name, File.ReadAllBytes(Path.Combine("../../../../TestFiles/WC/", name)));

    /// <summary>
    /// The reproducer pair, deliberately NOT in TestFiles/WC/. <c>WcCorpus</c> globs that folder and infers
    /// pairs by name, so anything dropped there silently joins the corpus-wide sweeps — and this pair would
    /// change two of them: the engines legitimately render this shape differently now (WmlComparer unwraps to
    /// w:drawing, DocxDiff keeps the wrapper), which trips the IR-vs-WmlComparer differential, and the source
    /// documents carry a pre-existing schema defect (a misspelled VML <c>mitterlimit</c> attribute) that trips
    /// the corpus validation sweep. Keeping them in their own folder leaves those sweeps measuring what they
    /// were written to measure.
    /// </summary>
    private static WmlDocument Fixture(string name) =>
        new WmlDocument(name, File.ReadAllBytes(Path.Combine("../../../../TestFiles/WCFallback/", name)));

    private static WmlDocument Left => Fixture("Textbox-Empty-Fallback.docx");
    private static WmlDocument Right => Fixture("Textbox-Empty-Fallback-Mod.docx");

    private static XElement Body(WmlDocument doc)
    {
        using var ms = new MemoryStream(doc.DocumentByteArray.ToArray());
        using var wDoc = WordprocessingDocument.Open(ms, false);
        XDocument xd;
        using (var s = wDoc.MainDocumentPart!.GetStream(FileMode.Open, FileAccess.Read))
            xd = XDocument.Load(s);
        return xd.Root!.Element(WNs + "body")!;
    }

    private static int Count(WmlDocument doc, XName name) => Body(doc).Descendants(name).Count();

    /// <summary>The visible textbox strings, in document order.</summary>
    private static string[] TextboxText(WmlDocument doc) =>
        Body(doc).Descendants(WNs + "txbxContent")
            .SelectMany(t => t.Descendants(WNs + "t"))
            .Select(t => t.Value)
            .Where(v => v.Length > 0)
            .ToArray();

    [Fact]
    public void Compare_preserves_the_shape()
    {
        var compared = WmlComparer.Compare(Left, Right, new WmlComparerSettings());

        // The shape itself, its DrawingML graphic, and its textbox content all survive — one copy for the
        // deleted side and one for the inserted side. Before the fix every one of these was zero.
        Assert.Equal(2, Count(compared, WNs + "drawing"));
        Assert.Equal(2, Count(compared, ANs + "graphic"));
        Assert.Equal(2, Count(compared, WNs + "txbxContent"));
    }

    [Fact]
    public void Compare_keeps_both_sides_text_inside_the_shape()
    {
        var compared = WmlComparer.Compare(Left, Right, new WmlComparerSettings());

        // The whole shape is one indivisible unit, so the redline carries BOTH versions of the box —
        // the deleted original and the inserted revision — rather than an inner-text revision.
        var texts = TextboxText(compared);
        Assert.Contains("This is textbox 1", texts);
        Assert.Contains("This is textbox 2", texts);
    }

    [Fact]
    public void Compare_reports_the_change()
    {
        var compared = WmlComparer.Compare(Left, Right, new WmlComparerSettings());

        // Previously the content vanished, so nothing was reported at all.
        Assert.NotEmpty(WmlComparer.GetRevisions(compared, new WmlComparerSettings()));
    }

    [Fact]
    public void Compare_round_trips()
    {
        var compared = WmlComparer.Compare(Left, Right, new WmlComparerSettings());

        var accepted = RevisionProcessor.AcceptRevisions(compared);
        Assert.Equal(new[] { "This is textbox 2" }, TextboxText(accepted));
        Assert.Equal(1, Count(accepted, WNs + "drawing"));

        var rejected = RevisionProcessor.RejectRevisions(compared);
        Assert.Equal(new[] { "This is textbox 1" }, TextboxText(rejected));
        Assert.Equal(1, Count(rejected, WNs + "drawing"));
    }

    [Fact]
    public void Comparing_the_document_with_itself_reports_nothing_and_keeps_the_shape()
    {
        var compared = WmlComparer.Compare(
            Fixture("Textbox-Empty-Fallback.docx"),
            Fixture("Textbox-Empty-Fallback.docx"),
            new WmlComparerSettings());

        Assert.Empty(WmlComparer.GetRevisions(compared, new WmlComparerSettings()));
        Assert.Equal(new[] { "This is textbox 1" }, TextboxText(compared));
    }

    /// <summary>
    /// The rescue is deliberately narrow: it must NOT fire when the fallback carries real content, or the
    /// established VML-flattening path — which is what produces per-word revisions inside a textbox for the
    /// WC048/WC050/WC051/WC066 fixtures — would stop happening. This pins the boundary using a fixture whose
    /// shape has a complete fallback: its textbox text is still compared, so a change inside the box yields
    /// text revisions rather than one whole-shape replacement.
    /// </summary>
    [Theory]
    [InlineData("WC048-Text-Box-in-Cell", 6)]
    [InlineData("WC050-Table-in-Text-Box", 8)]
    [InlineData("WC051-Table-in-Text-Box", 9)]
    public void Textbox_with_a_complete_fallback_keeps_its_exact_revision_count(string fixture, int expected)
    {
        var compared = WmlComparer.Compare(
            WcFixture(fixture + ".docx"), WcFixture(fixture + "-Mod.docx"), new WmlComparerSettings());

        // The EXACT count is the guard, not merely "some revisions". Making the rescue fire for every shape
        // turns each of these boxes into one whole-shape del/ins, which still yields non-empty revisions from
        // surrounding content — a "NotEmpty" assertion passes right through that regression (it did). Only the
        // per-word count pins that the established VML-flattening path is still doing the inner comparison.
        // These are the same counts the WC corpus asserts (WC-1900/1920/1930).
        Assert.Equal(expected, WmlComparer.GetRevisions(compared, new WmlComparerSettings()).Count);
    }
}
