#nullable enable

using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Docxodus;
using Xunit;

namespace OxPt;

/// <summary>
/// A floating DrawingML shape must survive the comparison, and a change to the text inside it must NOT show
/// up as a revision in the body flow — which is what Word reports for these documents.
/// <para><b>Bug 1 — the shape vanished.</b> <c>WmlComparer.PreProcessMarkup</c> flattens compatibility markup
/// by opening the package with <c>MarkupCompatibilityProcessMode.ProcessAllParts</c> targeting
/// <c>Office2007</c>, so the SDK rejects every <c>mc:Choice</c> requiring a post-2007 namespace and inlines the
/// <c>mc:Fallback</c>. Some producers write that Fallback as an empty placeholder — a bare <c>v:shape</c> with
/// no <c>w:txbxContent</c> — keeping the real content only in the Choice. Flattening those discarded the
/// shape's entire content before comparison: these fixtures, whose ONLY body content is one anchored textbox,
/// compared to an empty paragraph with no graphics anywhere in the output.</para>
/// <para><b>Bug 2 — a spurious body revision.</b> Rescuing the shape then made it one indivisible atom whose
/// hash included the box text, so two revisions of the same box were unequal atoms and rendered as a deleted
/// shape plus an inserted shape: a <c>w:del</c>/<c>w:ins</c> pair in the main text where Word shows nothing.
/// A DrawingML shape's hash now excludes its box text, so the atoms are equal and the shape is emitted once,
/// unmarked.</para>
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
    /// change two of them: the engines render this shape differently (WmlComparer unwraps to w:drawing,
    /// DocxDiff keeps the wrapper), which trips the IR-vs-WmlComparer differential, and the source documents
    /// carry a pre-existing schema defect (a misspelled VML <c>mitterlimit</c> attribute) that trips the
    /// corpus validation sweep. Their own folder leaves those sweeps measuring what they were written to.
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

        // Exactly ONE shape, with its DrawingML graphic and textbox content. Before the first fix every one
        // of these was zero; after it, before the second fix, each was two (a deleted + an inserted copy).
        Assert.Equal(1, Count(compared, WNs + "drawing"));
        Assert.Equal(1, Count(compared, ANs + "graphic"));
        Assert.Equal(1, Count(compared, WNs + "txbxContent"));
    }

    [Fact]
    public void Compare_reports_no_body_revision_for_a_change_inside_the_shape()
    {
        var compared = WmlComparer.Compare(Left, Right, new WmlComparerSettings());

        // What Word reports for these two documents: nothing. The box text differs, but a shape is compared
        // as one unit and its inner text is deliberately not compared, so there is no revision to show.
        Assert.Equal(0, Count(compared, WNs + "ins"));
        Assert.Equal(0, Count(compared, WNs + "del"));
        Assert.Empty(WmlComparer.GetRevisions(compared, new WmlComparerSettings()));
    }

    [Fact]
    public void Compare_keeps_the_revised_text_in_the_shape()
    {
        var compared = WmlComparer.Compare(Left, Right, new WmlComparerSettings());

        // The redline is the revised document with marks, so the surviving box carries the revised text.
        Assert.Equal(new[] { "This is textbox 2" }, TextboxText(compared));
    }

    [Fact]
    public void Accept_and_reject_both_keep_the_shape_intact()
    {
        var compared = WmlComparer.Compare(Left, Right, new WmlComparerSettings());

        // Nothing about the shape is tracked, so neither direction alters it — and neither loses it, which
        // was the original complaint. An untracked difference is by definition not reversible.
        foreach (var materialized in new[]
        {
            RevisionProcessor.AcceptRevisions(compared),
            RevisionProcessor.RejectRevisions(compared),
        })
        {
            Assert.Equal(1, Count(materialized, WNs + "drawing"));
            Assert.Equal(new[] { "This is textbox 2" }, TextboxText(materialized));
        }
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
    /// Both fixes are deliberately narrow and this pins the boundary. The fallback rescue must not fire when
    /// the fallback carries real content, and the hash change must not touch legacy VML — otherwise the
    /// established flattening path, which recurses into a <c>w:pict</c> and reports per-word revisions inside
    /// the box, would stop happening for these fixtures. The EXACT count is the guard: a whole-shape del/ins
    /// still yields non-empty revisions from surrounding content, so an "is not empty" assertion passes
    /// straight through that regression — it did, when this test was first written that way.
    /// These are the counts the WC corpus asserts (WC-1900/1920/1930).
    /// </summary>
    [Theory]
    [InlineData("WC048-Text-Box-in-Cell", 6)]
    [InlineData("WC050-Table-in-Text-Box", 8)]
    [InlineData("WC051-Table-in-Text-Box", 9)]
    public void Textbox_with_a_complete_fallback_keeps_its_exact_revision_count(string fixture, int expected)
    {
        var compared = WmlComparer.Compare(
            WcFixture(fixture + ".docx"), WcFixture(fixture + "-Mod.docx"), new WmlComparerSettings());

        Assert.Equal(expected, WmlComparer.GetRevisions(compared, new WmlComparerSettings()).Count);
    }

    /// <summary>
    /// The hash change removes only the BOX TEXT from a shape's identity, not the shape itself: a document
    /// whose shape is genuinely gone must still report that.
    /// </summary>
    [Fact]
    public void Removing_the_shape_entirely_is_still_reported()
    {
        var compared = WmlComparer.Compare(Left, StripBody(Left), new WmlComparerSettings());

        // A deletion keeps its content in the redline, wrapped in w:del — so the shape is still there,
        // marked, and the round trip decides it: accepting drops it, rejecting keeps it.
        Assert.True(Count(compared, WNs + "del") > 0);
        Assert.Equal(1, Count(compared, ANs + "graphic"));
        Assert.Equal(0, Count(RevisionProcessor.AcceptRevisions(compared), ANs + "graphic"));
        Assert.Equal(1, Count(RevisionProcessor.RejectRevisions(compared), ANs + "graphic"));
    }

    /// <summary>The same document with its single shape-bearing paragraph emptied.</summary>
    private static WmlDocument StripBody(WmlDocument doc)
    {
        using var ms = new MemoryStream();
        ms.Write(doc.DocumentByteArray, 0, doc.DocumentByteArray.Length);
        using (var wDoc = WordprocessingDocument.Open(ms, true))
        {
            var main = wDoc.MainDocumentPart!;
            XDocument xd;
            using (var s = main.GetStream(FileMode.Open, FileAccess.Read))
                xd = XDocument.Load(s);
            foreach (var run in xd.Descendants(WNs + "r").ToList())
                run.Remove();
            using (var s = main.GetStream(FileMode.Create, FileAccess.Write))
                xd.Save(s);
        }
        return new WmlDocument("stripped.docx", ms.ToArray());
    }
}
