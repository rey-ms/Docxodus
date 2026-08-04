#nullable enable

using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Docxodus;
using Xunit;

namespace OxPt;

/// <summary>
/// A floating shape whose <c>mc:Fallback</c> carries no content must survive the comparison, and a change to
/// the text inside it must be reported INSIDE the box rather than as a deleted-plus-inserted shape in the
/// body flow.
/// <para><b>Why the fallback matters.</b> <c>WmlComparer.PreProcessMarkup</c> flattens compatibility markup
/// by opening the package with <c>MarkupCompatibilityProcessMode.ProcessAllParts</c> targeting
/// <c>Office2007</c>, so the SDK rejects every <c>mc:Choice</c> requiring a post-2007 namespace and inlines
/// the <c>mc:Fallback</c>. Some producers write a fallback with full geometry, fill, stroke and wrap but no
/// <c>v:textbox</c> — no content at all — keeping the real content only in the Choice. Flattening those
/// discarded the shape's content before comparison: these fixtures, whose only body content is one anchored
/// textbox, compared to an empty paragraph with no graphics anywhere in the output.</para>
/// <para><b>Why the repair copies content into the fallback</b> instead of keeping the Choice. Keeping the
/// Choice leaves a bare <c>w:drawing</c> where a Word-authored document has a <c>w:pict</c>; those are
/// different elements to the atom comparison, so the SAME document written by two producers compared as a
/// deleted shape plus an inserted one (found in production against a MobiDocs-written export). Repairing the
/// fallback makes both producers' output flatten to the one shape Word itself writes, so an unchanged box
/// compares equal and a real edit inside one is reported per word instead of being dropped.</para>
/// </summary>
public class WmlComparerTextboxFallbackTests
{
    private static readonly XNamespace WNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace VNs = "urn:schemas-microsoft-com:vml";

    /// <summary>A WC-corpus fixture (TestFiles/WC/), used for the content-ful-fallback boundary cases.</summary>
    private static WmlDocument WcFixture(string name) =>
        new WmlDocument(name, File.ReadAllBytes(Path.Combine("../../../../TestFiles/WC/", name)));

    /// <summary>
    /// The reproducer pair, deliberately NOT in TestFiles/WC/. <c>WcCorpus</c> globs that folder and infers
    /// pairs by name, so anything dropped there silently joins the corpus-wide sweeps — and this pair would
    /// change two of them: the engines render this shape differently (WmlComparer flattens to w:pict, DocxDiff
    /// keeps the wrapper), which trips the IR-vs-WmlComparer differential, and the source documents carry a
    /// pre-existing schema defect (a misspelled VML <c>mitterlimit</c> attribute) that trips the corpus
    /// validation sweep. Their own folder leaves those sweeps measuring what they were written to.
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

    /// <summary>Revision wrappers split by whether they sit inside a textbox or in the body flow.</summary>
    private static (int InFlow, int InTextbox) RevisionPlacement(WmlDocument doc)
    {
        var wrappers = Body(doc).Descendants()
            .Where(e => e.Name == WNs + "ins" || e.Name == WNs + "del").ToList();
        return (wrappers.Count(e => !e.Ancestors(WNs + "txbxContent").Any()),
                wrappers.Count(e => e.Ancestors(WNs + "txbxContent").Any()));
    }

    /// <summary>The concatenated visible textbox text. Run boundaries are not asserted: comparing splits the
    /// edited run, so "This is textbox " + "2" is the same document text as one "This is textbox 2".</summary>
    private static string TextboxText(WmlDocument doc) =>
        string.Concat(Body(doc).Descendants(WNs + "txbxContent")
            .SelectMany(t => t.Descendants(WNs + "t")).Select(t => t.Value));

    [Fact]
    public void Compare_preserves_the_shape()
    {
        var compared = WmlComparer.Compare(Left, Right, new WmlComparerSettings());

        // One shape, carrying its text — the flattened VML form Word itself writes. Before the fix all of
        // these were zero: the shape was absent from the output entirely.
        Assert.Equal(1, Count(compared, WNs + "pict"));
        Assert.Equal(1, Count(compared, VNs + "textbox"));
        Assert.Equal(1, Count(compared, WNs + "txbxContent"));
    }

    [Fact]
    public void Compare_reports_the_change_inside_the_box_not_in_the_body_flow()
    {
        var compared = WmlComparer.Compare(Left, Right, new WmlComparerSettings());

        // The user-visible complaint was a deleted shape plus an inserted shape in the main text. The change
        // belongs to the box, so it is marked there.
        var (inFlow, inTextbox) = RevisionPlacement(compared);
        Assert.Equal(0, inFlow);
        Assert.True(inTextbox > 0, "the textbox change must be reported somewhere");
    }

    [Fact]
    public void Compare_round_trips_the_textbox_text()
    {
        var compared = WmlComparer.Compare(Left, Right, new WmlComparerSettings());

        // Reversible in both directions — the property an untracked, one-sided difference cannot offer.
        Assert.Equal("This is textbox 2", TextboxText(RevisionProcessor.AcceptRevisions(compared)));
        Assert.Equal("This is textbox 1", TextboxText(RevisionProcessor.RejectRevisions(compared)));
        Assert.Equal(1, Count(RevisionProcessor.AcceptRevisions(compared), WNs + "pict"));
        Assert.Equal(1, Count(RevisionProcessor.RejectRevisions(compared), WNs + "pict"));
    }

    [Fact]
    public void Comparing_the_document_with_itself_reports_nothing_and_keeps_the_shape()
    {
        var compared = WmlComparer.Compare(
            Fixture("Textbox-Empty-Fallback.docx"),
            Fixture("Textbox-Empty-Fallback.docx"),
            new WmlComparerSettings());

        Assert.Empty(WmlComparer.GetRevisions(compared, new WmlComparerSettings()));
        Assert.Equal("This is textbox 1", TextboxText(compared));
    }

    /// <summary>
    /// The repair is deliberately narrow and this pins the boundary: a fallback that already carries content
    /// must keep flattening untouched, or these fixtures lose the per-word comparison inside their boxes. The
    /// EXACT count is the guard — a whole-shape del/ins still yields non-empty revisions from surrounding
    /// content, so an "is not empty" assertion passes straight through that regression (it did, when this test
    /// was first written that way). These are the counts the WC corpus asserts (WC-1900/1920/1930).
    /// </summary>
    [Theory]
    [InlineData("WC048-Text-Box-in-Cell", 6)]
    [InlineData("WC050-Table-in-Text-Box", 8)]
    [InlineData("WC051-Table-in-Text-Box", 9)]
    public void Textbox_with_a_content_ful_fallback_keeps_its_exact_revision_count(string fixture, int expected)
    {
        var compared = WmlComparer.Compare(
            WcFixture(fixture + ".docx"), WcFixture(fixture + "-Mod.docx"), new WmlComparerSettings());

        Assert.Equal(expected, WmlComparer.GetRevisions(compared, new WmlComparerSettings()).Count);
    }

    /// <summary>
    /// A document whose shape is genuinely gone must still report that, and the box text must round-trip.
    /// <para>The empty VML shell survives accepting — the comparison marks the textbox's CONTENT deleted, not
    /// the shape element. That is long-standing behavior for every VML textbox, not something the fallback
    /// repair introduced: a Word-authored pict textbox (WC044) does exactly the same, verified side by side.
    /// Asserting <c>pict == 0</c> here would be asserting a behavior the engine does not have.</para>
    /// </summary>
    [Fact]
    public void Removing_the_shape_entirely_is_still_reported()
    {
        var compared = WmlComparer.Compare(Left, StripBody(Left), new WmlComparerSettings());

        Assert.True(Count(compared, WNs + "del") > 0);
        Assert.Equal("", TextboxText(RevisionProcessor.AcceptRevisions(compared)));
        Assert.Equal("This is textbox 1", TextboxText(RevisionProcessor.RejectRevisions(compared)));
    }

    /// <summary>
    /// The SAME shape written by two producers must compare EQUAL: one side a Word-style VML textbox, the
    /// other an <c>mc:AlternateContent</c> whose fallback carries no <c>v:textbox</c>. Keeping the Choice
    /// instead of repairing the fallback left a <c>w:drawing</c> against a <c>w:pict</c> — different elements
    /// to the atom comparison — so an unchanged box compared as a deleted shape plus an inserted one.
    /// <para>This is the production case (WINCMN-4188): the app rewrites the open document and compares it
    /// against a file on disk, so the pair is ALWAYS cross-producer and this is the normal user flow, not an
    /// edge case. Verified against the real pair before being reduced to this derived fixture.</para>
    /// </summary>
    [Fact]
    public void Same_shape_from_two_producers_compares_equal()
    {
        var compared = WmlComparer.Compare(VmlProducerForm(Left), Left, new WmlComparerSettings());

        Assert.Empty(WmlComparer.GetRevisions(compared, new WmlComparerSettings()));
        Assert.Equal(0, RevisionPlacement(compared).InFlow);
    }

    /// <summary>
    /// Rewrite the fixture's <c>mc:AlternateContent</c> as the plain VML textbox a Word-authored document
    /// carries: the fallback's own <c>v:shape</c>, given the Choice's textbox body, with no wrapper left. This
    /// is the second producer's representation of the identical shape.
    /// </summary>
    private static WmlDocument VmlProducerForm(WmlDocument doc)
    {
        XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        XNamespace w10 = "urn:schemas-microsoft-com:office:word";

        using var ms = new MemoryStream();
        ms.Write(doc.DocumentByteArray, 0, doc.DocumentByteArray.Length);
        using (var wDoc = WordprocessingDocument.Open(ms, true))
        {
            var main = wDoc.MainDocumentPart!;
            XDocument xd;
            using (var s = main.GetStream(FileMode.Open, FileAccess.Read))
                xd = XDocument.Load(s);

            foreach (var alternateContent in xd.Descendants(mc + "AlternateContent").ToList())
            {
                var pict = alternateContent.Element(mc + "Fallback")!.Element(WNs + "pict")!;
                var textboxContent = alternateContent.Element(mc + "Choice")!
                    .Descendants(WNs + "txbxContent").First();

                var shape = pict.Descendants(VNs + "shape").First();
                var textbox = new XElement(VNs + "textbox", new XElement(textboxContent));
                var wrap = shape.Element(w10 + "wrap");
                if (wrap != null)
                    wrap.AddBeforeSelf(textbox);
                else
                    shape.Add(textbox);

                alternateContent.ReplaceWith(new XElement(pict));
            }

            using (var s = main.GetStream(FileMode.Create, FileAccess.Write))
                xd.Save(s);
        }
        return new WmlDocument("vml-producer.docx", ms.ToArray());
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
