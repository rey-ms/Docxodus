#nullable enable
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using Docxodus;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// Word Compare's "Footnotes and endnotes" granularity — <see cref="DocxDiffSettings.CompareFootnotesEndnotes"/>
/// (default true). OFF suppresses comparison of a MATCHED note's TEXT only; a one-sided note is still
/// materialized, because a note reference is inline BODY content the body diff inserts/deletes regardless.
/// Every case asserts schema cleanliness and that every note reference resolves to exactly one definition —
/// the invariant a naive whole-store gate broke (a right-added reference with no definition).
/// </summary>
public class DocxDiffNoteGranularityTests
{
    private const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    private static readonly DocxDiffSettings NotesOff = new() { CompareFootnotesEndnotes = false };

    // ------------------------------------------------------------------ fixtures

    /// <summary>A document with one paragraph per entry; an entry with a non-null note gets a trailing footnote
    /// reference, ids 1..k in body order. No notes ⇒ NO FootnotesPart at all (the "left has no notes part"
    /// case).</summary>
    private static WmlDocument NoteDoc(params (string Para, string? Note)[] paras) => NoteDoc(false, paras);

    private static WmlDocument NoteDoc(bool endnote, params (string Para, string? Note)[] paras)
    {
        string nd = endnote ? "endnote" : "footnote";
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.AddNewPart<StyleDefinitionsPart>().Styles = new Styles(new DocDefaults(new RunPropertiesDefault(
                new RunPropertiesBaseStyle(new RunFonts { Ascii = "Calibri" }, new FontSize { Val = "22" }))));
            main.AddNewPart<DocumentSettingsPart>().Settings = new Settings();

            var notes = new StringBuilder();
            notes.Append($"<w:{nd}s xmlns:w=\"{W}\">")
                .Append($"<w:{nd} w:type=\"separator\" w:id=\"-1\"><w:p><w:r><w:separator/></w:r></w:p></w:{nd}>")
                .Append($"<w:{nd} w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:{nd}>");
            var body = new StringBuilder();
            int nextId = 1;
            int noteCount = 0;
            foreach (var (para, note) in paras)
            {
                body.Append($"<w:p><w:r><w:t xml:space=\"preserve\">{para}</w:t></w:r>");
                if (note != null)
                {
                    body.Append($"<w:r><w:{nd}Reference w:id=\"{nextId}\"/></w:r>");
                    notes.Append($"<w:{nd} w:id=\"{nextId}\"><w:p><w:r><w:t xml:space=\"preserve\">{note}</w:t></w:r></w:p></w:{nd}>");
                    nextId++;
                    noteCount++;
                }
                body.Append("</w:p>");
            }
            notes.Append($"</w:{nd}s>");

            // A document with no notes at all carries NO footnotes/endnotes part — exactly what Word writes.
            if (noteCount > 0)
                WritePartXml(endnote ? main.AddNewPart<EndnotesPart>() : main.AddNewPart<FootnotesPart>(),
                    notes.ToString());
            WritePartXml(main,
                $"<w:document xmlns:w=\"{W}\"><w:body>{body}" +
                "<w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/></w:sectPr></w:body></w:document>");
        }
        return new WmlDocument("notes.docx", ms.ToArray());
    }

    private static void WritePartXml(OpenXmlPart part, string xml)
    {
        using var stream = part.GetStream(FileMode.Create, FileAccess.Write);
        using var writer = new StreamWriter(stream, new UTF8Encoding(false));
        writer.Write(xml);
    }

    // ------------------------------------------------------------------ oracles

    /// <summary>The FOOTNOTE texts referenced from the body, in body-reference order; "(unresolved)" for a
    /// reference that does not resolve to exactly one definition — resolution AND content in one shape.</summary>
    private static List<string> ReferencedNoteTexts(WmlDocument doc) => NoteTexts(doc, endnote: false);

    /// <summary>The ENDNOTE counterpart of <see cref="ReferencedNoteTexts"/>.</summary>
    private static List<string> ReferencedEndnoteTexts(WmlDocument doc) => NoteTexts(doc, endnote: true);

    private static List<string> NoteTexts(WmlDocument doc, bool endnote)
    {
        using var ms = new MemoryStream(doc.DocumentByteArray);
        using var w = WordprocessingDocument.Open(ms, false);
        var main = w.MainDocumentPart!;
        XNamespace ns = W;
        string nd = endnote ? "endnote" : "footnote";
        var notePart = endnote ? (OpenXmlPart?)main.EndnotesPart : main.FootnotesPart;
        var defs = (notePart?.GetXDocument().Root?.Elements(ns + nd) ?? Enumerable.Empty<XElement>())
            .Where(f => (string?)f.Attribute(ns + "id") is not null)
            .GroupBy(f => (string)f.Attribute(ns + "id")!)
            .ToDictionary(g => g.Key, g => (Count: g.Count(),
                Text: string.Concat(g.First().Descendants(ns + "t").Select(t => t.Value))));

        var refs = main.GetXDocument().Root?.Element(ns + "body")?.Descendants(ns + $"{nd}Reference")
                   ?? Enumerable.Empty<XElement>();
        return refs
            .Select(r => (string?)r.Attribute(ns + "id"))
            .Select(id => id is not null && defs.TryGetValue(id, out var d) && d.Count == 1 ? d.Text : "(unresolved)")
            .ToList();
    }

    /// <summary>Assert the compare output and BOTH round-trip sides are schema-clean (no error the LEFT input did
    /// not already have) and carry no unresolved note reference of EITHER kind.</summary>
    private static void AssertValidAndResolvable(WmlDocument left, WmlDocument result)
    {
        var baseErrors = SchemaErrors(left);
        foreach (var doc in new[] { result, RevisionProcessor.AcceptRevisions(result), RevisionProcessor.RejectRevisions(result) })
        {
            var newErrors = SchemaErrors(doc).Where(e => !baseErrors.Contains(e)).ToList();
            Assert.True(newErrors.Count == 0, $"schema errors: {string.Join(" | ", newErrors.Take(5))}");
            Assert.DoesNotContain("(unresolved)", ReferencedNoteTexts(doc));
            Assert.DoesNotContain("(unresolved)", ReferencedEndnoteTexts(doc));
        }
    }

    private static HashSet<string> SchemaErrors(WmlDocument doc)
    {
        using var ms = new MemoryStream(doc.DocumentByteArray);
        using var w = WordprocessingDocument.Open(ms, false);
        return new OpenXmlValidator(FileFormatVersions.Office2019)
            .Validate(w).Select(e => $"{e.Id}@{e.Path?.XPath}: {e.Description}").ToHashSet();
    }

    private static WmlDocument Accept(WmlDocument d) => RevisionProcessor.AcceptRevisions(d);

    private static WmlDocument Reject(WmlDocument d) => RevisionProcessor.RejectRevisions(d);

    // ------------------------------------------------------------------ 1. matched-note text change

    [Fact]
    public void Matched_note_text_change_is_compared_by_default()
    {
        var left = NoteDoc(("Alpha paragraph.", "the base note text"));
        var right = NoteDoc(("Alpha paragraph.", "the EDITED note text"));

        var result = DocxDiff.Compare(left, right);

        Assert.Contains(DocxDiff.GetRevisions(left, right), r => r.Text.Contains("EDITED"));
        Assert.Equal(new List<string> { "the EDITED note text" }, ReferencedNoteTexts(Accept(result)));
        Assert.Equal(new List<string> { "the base note text" }, ReferencedNoteTexts(Reject(result)));
        AssertValidAndResolvable(left, result);
    }

    [Fact]
    public void Matched_note_text_change_is_ignored_when_off()
    {
        var left = NoteDoc(("Alpha paragraph.", "the base note text"));
        var right = NoteDoc(("Alpha paragraph.", "the EDITED note text"));

        var result = DocxDiff.Compare(left, right, NotesOff);

        Assert.Empty(DocxDiff.GetRevisions(left, right, NotesOff));
        // Suppressed ⇒ the LEFT definition rides through verbatim on both sides of the round trip.
        Assert.Equal(new List<string> { "the base note text" }, ReferencedNoteTexts(Accept(result)));
        Assert.Equal(new List<string> { "the base note text" }, ReferencedNoteTexts(Reject(result)));
        AssertValidAndResolvable(left, result);
    }

    [Fact]
    public void Off_still_reports_body_edits()
    {
        var left = NoteDoc(("Alpha paragraph.", "the base note text"));
        var right = NoteDoc(("Gamma paragraph.", "the EDITED note text"));

        var revisions = DocxDiff.GetRevisions(left, right, NotesOff);

        Assert.Contains(revisions, r => r.Text.Contains("Gamma"));
        Assert.DoesNotContain(revisions, r => r.Text.Contains("EDITED"));
        AssertValidAndResolvable(left, DocxDiff.Compare(left, right, NotesOff));
    }

    [Fact]
    public void Endnotes_are_gated_by_the_same_setting()
    {
        var left = NoteDoc(true, ("Alpha paragraph.", "the base endnote"), ("Beta paragraph.", null));
        var right = NoteDoc(true, ("Alpha paragraph.", "the EDITED endnote"), ("Beta paragraph.", "the ADDED endnote"));

        var result = DocxDiff.Compare(left, right, NotesOff);

        AssertValidAndResolvable(left, result);
        Assert.Equal(new List<string> { "the base endnote", "the ADDED endnote" },
            ReferencedEndnoteTexts(Accept(result)));
        Assert.Equal(new List<string> { "the base endnote" }, ReferencedEndnoteTexts(Reject(result)));
    }

    // ------------------------------------------------------------------ 2. one-sided notes still materialize

    [Fact]
    public void Note_added_on_the_right_is_materialized_when_off()
    {
        // The naive whole-store gate broke exactly here: the body diff inserts the new w:footnoteReference,
        // but no definition was minted — "does not exist in part '/word/footnotes.xml'".
        var left = NoteDoc(("Alpha paragraph.", "note one"), ("Beta paragraph.", null));
        var right = NoteDoc(("Alpha paragraph.", "note one"), ("Beta paragraph.", "the ADDED note"));

        var result = DocxDiff.Compare(left, right, NotesOff);

        AssertValidAndResolvable(left, result);
        Assert.Equal(new List<string> { "note one", "the ADDED note" }, ReferencedNoteTexts(Accept(result)));
        Assert.Equal(new List<string> { "note one" }, ReferencedNoteTexts(Reject(result)));
    }

    [Fact]
    public void Note_removed_on_the_left_is_resolved_when_off()
    {
        var left = NoteDoc(("Alpha paragraph.", "note one"), ("Beta paragraph.", "the DOOMED note"));
        var right = NoteDoc(("Alpha paragraph.", "note one"), ("Beta paragraph.", null));

        var result = DocxDiff.Compare(left, right, NotesOff);

        AssertValidAndResolvable(left, result);
        Assert.Equal(new List<string> { "note one" }, ReferencedNoteTexts(Accept(result)));
        Assert.Equal(new List<string> { "note one", "the DOOMED note" }, ReferencedNoteTexts(Reject(result)));
    }

    [Fact]
    public void Note_added_when_left_has_no_notes_part_when_off()
    {
        var left = NoteDoc(("Alpha paragraph.", null));
        var right = NoteDoc(("Alpha paragraph.", "the first note ever"));

        using (var ms = new MemoryStream(left.DocumentByteArray))
        using (var w = WordprocessingDocument.Open(ms, false))
            Assert.Null(w.MainDocumentPart!.FootnotesPart);

        var result = DocxDiff.Compare(left, right, NotesOff);

        AssertValidAndResolvable(left, result);
        Assert.Equal(new List<string> { "the first note ever" }, ReferencedNoteTexts(Accept(result)));
        Assert.Empty(ReferencedNoteTexts(Reject(result)));
    }

    [Fact]
    public void Inserted_reference_shifting_matched_note_ids_stays_resolvable_when_off()
    {
        // The id-shift case: the ADDED note takes id 1, so the matched note's definition must be re-id'd from
        // left id 1 to right id 2 even though its text is not compared — otherwise accept/reject dangles.
        var left = NoteDoc(("Alpha paragraph.", null), ("Beta paragraph.", "the matched note"));
        var right = NoteDoc(("Alpha paragraph.", "the ADDED note"), ("Beta paragraph.", "the matched note EDITED"));

        var result = DocxDiff.Compare(left, right, NotesOff);

        AssertValidAndResolvable(left, result);
        Assert.Equal(new List<string> { "the ADDED note", "the matched note" }, ReferencedNoteTexts(Accept(result)));
        Assert.Equal(new List<string> { "the matched note" }, ReferencedNoteTexts(Reject(result)));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Inserted_reference_shifting_TWO_matched_note_ids_keeps_each_text_with_its_reference(bool compareNotes)
    {
        // Two matched notes both shift by one (1→2, 2→3). Re-iding them one at a time inside the walk that
        // LOCATES notes by left id makes the second lookup find the note the first pass just re-id'd.
        var left = NoteDoc(("Alpha paragraph.", null), ("Beta paragraph.", "note A"), ("Gamma paragraph.", "note B"));
        var right = NoteDoc(("Alpha paragraph.", "note NEW"), ("Beta paragraph.", "note A"), ("Gamma paragraph.", "note B"));
        var settings = new DocxDiffSettings { CompareFootnotesEndnotes = compareNotes };

        var result = DocxDiff.Compare(left, right, settings);

        AssertValidAndResolvable(left, result);
        Assert.Equal(new List<string> { "note NEW", "note A", "note B" }, ReferencedNoteTexts(Accept(result)));
        Assert.Equal(new List<string> { "note A", "note B" }, ReferencedNoteTexts(Reject(result)));
    }

    // ------------------------------------------------------------------ 3. through Consolidate

    [Fact]
    public void Consolidate_ignores_matched_note_edits_but_lands_a_reviewer_added_note_when_off()
    {
        var baseDoc = NoteDoc(("Alpha paragraph.", "the base note"), ("Beta paragraph.", null));
        var alice = NoteDoc(("Alpha paragraph.", "the ALICE note"), ("Beta paragraph.", null));
        var bob = NoteDoc(("Alpha paragraph.", "the base note"), ("Beta paragraph.", "the BOB note"));

        var merged = DocxDiff.Consolidate(
            baseDoc,
            new List<DocxDiffReviewer>
            {
                new() { Author = "Alice", Document = alice },
                new() { Author = "Bob", Document = bob },
            },
            new DocxDiffConsolidateSettings { Diff = NotesOff });

        AssertValidAndResolvable(baseDoc, merged);
        // Alice's matched-note edit is suppressed; Bob's added note lands and resolves.
        Assert.Equal(new List<string> { "the base note", "the BOB note" }, ReferencedNoteTexts(Accept(merged)));
        Assert.Equal(new List<string> { "the base note" }, ReferencedNoteTexts(Reject(merged)));
    }

    // ------------------------------------------------------------------ 4. plumbing

    [Fact]
    public void Setting_defaults_true_and_maps_through_every_layer()
    {
        Assert.True(new DocxDiffSettings().CompareFootnotesEndnotes);
        Assert.True(new DocxDiffSettings().ToIrDiffSettings().CompareFootnotesEndnotes);
        Assert.False(new DocxDiffSettings { CompareFootnotesEndnotes = false }
            .ToIrDiffSettings().CompareFootnotesEndnotes);

        Assert.True(Docxodus.Internal.DocxDiffOps.ParseSettings(null).CompareFootnotesEndnotes);
        Assert.False(Docxodus.Internal.DocxDiffOps
            .ParseSettings("{\"compareFootnotesEndnotes\":false}").CompareFootnotesEndnotes);
    }
}
