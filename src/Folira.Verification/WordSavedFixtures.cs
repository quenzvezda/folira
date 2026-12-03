using System.Diagnostics;
using System.Runtime.InteropServices;

namespace Folira;

// Generates synthetic documents saved by Microsoft Word itself, for the --office part
// of word-test. Word runs in a Folira-owned process: the PID must be new, the
// application is never shown, macros are force-disabled, personal information is
// removed on save and the process is quit and awaited before returning. Never attaches
// to a user's Word. Excel is never started.
public static class WordSavedFixtures
{
    [DllImport("user32.dll")]
    static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);

    // Feature sets, one document each, so a refusal can be attributed to one structure.
    internal static readonly string[] Variants =
    [
        "plain", "lists-table", "image", "hyperlink", "notes", "comment", "bookmark",
        "toc", "header-footer", "sections", "revisions", "textbox", "content-control", "everything",
    ];

    /// <summary>Creates ws-&lt;variant&gt;.docx files and returns their paths.</summary>
    public static Dictionary<string, string> Generate(string directory)
    {
        Directory.CreateDirectory(directory);
        string png = Path.Combine(directory, "ws-pixel.png");
        if (!File.Exists(png))
            WritingVerification.WriteColorFixture(png);
        var result = new Dictionary<string, string>(StringComparer.Ordinal);
        WithWord((documents, keep) =>
        {
            foreach (string variant in Variants)
            {
                string path = Path.Combine(directory, "ws-" + variant + ".docx");
                if (File.Exists(path))
                    throw new IOException("Fixture output must be new: " + path);
                dynamic document = keep((object)documents.Add());
                Build((object)document, variant, png, keep);
                document.RemovePersonalInformation = true;
                document.SaveAs2(path, FileFormat: 12, AddToRecentFiles: false);
                document.Close(0);
                result[variant] = path;
            }
        });
        return result;
    }

    /// <summary>
    /// Opens each document read-only in an owned Word without repair and returns its
    /// paragraph count: evidence that Word accepts a package Folira edited.
    /// </summary>
    public static Dictionary<string, int> Reopen(IEnumerable<string> paths)
    {
        var result = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        WithWord((documents, keep) =>
        {
            foreach (string path in paths)
            {
                dynamic document = keep((object)documents.Open(path, ConfirmConversions: false, ReadOnly: true, AddToRecentFiles: false, Visible: false, OpenAndRepair: false, NoEncodingDialog: true));
                result[path] = (int)keep((object)document.Paragraphs).Count;
                document.Close(0);
            }
        });
        return result;
    }

    static void WithWord(Action<dynamic, Func<object, dynamic>> work)
    {
        Exception? failure = null;
        var thread = new Thread(() =>
        {
            try
            {
                Run(work);
            }
            catch (Exception e)
            {
                failure = e;
            }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join();
        if (failure is not null)
            throw new InvalidOperationException("Owned Word work failed: " + failure.GetType().Name + ": " + failure.Message, failure);
    }

    static void Run(Action<dynamic, Func<object, dynamic>> work)
    {
        var refs = new List<object>();
        T Keep<T>(T value)
            where T : class
        {
            refs.Add(value);
            return value;
        }
        var before = Process.GetProcesses().Select(p =>
        {
            using (p)
                return p.Id;
        }).ToHashSet();
        dynamic? app = null;
        Process? owned = null;
        try
        {
            var type = Type.GetTypeFromProgID("Word.Application") ?? throw new InvalidOperationException("Word is not registered");
            app = Keep(Activator.CreateInstance(type)!);
            app.AutomationSecurity = 3; // msoAutomationSecurityForceDisable, before any document opens
            dynamic documents = Keep((object)app.Documents);
            dynamic probe = Keep((object)documents.Add());
            dynamic window = Keep((object)probe.ActiveWindow);
            GetWindowThreadProcessId(new IntPtr((int)window.Hwnd), out uint pid);
            probe.Close(0);
            if (pid == 0 || before.Contains((int)pid))
                throw new InvalidOperationException("Cannot prove a newly created Word process; generation refused");
            owned = Process.GetProcessById((int)pid);
            app.Visible = false;
            app.DisplayAlerts = 0;
            work((object)documents, Keep<object>);
        }
        finally
        {
            if (app is not null)
            {
                try
                {
                    dynamic normal = app.NormalTemplate;
                    normal.Saved = true;
                    Marshal.FinalReleaseComObject(normal);
                }
                catch (COMException)
                {
                }
                try
                {
                    app.Quit(0);
                }
                catch (COMException)
                {
                }
            }
            for (int i = refs.Count - 1; i >= 0; i--)
                if (Marshal.IsComObject(refs[i]))
                    try
                    {
                        Marshal.FinalReleaseComObject(refs[i]);
                    }
                    catch (ArgumentException)
                    {
                    }
            refs.Clear();
            app = null;
            GC.Collect();
            GC.WaitForPendingFinalizers();
            if (owned is not null)
            {
                bool exited = owned.WaitForExit(15000);
                owned.Dispose();
                if (!exited)
                    throw new InvalidOperationException("Owned Word process did not exit after Quit; it was not terminated");
            }
        }
    }

    static dynamic Paragraph(dynamic document, string text, int? style, Func<object, dynamic> keep)
    {
        // Appends to the document's final paragraph, adding a new one unless the
        // final paragraph is still the empty one of a new document.
        dynamic paragraph = keep((object)document.Paragraphs.Last);
        dynamic range = keep((object)paragraph.Range);
        if ((string)range.Text != "\r")
        {
            range.InsertParagraphAfter();
            paragraph = keep((object)document.Paragraphs.Last);
            range = keep((object)paragraph.Range);
        }
        if (style is not null)
            paragraph.Style = style.Value;
        keep((object)range.ListFormat).RemoveNumbers();
        keep((object)range.Font).Reset();
        range.InsertBefore(text);
        return paragraph;
    }

    // Paragraph whose range excludes its paragraph mark.
    static dynamic Words(dynamic paragraph, Func<object, dynamic> keep)
    {
        dynamic range = keep((object)paragraph.Range);
        range.MoveEnd(1, -1); // wdCharacter
        return range;
    }

    // Paragraph objects follow range changes, so later steps look paragraphs up again.
    static dynamic Find(dynamic document, string prefix, Func<object, dynamic> keep)
    {
        dynamic paragraphs = keep((object)document.Paragraphs);
        int count = (int)paragraphs.Count;
        for (int i = 1; i <= count; i++)
        {
            dynamic paragraph = keep((object)paragraphs[i]);
            if (((string)keep((object)paragraph.Range).Text).StartsWith(prefix, StringComparison.Ordinal))
                return paragraph;
        }
        throw new InvalidOperationException("Fixture paragraph not found: " + prefix);
    }

    static void Build(dynamic document, string variant, string png, Func<object, dynamic> keep)
    {
        const int Heading1 = -2, Heading2 = -3, Normal = -1, Title = -63;
        bool all = variant == "everything";
        Paragraph(document, "Synthetic Word-saved fixture", Title, keep);
        Paragraph(document, "Overview", Heading1, keep);
        Paragraph(document, "Alpha paragraph with teh misspelled word.", Normal, keep);
        Paragraph(document, "Beta paragraph for targeted edits.", Normal, keep);
        Paragraph(document, "Gamma paragraph carrying structures.", Normal, keep);
        dynamic Gamma() => Find(document, "Gamma", keep);
        if (variant == "lists-table" || all)
        {
            dynamic bullet = Paragraph(document, "Bullet item", Normal, keep);
            keep((object)bullet.Range.ListFormat).ApplyBulletDefault();
            dynamic number = Paragraph(document, "Numbered item", Normal, keep);
            keep((object)number.Range.ListFormat).ApplyNumberDefault();
            dynamic anchor = Paragraph(document, "", Normal, keep);
            dynamic table = keep((object)document.Tables.Add(Words(anchor, keep), 2, 2));
            table.Borders.Enable = 1;
            for (int r = 1; r <= 2; r++)
                for (int c = 1; c <= 2; c++)
                    keep((object)table.Cell(r, c)).Range.Text = $"Cell {r}-{c}";
        }
        if (variant == "image" || all)
        {
            dynamic picture = Paragraph(document, "", Normal, keep);
            keep((object)Words(picture, keep).InlineShapes).AddPicture(png);
        }
        if (variant == "hyperlink" || all)
        {
            dynamic link = Paragraph(document, "Visit the site", Normal, keep);
            dynamic range = Words(link, keep);
            range.MoveStart(1, 10);
            keep((object)document.Hyperlinks).Add(Anchor: range, Address: "https://example.invalid/word-saved");
        }
        if (variant == "notes" || all)
        {
            dynamic range = Words(Gamma(), keep);
            range.Collapse(0);
            keep((object)document.Footnotes).Add(range).Range.Text = "Synthetic footnote.";
            dynamic second = Words(Gamma(), keep);
            second.Collapse(0);
            keep((object)document.Endnotes).Add(second).Range.Text = "Synthetic endnote.";
        }
        if (variant == "comment" || all)
            keep((object)document.Comments).Add(Words(Gamma(), keep), "Synthetic comment.");
        if (variant == "bookmark" || all)
            keep((object)document.Bookmarks).Add("SyntheticMark", Words(Gamma(), keep));
        if (variant == "textbox" || all)
        {
            dynamic shape = keep((object)document.Shapes.AddTextbox(1, 100, 400, 200, 50, Words(Gamma(), keep)));
            keep((object)shape.TextFrame).TextRange.Text = "Text box content";
        }
        if (variant == "content-control" || all)
        {
            dynamic control = Paragraph(document, "", Normal, keep);
            dynamic added = keep((object)document.ContentControls.Add(1, Words(control, keep)));
            added.Range.Text = "Content control text";
        }
        Paragraph(document, "Details", Heading2, keep);
        // Enough body text for several pages, so Word records rendered page breaks.
        for (int i = 1; i <= 60; i++)
            Paragraph(document, $"Filler paragraph {i} keeps the document long enough to span several printed pages.", Normal, keep);
        if (variant == "header-footer" || variant == "sections" || all)
        {
            dynamic section = keep((object)document.Sections[1]);
            keep((object)section.Headers[1]).Range.Text = "Synthetic header";
            dynamic story = keep((object)section.Footers[1]);
            keep((object)story.Range).Text = "Page ";
            dynamic footer = keep((object)story.Range);
            footer.MoveEnd(1, -1);
            footer.Collapse(0);
            keep((object)document.Fields).Add(footer, 33); // wdFieldPage
        }
        if (variant == "sections" || all)
        {
            dynamic breakParagraph = Paragraph(document, "Second section starts after this paragraph.", Normal, keep);
            dynamic end = Words(breakParagraph, keep);
            end.Collapse(0);
            end.InsertBreak(2); // wdSectionBreakNextPage
            Paragraph(document, "Second section paragraph.", Normal, keep);
        }
        if (variant == "toc" || all)
        {
            // Inserted last so the field covers the headings; it sits before Alpha.
            dynamic at = keep((object)Find(document, "Alpha", keep).Range);
            at.InsertParagraphBefore();
            dynamic empty = keep((object)keep((object)at.Paragraphs[1]).Range);
            empty.MoveEnd(1, -1);
            keep((object)document.TablesOfContents).Add(empty, UseHeadingStyles: true, UpperHeadingLevel: 1, LowerHeadingLevel: 2);
        }
        if (variant == "revisions" || all)
        {
            document.TrackRevisions = true;
            dynamic range = Words(Find(document, "Beta", keep), keep);
            range.InsertAfter(" Inserted with tracking.");
            dynamic deletion = Words(Gamma(), keep);
            deletion.SetRange(deletion.Start, deletion.Start + 6);
            deletion.Delete();
            // "everything" keeps its revisions but saves with Track Changes off, so
            // editing beside them is possible; "revisions" saves with tracking on.
            if (all)
                document.TrackRevisions = false;
        }
    }
}
