// Versi kita (bukan bagian Filee resmi): uji mesin Microsoft Office. Bagian yang menyalakan Office dilewati di PC tanpa Office.

using System.Diagnostics;
using System.IO.Compression;
using System.Text;
using Filee.Core.Conversion;
using Filee.Core.Presets;
using Filee.Engines.Office;
using PdfSharp.Pdf.IO;

#pragma warning disable CA1416, xUnit1051
namespace Filee.Engines.Tests;

public sealed class MicrosoftOfficeTests(EngineFixture fx) : IClassFixture<EngineFixture>
{
    private static readonly bool HasOffice = OperatingSystem.IsWindows()
        && new[] { "Word", "Excel", "PowerPoint" }.All(a => Type.GetTypeFromProgID(a + ".Application") is not null);

    [Theory]
    [InlineData("https://contoh.id/a.png", true)]
    [InlineData(@"\\server\bagi\a.dotm", true)]
    [InlineData("file://server/bagi/a.png", true)]
    [InlineData("file:///\\\\server\\bagi\\a.png", true)]
    [InlineData("file:///C:/Gambar/a.png", false)]
    [InlineData(@"C:\Gambar\a.png", false)]
    [InlineData("gambar/a.png", false)]
    public void Remote_links_are_told_from_local_ones(string target, bool remote) =>
        Assert.Equal(remote, MicrosoftOfficeConverter.IsRemote(target));

    [Theory]
    [InlineData(null, @"C:\Filee\Filee.exe", true)]
    [InlineData(null, @"C:\Filee\filee-cli.exe", true)]
    [InlineData(null, @"C:\uji\testhost.exe", false)]
    [InlineData("0", @"C:\Filee\Filee.exe", false)]
    [InlineData("1", @"C:\uji\testhost.exe", true)]
    public void It_is_on_only_in_Filee(string? setting, string program, bool on) =>
        Assert.Equal(on && OperatingSystem.IsWindows(), MicrosoftOfficeConverter.IsTurnedOn(setting, program));

    [Fact]
    public void Edges_are_for_office_files_only()
    {
        var edges = MicrosoftOfficeConverter.BuildEdges(_ => true, pdfThroughWord: false);
        Assert.All(edges, e => Assert.Contains(e.From, e.Sources!));
        Assert.Contains(edges, e => e is { From: "doc", To: "docx" });
        Assert.DoesNotContain(edges, e => e.From == "pdf");
        Assert.Contains(MicrosoftOfficeConverter.BuildEdges(_ => true, pdfThroughWord: true), e => e is { From: "pdf", To: "docx" });
        Assert.Empty(MicrosoftOfficeConverter.BuildEdges(_ => false, pdfThroughWord: true));
    }

    [Fact]
    public void Long_names_are_shortened()
    {
        var name = MicrosoftOfficeConverter.SafeName(@"C:\x\" + new string('a', 220) + ".docx", "docx", 100);
        Assert.True(name.Length + 100 < 200);
        Assert.EndsWith(".docx", name);
        Assert.Equal("Bab (1) akhir.docx", MicrosoftOfficeConverter.SafeName(@"C:\x\Bab [1] akhir.docx", "docx", 60));
    }

    [Fact]
    public async Task Links_to_other_computers_are_cut_and_the_rest_stays()
    {
        var docx = await MakeDocxAsync("tautan");
        AddRelationship(docx, "image", "https://contoh.invalid/lacak.png");
        AddRelationship(docx, "hyperlink", "https://contoh.invalid/halaman");
        Assert.True(MicrosoftOfficeConverter.CutRemoteLinks(docx));
        var rels = ReadPart(docx, "word/_rels/document.xml.rels");
        Assert.DoesNotContain("lacak.png", rels);
        Assert.Contains("halaman", rels);
        Assert.False(MicrosoftOfficeConverter.CutRemoteLinks(docx));
    }

    [Fact]
    public async Task Word_documents_become_pdf_and_each_other()
    {
        if (!HasOffice) return;
        var docx = await MakeDocxAsync("Laporan akhir (rev 2) é");
        var original = await File.ReadAllBytesAsync(docx);
        Assert.Equal(1, PagesOf(await RunAsync(docx, "pdf")));
        var doc = await RunAsync(docx, "doc");
        Assert.Equal([0xD0, 0xCF, 0x11, 0xE0], (await File.ReadAllBytesAsync(doc))[..4]);
        Assert.Equal(1, PagesOf(await RunAsync(doc, "pdf")));
        Assert.Contains("Isi dokumen", ReadPart(await RunAsync(doc, "docx"), "word/document.xml"));
        Assert.Equal(original, await File.ReadAllBytesAsync(docx));
        AssertNoOfficeLeft();
    }

    [Fact]
    public async Task Sheets_and_slides_become_pdf_and_the_new_formats()
    {
        if (!HasOffice) return;
        var csv = Path.Combine(fx.NewFolder(), "nilai.csv");
        await File.WriteAllTextAsync(csv, "Nama,Nilai\nBudi,90\nSiti,95\n");
        var xlsx = (await fx.ConvertAsync([csv], new Preset { TargetFormat = "xlsx" })).Outputs.Single();
        Assert.Equal(1, PagesOf(await RunAsync(xlsx, "pdf")));
        var xls = await RunAsync(xlsx, "xls");
        Assert.Contains("Budi", ReadPart(await RunAsync(xls, "xlsx"), "xl/sharedStrings.xml"));

        var pdf = await RunAsync(await MakeDocxAsync("untuk slide"), "pdf");
        var pptx = (await fx.ConvertAsync([pdf], new Preset { TargetFormat = "pptx" })).Outputs.Single();
        Assert.Equal(1, PagesOf(await RunAsync(pptx, "pdf")));
        var ppt = await RunAsync(pptx, "ppt");
        Assert.Contains("ppt/slides/slide1.xml", Parts(await RunAsync(ppt, "pptx")));
        AssertNoOfficeLeft();
    }

    [Fact]
    public async Task Word_reads_a_pdf_when_asked()
    {
        if (!HasOffice) return;
        var pdf = await RunAsync(await MakeDocxAsync("pdf ke word"), "pdf");
        Environment.SetEnvironmentVariable(MicrosoftOfficeConverter.PdfVariable, "1");
        try
        {
            Assert.Contains("Isi dokumen", ReadPart(await RunAsync(pdf, "docx"), "word/document.xml"));
        }
        finally
        {
            Environment.SetEnvironmentVariable(MicrosoftOfficeConverter.PdfVariable, null);
        }
        AssertNoOfficeLeft();
    }

    [Fact]
    public async Task A_damaged_pdf_is_refused_instead_of_becoming_garbage()
    {
        var folder = fx.NewFolder();
        var text = Path.Combine(folder, "bukan.pdf");
        var cut = Path.Combine(folder, "terpotong.pdf");
        var whole = Path.Combine(folder, "utuh.pdf");
        await File.WriteAllTextAsync(text, "bukan pdf");
        using (var document = new PdfSharp.Pdf.PdfDocument())
        {
            document.AddPage();
            document.Save(whole);
        }
        await File.WriteAllBytesAsync(cut, (await File.ReadAllBytesAsync(whole))[..200]);
        Assert.True(MicrosoftOfficeConverter.LooksLikePdf(whole));
        Assert.False(MicrosoftOfficeConverter.LooksLikePdf(text));
        Assert.False(MicrosoftOfficeConverter.LooksLikePdf(cut));
        if (!HasOffice) return;
        Environment.SetEnvironmentVariable(MicrosoftOfficeConverter.PdfVariable, "1");
        try
        {
            var job = await JobAsync(cut, "docx");
            Assert.NotEqual(JobState.Completed, job.State);
            Assert.Contains("PDF ini rusak", job.Files.Single().ErrorKey);
        }
        finally
        {
            Environment.SetEnvironmentVariable(MicrosoftOfficeConverter.PdfVariable, null);
        }
    }

    [Theory]
    [InlineData("docx")]
    [InlineData("doc")]
    [InlineData("xlsx")]
    [InlineData("pptx")]
    public async Task A_damaged_file_fails_quickly_with_a_reason(string format)
    {
        if (!HasOffice) return;
        var path = Path.Combine(fx.NewFolder(), "rusak." + format);
        var bytes = new byte[40_000];
        new Random(7).NextBytes(bytes);
        (format == "doc" ? new byte[] { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 } : "PK\u0003\u0004"u8.ToArray()).CopyTo(bytes, 0);
        await File.WriteAllBytesAsync(path, bytes);
        var watch = Stopwatch.StartNew();
        var job = await JobAsync(path, "pdf");
        Assert.NotEqual(JobState.Completed, job.State);
        Assert.False(string.IsNullOrEmpty(job.Files.Single().ErrorKey));
        Assert.True(watch.Elapsed < TimeSpan.FromSeconds(60), watch.Elapsed.ToString());
        AssertNoOfficeLeft();
    }

    [Fact]
    public async Task A_file_office_refuses_is_done_by_the_built_in_engines()
    {
        if (!HasOffice) return;
        // A table cell without a paragraph: Word calls the document damaged, Filee's own reader doesn't mind.
        var docx = await MakeDocxAsync("ditolak Word");
        Rewrite(docx, "word/document.xml", xml => xml.Replace("<w:sectPr", "<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc></w:tc></w:tr></w:tbl><w:sectPr"));
        Assert.NotEqual(JobState.Completed, (await JobAsync(docx, "pdf")).State);
        var withHelp = new MicrosoftOfficeConverter(new Infrastructure.EngineEnvironment(fx.NewFolder())) { AlwaysOn = true };
        var job = await JobAsync(docx, "pdf", withHelp);
        Assert.True(job.State == JobState.Completed, string.Join("; ", job.Files.Select(f => $"{f.ErrorKey} {f.ErrorDetail}")));
        Assert.Equal(1, PagesOf(job.Outputs.Single()));
        AssertNoOfficeLeft();
    }

    [Fact]
    public async Task Only_a_pdf_without_a_form_goes_through_ghostscript_by_itself()
    {
        var folder = fx.NewFolder();
        var plain = Path.Combine(folder, "polos.pdf");
        var form = Path.Combine(folder, "formulir.pdf");
        foreach (var path in new[] { plain, form })
        {
            using var document = new PdfSharp.Pdf.PdfDocument();
            document.AddPage();
            if (path == form)
                document.Internals.Catalog.Elements["/AcroForm"] = new PdfSharp.Pdf.PdfDictionary(document);
            document.Save(path);
        }
        var broken = Path.Combine(folder, "rusak.pdf");
        await File.WriteAllTextAsync(broken, "bukan pdf");
        Assert.True(Pdf.PdfFormCheck.MayUseGhostscript(new PdfOptions(), plain));
        Assert.False(Pdf.PdfFormCheck.MayUseGhostscript(new PdfOptions(), form));
        Assert.True(Pdf.PdfFormCheck.MayUseGhostscript(new PdfOptions { CompressWithGhostscript = true }, form));
        Assert.False(Pdf.PdfFormCheck.MayUseGhostscript(new PdfOptions(), broken));
    }

    [Fact]
    public async Task A_locked_document_fails_instead_of_asking()
    {
        if (!HasOffice || !OperatingSystem.IsWindows()) return;
        var plain = await MakeDocxAsync("terkunci");
        var folder = fx.NewFolder();
        var lockedNew = Path.Combine(folder, "terkunci.docx");
        var lockedOld = Path.Combine(folder, "terkunci.doc");
        var thread = new Thread(() =>
        {
            dynamic word = Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application")!)!;
            word.DisplayAlerts = 0;
            Retry(() =>
            {
                dynamic document = word.Documents.Open(plain, false, true, false);
                Retry(() => document.SaveAs2(lockedNew, 16, false, "rahasia"));
                Retry(() => document.SaveAs2(lockedOld, 0, false, "rahasia"));
                Retry(() => document.Close(0));
            });
            Retry(() => word.Quit(0));
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        Assert.True(thread.Join(TimeSpan.FromSeconds(60)));

        Assert.True(MicrosoftOfficeConverter.IsEncryptedPackage(lockedNew));
        Assert.False(MicrosoftOfficeConverter.IsEncryptedPackage(plain));
        foreach (var path in new[] { lockedNew, lockedOld })
        {
            var job = await JobAsync(path, "pdf");
            Assert.NotEqual(JobState.Completed, job.State);
            Assert.Contains("kata sandi", job.Files.Single().ErrorKey);
        }
    }

    [Fact]
    public async Task A_stuck_office_is_stopped()
    {
        if (!HasOffice) return;
        var docx = await MakeDocxAsync("macet");
        var job = await JobAsync(docx, "pdf", new MicrosoftOfficeConverter { AlwaysOn = true, Limit = TimeSpan.FromMilliseconds(400) });
        Assert.NotEqual(JobState.Completed, job.State);
        AssertNoOfficeLeft();
    }

    private static void Retry(Action call)
    {
        for (var i = 0; ; i++)
        {
            try
            {
                call();
                return;
            }
            catch (System.Runtime.InteropServices.COMException) when (i < 50)
            {
                Thread.Sleep(200);
            }
        }
    }

    private async Task<string> MakeDocxAsync(string name)
    {
        var txt = Path.Combine(fx.NewFolder(), name + ".txt");
        await File.WriteAllTextAsync(txt, "Isi dokumen\n\nParagraf kedua dengan huruf é dan ü.");
        var job = await fx.ConvertAsync([txt], new Preset { TargetFormat = "docx" });
        Assert.Equal(JobState.Completed, job.State);
        return job.Outputs.Single();
    }

    private Task<ConversionJob> JobAsync(string path, string to, MicrosoftOfficeConverter? engine = null) =>
        fx.ConvertAsync([path], new Preset { TargetFormat = to }, new ConverterCatalog([engine ?? new MicrosoftOfficeConverter { AlwaysOn = true }]));

    private async Task<string> RunAsync(string path, string to)
    {
        // Into a folder of its own, so a result never meets a file of the same name.
        var copy = Path.Combine(fx.NewFolder(), Path.GetFileName(path));
        File.Copy(path, copy);
        var job = await JobAsync(copy, to);
        Assert.True(job.State == JobState.Completed, string.Join("; ", job.Files.Select(f => $"{f.ErrorKey} {f.ErrorDetail}")));
        return job.Outputs.Single();
    }

    private static int PagesOf(string pdf)
    {
        using var document = PdfReader.Open(pdf, PdfDocumentOpenMode.Import);
        return document.PageCount;
    }

    private static void AssertNoOfficeLeft()
    {
        // Office started by a conversion has no window title; one the user works in does.
        foreach (var program in new[] { "WINWORD", "EXCEL", "POWERPNT" })
            Assert.DoesNotContain(Process.GetProcessesByName(program), p => p.MainWindowTitle.Length == 0 && !p.HasExited);
    }

    private static List<string> Parts(string package)
    {
        using var zip = ZipFile.OpenRead(package);
        return [.. zip.Entries.Select(e => e.FullName)];
    }

    private static string ReadPart(string package, string part)
    {
        using var zip = ZipFile.OpenRead(package);
        using var reader = new StreamReader(zip.GetEntry(part)!.Open(), Encoding.UTF8);
        return reader.ReadToEnd();
    }

    private static void AddRelationship(string package, string type, string target) =>
        Rewrite(package, "word/_rels/document.xml.rels", xml => xml.Replace("</Relationships>",
            $"<Relationship Id=\"rUji{type}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/{type}\" Target=\"{target}\" TargetMode=\"External\"/></Relationships>"));

    private static void Rewrite(string package, string part, Func<string, string> change)
    {
        using var zip = ZipFile.Open(package, ZipArchiveMode.Update);
        var entry = zip.GetEntry(part)!;
        string text;
        using (var reader = new StreamReader(entry.Open()))
            text = reader.ReadToEnd();
        entry.Delete();
        using var writer = new StreamWriter(zip.CreateEntry(part).Open());
        writer.Write(change(text));
    }
}
