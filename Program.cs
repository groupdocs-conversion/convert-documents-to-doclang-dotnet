// Topic: Convert PDF, Word and Outlook documents to DocLang, an XML description of what
// each element of a document is - a package, bare markup, page pictures and page chunks.
// Uses GroupDocs.Conversion for .NET 26.11: DocLangConvertOptions and DocLangFileType.

using System.IO.Compression;
using GroupDocs.Conversion;
using GroupDocs.Conversion.FileTypes;
using GroupDocs.Conversion.Options.Convert;

namespace Demo.DocLang;

internal static class Program
{
    private const string InputFolder = "resources";
    private const string OutputFolder = "output";

    private static readonly string Guide = Path.Combine(InputFolder, "sample.pdf");
    private static readonly string Report = Path.Combine(InputFolder, "sample.docx");
    private static readonly string Message = Path.Combine(InputFolder, "sample.msg");

    private static int Main()
    {
        ApplyLicense();

        foreach (string input in new[] { Guide, Report, Message })
        {
            if (!File.Exists(input))
            {
                Console.Error.WriteLine($"Missing input: {Path.GetFullPath(input)}");
                return 1;
            }
        }

        Directory.CreateDirectory(OutputFolder);

        Console.WriteLine("1. PDF to a DocLang package:");
        string package = Path.Combine(OutputFolder, "guide.dclx");
        int parts = ConvertToDocLangPackage(Guide, package);

        Console.WriteLine("2. Word document to bare DocLang markup:");
        string markupPath = Path.Combine(OutputFolder, "report.dclg");
        long markup = ConvertToBareMarkup(Report, markupPath);

        Console.WriteLine("3. PDF to a DocLang package with a picture of every page:");
        string pagesPackage = Path.Combine(OutputFolder, "guide-pages.dclx");
        int pictures = AddPagePictures(Guide, pagesPackage);

        string chunksFolder = Path.Combine(OutputFolder, "guide-chunks");
        Directory.CreateDirectory(chunksFolder);
        Console.WriteLine("4. PDF to one DocLang file per page:");
        int chunks = ConvertPageByPage(Guide, chunksFolder);

        string batchFolder = Path.Combine(OutputFolder, "batch");
        Directory.CreateDirectory(batchFolder);
        Console.WriteLine("5. A folder of mixed documents to DocLang:");
        int converted = ConvertFolder(InputFolder, batchFolder);

        Console.WriteLine($"Output folder: {Path.GetFullPath(OutputFolder)}");
        bool written = parts > 0 && markup > 0 && pictures > 0 && chunks > 0;
        return written && converted == 3 ? 0 : 2;
    }

    private static void ApplyLicense()
    {
        // Point this at your .lic file to remove evaluation limits.
        // Get a free temporary licence:
        // https://purchase.groupdocs.com/temporary-license
        const string licensePath = "REPLACE_WITH_YOUR_LICENSE_PATH";
        if (File.Exists(licensePath))
        {
            new License().SetLicense(licensePath);
            Console.WriteLine("[license] applied");
        }
        else
        {
            Console.WriteLine("[license] no licence set - running in evaluation mode");
        }
    }

    /// <summary>
    /// Converts a document to a DocLang package (DCLX) and lists the parts inside it.
    /// </summary>
    /// <remarks>
    /// DCLX is the default DocLang format: a zip package that holds document.xml with the
    /// markup, every picture of the document under assets/, and the position of each
    /// element on its page. Returns the number of parts in the package.
    /// </remarks>
    private static int ConvertToDocLangPackage(string inputPath, string outputPath)
    {
        using (var converter = new Converter(inputPath))
        {
            converter.Convert(outputPath, new DocLangConvertOptions());
        }

        using (ZipArchive package = ZipFile.OpenRead(outputPath))
        {
            foreach (ZipArchiveEntry part in package.Entries)
            {
                Console.WriteLine($"   {part.FullName} ({part.Length} bytes)");
            }

            return package.Entries.Count;
        }
    }

    /// <summary>
    /// Converts a document to bare DocLang markup (DCLG) without element positions.
    /// </summary>
    /// <remarks>
    /// DCLG is one XML file with no picture payload. With IncludeLocations switched off it
    /// keeps headings, paragraphs, text styles and tables but drops the page coordinates,
    /// which makes it the smallest DocLang file for text processing. Returns its size.
    /// </remarks>
    private static long ConvertToBareMarkup(string inputPath, string outputPath)
    {
        var options = new DocLangConvertOptions
        {
            Format = DocLangFileType.Dclg,
            IncludeLocations = false
        };

        using (var converter = new Converter(inputPath))
        {
            converter.Convert(outputPath, options);
        }

        long size = new FileInfo(outputPath).Length;
        Console.WriteLine($"   {Path.GetFileName(outputPath)}: {size} bytes");
        return size;
    }

    /// <summary>
    /// Converts a document to a DocLang package that also holds a picture of every page.
    /// </summary>
    /// <remarks>
    /// IncludePageImages adds pages/1.png, pages/2.png and so on to the DCLX package, so
    /// each page's appearance travels beside its markup. Page pictures need DCLX: bare
    /// markup cannot hold them, and DCLG with IncludePageImages is rejected with
    /// InvalidConvertOptionsException. Returns the number of page pictures.
    /// </remarks>
    private static int AddPagePictures(string inputPath, string outputPath)
    {
        var options = new DocLangConvertOptions { IncludePageImages = true };

        using (var converter = new Converter(inputPath))
        {
            converter.Convert(outputPath, options);
        }

        using (ZipArchive package = ZipFile.OpenRead(outputPath))
        {
            const StringComparison exact = StringComparison.Ordinal;
            int pictures = package.Entries
                .Count(part => part.FullName.StartsWith("pages/", exact));
            Console.WriteLine($"   page pictures: {pictures}");
            return pictures;
        }
    }

    /// <summary>
    /// Converts each page of a document to its own DocLang file, one chunk per page.
    /// </summary>
    /// <remarks>
    /// GetDocumentInfo reports the page count; PageNumber and PagesCount then select one
    /// page per conversion. Each chunk keeps the page's structure and can be indexed on its
    /// own with the page number as its reference. Returns the number of chunks written.
    /// </remarks>
    private static int ConvertPageByPage(string inputPath, string outputFolder)
    {
        int pages;
        using (var converter = new Converter(inputPath))
        {
            pages = converter.GetDocumentInfo().PagesCount;
        }

        for (int page = 1; page <= pages; page++)
        {
            var options = new DocLangConvertOptions
            {
                Format = DocLangFileType.Dclg,
                PageNumber = page,
                PagesCount = 1
            };
            string chunkPath = Path.Combine(outputFolder, $"page-{page}.dclg");

            using (var converter = new Converter(inputPath))
            {
                converter.Convert(chunkPath, options);
            }

            Console.WriteLine($"   page {page}: {new FileInfo(chunkPath).Length} bytes");
        }

        return pages;
    }

    /// <summary>
    /// Converts every document in a folder to DocLang markup named after its source file.
    /// </summary>
    /// <remarks>
    /// PDF, Word and Outlook files go through the same DocLangConvertOptions. Each output
    /// keeps its source file name plus .dclg, so the source of every piece of text stays
    /// known when it is retrieved later. Returns the number of documents converted.
    /// </remarks>
    private static int ConvertFolder(string inputFolder, string outputFolder)
    {
        var options = new DocLangConvertOptions { Format = DocLangFileType.Dclg };
        int converted = 0;

        foreach (string inputPath in Directory.GetFiles(inputFolder).OrderBy(path => path))
        {
            string sourceName = Path.GetFileName(inputPath);
            string outputName = sourceName + ".dclg";

            using (var converter = new Converter(inputPath))
            {
                converter.Convert(Path.Combine(outputFolder, outputName), options);
            }

            converted++;
            Console.WriteLine($"   {sourceName} -> {outputName}");
        }

        return converted;
    }
}
