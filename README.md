# Converting PDF, Word and Email to DocLang

[![Product Page](https://img.shields.io/badge/Product%20Page-2865E0?style=for-the-badge&logo=appveyor&logoColor=white)](https://products.groupdocs.com/conversion/net/) 
[![Docs](https://img.shields.io/badge/Docs-2865E0?style=for-the-badge&logo=Hugo&logoColor=white)](https://docs.groupdocs.com/conversion/net/) 
[![Blog](https://img.shields.io/badge/Blog-2865E0?style=for-the-badge&logo=WordPress&logoColor=white)](https://blog.groupdocs.com/categories/groupdocs.conversion-product-family/) 
[![Free Support](https://img.shields.io/badge/Free%20Support-2865E0?style=for-the-badge&logo=Discourse&logoColor=white)](https://forum.groupdocs.com/c/conversion/) 
[![Temporary License](https://img.shields.io/badge/Temporary%20License-2865E0?style=for-the-badge&logo=rocket&logoColor=white)](https://purchase.groupdocs.com/temporary-license)

## Overview

convert-documents-to-doclang-dotnet is a runnable .NET console demo that converts a PDF file, a Word document and an Outlook message to DocLang, an XML description of what each element of a document is, where it sits on its page and how its pieces connect. It uses GroupDocs.Conversion for .NET 26.11 and C#, and it produces a DCLX package, bare DCLG markup, a package with a picture of every page, one file per page and a folder of mixed documents in a single run. It is written for developers who need to store, index or review the document structure of mixed files without writing a parser for each format.

## Technology Stack

- **Platform**: .NET 8.0 console application
- **Product**: GroupDocs.Conversion for .NET 26.11.0
- **Language**: C#
- **Framework**: none beyond the .NET SDK; the DCLX package is inspected with `System.IO.Compression`

## Problem Statement

A document collection rarely holds one format. A shared folder can contain a PDF guide, a Word report and an Outlook message, and each of them keeps its content in a different way: pages and fonts in one, styles and tables in another, header fields and a body in the third. A pipeline that wants to know what each piece of text is, a heading, a paragraph or a table cell, has to read all three formats before it can compare anything.

DocLang gives those formats one XML shape. GroupDocs.Conversion reads and writes two DocLang file types since 26.11: DCLG, bare markup with a root element named `doclang`, and DCLX, a package that holds the markup, the document's pictures and, optionally, a picture of every page. The questions that remain are practical ones. Which of the two types fits the job, how do you keep the page pictures, how do you split a long file into page chunks, and how do you run a whole folder?

This repository answers those questions with five short methods in one `Program.cs`. I ran the sample against a two-page PDF guide, a Word report and an Outlook message, and every number below comes from that run on GroupDocs.Conversion 26.11.0 with a license applied.

## Solution Overview

GroupDocs.Conversion addresses these questions through a single options class, `DocLangConvertOptions`, passed to `Converter.Convert`. The class covers the choices the sample needs:

- **Format**: `DocLangFileType.Dclx` (the default) writes a package; `DocLangFileType.Dclg` writes bare markup.
- **IncludeLocations**: on by default, it writes where each element sits on its page.
- **IncludePageImages**: off by default, it adds a picture of every page to a DCLX package.
- **PageNumber and PagesCount**: convert consecutive pages, which is how the sample writes one file per page.
- **Pages**: converts the pages you list.

### When should I choose DCLX and when DCLG?

Choose DCLX when pictures matter: the package holds the markup, the document's pictures and, with `IncludePageImages`, a picture of every page. Choose DCLG when the markup alone is enough, because it is one XML file with no picture payload. In the sample, the Word report is 18,993 bytes as DCLG with locations and 9,391 bytes without them.

For the format itself, see [the DocLang format](https://github.com/doclang-project/doclang); the option reference is on the [DocLangConvertOptions](https://reference.groupdocs.com/conversion/net/groupdocs.conversion.options.convert/doclangconvertoptions/) page.

## Prerequisites

Before running these examples, ensure you have:

- **.NET SDK** - 8.0 or later; the project file targets `net8.0`
- **Package** - GroupDocs.Conversion for .NET 26.11.0 from NuGet, restored by the project file
- **License** - optional; without one the sample runs in evaluation mode, with evaluation limits and an evaluation notice at the top of the markup
- **Input files** - `sample.pdf`, `sample.docx` and `sample.msg`, already in the `resources` folder

## Getting Started

### Installation

**Using Package Manager:**

```bash
dotnet add package GroupDocs.Conversion --version 26.11.0
```

**Manual Installation:**

The project file already contains the package reference, so `dotnet restore` in the repository folder is enough. To add the package to your own console project, use the command above.

### Configuration

1. Open `Program.cs` and point `licensePath` in `ApplyLicense` at your `.lic` file to remove evaluation limits. A [temporary license](https://purchase.groupdocs.com/temporary-license) is free.
2. Keep the input files in the `resources` folder next to the project file; the sample reads them through relative paths.
3. Run `dotnet run` from the repository folder. The sample exits with 0 when every output was written, 1 when an input file is missing and 2 when a step produced nothing or the folder run did not convert exactly 3 files.

## Repository Structure

```
convert-documents-to-doclang-dotnet/
│
├── DocLangDemo.csproj
├── Program.cs
└── resources/
    ├── sample.docx
    ├── sample.msg
    └── sample.pdf
```

### File Descriptions

- **DocLangDemo.csproj** - Console project targeting `net8.0` with a reference to GroupDocs.Conversion 26.11.0 and a rule that copies `resources` to the output folder.
- **Program.cs** - Entry point plus the five methods: `ConvertToDocLangPackage`, `ConvertToBareMarkup`, `AddPagePictures`, `ConvertPageByPage` and `ConvertFolder`.
- **resources/sample.docx** - Word report with headings, styled text and tables; source for the bare markup.
- **resources/sample.msg** - Outlook message with Sent, To and Subject header lines and a body.
- **resources/sample.pdf** - Two-page illustrated guide, "How to fold origami candy boxes"; source for the package, the page pictures and the page chunks.

## Code Implementation

Each snippet below is the body of one method in `Program.cs`, and its parameters (`inputPath`, `outputPath`, `outputFolder`, `inputFolder`) are listed under it. The sample passes `resources/sample.pdf` and `output/guide.dclx` to the first one.

### Implementation: Convert a document to a DocLang package

DCLX is the default DocLang format, so an empty `DocLangConvertOptions` is enough. The second block reads the package back as a zip archive and lists its parts.

```csharp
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
```

#### Technical Details

The converted PDF became `guide.dclx`, 1,687,733 bytes in 11 parts: `[Content_Types].xml` (696 bytes), `_rels/.rels` (263 bytes), `document.xml` (5,062 bytes) and eight pictures under `assets/`. The markup in `document.xml` is 5,062 bytes, while the largest pictures are `image-9.png` (694,909 bytes) and `image-10.png` (658,355 bytes).

**Key Components:**
- `Converter`: opens the source document and must be disposed, hence the `using` block.
- `DocLangConvertOptions`: all defaults, so DCLX with locations and without page pictures.
- `ZipFile.OpenRead`: opens the package for inspection only.

**Parameters:**
- `inputPath`: the source document.
- `outputPath`: where the `.dclx` package is written.

**Output:** `guide.dclx` and a printed list of its 11 parts.

---

### Implementation: Convert a document to bare DocLang markup

Setting `Format` to `DocLangFileType.Dclg` writes one XML file instead of a package. Switching `IncludeLocations` off also drops the page coordinates.

```csharp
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
```

#### Technical Details

The Word report became `report.dclg`, 9,391 bytes. The same document as DCLG with locations is 18,993 bytes. The markup has a `doclang` root element with `version="0.10"` and holds `<heading level="1">` and `<heading level="2">` headings, text with bold, italic, underline, strikethrough, superscript and subscript styling, and tables built from `<table>` with `<fcel />` cells.

**Key Components:**
- `DocLangFileType.Dclg`: selects bare markup.
- `IncludeLocations`: `false` leaves out where each element sits on its page.

**Parameters:**
- `inputPath`: the Word document.
- `outputPath`: where the `.dclg` file is written.

**Output:** `report.dclg` and a line with its size.

---

### Implementation: Add a picture of every page to the package

`IncludePageImages` adds `pages/1.png`, `pages/2.png` and so on to a DCLX package, so the look of each page travels beside its markup.

```csharp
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
```

#### Technical Details

For the two-page PDF the package grew from 1,687,733 to 2,570,172 bytes (`guide-pages.dclx`) and gained `pages/1.png` and `pages/2.png`. Page pictures need DCLX. Bare markup cannot hold them, and DCLG with `IncludePageImages = true` fails with `InvalidConvertOptionsException`: "DocLangConvertOptions.IncludePageImages cannot be combined with the dclg format: bare DocLang markup cannot hold page pictures. Use the dclx format for page pictures."

**Key Components:**
- `IncludePageImages`: `true` adds the page pictures; the default is `false`.
- `StringComparison.Ordinal`: counts the parts whose name starts with `pages/`.

**Parameters:**
- `inputPath`: the PDF.
- `outputPath`: where the package with page pictures is written.

**Output:** `guide-pages.dclx` and the line `page pictures: 2`.

---

### Implementation: Write one DocLang file per page

`GetDocumentInfo` reports the page count, and `PageNumber` with `PagesCount` selects one page per conversion, so the loop below writes one chunk per page.

```csharp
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
```

#### Technical Details

The guide has 2 pages, so the loop wrote `page-1.dclg` (4,172 bytes) and `page-2.dclg` (727 bytes). Each chunk is a DocLang file of its own and can be indexed with the page number as its reference. Here `outputFolder` is the folder the sample creates for the chunks, `output/guide-chunks`.

**Key Components:**
- `GetDocumentInfo().PagesCount`: the number of pages to loop over.
- `PageNumber` and `PagesCount`: select the first page to convert and how many pages follow it.

**Parameters:**
- `inputPath`: the PDF.
- `outputFolder`: the folder that receives `page-1.dclg`, `page-2.dclg` and so on.

**Output:** one `.dclg` file per page and a line with each size.

---

### Implementation: Convert a folder of mixed documents

PDF, Word and Outlook files pass through the same `DocLangConvertOptions`. Each output keeps its source file name plus `.dclg`.

```csharp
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
```

#### Technical Details

The folder run produced `sample.docx.dclg` (18,993 bytes), `sample.msg.dclg` (1,140 bytes) and `sample.pdf.dclg` (4,804 bytes). The message output holds the Sent, To and Subject header lines and the body text. The PDF output holds text, tables, a list with a link, `<picture>` elements that hold only their page location, because DCLG holds no picture payload, and `<page_break />`. The method that holds this body is at [Program.cs lines 205-225](https://github.com/groupdocs-conversion/convert-documents-to-doclang-dotnet/blob/main/Program.cs#L205-L225).

**Key Components:**
- `Directory.GetFiles` with `OrderBy`: a stable order across runs.
- `sourceName + ".dclg"`: keeps the origin of every output visible in its name.

**Parameters:**
- `inputFolder`: the folder to convert, `resources` in the sample.
- `outputFolder`: the folder that receives the `.dclg` files, `output/batch` in the sample.

**Output:** three `.dclg` files and the number 3 returned to `Main`.

## Best Practices

When implementing a conversion from PDF, Word or Outlook files to DocLang, consider these best practices:

- **Pick the type before the options**: DCLX for pictures and page pictures, DCLG for markup alone. The two are not interchangeable once `IncludePageImages` is set.
- **Switch locations off for plain text work**: `IncludeLocations = false` cut the Word report from 18,993 to 9,391 bytes, roughly in half.
- **Dispose every Converter**: each snippet opens its own `Converter` in a `using` block, including the page loop.
- **Name outputs after their sources**: `sample.pdf.dclg` still says where its text came from.
- **Check for evaluation mode**: the markup of an unlicensed run starts with an evaluation notice line, and its sizes differ from the numbers on this page.

## Additional Resources

For more in-depth information about converting documents to DocLang with GroupDocs.Conversion for .NET, explore these technical resources:

* **Convert documents to DocLang: step-by-step guide** - Five patterns with a decision table for the options: [Read the article →](https://docs.groupdocs.com/conversion/net/use-cases/convert-documents-to-doclang/)

* **Turn PDF, Word and Outlook files into DocLang in C#** - A tutorial around the same sample, with the measured sizes: [Read the article →](https://blog.groupdocs.com/conversion/convert-documents-to-doclang-net/)

* **Convert to and from DocLang** - The documentation page for the two DocLang file types: [Read the article →](https://docs.groupdocs.com/conversion/net/convert/doclang/)

* **Load DocLang document with options** - The load side, for reading a DocLang file back: [Read the article →](https://docs.groupdocs.com/conversion/net/load-doclang-document-with-options/)

## Keywords

`GroupDocs.Conversion`, `.NET`, `C#`, `DocLang`, `DCLX`, `DCLG`, `convert PDF to DocLang`, `convert Word to DocLang`, `convert email to DocLang`, `page chunks`, `page images`, `document structure`, `DocLangConvertOptions`, `DocLangFileType`, `Outlook MSG`, `bare markup`, `batch conversion`

## Support

For technical support, visit:
- [Free Support Forum](https://forum.groupdocs.com/c/conversion/)
- [Product Documentation](https://docs.groupdocs.com/conversion/net/)
- [Get Temporary License](https://purchase.groupdocs.com/temporary-license)
