# ComOffice for Windows and Linux

**Word, Excel and PowerPoint files from .NET, on Windows and x64 Linux, in your apps and on your
servers.** Open `.docx`, `.odt`, `.xlsx`, `.xlsm`, `.pptx`, `.csv` and `.tsv` files, render their pages as
images, export them as PDF, read and replace a document's text, compare two documents, read and write
cells, and edit paragraphs, cells and slides through a document model — in your process, with the
native engines for both platforms inside the one package. No Microsoft Office, no LibreOffice, no
network calls.

> **Current release: 1.19.1** — what changed: [CHANGELOG](CHANGELOG.md). Its package,
> `ComOfficeKit.1.19.1.nupkg` (58.4 MB, with the engines for Windows and Linux), is attached to
> [the release](https://github.com/ComOfficeKit/ComOfficeKit-Windows/releases/tag/v1.19.1); `Scripts/fetch-nupkg.ps1 -Tag v1.19.1`
> puts it in `packages/` for the samples.

```csharp
using ComOfficeKit;

License.Activate(licenceKey);                       // the key you received with your licence

using var document = Document.Open("report.docx");  // a WordDocument, a Spreadsheet or a Presentation
document.RenderPage(0, dpi: 144).SavePng("page-1.png");
document.ExportPdf("report.pdf");
```

## What it does

| | Word (.docx, .odt) | Spreadsheet (.xlsx, .xlsm, .csv, .tsv) | Presentation (.pptx) |
|---|---|---|---|
| **Open** | from a path or a stream | from a path or a stream | from a path or a stream |
| **Pages** | laid out as Word paginates | the sheet's printed pages, from its page setup | one per slide |
| **Render** | any page as a BGRA32 image, 24 to 600 dpi; PNG | the active sheet's pages | any slide |
| **PDF** | every page, text kept as text | the active sheet's pages | the slides that are not hidden |
| **Read** | the body's text; paragraphs, runs, tables and comments as records; a picture's bytes | each cell as it shows, or its formula; sheets, cells and formats as records | the slide count; slides, shapes and text as records; the deck's layouts |
| **Edit** | replace text everywhere, keeping its formatting; text, formatting, paragraphs, tables and pictures | type into a cell as in Excel; what depends on it recalculates; paste a table copied from Excel, Google Sheets or a web page, and copy a range as text and HTML; formats, conditional formats, rows, columns, tables and charts | text and its formatting, shapes, notes; insert a slide from a layout, copy and delete slides |
| **Compare** | two documents, written as tracked changes | — | — |
| **Save** | `.docx`, carrying unchanged parts over; `.odt`, refusing a save that would leave content out unless you accept it | `.xlsx`, `.xlsm`, `.csv`, `.tsv` | `.pptx` |

The whole public API is in [the API overview](docs/getting-started.md#the-api-at-a-glance), and the
document model in [The document model](docs/object-model.md).

## Requirements

| | |
|---|---|
| Windows | Windows 11; Windows Server 2022 and 2025. x64 |
| Linux | x64, with glibc 2.34 or later: Ubuntu 24.04, Debian 12 and Red Hat Enterprise Linux 9 are tested. Not Alpine ([ComOffice on Linux](docs/linux.md)) |
| .NET | .NET 8 or later. The library targets `net8.0` |
| Process | x64 |
| Installed on the machine | on Windows, nothing: the engine and the Visual C++ runtime it needs ship in the package. On Linux, the distribution's libxml2 |
| PDF | nothing more: the engine writes it, with no printer and no Print Spooler service |
| Network | none: licences are verified on the machine |

## Documentation

| | |
|---|---|
| [Getting started](docs/getting-started.md) | install, activate, the first program, OpenDocument text, the API at a glance |
| [Licensing](docs/licensing.md) | keys and licence files, where an activation is kept, the errors |
| [Rendering and PDF](docs/rendering-and-pdf.md) | page images, DPI and sizes, showing pages in WPF and WinUI, page text, PDF |
| [Spreadsheets](docs/spreadsheets.md) | sheets, cell names, reading and typing into cells, copy and paste, CSV |
| [The document model](docs/object-model.md) | paragraphs, cells and slides as records, and the commands that edit them |
| [Errors and threading](docs/errors-and-threading.md) | what is thrown when, threads, disposal, streams |
| [Deployment](docs/deployment.md) | the native files, publishing, servers and services |
| [Running on a server](docs/servers.md) | worker processes, limits on disk, time and memory, fonts, Windows and Linux containers, documents in a browser |
| [ComOffice on Linux](docs/linux.md) | what a Linux machine needs, publishing for `linux-x64`, fonts, what differs from Windows |
| [Limits and FAQ](docs/limits-and-faq.md) | what this version does not do |

## Samples

| | |
|---|---|
| [Sample-Convert](Samples/Sample-Convert) | a console app: any supported file to PDF and PNG pages |
| [Sample-TemplateFill](Samples/Sample-TemplateFill) | fill a Word template and a workbook, then save them |
| [Sample-WpfPreview](Samples/Sample-WpfPreview) | page images in a WPF window |
| [Sample-ObjectModel](Samples/Sample-ObjectModel) | edit a report, a workbook and a deck through the document model |
| [Sample-ServerWorkers](Samples/Sample-ServerWorkers) | a supervisor and its worker processes convert a folder of documents to PDF; Dockerfiles for a Windows and a Linux container |
| [Sample-WebViewer](Samples/Sample-WebViewer) | an ASP.NET service and its page: a document's pages as images, and the document as PDF, in a browser |

To show documents in your web pages, deploy [ComOfficeKit-WebViewer](https://github.com/ComOfficeKit/ComOfficeKit-WebViewer)
rather than the sample. It shows a document in an iframe by a link your server signs, converts files to PDF and page
images in one request, and runs as a Linux image, `ghcr.io/comofficekit/viewer`. It is open source, under the MIT
licence.

## Free trial and licence

ComOffice is commercial software, quoted and licensed by our sales team. Every release also
publishes a free evaluation key, so you can try the whole SDK without signing up.

1. **How long.** The key below unlocks everything until **2027-04-01** at 00:00 UTC.
   It names no application, so it also works in command-line tools and test runners. A later release publishes a new key.

   ```text
   kDBlylCedlcIQJ+ipfm1ZqJahEnc9O9IthDWgG713yv9aXs+x9nTuoqVBcDXLDCjsiTr6/iKZeWq3Ys0mwjKqr5ljSAQZIhlnDTyRsiudb/OF7ci0NNO0pVq3k6teOSr8i2Dm4w9nt/NMWPNvhjicFG3L0ORh+szBdZRcJzeWvvjolx64zbhTFnxFuJFs74E2zy+uxcd8uStwHKUbi4VfmSyoBlTRWf8Q58tr6s9fqcssvYLlEEFTCqqqQBLzCMEMqfC17RGN5fVLvT5pYPB9tFwp62do7MI0xTkYJdlFm7ajnB3uZ643lJC9M0+Yk6l3Bi3ISLuTG7B6ugz+gTMtfQU1RxzE+64PWmYdGnEDP9d8VQGqPJnKvbOKEWJm5gffXpgJH1EL1qavnpH8aN4nGwJsmKlykVZQ9q7+hJkLvWA+dYJtQIacXL8SbrC76ZXTI/9RinK7juAEJR6N/a55+qLWz2L36I8355kLaM6l2vvWlH8VuPjMy8QqKEBZrghyuyVMeNCvmjqH4tYm3kpFvo4Q9NrkXDQW+36hIBV0ArcHaZT4AAXLE30SiaeKOlqYk9fU8tB9/ftO7VXPpG0nkbwuI5/UxIp1hhVIKlbHChXQWfo8glazlE9vR7AKTfzvdgfNF7TQ0GEt7A1mNEAUuBvUELJa74FzxyzyqPGsf5Yczm1ufTBthr1fLdnzzEHiGebo56qBmw1/tbjRH5HZiYJLPCK3kOJ8tVP58MAeOAU/Wd7ywTEkCttwt6xWeyxOFunIShdymT/gGlAGSaxbRp4QwnmrRTCbSPjibbJFmCpWUf7VPYA+/pgLyjBt1cY3mjVOsTv0DsNrksqHGKXnZXysHse4UXcv80KcrL7f0v+gbuRUxmx8FIc//5HiYYbJANemf/5xOhPA2HZyb+PaQiREaheWKgT6A6K6U7Is7GPTPfGLabcLDHfhl0B64XfASA2j95lX5UY7/luHGK22JJug1ep2Il3WdSn6iewWzCa1PwlTPicNK1Qhe7kAmlSEu55Dl9AF280Y5Q/540TYA==
   ```

2. **How to apply it.** Pass it to `License.Activate` before the first document;
   [Licensing](docs/licensing.md) covers where an activation is kept, the licence states and the
   errors. Once the key has expired, every operation on a document throws `LicenseException` until
   a licence key is applied.
3. **What it is for.** Evaluation only: build prototypes, run your tests and the samples. Do not
   ship, sell or distribute anything built on an evaluation key. The
   [Service Terms](https://comofficekit.com/service-terms/) and [LICENSE.md](LICENSE.md) apply.
4. **Buying a licence.** For a production licence or a quote, email our sales team at
   **sales@comofficekit.com**.

## Support

support@comofficekit.com
