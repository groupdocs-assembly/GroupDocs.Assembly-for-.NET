using System;
using System.IO;
using GroupDocs.Assembly;
using GroupDocs.Assembly.Data;

namespace GroupDocs.Assembly.Examples.CSharp.AdvancedUsage
{
    /// <summary>
    /// Renders pages of an assembled document to images. Supported since 26.11.
    /// </summary>
    public static class GenerateDocumentPreview
    {
        public static void Run()
        {
            Console.WriteLine("\n--------------------------------------------------------------------------------------------------------------------");
            Console.WriteLine("[Example Advanced Usage] # GenerateDocumentPreview : Render pages of an assembled document to PNG images \n");

            using (FileStream template = File.OpenRead(Path.Combine(Constants.TemplatesPath, "Customer orders.docx")))
            using (MemoryStream report = new MemoryStream())
            {
                DocumentAssembler assembler = new DocumentAssembler();
                assembler.AssembleDocument(
                    template,
                    report,
                    new DataSourceInfo(new JsonDataSource(Path.Combine(Constants.DataSourcesPath, "Customers.json")), "customers"));

                report.Position = 0;

                // A stream is created for every page and released when the page is written.
                PreviewOptions previewOptions = new PreviewOptions(
                    pageNumber => File.Create(Path.Combine(Constants.OutputPath, $"GenerateDocumentPreview-page{pageNumber}.png")),
                    (pageNumber, pageStream) => pageStream.Dispose());

                previewOptions.PreviewFormat = PreviewFormats.PNG;
                previewOptions.Resolution = 120; // Dots per inch, 96 by default.

                assembler.GeneratePreview(report, previewOptions);
            }
        }
    }
}
