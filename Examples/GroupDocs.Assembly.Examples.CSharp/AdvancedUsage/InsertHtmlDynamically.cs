using System;
using System.IO;
using GroupDocs.Assembly;

namespace GroupDocs.Assembly.Examples.CSharp.AdvancedUsage
{
    /// <summary>
    /// Inserts HTML from data with the -html switch of an expression tag: block elements become paragraphs and lists,
    /// inline elements keep their formatting. Since 26.11, a tag ending its paragraph leaves no empty paragraph after
    /// HTML ending with a block element.
    /// </summary>
    public static class InsertHtmlDynamically
    {
        public static void Run()
        {
            Console.WriteLine("\n--------------------------------------------------------------------------------------------------------------------");
            Console.WriteLine("[Example Advanced Usage] # InsertHtmlDynamically : Insert HTML content from data with the -html switch \n");

            ProductInfo product = new ProductInfo
            {
                Name = "Wireless keyboard K-200",
                Description = "<p>A compact <b>wireless keyboard</b> for daily work.</p>" +
                              "<ul><li>Bluetooth 5.1</li><li>Battery life: 12 months</li></ul>" +
                              "<p>Compatible with Windows and macOS.</p>",
                Note = "<i>prices exclude VAT</i>",
            };

            // The template has "<<[product.Description] -html>>" as a whole paragraph and
            // "Price note: <<[product.Note] -html>>" with inline HTML.
            DocumentAssembler assembler = new DocumentAssembler();
            assembler.AssembleDocument(
                Path.Combine(Constants.TemplatesPath, "Inserting HTML.docx"),
                Path.Combine(Constants.OutputPath, "InsertHtmlDynamically.docx"),
                new DataSourceInfo(product, "product"));
        }

        public class ProductInfo
        {
            public string Name { get; set; }

            public string Description { get; set; }

            public string Note { get; set; }
        }
    }
}
