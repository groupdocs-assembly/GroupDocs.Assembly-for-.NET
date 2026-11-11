using System;
using System.IO;
using GroupDocs.Assembly;

namespace GroupDocs.Assembly.Examples.CSharp.AdvancedUsage
{
    /// <summary>
    /// In a presentation template, an image tag can be placed in a table cell: the image becomes the picture fill of the
    /// cell, including cells of rows repeated by foreach. Supported since 26.11.
    /// </summary>
    public static class InsertImageIntoTableCell
    {
        public static void Run()
        {
            Console.WriteLine("\n--------------------------------------------------------------------------------------------------------------------");
            Console.WriteLine("[Example Advanced Usage] # InsertImageIntoTableCell : Images in table cells of a presentation \n");

            Product[] products =
            {
                new Product { Name = "Logo", Photo = Path.Combine(Constants.ImagesPath, "Logo.jpg") },
                new Product { Name = "No photo", Photo = Path.Combine(Constants.ImagesPath, "no-photo.jpg") },
            };

            // With -fitHeight, a row grows to show the image keeping its aspect ratio.
            DocumentAssembler assembler = new DocumentAssembler();
            assembler.AssembleDocument(
                Path.Combine(Constants.TemplatesPath, "Image in table cell.pptx"),
                Path.Combine(Constants.OutputPath, "InsertImageIntoTableCell.pptx"),
                new DataSourceInfo(products, "products"));
        }

        public class Product
        {
            public string Name { get; set; }

            public string Photo { get; set; }
        }
    }
}
