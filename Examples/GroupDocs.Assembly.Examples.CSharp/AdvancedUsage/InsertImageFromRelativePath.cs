using System;
using System.IO;
using GroupDocs.Assembly;

namespace GroupDocs.Assembly.Examples.CSharp.AdvancedUsage
{
    /// <summary>
    /// A relative image path from data is resolved against the template folder. Supported since 26.11.
    /// </summary>
    public static class InsertImageFromRelativePath
    {
        public static void Run()
        {
            Console.WriteLine("\n--------------------------------------------------------------------------------------------------------------------");
            Console.WriteLine("[Example Advanced Usage] # InsertImageFromRelativePath : Insert an image by a path relative to the template \n");

            // Templates are in Data/Templates, images in Data/Images.
            const string relativePath = "../Images/no-photo.jpg";

            DocumentAssembler assembler = new DocumentAssembler();

            // A template loaded from a file: the path is resolved against the folder of the template.
            assembler.AssembleDocument(
                Path.Combine(Constants.TemplatesPath, "Inserting image.docx"),
                Path.Combine(Constants.OutputPath, "InsertImageFromRelativePath.docx"),
                new DataSourceInfo(relativePath, "expression"));

            // A template loaded from a stream has no folder: set it with ResourceLoadBaseUri.
            LoadSaveOptions options = new LoadSaveOptions();
            options.ResourceLoadBaseUri = Constants.TemplatesPath;

            using (FileStream template = File.OpenRead(Path.Combine(Constants.TemplatesPath, "Inserting image.docx")))
            using (FileStream report = File.Create(Path.Combine(Constants.OutputPath, "InsertImageFromRelativePath.Stream.docx")))
            {
                assembler.AssembleDocument(template, report, options, new DataSourceInfo(relativePath, "expression"));
            }
        }
    }
}
