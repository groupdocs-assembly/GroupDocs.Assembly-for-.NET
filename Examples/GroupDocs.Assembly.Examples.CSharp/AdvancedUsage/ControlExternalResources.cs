using System;
using System.IO;
using GroupDocs.Assembly;

namespace GroupDocs.Assembly.Examples.CSharp.AdvancedUsage
{
    /// <summary>
    /// Controls loading of external resources (http, https, ftp, UNC) referenced by templates and data.
    /// By default, resources whose references come from data are skipped. Supported since 26.11.
    /// </summary>
    public static class ControlExternalResources
    {
        public static void Run()
        {
            Console.WriteLine("\n--------------------------------------------------------------------------------------------------------------------");
            Console.WriteLine("[Example Advanced Usage] # ControlExternalResources : Allow, skip or provide external resources \n");

            // The image URI comes from data, so it is skipped by default and the image is left empty.
            const string photoUri = "https://images.example.com/photos/no-photo.jpg";

            DocumentAssembler assembler = new DocumentAssembler();
            assembler.AssembleDocument(
                Path.Combine(Constants.TemplatesPath, "Inserting image.docx"),
                Path.Combine(Constants.OutputPath, "ControlExternalResources.Skipped.docx"),
                new DataSourceInfo(photoUri, "expression"));

            // Allow a trusted host and see every decision. The handler can also provide the content itself, here from a
            // local file, so the example needs no network access.
            LoadSaveOptions options = new LoadSaveOptions();
            options.WhitelistedResources.Add("images.example.com");
            options.ExternalResourceHandler = new LocalImageHandler(Path.Combine(Constants.ImagesPath, "no-photo.jpg"));

            assembler.AssembleDocument(
                Path.Combine(Constants.TemplatesPath, "Inserting image.docx"),
                Path.Combine(Constants.OutputPath, "ControlExternalResources.Provided.docx"),
                options,
                new DataSourceInfo(photoUri, "expression"));
        }

        public class LocalImageHandler : ExternalResourceHandler
        {
            private readonly string mImagePath;

            public LocalImageHandler(string imagePath)
            {
                mImagePath = imagePath;
            }

            public override void OnLoading(ExternalResourceLoadingArgs args)
            {
                Console.WriteLine($"{args.Origin} resource {args.Uri}: {(args.Skipped ? "skipped" : "allowed")}");

                // Provide the content instead of requesting it.
                if (!args.Skipped && args.Uri.StartsWith("https://images.example.com/", StringComparison.OrdinalIgnoreCase))
                    args.Data = File.ReadAllBytes(mImagePath);
            }
        }
    }
}
