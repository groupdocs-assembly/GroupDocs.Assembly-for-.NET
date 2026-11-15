using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using AssemblyExamples.Data;
using GroupDocs.Assembly;
using GroupDocs.Assembly.Data;
using NUnit.Framework;

namespace AssemblyExamples
{
    [TestFixture]
    public class Options : AssemblyExamplesBase
    {
        /// <summary>
        /// Loading of template documents from HTML with resources from an explicitly specified folder.
        /// Features is supported by version 19.5 or greater.
        /// </summary>
        [Test]
        public void LoadExternalResourceFiles()
        {
            //ExStart:ExternalResourceFiles
            DocumentAssembler assembler = new DocumentAssembler();

            LoadSaveOptions loadSaveOptions = new LoadSaveOptions
            {
                // Resolve URIs from the specified alternative folder.
                ResourceLoadBaseUri = TemplatesDir + "ExternalResourceFiles"
            };

            assembler.AssembleDocument(TemplatesDir + "ExternalResourceFiles.htm",
                ArtifactsDir + "Options.ExternalResourceFiles.docx", loadSaveOptions,
                new DataSourceInfo("It should be a sport car image.", "value"));
            //ExEnd:ExternalResourceFiles
        }

        /// <summary>
        /// Saving of external resource files in a specified folder at relative path while saving output to HTML.
        /// Features is supported by version 19.5 or greater.
        /// </summary>
        [Test]
        public void SaveExternalResourceFiles()
        {
            //ExStart:SaveDocToHtmlWithResource
            DocumentAssembler assembler = new DocumentAssembler();

            LoadSaveOptions loadSaveOptions = new LoadSaveOptions
            {
                // Resolve URIs from the specified alternative folder.
                ResourceSaveFolder = ArtifactsDir + "SaveExternalResourceFiles"
            };

            assembler.AssembleDocument(TemplatesDir + "ExternalResourceFiles.docx",
                ArtifactsDir + "Options.SaveExternalResourceFiles.htm", loadSaveOptions,
                new DataSourceInfo("Hello!", "value"));
            //ExEnd:SaveDocToHtmlWithResource
        }

        /// <summary>
        /// In-lining syntax error messages into templates
        /// features is supported by version 19.3 or greater.
        /// </summary>
        [Test]
        public void InLineSyntaxError()
        {
            //ExStart:InLineSyntaxError
            DocumentAssembler assembler = new DocumentAssembler();
            assembler.Options |= DocumentAssemblyOptions.InlineErrorMessages;

            // The AssembleDocument will return a boolean value to indicate the success or failed with inline error.
            Console.WriteLine(assembler.AssembleDocument(TemplatesDir + "Inline error.docx",
                ArtifactsDir + "Options.InLineSyntaxError.pdf", new LoadSaveOptions(FileFormat.Pdf),
                new DataSourceInfo(DataLayer.GetCustomerData(), "customer"))
                ? "No error found in template"
                : "Do something with a report containing a template syntax error.");
            //ExEnd:InLineSyntaxError
        }

        [TestCase("Update field.docx")]
        [TestCase("Update field.xlsx")]
        public void UpdateFields(string template)
        {
            string extension = Path.GetExtension(template);

            //ExStart:UpdateFields
            DocumentAssembler assembler = new DocumentAssembler();
            assembler.Options |= DocumentAssemblyOptions.UpdateFieldsAndFormulas;

            assembler.AssembleDocument(TemplatesDir + template, "Options.UpdateFields" + extension,
                new DataSourceInfo(DataLayer.GetAllDataFromXml(), "ds"));
            //ExEnd:UpdateFields
        }

        [TestCase("Empty paragraph.docx")]
        [TestCase("Empty paragraph.pptx")]
        [TestCase("Empty paragraph.msg")]
        [TestCase("Empty paragraph.xlsx")] // Spreadsheets and plain text since 26.11.
        [TestCase("Empty paragraph.txt")]
        public void RemoveEmptyParagraphs(string template)
        {
            string extension = Path.GetExtension(template);

            DocumentAssembler assembler = new DocumentAssembler { Options = DocumentAssemblyOptions.RemoveEmptyParagraphs };

            assembler.AssembleDocument(TemplatesDir + template, ArtifactsDir + "Options.RemoveEmptyParagraphs" + extension,
                new DataSourceInfo("dummy", "dummy"));
        }

        [Test]
        public void SyntaxFormatting()
        {
            //ExStart:SyntaxFormatting
            DocumentAssembler assembler = new DocumentAssembler();

            assembler.AssembleDocument(TemplatesDir + "Numeric format.odt",
                ArtifactsDir + "Options.SyntaxFormatting.odt",
                new DataSourceInfo(DataLayer.GetOrdersData(), "orders"));
            //ExEnd:SyntaxFormatting 
        }

        /// <summary>
        /// Support for analogue of Microsoft Word NEXT Field.
        /// </summary>
        [Test]
        public void NextField()
        {
            //ExStart:NextField
            DocumentAssembler assembler = new DocumentAssembler();
            // Call AssembleDocument to generate Report.
            assembler.AssembleDocument(TemplatesDir + "Next field.docx",
                ArtifactsDir + "Options.NextField.docx",
                new DataSourceInfo(DataLayer.GetAllDataFromXml(), "ds"));
            //ExEnd:NextField
        }

        /// <summary>
        /// A member missing in data fails the assembly by default. With AllowMissingMembers, it gives an empty value.
        /// </summary>
        [Test]
        public void AllowMissingMembers()
        {
            //ExStart:AllowMissingMembers
            // The template prints customer.Fax, which the data does not have.
            Assert.Throws<InvalidOperationException>(() => new DocumentAssembler().AssembleDocument(
                TemplatesDir + "Missing member.txt", ArtifactsDir + "Options.MissingMember.txt",
                new DataSourceInfo(CustomerJson(), "customer")));

            DocumentAssembler assembler = new DocumentAssembler { Options = DocumentAssemblyOptions.AllowMissingMembers };
            assembler.AssembleDocument(TemplatesDir + "Missing member.txt", ArtifactsDir + "Options.AllowMissingMembers.txt",
                new DataSourceInfo(CustomerJson(), "customer"));
            //ExEnd:AllowMissingMembers

            StringAssert.Contains("Customer: Quayside Bistro", File.ReadAllText(ArtifactsDir + "Options.AllowMissingMembers.txt"));
        }

        /// <summary>
        /// With InlineErrorMessages, a template error does not throw: AssembleDocument returns false and the report shows
        /// the error next to the tag.
        /// </summary>
        [TestCase("Syntax error.txt", "Character '>' is unexpected.")]
        [TestCase("Missing member.txt", "Can not get the value of member 'Fax'")]
        public void InlineErrorMessagesInReport(string template, string expectedError)
        {
            //ExStart:InlineErrorMessagesInReport
            DocumentAssembler assembler = new DocumentAssembler { Options = DocumentAssemblyOptions.InlineErrorMessages };

            bool success = assembler.AssembleDocument(TemplatesDir + template, ArtifactsDir + "Options.InlineError.txt",
                new DataSourceInfo(CustomerJson(), "customer"));
            //ExEnd:InlineErrorMessagesInReport

            Assert.IsFalse(success);
            StringAssert.Contains("Error! " + expectedError, File.ReadAllText(ArtifactsDir + "Options.InlineError.txt"));
        }

        /// <summary>
        /// External resources (http, https, ftp, UNC) whose references come from data are skipped by default. A whitelist
        /// allows trusted hosts, and a handler sees every decision and can provide the content itself.
        /// Feature is supported by version 26.11 or greater.
        /// </summary>
        [Test]
        public void ControlExternalResources()
        {
            //ExStart:ControlExternalResources
            const string photoUri = "https://images.example.com/photos/no-photo.jpg";

            RecordingHandler handler = new RecordingHandler(ImagesDir + "no-photo.jpg");
            LoadSaveOptions options = new LoadSaveOptions();
            options.WhitelistedResources.Add("images.example.com");
            options.ExternalResourceHandler = handler;

            DocumentAssembler assembler = new DocumentAssembler();
            assembler.AssembleDocument(TemplatesDir + "Inserting image.docx",
                ArtifactsDir + "Options.ControlExternalResources.docx", options,
                new DataSourceInfo(photoUri, "expression"));
            //ExEnd:ControlExternalResources

            CollectionAssert.Contains(handler.Decisions, "Data " + photoUri + ": allowed");
        }

        /// <summary>
        /// Render pages of a document to images.
        /// Feature is supported by version 26.11 or greater.
        /// </summary>
        [Test]
        public void GeneratePreview()
        {
            //ExStart:GeneratePreview
            List<string> pages = new List<string>();

            PreviewOptions previewOptions = new PreviewOptions(
                pageNumber =>
                {
                    string path = ArtifactsDir + $"Options.GeneratePreview.page{pageNumber}.png";
                    pages.Add(path);
                    return File.Create(path);
                },
                (pageNumber, pageStream) => pageStream.Dispose());
            previewOptions.PreviewFormat = PreviewFormats.PNG;
            previewOptions.Resolution = 120;

            new DocumentAssembler().GeneratePreview(TemplatesDir + "Customer orders.docx", previewOptions);
            //ExEnd:GeneratePreview

            Assert.IsNotEmpty(pages);
            Assert.IsTrue(new FileInfo(pages[0]).Length > 0);
        }

        private static JsonDataSource CustomerJson()
        {
            return new JsonDataSource(new MemoryStream(Encoding.UTF8.GetBytes("{ \"Name\": \"Quayside Bistro\", \"Total\": 1234.5 }")));
        }

        public class RecordingHandler : ExternalResourceHandler
        {
            private readonly string mImagePath;

            public RecordingHandler(string imagePath)
            {
                mImagePath = imagePath;
            }

            public List<string> Decisions { get; } = new List<string>();

            public override void OnLoading(ExternalResourceLoadingArgs args)
            {
                Decisions.Add($"{args.Origin} {args.Uri}: {(args.Skipped ? "skipped" : "allowed")}");

                // Provide the content instead of requesting it, so the example needs no network access.
                if (!args.Skipped)
                    args.Data = File.ReadAllBytes(mImagePath);
            }
        }
    }
}
