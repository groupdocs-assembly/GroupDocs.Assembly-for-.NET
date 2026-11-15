using System.IO;
using AssemblyExamples.Data;
using GroupDocs.Assembly;
using NUnit.Framework;

namespace AssemblyExamples
{
    [TestFixture]
    public class DynamicallyInsertion : AssemblyExamplesBase
    {
        /// <summary>
        /// Insert Hyperlink Dynamically in Email Document.
        /// Feature is supported by version 18.7 or greater.
        /// </summary>
        [TestCase("Inserting hyperlink.docx")]
        [TestCase("Inserting hyperlink.pptx")]
        [TestCase("Inserting hyperlink.xlsx")]
        [TestCase("Inserting hyperlink.msg")]
        public void Hyperlink(string template)
        {
            string extension = Path.GetExtension(template);

            DocumentAssembler assembler = new DocumentAssembler();

            assembler.AssembleDocument(TemplatesDir + template,
                ArtifactsDir + "DynamicallyInsertion.Hyperlink" + extension,
                new DataSourceInfo("https://www.groupdocs.com/", "uriExpression"),
                new DataSourceInfo("GroupDocs", "displayTextExpression"));
        }

        /// <summary>
        /// Insert Bookmarks Dynamically in Word Document.
        /// Feature is supported by version 20.1 or greater.
        /// </summary>
        [TestCase("Inserting bookmark.docx")]
        [TestCase("Inserting bookmark.xlsx")]
        public void Bookmark(string template)
        {
            string extension = Path.GetExtension(template);

            DocumentAssembler assembler = new DocumentAssembler();

            assembler.AssembleDocument(TemplatesDir + template,
                ArtifactsDir + "DynamicallyInsertion.Bookmark" + extension,
                new DataSourceInfo("gd_bookmark", "bookmark_expression"),
                new DataSourceInfo("GroupDocs", "displayTextExpression"));
        }

        /// <summary>
        /// Insert Image Dynamically in Word Document.
        /// Features is supported by version 20.3 or greater.
        /// </summary>
        [Test]
        public void Image()
        {
            //ExStart:InsertImageDynamically
            DocumentAssembler assembler = new DocumentAssembler();

            assembler.AssembleDocument(TemplatesDir + "Inserting image.docx",
                ArtifactsDir + "DynamicallyInsertion.Image.docx",
                new DataSourceInfo(ImagesDir + "no-photo.jpg", "expression"));
            //ExEnd:InsertImageDynamically
        }

        /// <summary>
        /// Insert Document Dynamically in Word Document.
        /// Features is supported by version 20.3 or greater.
        /// </summary>
        [TestCase("Inserting document.docx")]
        [TestCase("Inserting document.odt")]
        public void Document(string template)
        {
            string extension = Path.GetExtension(template);

            //ExStart:InsertDocumentDynamically
            DocumentAssembler assembler = new DocumentAssembler();

            assembler.AssembleDocument(TemplatesDir + template,
                ArtifactsDir + $"DynamicallyInsertion.Document{extension}",
                new DataSourceInfo(TemplatesDir + "Outer document.docx", "document_expression"),
                new DataSourceInfo(DataLayer.GetCustomerData(), "customer"));
            //ExEnd:InsertDocumentDynamically
        }

        /// <summary>
        /// Set the values of drop down list items dynamically in Word document.
        /// Features is supported by version 21.3 or greater.
        /// </summary>
        [TestCase("Dropdown.docx", "DropDown")]
        [TestCase("ComboBox.docx", "ComboBox")]
        public void ComboBoxDropDownValues(string template, string element)
        {
            //ExStart:ComboBoxDropDownValues
            DocumentAssembler assembler = new DocumentAssembler();

            assembler.AssembleDocument(TemplatesDir + template,
                ArtifactsDir + $"DynamicallyInsertion.ComboBoxDropDownValues.{element}.docx",
                new DataSourceInfo("Green apple", "choice_one"),
                new DataSourceInfo("Yellow banana", "choice_two"),
                new DataSourceInfo("Red cherry", "choice_three"),
                new DataSourceInfo("Apple", "choice_one_display_name"),
                new DataSourceInfo("Banana", "choice_two_display_name"),
                new DataSourceInfo("Cherry", "choice_three_display_name"));
            //ExEnd:ComboBoxDropDownValues
        }

        /// <summary>
        /// Set checkbox value dynamically in Word document.
        /// Features is supported by version 20.3 or greater.
        /// </summary>
        [Test]
        public void Checkbox()
        {
            //ExStart:Checkbox
            DocumentAssembler assembler = new DocumentAssembler();

            assembler.AssembleDocument(TemplatesDir + "CheckBox.docx",
                ArtifactsDir + "DynamicallyInsertion.Checkbox.docx",
                new DataSourceInfo(true, "conditional_expression"));
            //ExEnd:Checkbox
        }

        /// <summary>
        /// This method inserts nested external documents.
        /// </summary>
        [TestCase("Nested external document.docx")]
        [TestCase("Nested external document.msg")]
        public void NestedExternalDocuments(string template)
        {
            string extension = Path.GetExtension(template);

            DocumentAssembler assembler = new DocumentAssembler();
            
            assembler.AssembleDocument(TemplatesDir + template,
                ArtifactsDir + "DynamicallyInsertion.NestedExternalDocuments" + extension,
                new DataSourceInfo(DataLayer.GetCustomerData(), "customer"));
        }

        /// <summary>
        /// Insert HTML content from data with the -html switch of an expression tag.
        /// Since 26.11, a tag ending its paragraph leaves no empty paragraph after HTML ending with a block element.
        /// </summary>
        [Test]
        public void Html()
        {
            //ExStart:InsertHtmlDynamically
            HtmlProduct product = new HtmlProduct
            {
                Name = "Wireless keyboard K-200",
                Description = "<p>A compact <b>wireless keyboard</b> for daily work.</p>" +
                              "<ul><li>Bluetooth 5.1</li><li>Battery life: 12 months</li></ul>" +
                              "<p>Compatible with Windows and macOS.</p>",
                Note = "<i>prices exclude VAT</i>",
            };

            DocumentAssembler assembler = new DocumentAssembler();

            assembler.AssembleDocument(TemplatesDir + "Inserting HTML.docx",
                ArtifactsDir + "DynamicallyInsertion.Html.docx",
                new DataSourceInfo(product, "product"));
            //ExEnd:InsertHtmlDynamically

            string text = AssembleToText("Inserting HTML.docx", new DataSourceInfo(product, "product"));
            StringAssert.Contains("A compact wireless keyboard for daily work.", text);
            StringAssert.Contains("Battery life: 12 months", text);
            StringAssert.Contains("Price note: prices exclude VAT", text);
        }

        /// <summary>
        /// In a presentation template, an image tag in a table cell makes the image the picture fill of the cell,
        /// including cells of rows repeated by foreach.
        /// Feature is supported by version 26.11 or greater.
        /// </summary>
        [Test]
        public void ImageIntoTableCell()
        {
            //ExStart:ImageIntoTableCell
            PhotoItem[] products =
            {
                new PhotoItem { Name = "Logo", Photo = ImagesDir + "Logo.jpg" },
                new PhotoItem { Name = "No photo", Photo = ImagesDir + "no-photo.jpg" },
            };

            DocumentAssembler assembler = new DocumentAssembler();
            assembler.AssembleDocument(TemplatesDir + "Image in table cell.pptx",
                ArtifactsDir + "DynamicallyInsertion.ImageIntoTableCell.pptx",
                new DataSourceInfo(products, "products"));
            //ExEnd:ImageIntoTableCell
        }

        /// <summary>
        /// A relative image path from data is resolved against the template folder, or against
        /// LoadSaveOptions.ResourceLoadBaseUri for a template loaded from a stream.
        /// Feature is supported by version 26.11 or greater.
        /// </summary>
        [Test]
        public void ImageFromRelativePath()
        {
            //ExStart:ImageFromRelativePath
            const string relativePath = "../Images/no-photo.jpg";

            DocumentAssembler assembler = new DocumentAssembler();
            assembler.AssembleDocument(TemplatesDir + "Inserting image.docx",
                ArtifactsDir + "DynamicallyInsertion.ImageFromRelativePath.docx",
                new DataSourceInfo(relativePath, "expression"));

            LoadSaveOptions options = new LoadSaveOptions();
            options.ResourceLoadBaseUri = TemplatesDir;

            using (FileStream template = File.OpenRead(TemplatesDir + "Inserting image.docx"))
            using (FileStream report = File.Create(ArtifactsDir + "DynamicallyInsertion.ImageFromRelativePath.Stream.docx"))
            {
                assembler.AssembleDocument(template, report, options, new DataSourceInfo(relativePath, "expression"));
            }
            //ExEnd:ImageFromRelativePath
        }

        public class PhotoItem
        {
            public string Name { get; set; }

            public string Photo { get; set; }
        }

        private static string AssembleToText(string template, DataSourceInfo data)
        {
            using (FileStream source = File.OpenRead(TemplatesDir + template))
            using (MemoryStream result = new MemoryStream())
            {
                new DocumentAssembler().AssembleDocument(source, result, new LoadSaveOptions(FileFormat.Text), data);

                return System.Text.Encoding.UTF8.GetString(result.ToArray());
            }
        }

        public class HtmlProduct
        {
            public string Name { get; set; }

            public string Description { get; set; }

            public string Note { get; set; }
        }
    }
}
