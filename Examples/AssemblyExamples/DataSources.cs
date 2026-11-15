using System.IO;
using System.Text;
using AssemblyExamples.Data;
using GroupDocs.Assembly;
using GroupDocs.Assembly.Data;
using NUnit.Framework;

namespace AssemblyExamples
{
    [TestFixture]
    public class DataSources : AssemblyExamplesBase
    {
        /// <summary>
        /// Working with JSON data sources.
        /// Features is supported by version 19.10 or greater.
        /// </summary>
        [Test]
        public void Json()
        {
            //ExStart:JsonDataSource
            JsonDataSource dataSource = new JsonDataSource(DataSourcesDir + "Managers.json");

            DocumentAssembler assembler = new DocumentAssembler();
            assembler.AssembleDocument(TemplatesDir + "Data destination with nested elements.docx",
                ArtifactsDir + "DataSources.JsonDataSource.docx",
                new DataSourceInfo(dataSource, "managers"));
            //ExEnd:JsonDataSource
        }

        /// <summary>
        /// Working with XML data sources.
        /// Features is supported by version 19.10 or greater.
        /// </summary>
        [Test]
        public void Xml()
        {
            //ExStart:XmlDataSource
            XmlDataSource dataSource = new XmlDataSource(DataSourcesDir + "Managers.xml");

            DocumentAssembler assembler = new DocumentAssembler();
            assembler.AssembleDocument(TemplatesDir + "Data destination with nested elements.docx",
                ArtifactsDir + "DataSources.XmlDataSource.docx",
                new DataSourceInfo(dataSource, "managers"));
            //ExEnd:XmlDataSource
        }

        /// <summary>
        /// Working with csv data sources.
        /// Features is supported by version 19.10 or greater.
        /// </summary>
        [Test]
        public void Csv()
        {
            //ExStart:CsvDataSource
            CsvDataSource dataSource =
                new CsvDataSource(DataSourcesDir + "Persons.csv", new CsvDataLoadOptions(true));

            DocumentAssembler assembler = new DocumentAssembler();

            assembler.AssembleDocument(TemplatesDir + "Data destination with nested elements.txt",
                ArtifactsDir + "DataSources.CsvDataSource.docx",
                new DataSourceInfo(dataSource, "persons"));
            //ExEnd:CsvDataSource
        }

        [TestCase("Multiple data source.odt")]
        [TestCase("Multiple data source.ods")]
        [TestCase("Multiple data source.odp")]
        public void MultipleDataSources(string template)
        {
            string extension = Path.GetExtension(template);

            //ExStart:MultipleDataSources
            DocumentAssembler assembler = new DocumentAssembler();
            
            assembler.AssembleDocument(TemplatesDir + template,
                ArtifactsDir + "DataSources.MultipleDataSources" + extension,
                new DataSourceInfo(DataLayer.GetAllDataFromXml(), "ds"),
                new DataSourceInfo(DataLayer.GetProductsDataJson(), "products"));
            //ExEnd:MultipleDataSources
        }

        /// <summary>
        /// Generate report from excel data source.
        /// </summary>
        [Test]
        public void Spreadsheet()
        {
            //ExStart:SpreadsheetDataSource
            DocumentAssembler assembler = new DocumentAssembler();

            assembler.AssembleDocument(TemplatesDir + "Table row.docx",
                ArtifactsDir + "DataSources.SpreadsheetDataSource.docx",
                new DataSourceInfo(DataLayer.ExcelData(), "contracts"));
            //ExEnd:SpreadsheetDataSource
        }

        /// <summary>
        /// Generate report from presentation data source.
        /// </summary>
        [Test]
        public void Presentation()
        {
            // Do not extract column names from the first row, so that the first row to be treated as a data row.
            // Limit the largest row index, so that only the first four data rows to be loaded.
            DocumentTable table = new DocumentTable(DataSourcesDir + "Managers.pptx", 1,
                new DocumentTableOptions { MaxRowIndex = 3 });

            // Check column count and names.
            Assert.AreEqual(2, table.Columns.Count);
            // NOTE: Default column names are used, because we do not extract the names from the first row.
            Assert.AreEqual("Column1", table.Columns[0].Name);
            Assert.AreEqual("Column2", table.Columns[1].Name);

            DocumentAssembler assembler = new DocumentAssembler();

            assembler.AssembleDocument(TemplatesDir + "Table row.pptx",
                ArtifactsDir + "DataSources.PresentationDataSource.pptx",
                new DataSourceInfo(table, "table"));
        }

        [Test]
        public void String()
        {
            DocumentAssembler assembler = new DocumentAssembler();

            const string sourceString = @"<<[yourValue]>>";
            byte[] sourceBytes = Encoding.UTF8.GetBytes(sourceString);
            byte[] targetBytes;

            using (MemoryStream sourceStream = new MemoryStream(sourceBytes))
            {
                using (MemoryStream targetStream = new MemoryStream())
                {
                    assembler.AssembleDocument(sourceStream, targetStream,
                        new DataSourceInfo("Hello, World!", "yourValue"));
                    targetBytes = targetStream.ToArray();
                }
            }

            string targetString = Encoding.UTF8.GetString(targetBytes);

            Assert.AreEqual("Hello, World!", targetString);
        }

        /// <summary>
        /// Check a template against a JSON Schema instead of the data: members declared in the schema can be used even if
        /// they are empty, null or missing in the data, and value types come from the schema.
        /// Feature is supported by version 26.11 or greater.
        /// </summary>
        [Test]
        public void JsonWithSchema()
        {
            //ExStart:JsonWithSchema
            // Customer.json has "Cards": [] and "Loyalty": null; the schema also keeps "Account": "00042" a string.
            JsonDataSource dataSource = new JsonDataSource(DataSourcesDir + "Customer.json", DataSourcesDir + "Customer.schema.json");

            DocumentAssembler assembler = new DocumentAssembler();
            assembler.AssembleDocument(TemplatesDir + "Json schema.docx",
                ArtifactsDir + "DataSources.JsonWithSchema.docx",
                new DataSourceInfo(dataSource, "customer"));
            //ExEnd:JsonWithSchema

            string text = AssembleToText("Json schema.docx",
                new DataSourceInfo(new JsonDataSource(DataSourcesDir + "Customer.json", DataSourcesDir + "Customer.schema.json"), "customer"));
            StringAssert.Contains("Account number: 00042", text);
            StringAssert.Contains("No payment card on file.", text);
        }

        /// <summary>
        /// Templates written for typed objects work on the same data loaded from JSON: members of dates without .Value,
        /// $id/$ref references of Json.NET, GroupBy over nested objects.
        /// Feature is supported by version 26.11 or greater.
        /// </summary>
        [Test]
        public void FileDataLikeTypedObjects()
        {
            //ExStart:FileDataLikeTypedObjects
            // Every order of Customers.json refers to its customer with "$ref"; the template uses o.OrderDate.Month.
            DocumentAssembler assembler = new DocumentAssembler();
            assembler.AssembleDocument(TemplatesDir + "Customer orders.docx",
                ArtifactsDir + "DataSources.FileDataLikeTypedObjects.docx",
                new DataSourceInfo(new JsonDataSource(DataSourcesDir + "Customers.json"), "customers"));
            //ExEnd:FileDataLikeTypedObjects

            string text = AssembleToText("Customer orders.docx",
                new DataSourceInfo(new JsonDataSource(DataSourcesDir + "Customers.json"), "customers"));
            StringAssert.Contains("2/2015: Lenovo G50 for Ali Ahmed", text);
        }

        private static string AssembleToText(string template, DataSourceInfo data)
        {
            using (FileStream source = File.OpenRead(TemplatesDir + template))
            using (MemoryStream result = new MemoryStream())
            {
                new DocumentAssembler().AssembleDocument(source, result, new LoadSaveOptions(FileFormat.Text), data);

                return Encoding.UTF8.GetString(result.ToArray());
            }
        }
    }
}
