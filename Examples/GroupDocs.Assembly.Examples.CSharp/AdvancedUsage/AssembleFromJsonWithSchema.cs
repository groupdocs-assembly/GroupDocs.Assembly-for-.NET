using System;
using System.IO;
using GroupDocs.Assembly;
using GroupDocs.Assembly.Data;

namespace GroupDocs.Assembly.Examples.CSharp.AdvancedUsage
{
    /// <summary>
    /// Checks a template against a JSON Schema instead of the data. Members declared in the schema can be used even if
    /// they are empty, null or missing in the data, and value types come from the schema. Supported since 26.11.
    /// </summary>
    public static class AssembleFromJsonWithSchema
    {
        public static void Run()
        {
            Console.WriteLine("\n--------------------------------------------------------------------------------------------------------------------");
            Console.WriteLine("[Example Advanced Usage] # AssembleFromJsonWithSchema : Assemble a document from JSON data described by a JSON Schema \n");

            // Customer.json has no payment cards ("Cards": []) and no loyalty data ("Loyalty": null). Without the schema,
            // the template fails on <<[customer.Cards.First().Type]>> even though that branch is not rendered.
            // The schema also keeps "Account": "00042" a string, it is not turned into the number 42.
            JsonDataSource dataSource = new JsonDataSource(
                Path.Combine(Constants.DataSourcesPath, "Customer.json"),
                Path.Combine(Constants.DataSourcesPath, "Customer.schema.json"));

            DocumentAssembler assembler = new DocumentAssembler();
            assembler.AssembleDocument(
                Path.Combine(Constants.TemplatesPath, "Json schema.docx"),
                Path.Combine(Constants.OutputPath, "AssembleFromJsonWithSchema.docx"),
                new DataSourceInfo(dataSource, "customer"));
        }
    }
}
