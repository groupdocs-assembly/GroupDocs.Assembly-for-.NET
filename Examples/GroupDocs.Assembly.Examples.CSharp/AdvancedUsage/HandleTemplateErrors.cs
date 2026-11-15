using System;
using System.IO;
using System.Text;
using GroupDocs.Assembly;
using GroupDocs.Assembly.Data;

namespace GroupDocs.Assembly.Examples.CSharp.AdvancedUsage
{
    /// <summary>
    /// How a template error is reported: by default AssembleDocument throws; AllowMissingMembers gives an empty value for
    /// a member missing in data; InlineErrorMessages writes the error into the report and AssembleDocument returns false.
    /// </summary>
    public static class HandleTemplateErrors
    {
        public static void Run()
        {
            Console.WriteLine("\n--------------------------------------------------------------------------------------------------------------------");
            Console.WriteLine("[Example Advanced Usage] # HandleTemplateErrors : Missing members and inline error messages \n");

            // "Missing member.txt" prints customer.Fax, which the data does not have.
            string missingMember = Path.Combine(Constants.TemplatesPath, "Missing member.txt");
            string outputPath = Path.Combine(Constants.OutputPath, "HandleTemplateErrors.txt");

            try
            {
                new DocumentAssembler().AssembleDocument(missingMember, outputPath, new DataSourceInfo(CustomerData(), "customer"));
            }
            catch (InvalidOperationException ex)
            {
                Console.WriteLine("Default options: " + ex.Message);
            }

            DocumentAssembler lenient = new DocumentAssembler { Options = DocumentAssemblyOptions.AllowMissingMembers };
            lenient.AssembleDocument(missingMember, outputPath, new DataSourceInfo(CustomerData(), "customer"));
            Console.WriteLine("AllowMissingMembers:\n" + File.ReadAllText(outputPath));

            // "Syntax error.txt" has a tag without its closing ">>".
            DocumentAssembler inline = new DocumentAssembler { Options = DocumentAssemblyOptions.InlineErrorMessages };
            bool success = inline.AssembleDocument(
                Path.Combine(Constants.TemplatesPath, "Syntax error.txt"),
                outputPath,
                new DataSourceInfo(CustomerData(), "customer"));
            Console.WriteLine($"InlineErrorMessages, success = {success}:\n" + File.ReadAllText(outputPath));
        }

        private static JsonDataSource CustomerData()
        {
            return new JsonDataSource(new MemoryStream(Encoding.UTF8.GetBytes("{ \"Name\": \"Quayside Bistro\", \"Total\": 1234.5 }")));
        }
    }
}
