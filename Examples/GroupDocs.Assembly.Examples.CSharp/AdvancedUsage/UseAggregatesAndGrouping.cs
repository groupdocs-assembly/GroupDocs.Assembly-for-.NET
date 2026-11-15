using System;
using System.IO;
using GroupDocs.Assembly;
using GroupDocs.Assembly.Data;

namespace GroupDocs.Assembly.Examples.CSharp.AdvancedUsage
{
    /// <summary>
    /// Totals, averages, sorting and grouping in a template: Count, Sum, Average, Max, Min, OrderByDescending and GroupBy
    /// over JSON data. A var tag keeps the collection of all orders, so the template computes it once.
    /// </summary>
    public static class UseAggregatesAndGrouping
    {
        public static void Run()
        {
            Console.WriteLine("\n--------------------------------------------------------------------------------------------------------------------");
            Console.WriteLine("[Example Advanced Usage] # UseAggregatesAndGrouping : Totals, sorting and grouping in a template \n");

            string outputPath = Path.Combine(Constants.OutputPath, "UseAggregatesAndGrouping.txt");

            DocumentAssembler assembler = new DocumentAssembler();
            assembler.AssembleDocument(
                Path.Combine(Constants.TemplatesPath, "Aggregates and grouping.txt"),
                outputPath,
                new DataSourceInfo(new JsonDataSource(Path.Combine(Constants.DataSourcesPath, "Customers.json")), "customers"));

            Console.WriteLine(File.ReadAllText(outputPath));
        }
    }
}
