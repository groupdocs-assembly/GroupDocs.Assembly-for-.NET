using System;
using System.IO;
using GroupDocs.Assembly;

namespace GroupDocs.Assembly.Examples.CSharp.BasicUsage
{
    /// <summary>
    /// Formats values in expression tags: .NET format strings for numbers and dates, and the text switches upper, caps,
    /// firstCap, cardinal, ordinal, ordinalText, roman, alphabetic and hex. Format strings use the current culture.
    /// </summary>
    public static class FormatValues
    {
        public static void Run()
        {
            Console.WriteLine("\n--------------------------------------------------------------------------------------------------------------------");
            Console.WriteLine("[Example Basic Usage] # FormatValues : Format numbers, dates and text in expression tags \n");

            OrderInfo order = new OrderInfo
            {
                Customer = "quayside bistro",
                Date = new DateTime(2026, 11, 13),
                Total = 1234.5m,
                Items = 3,
                Visit = 4,
                Code = 255,
                Note = "deliver to the back door",
            };

            string outputPath = Path.Combine(Constants.OutputPath, "FormatValues.txt");

            DocumentAssembler assembler = new DocumentAssembler();
            assembler.AssembleDocument(
                Path.Combine(Constants.TemplatesPath, "Formatting values.txt"),
                outputPath,
                new DataSourceInfo(order, "order"));

            Console.WriteLine(File.ReadAllText(outputPath));
        }

        public class OrderInfo
        {
            public string Customer { get; set; }

            public DateTime Date { get; set; }

            public decimal Total { get; set; }

            public int Items { get; set; }

            public int Visit { get; set; }

            public int Code { get; set; }

            public string Note { get; set; }
        }
    }
}
