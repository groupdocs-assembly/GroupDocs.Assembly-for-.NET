using System;
using System.IO;
using GroupDocs.Assembly;

namespace GroupDocs.Assembly.Examples.CSharp.BasicUsage
{
    /// <summary>
    /// Chooses content with if, elseif and else tags, and keeps an intermediate result in a variable declared by a var
    /// tag. Conditions can use LINQ-like methods over collections, such as Any and Count.
    /// </summary>
    public static class UseConditionsAndVariables
    {
        public static void Run()
        {
            Console.WriteLine("\n--------------------------------------------------------------------------------------------------------------------");
            Console.WriteLine("[Example Basic Usage] # UseConditionsAndVariables : Conditional content and variables \n");

            OrderLine[] orders =
            {
                new OrderLine { Number = 1, Price = 450m, Quantity = 3 },
                new OrderLine { Number = 2, Price = 120m, Quantity = 5 },
                new OrderLine { Number = 3, Price = 80m, Quantity = 2 },
            };

            string outputPath = Path.Combine(Constants.OutputPath, "UseConditionsAndVariables.txt");

            // <<var [total = o.Price * o.Quantity]>> computes the total once per order; if, elseif and else choose
            // the delivery terms.
            DocumentAssembler assembler = new DocumentAssembler();
            assembler.AssembleDocument(
                Path.Combine(Constants.TemplatesPath, "Conditional content.txt"),
                outputPath,
                new DataSourceInfo(orders, "orders"));

            Console.WriteLine(File.ReadAllText(outputPath));
        }

        public class OrderLine
        {
            public int Number { get; set; }

            public decimal Price { get; set; }

            public int Quantity { get; set; }
        }
    }
}
