using System;
using System.IO;
using GroupDocs.Assembly;

namespace GroupDocs.Assembly.Examples.CSharp.AdvancedUsage
{
    /// <summary>
    /// A color of a backColor or chart color tag can be a hex string: "#RRGGBB", "#RGB" or "#AARRGGBB", as well as a
    /// color name or an ARGB integer. Hex strings are supported since 26.11.
    /// </summary>
    public static class SetBackColorFromHexString
    {
        public static void Run()
        {
            Console.WriteLine("\n--------------------------------------------------------------------------------------------------------------------");
            Console.WriteLine("[Example Advanced Usage] # SetBackColorFromHexString : Background colors given as hex strings in data \n");

            OrderStatus[] statuses =
            {
                new OrderStatus { Name = "Paid", Color = "#C6EFCE" },
                new OrderStatus { Name = "Pending", Color = "#FFEB9C" },
                new OrderStatus { Name = "Overdue", Color = "#F00" },
                new OrderStatus { Name = "Cancelled", Color = "LightGray" },
            };

            DocumentAssembler assembler = new DocumentAssembler();
            assembler.AssembleDocument(
                Path.Combine(Constants.TemplatesPath, "Hex color.docx"),
                Path.Combine(Constants.OutputPath, "SetBackColorFromHexString.docx"),
                new DataSourceInfo(statuses, "statuses"));
        }

        public class OrderStatus
        {
            public string Name { get; set; }

            public string Color { get; set; }
        }
    }
}
