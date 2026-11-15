using System;
using System.IO;
using GroupDocs.Assembly;
using GroupDocs.Assembly.Data;
using NUnit.Framework;

namespace AssemblyExamples
{
    [TestFixture]
    public class TemplateSyntax : AssemblyExamplesBase
    {
        /// <summary>
        /// Format numbers, dates and text in expression tags: .NET format strings and the switches upper, caps, firstCap,
        /// cardinal, ordinal, ordinalText, roman, alphabetic and hex. Format strings use the current culture.
        /// </summary>
        [Test]
        public void FormatValues()
        {
            //ExStart:FormatValues
            FormattedOrder order = new FormattedOrder
            {
                Customer = "quayside bistro",
                Date = new DateTime(2026, 11, 13),
                Total = 1234.5m,
                Items = 3,
                Visit = 4,
                Code = 255,
                Note = "deliver to the back door",
            };

            DocumentAssembler assembler = new DocumentAssembler();

            assembler.AssembleDocument(TemplatesDir + "Formatting values.txt",
                ArtifactsDir + "TemplateSyntax.FormatValues.txt",
                new DataSourceInfo(order, "order"));
            //ExEnd:FormatValues

            string text = File.ReadAllText(ArtifactsDir + "TemplateSyntax.FormatValues.txt");
            StringAssert.Contains("Customer: QUAYSIDE BISTRO (Quayside Bistro)", text);
            StringAssert.Contains("(Three)", text);
            StringAssert.Contains("Visit: 4th (Fourth), section IV, appendix D", text);
            StringAssert.Contains("Code: 0xFF", text);
            StringAssert.Contains("Note: Deliver to the back door", text);
        }

        /// <summary>
        /// Choose content with if, elseif and else tags, and keep an intermediate result in a variable of a var tag.
        /// </summary>
        [Test]
        public void ConditionsAndVariables()
        {
            //ExStart:ConditionsAndVariables
            OrderLine[] orders =
            {
                new OrderLine { Number = 1, Price = 450m, Quantity = 3 },
                new OrderLine { Number = 2, Price = 120m, Quantity = 5 },
                new OrderLine { Number = 3, Price = 80m, Quantity = 2 },
            };

            DocumentAssembler assembler = new DocumentAssembler();

            assembler.AssembleDocument(TemplatesDir + "Conditional content.txt",
                ArtifactsDir + "TemplateSyntax.ConditionsAndVariables.txt",
                new DataSourceInfo(orders, "orders"));
            //ExEnd:ConditionsAndVariables

            string[] lines = File.ReadAllLines(ArtifactsDir + "TemplateSyntax.ConditionsAndVariables.txt");
            StringAssert.EndsWith(", free delivery", lines[0]);
            StringAssert.EndsWith(", 5% discount", lines[1]);
            StringAssert.EndsWith(", standard delivery", lines[2]);
            Assert.AreEqual("Orders with free delivery: 1.", lines[3]);
        }

        /// <summary>
        /// Totals, averages, sorting and grouping in a template: Count, Sum, Average, Max, Min, OrderByDescending and
        /// GroupBy over JSON data, with an intermediate collection kept in a var tag.
        /// </summary>
        [Test]
        public void AggregatesAndGrouping()
        {
            //ExStart:AggregatesAndGrouping
            DocumentAssembler assembler = new DocumentAssembler();

            assembler.AssembleDocument(TemplatesDir + "Aggregates and grouping.txt",
                ArtifactsDir + "TemplateSyntax.AggregatesAndGrouping.txt",
                new DataSourceInfo(new JsonDataSource(DataSourcesDir + "Customers.json"), "customers"));
            //ExEnd:AggregatesAndGrouping

            string text = File.ReadAllText(ArtifactsDir + "TemplateSyntax.AggregatesAndGrouping.txt");
            StringAssert.Contains("Orders: 5, units sold: 11", text);
            StringAssert.Contains("Ali Ahmed: 3 orders", text);
            StringAssert.Contains("Nexus 5: 3", text);
        }

        /// <summary>
        /// Colors of backColor and chart color tags given as hex strings: "#RRGGBB", "#RGB" or "#AARRGGBB", as well as
        /// color names.
        /// Feature is supported by version 26.11 or greater.
        /// </summary>
        [Test]
        public void BackColorFromHexString()
        {
            //ExStart:BackColorFromHexString
            OrderStatus[] statuses =
            {
                new OrderStatus { Name = "Paid", Color = "#C6EFCE" },
                new OrderStatus { Name = "Pending", Color = "#FFEB9C" },
                new OrderStatus { Name = "Overdue", Color = "#F00" },
                new OrderStatus { Name = "Cancelled", Color = "LightGray" },
            };

            DocumentAssembler assembler = new DocumentAssembler();
            assembler.AssembleDocument(TemplatesDir + "Hex color.docx",
                ArtifactsDir + "TemplateSyntax.BackColorFromHexString.docx",
                new DataSourceInfo(statuses, "statuses"));
            //ExEnd:BackColorFromHexString
        }

        public class OrderStatus
        {
            public string Name { get; set; }

            public string Color { get; set; }
        }

        public class FormattedOrder
        {
            public string Customer { get; set; }

            public DateTime Date { get; set; }

            public decimal Total { get; set; }

            public int Items { get; set; }

            public int Visit { get; set; }

            public int Code { get; set; }

            public string Note { get; set; }
        }

        public class OrderLine
        {
            public int Number { get; set; }

            public decimal Price { get; set; }

            public int Quantity { get; set; }
        }
    }
}
