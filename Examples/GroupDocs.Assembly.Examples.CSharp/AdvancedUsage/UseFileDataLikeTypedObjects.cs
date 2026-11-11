using System;
using System.IO;
using System.Text;
using GroupDocs.Assembly;
using GroupDocs.Assembly.Data;

namespace GroupDocs.Assembly.Examples.CSharp.AdvancedUsage
{
    /// <summary>
    /// Templates written for typed objects work on the same data loaded from JSON, XML or CSV. Supported since 26.11:
    /// - members of dates and numbers, which may be missing in a file: o.OrderDate.Month without .Value;
    /// - Booleans in conditions and predicates: o.Paid ? "paid" : "due", Where(x => x.Paid);
    /// - $id/$ref references written by Json.NET with preserved references;
    /// - GroupBy and Distinct over nested objects, which compare by value.
    /// </summary>
    public static class UseFileDataLikeTypedObjects
    {
        public static void Run()
        {
            Console.WriteLine("\n--------------------------------------------------------------------------------------------------------------------");
            Console.WriteLine("[Example Advanced Usage] # UseFileDataLikeTypedObjects : Templates for typed objects over JSON data \n");

            // Customers.json: every order refers to its customer with "$ref", order dates are read as nullable dates.
            DocumentAssembler assembler = new DocumentAssembler();
            assembler.AssembleDocument(
                Path.Combine(Constants.TemplatesPath, "Customer orders.docx"),
                Path.Combine(Constants.OutputPath, "UseFileDataLikeTypedObjects.docx"),
                new DataSourceInfo(new JsonDataSource(Path.Combine(Constants.DataSourcesPath, "Customers.json")), "customers"));

            // Grouping by a nested object and Booleans as conditions, with a text template.
            const string json =
                "{ \"Orders\": [" +
                "{ \"Number\": 1, \"Paid\": true,  \"Customer\": { \"Name\": \"Quayside Bistro\" } }," +
                "{ \"Number\": 2, \"Paid\": false, \"Customer\": { \"Name\": \"Harbor Lane Provisions\" } }," +
                "{ \"Number\": 3, \"Paid\": null,  \"Customer\": { \"Name\": \"Quayside Bistro\" } } ] }";

            const string template =
                "<<foreach [g in ds.Orders.GroupBy(o => o.Customer)]>>" +
                "<<[g.Key.Name]>>: <<[g.Count()]>> order(s), paid: <<[g.Count(o => o.Paid)]>>\r\n" +
                "<<foreach [o in g]>>  #<<[o.Number]>> <<[o.Paid ? \"paid\" : \"due\"]>>\r\n<</foreach>>" +
                "<</foreach>>";

            JsonDataLoadOptions options = new JsonDataLoadOptions();
            options.AlwaysGenerateRootObject = true;

            using (MemoryStream templateStream = new MemoryStream(Encoding.UTF8.GetBytes(template)))
            using (MemoryStream dataStream = new MemoryStream(Encoding.UTF8.GetBytes(json)))
            using (FileStream report = File.Create(Path.Combine(Constants.OutputPath, "UseFileDataLikeTypedObjects.txt")))
            {
                assembler.AssembleDocument(templateStream, report, new DataSourceInfo(new JsonDataSource(dataStream, options), "ds"));
            }

            Console.WriteLine(File.ReadAllText(Path.Combine(Constants.OutputPath, "UseFileDataLikeTypedObjects.txt")));
        }
    }
}
