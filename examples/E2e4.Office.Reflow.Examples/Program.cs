using System.Globalization;

using E2e4.Office.Reflow.Examples;

//Writes the example documents into a folder: dotnet run --project examples/E2e4.Office.Reflow.Examples [folder]. The folder defaults to
//examples, from the repository root.
string folder = args.Length > 0 ? args[0] : "examples";
Directory.CreateDirectory(folder);

(string Name, Func<byte[]> Create)[] examples =
[
    ("01-annual-report.docx", AnnualReport.Create),
    ("02-user-guide.docx", UserGuide.Create),
    ("03-services-agreement.docx", ServicesAgreement.Create),
    ("04-technical-report.docx", TechnicalReport.Create),
    ("05-newsletter.docx", Newsletter.Create),
    ("06-sales-workbook.xlsx", SalesWorkbook.Create),
];

foreach ((string name, Func<byte[]> create) in examples)
{
    byte[] bytes = create();
    File.WriteAllBytes(Path.Combine(folder, name), bytes);
    Console.WriteLine(string.Format(CultureInfo.InvariantCulture, "Wrote {0} ({1:N0} bytes)", name, bytes.Length));
}
