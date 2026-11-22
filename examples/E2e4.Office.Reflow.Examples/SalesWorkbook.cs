using System.Globalization;

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace E2e4.Office.Reflow.Examples;

/// <summary>
/// 06: a sales workbook. Monthly units by region, a quarterly summary and targets, with formulas within and across sheets (SUM, AVERAGE,
/// ROUND, SUMPRODUCT, INDEX/MATCH, IF). As a generator would write it, every formula is saved with a stale value (0, or empty text), so
/// that only a recalculation makes the numbers right.
/// </summary>
internal static class SalesWorkbook
{
    private static readonly string[] Regions = ["North", "South", "East", "West", "Central"];
    private static readonly int[][] Units =
    [
        [410, 395, 430, 452, 470, 488],
        [380, 362, 371, 390, 405, 398],
        [295, 310, 322, 318, 340, 356],
        [505, 512, 498, 530, 547, 561],
        [220, 236, 241, 250, 262, 270],
    ];
    private static readonly int[] Prices = [42, 44, 39, 41, 46];
    private static readonly int[] Targets = [105000, 104000, 74000, 128000, 66000];

    public static byte[] Create()
    {
        using MemoryStream stream = new();
        using (SpreadsheetDocument book = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            WorkbookPart workbook = book.AddWorkbookPart();
            workbook.Workbook = new Workbook(new Sheets());
            AddSheet(workbook, "Sales", SalesRows());
            AddSheet(workbook, "Summary", SummaryRows());
            AddSheet(workbook, "Targets", TargetRows());
        }
        return stream.ToArray();
    }

    //Units for January to June, then each region's total, average, price and revenue, and a row of totals.
    private static List<List<Cell>> SalesRows()
    {
        List<List<Cell>> rows = [[Text("Region"), Text("Jan"), Text("Feb"), Text("Mar"), Text("Apr"), Text("May"), Text("Jun"),
            Text("Total units"), Text("Monthly average"), Text("Price"), Text("Revenue")]];
        for (int r = 0; r < Regions.Length; r++)
        {
            string row = N(r + 2);
            List<Cell> cells = [Text(Regions[r])];
            cells.AddRange(Units[r].Select(Number));
            cells.Add(Formula("SUM(B" + row + ":G" + row + ")"));
            cells.Add(Formula("ROUND(AVERAGE(B" + row + ":G" + row + "),1)"));
            cells.Add(Number(Prices[r]));
            cells.Add(Formula("H" + row + "*J" + row));
            rows.Add(cells);
        }
        List<Cell> totals = [Text("Total")];
        foreach (string column in new[] { "B", "C", "D", "E", "F", "G", "H" })
        {
            totals.Add(Formula("SUM(" + column + "2:" + column + "6)"));
        }
        totals.AddRange([Text(string.Empty), Text(string.Empty), Formula("SUM(K2:K6)")]);
        rows.Add(totals);
        return rows;
    }

    //Units and revenue for each quarter from the Sales sheet, each quarter's share, the growth, and the best region.
    private static List<List<Cell>> SummaryRows()
    {
        return
        [
            [Text("Half-year summary")],
            [],
            [Text("Quarter"), Text("Units"), Text("Revenue"), Text("Share of revenue (%)")],
            [Text("Q1"), Formula("SUM(Sales!B7:D7)"), Formula("SUMPRODUCT((Sales!B2:B6+Sales!C2:C6+Sales!D2:D6)*Sales!J2:J6)"), Formula("ROUND(C4/C6*100,1)")],
            [Text("Q2"), Formula("SUM(Sales!E7:G7)"), Formula("SUMPRODUCT((Sales!E2:E6+Sales!F2:F6+Sales!G2:G6)*Sales!J2:J6)"), Formula("ROUND(C5/C6*100,1)")],
            [Text("Total"), Formula("B4+B5"), Formula("C4+C5"), Formula("ROUND(C6/Sales!K7*100,1)")],
            [],
            [Text("Growth in revenue, Q2 on Q1 (%)"), Formula("ROUND((C5-C4)/C4*100,1)")],
            [Text("Region with the most revenue"), Formula("INDEX(Sales!A2:A6,MATCH(MAX(Sales!K2:K6),Sales!K2:K6,0))", text: true)],
        ];
    }

    //Each region's revenue against its target, and whether it met it.
    private static List<List<Cell>> TargetRows()
    {
        List<List<Cell>> rows = [[Text("Region"), Text("Target revenue"), Text("Actual revenue"), Text("Variance"), Text("Status")]];
        for (int r = 0; r < Regions.Length; r++)
        {
            string row = N(r + 2);
            rows.Add([Text(Regions[r]), Number(Targets[r]), Formula("Sales!K" + row), Formula("C" + row + "-B" + row),
                Formula("IF(D" + row + ">=0,\"Met\",\"Missed\")", text: true)]);
        }
        rows.Add([Text("Total"), Formula("SUM(B2:B6)"), Formula("Summary!C6"), Formula("C7-B7"), Formula("COUNTIF(E2:E6,\"Met\")&\" of 5 met\"", text: true)]);
        return rows;
    }

    private static void AddSheet(WorkbookPart workbook, string name, List<List<Cell>> rows)
    {
        WorksheetPart part = workbook.AddNewPart<WorksheetPart>();
        SheetData data = new();
        for (int r = 0; r < rows.Count; r++)
        {
            Row row = new() { RowIndex = (uint)(r + 1) };
            for (int c = 0; c < rows[r].Count; c++)
            {
                Cell cell = rows[r][c];
                cell.CellReference = Column(c) + N(r + 1);
                row.Append(cell);
            }
            data.Append(row);
        }
        part.Worksheet = new Worksheet(new SheetFormatProperties { DefaultRowHeight = 15, BaseColumnWidth = 14 }, data);
        Sheets sheets = workbook.Workbook!.Sheets!;
        sheets.Append(new Sheet { Id = workbook.GetIdOfPart(part), SheetId = (uint)(sheets.Count() + 1), Name = name });
    }

    private static Cell Text(string text)
    {
        return new Cell { DataType = CellValues.InlineString, InlineString = new InlineString(new Text(text)) };
    }

    private static Cell Number(int value)
    {
        return new Cell { CellValue = new CellValue(N(value)) };
    }

    //A formula saved with a stale value: 0 for a number, empty for text.
    private static Cell Formula(string formula, bool text = false)
    {
        return text
            ? new Cell { CellFormula = new CellFormula(formula), DataType = CellValues.String, CellValue = new CellValue(string.Empty) }
            : new Cell { CellFormula = new CellFormula(formula), CellValue = new CellValue("0") };
    }

    private static string Column(int index)
    {
        return ((char)('A' + index)).ToString();
    }

    private static string N(int value)
    {
        return value.ToString(CultureInfo.InvariantCulture);
    }
}
