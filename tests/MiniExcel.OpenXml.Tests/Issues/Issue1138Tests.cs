using System.Xml.Linq;
using ClosedXML.Excel;
using MiniExcelLib.Core.Exceptions;
using MiniExcelLib.OpenXml.Models;
using MiniExcelLib.OpenXml.Tests.Utils;
using MiniExcelLib.Tests.Common.Utils;

namespace MiniExcelLib.OpenXml.Tests.Issues;

// https://github.com/apache/luovell/issues/1138
// https://github.com/apache/luovell/issues/1207
public class Issue1138Tests
{
    private static readonly XNamespace Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    private readonly OpenXmlImporter _excelImporter = MiniExcelV2.Importers.GetOpenXmlImporter();
    private readonly OpenXmlExporter _excelExporter = MiniExcelV2.Exporters.GetOpenXmlExporter();

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ConfigurationOfIssue1207IsAppliedToReader(bool useAsync)
    {
        // The columns of the screenshot in the issue, in that order
        using var table = new DataTable();
        table.Columns.Add("DepartmentName", typeof(string));
        table.Columns.Add("DepartmentFullName", typeof(string));
        table.Columns.Add("Id", typeof(long));
        table.Columns.Add("UserId", typeof(long));
        table.Columns.Add("UserName", typeof(string));
        table.Columns.Add("UserAccount", typeof(string));
        table.Columns.Add("CreatedAt", typeof(DateTime));
        table.Columns.Add("OperateType", typeof(string));
        table.Columns.Add("UserType", typeof(int));
        table.Columns.Add("LogType", typeof(int));
        table.Columns.Add("LogMessage", typeof(string));
        table.Columns.Add("Exception", typeof(string));
        table.Columns.Add("DisplayName", typeof(string));
        table.Rows.Add("Dev", "Dev dept", 1001L, 2001L, "Jack", "jack01", new DateTime(2023, 10, 24, 6, 3, 0), "LoginSuccess", 1, 1, "info: login", null, "Login ok");
        table.Rows.Add("Ops", "Ops dept", 1002L, 2002L, "Rose", "rose02", new DateTime(2023, 10, 25, 7, 0, 0), "SearchUser", 2, 1, "info: search", null, "User list");

        var configuration = new OpenXmlConfiguration
        {
            DynamicColumns =
            [
                new DynamicExcelColumn("UserAccount") { Ignore = true },
                new DynamicExcelColumn("UserName") { Index = 1, Width = 10 },
                new DynamicExcelColumn("CreatedAt") { Index = 0, Format = "yyyy-MM-dd", Width = 15 },
                new DynamicExcelColumn("LogMessage") { Index = 2, Width = 50 }
            ]
        };

        using var path = AutoDeletingPath.Create();
        await ExportReaderAsync(path.FilePath, table, configuration, useAsync);

        Assert.Equal(
            [
                ["A1=CreatedAt", "B1=UserName", "C1=LogMessage", "D1=DepartmentName", "E1=DepartmentFullName", "F1=Id", "G1=UserId", "H1=OperateType", "I1=UserType", "J1=LogType", "K1=Exception", "L1=DisplayName"],
                ["A2=2023-10-24", "B2=Jack", "C2=info: login", "D2=Dev", "E2=Dev dept", "F2=1001", "G2=2001", "H2=LoginSuccess", "I2=1", "J2=1", "K2=", "L2=Login ok"],
                ["A3=2023-10-25", "B3=Rose", "C3=info: search", "D3=Ops", "E3=Ops dept", "F3=1002", "G3=2002", "H3=SearchUser", "I3=2", "J3=1", "K3=", "L3=User list"]
            ],
            ReadCells(path.FilePath));
        Assert.Equal([(1, 15d), (2, 10d), (3, 50d)], ReadWidths(path.FilePath));

        using var dictionaryPath = AutoDeletingPath.Create();
        await ExportDictionariesAsync(dictionaryPath.FilePath, table, configuration, useAsync);
        Assert.Equal(ReadCells(dictionaryPath.FilePath), ReadCells(path.FilePath));
        Assert.Equal(ReadWidths(dictionaryPath.FilePath), ReadWidths(path.FilePath));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ReaderColumnsAreWrittenInTheOrderOfTheirIndex(bool useAsync)
    {
        // The table and the dynamic columns of issue 1138
        using var table = new DataTable();
        table.Columns.Add("id");
        table.Columns.Add("value");
        table.Rows.Add("id1", "value1");

        var configuration = new OpenXmlConfiguration
        {
            DynamicColumns =
            [
                new DynamicExcelColumn("value") { Index = 0, Name = "value" },
                new DynamicExcelColumn("id") { Index = 1, Name = "id" }
            ]
        };

        using var path = AutoDeletingPath.Create();
        await ExportReaderAsync(path.FilePath, table, configuration, useAsync);

        Assert.Equal(
            [
                ["A1=value", "B1=id"],
                ["A2=value1", "B2=id1"]
            ],
            ReadCells(path.FilePath));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ReaderColumnsWithoutIndexFillTheFreePlacesInReaderOrder(bool useAsync)
    {
        using var table = CreateTable("a", "b", "c");
        var configuration = new OpenXmlConfiguration
        {
            DynamicColumns = [new DynamicExcelColumn("c") { Index = 0, Width = 30 }]
        };

        using var path = AutoDeletingPath.Create();
        await ExportReaderAsync(path.FilePath, table, configuration, useAsync);

        Assert.Equal(
            [
                ["A1=c", "B1=a", "C1=b"],
                ["A2=c1", "B2=a1", "C2=b1"],
                ["A3=c2", "B3=a2", "C3=b2"]
            ],
            ReadCells(path.FilePath));
        Assert.Equal([(1, 30d)], ReadWidths(path.FilePath));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task IndexGapLeavesAnEmptyColumnAsItDoesForDictionaries(bool useAsync)
    {
        using var table = CreateTable("a", "b", "c");
        var configuration = new OpenXmlConfiguration
        {
            DynamicColumns = [new DynamicExcelColumn("b") { Index = 3 }]
        };

        using var path = AutoDeletingPath.Create();
        await ExportReaderAsync(path.FilePath, table, configuration, useAsync);

        Assert.Equal(
            [
                ["A1=a", "B1=c", "D1=b"],
                ["A2=a1", "B2=c1", "C2=", "D2=b1"],
                ["A3=a2", "B3=c2", "C3=", "D3=b2"]
            ],
            ReadCells(path.FilePath));

        using var dictionaryPath = AutoDeletingPath.Create();
        await ExportDictionariesAsync(dictionaryPath.FilePath, table, configuration, useAsync);
        Assert.Equal(ReadCells(dictionaryPath.FilePath), ReadCells(path.FilePath));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task IndexFarBeyondTheReaderColumnsKeepsEveryValue(bool useAsync)
    {
        using var table = CreateTable("a", "b");
        var configuration = new OpenXmlConfiguration
        {
            DynamicColumns = [new DynamicExcelColumn("a") { Index = 5 }]
        };

        using var path = AutoDeletingPath.Create();
        await ExportReaderAsync(path.FilePath, table, configuration, useAsync);

        Assert.Equal(
            [
                ["A1=b", "F1=a"],
                ["A2=b1", "B2=", "C2=", "D2=", "E2=", "F2=a1"],
                ["A3=b2", "B3=", "C3=", "D3=", "E3=", "F3=a2"]
            ],
            ReadCells(path.FilePath));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task IgnoredReaderColumnTakesNoPlaceAndNoWidth(bool useAsync)
    {
        using var table = CreateTable("a", "b", "c", "d");
        var configuration = new OpenXmlConfiguration
        {
            DynamicColumns =
            [
                new DynamicExcelColumn("a") { Width = 10 },
                new DynamicExcelColumn("b") { Index = 0, Width = 20, Ignore = true },
                new DynamicExcelColumn("d") { Index = 0, Width = 40 }
            ]
        };

        using var path = AutoDeletingPath.Create();
        await ExportReaderAsync(path.FilePath, table, configuration, useAsync);

        Assert.Equal(
            [
                ["A1=d", "B1=a", "C1=c"],
                ["A2=d1", "B2=a1", "C2=c1"],
                ["A3=d2", "B3=a2", "C3=c2"]
            ],
            ReadCells(path.FilePath));
        Assert.Equal([(1, 40d), (2, 10d)], ReadWidths(path.FilePath));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task IndexedReaderColumnsWithAutoWidthAndFastModeGiveReadableFile(bool useAsync)
    {
        using var table = CreateTable("a", "b", "c");
        var configuration = new OpenXmlConfiguration
        {
            DynamicColumns = [new DynamicExcelColumn("c") { Index = 0 }],
            EnableAutoWidth = true,
            FastMode = true
        };

        using var path = AutoDeletingPath.Create();
        await ExportReaderAsync(path.FilePath, table, configuration, useAsync);

        var rows = _excelImporter.Query(path.FilePath, hasHeaderRow: true).Cast<IDictionary<string, object>>().ToList();
        Assert.Equal(2, rows.Count);
        Assert.Equal(["c", "a", "b"], rows[0].Keys);
        Assert.Equal(["c1", "a1", "b1"], rows[0].Values);
        Assert.Equal(["c2", "a2", "b2"], rows[1].Values);
        Assert.Equal("A1:C3", SheetHelper.GetFirstSheetDimensionRefValue(path.FilePath));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task SameIndexOnTwoReaderColumnsIsRejected(bool useAsync)
    {
        using var table = CreateTable("a", "b", "c");
        var configuration = new OpenXmlConfiguration
        {
            DynamicColumns =
            [
                new DynamicExcelColumn("a") { Index = 1 },
                new DynamicExcelColumn("c") { Index = 1 }
            ]
        };

        using var path = AutoDeletingPath.Create();
        var exception = await Assert.ThrowsAsync<InvalidMappingException>(() => ExportReaderAsync(path.FilePath, table, configuration, useAsync));
        Assert.Contains("Duplicate column index", exception.Message);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ReaderWithoutAnyIndexKeepsTheReaderOrder(bool useAsync)
    {
        using var table = CreateTable("a", "b", "c");
        var configuration = new OpenXmlConfiguration
        {
            DynamicColumns = [new DynamicExcelColumn("c") { Name = "Renamed", Width = 30 }]
        };

        using var path = AutoDeletingPath.Create();
        await ExportReaderAsync(path.FilePath, table, configuration, useAsync);

        Assert.Equal(
            [
                ["A1=a", "B1=b", "C1=Renamed"],
                ["A2=a1", "B2=b1", "C2=c1"],
                ["A3=a2", "B3=b2", "C3=c2"]
            ],
            ReadCells(path.FilePath));
        Assert.Equal([(3, 30d)], ReadWidths(path.FilePath));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task IgnoredReaderColumnWithoutAnyIndexKeepsTheReaderOrder(bool useAsync)
    {
        using var table = CreateTable("a", "b", "c");
        var configuration = new OpenXmlConfiguration
        {
            DynamicColumns = [new DynamicExcelColumn("b") { Ignore = true }]
        };

        using var path = AutoDeletingPath.Create();
        await ExportReaderAsync(path.FilePath, table, configuration, useAsync);

        Assert.Equal(
            [
                ["A1=a", "B1=c"],
                ["A2=a1", "B2=c1"],
                ["A3=a2", "B3=c2"]
            ],
            ReadCells(path.FilePath));
    }

    // Two rows, the value of column x in row n is "xn"
    private static DataTable CreateTable(params string[] columns)
    {
        var table = new DataTable();
        foreach (var column in columns)
        {
            table.Columns.Add(column, typeof(string));
        }

        for (var row = 1; row <= 2; row++)
        {
            table.Rows.Add(columns.Select(column => (object)$"{column}{row}").ToArray());
        }

        return table;
    }

    private async Task ExportReaderAsync(string path, DataTable table, OpenXmlConfiguration configuration, bool useAsync)
    {
        using var reader = table.CreateDataReader();
        await ExportAsync(path, reader, table.Rows.Count, configuration, useAsync);
    }

    private async Task ExportDictionariesAsync(string path, DataTable table, OpenXmlConfiguration configuration, bool useAsync)
    {
        var rows = table.Rows
            .Cast<DataRow>()
            .Select(row => table.Columns.Cast<DataColumn>().ToDictionary(column => column.ColumnName, column => row[column]))
            .ToList();

        await ExportAsync(path, rows, rows.Count, configuration, useAsync);
    }

    private async Task ExportAsync(string path, object value, int expectedRows, OpenXmlConfiguration configuration, bool useAsync)
    {
        var rowsWritten = useAsync
            ? await _excelExporter.ExportAsync(path, value, configuration: configuration)
            : _excelExporter.Export(path, value, configuration: configuration);

        Assert.Equal([expectedRows], rowsWritten);
    }

    private static XDocument LoadSheet(string path) => XDocument.Parse(SheetHelper.GetZipFileContent(path, "xl/worksheets/sheet1.xml"));

    // Lists the cells that are in the xml with their formatted text, so that a value in the wrong column or an extra cell shows up
    private static string[][] ReadCells(string path)
    {
        using var workbook = new XLWorkbook(path);
        var sheet = workbook.Worksheet(1);

        return LoadSheet(path)
            .Descendants(Ns + "row")
            .Select(row => row.Elements(Ns + "c")
                .Select(c => c.Attribute("r")!.Value)
                .Select(r => $"{r}={sheet.Cell(r).GetFormattedString(CultureInfo.InvariantCulture)}")
                .ToArray())
            .ToArray();
    }

    private static (int Column, double Width)[] ReadWidths(string path) => LoadSheet(path)
        .Descendants(Ns + "col")
        .Select(col => (
            (int)col.Attribute("min")!,
            Math.Round((double)col.Attribute("width")! - ExcelColumnWidth.Aptos11Padding, 6)))
        .ToArray();
}
