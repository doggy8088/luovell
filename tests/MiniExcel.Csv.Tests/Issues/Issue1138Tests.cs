namespace MiniExcelLib.Csv.Tests.Issues;

// https://github.com/apache/luovell/issues/1138
public class Issue1138Tests
{
    private readonly CsvExporter _csvExporter = MiniExcelV2.Exporters.GetCsvExporter();

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ReaderColumnsAreWrittenInTheOrderOfTheirIndex(bool useAsync)
    {
        // The table and the configuration of the issue
        using var table = new DataTable();
        table.Columns.Add("id");
        table.Columns.Add("value");
        table.Rows.Add("id1", "value1");

        var configuration = new CsvConfiguration
        {
            DynamicColumns =
            [
                new DynamicExcelColumn("value") { Index = 0, Name = "value" },
                new DynamicExcelColumn("id") { Index = 1, Name = "id" }
            ]
        };

        Assert.Equal("value,id\r\nvalue1,id1\r\n", await ExportReaderAsync(table, configuration, useAsync));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ReaderColumnsWithoutIndexFillTheFreePlacesInReaderOrder(bool useAsync)
    {
        using var table = CreateTable("a", "b", "c");
        var configuration = new CsvConfiguration
        {
            DynamicColumns = [new DynamicExcelColumn("c") { Index = 0 }]
        };

        var csv = await ExportReaderAsync(table, configuration, useAsync);

        Assert.Equal("c,a,b\r\nc1,a1,b1\r\nc2,a2,b2\r\n", csv);
        Assert.Equal(await ExportDictionariesAsync(table, configuration, useAsync), csv);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task IndexGapLeavesAnEmptyColumnAsItDoesForDictionaries(bool useAsync)
    {
        using var table = CreateTable("a", "b", "c");
        var configuration = new CsvConfiguration
        {
            DynamicColumns = [new DynamicExcelColumn("b") { Index = 3 }]
        };

        var csv = await ExportReaderAsync(table, configuration, useAsync);

        Assert.Equal("a,c,,b\r\na1,c1,,b1\r\na2,c2,,b2\r\n", csv);
        Assert.Equal(await ExportDictionariesAsync(table, configuration, useAsync), csv);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task IndexFarBeyondTheReaderColumnsKeepsEveryValue(bool useAsync)
    {
        using var table = CreateTable("a", "b");
        var configuration = new CsvConfiguration
        {
            DynamicColumns = [new DynamicExcelColumn("a") { Index = 5 }]
        };

        var csv = await ExportReaderAsync(table, configuration, useAsync);

        Assert.Equal("b,,,,,a\r\nb1,,,,,a1\r\nb2,,,,,a2\r\n", csv);
        Assert.Equal(await ExportDictionariesAsync(table, configuration, useAsync), csv);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task IgnoredReaderColumnTakesNoPlaceInTheOrder(bool useAsync)
    {
        using var table = CreateTable("a", "b", "c", "d");
        var configuration = new CsvConfiguration
        {
            DynamicColumns =
            [
                new DynamicExcelColumn("a") { Index = 3 },
                new DynamicExcelColumn("b") { Index = 0, Ignore = true },
                new DynamicExcelColumn("d") { Index = 0 }
            ]
        };

        // Without the header, it still names the ignored column of a reader
        var csv = await ExportReaderAsync(table, configuration, useAsync, printHeader: false);

        Assert.Equal("d1,c1,,a1\r\nd2,c2,,a2\r\n", csv);
        Assert.Equal(await ExportDictionariesAsync(table, configuration, useAsync, printHeader: false), csv);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task DynamicColumnFirstReaderColumnsFollowTheIndexToo(bool useAsync)
    {
        using var table = CreateTable("a", "b", "c");
        var configuration = new CsvConfiguration
        {
            DynamicColumnFirst = true,
            DynamicColumns =
            [
                new DynamicExcelColumn("a"),
                new DynamicExcelColumn("b") { Index = 0 },
                new DynamicExcelColumn("c")
            ]
        };

        Assert.Equal("b,a,c\r\nb1,a1,c1\r\nb2,a2,c2\r\n", await ExportReaderAsync(table, configuration, useAsync));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task SameIndexOnTwoReaderColumnsIsRejected(bool useAsync)
    {
        using var table = CreateTable("a", "b", "c");
        var configuration = new CsvConfiguration
        {
            DynamicColumns =
            [
                new DynamicExcelColumn("a") { Index = 1 },
                new DynamicExcelColumn("c") { Index = 1 }
            ]
        };

        var exception = await Assert.ThrowsAsync<InvalidMappingException>(() => ExportReaderAsync(table, configuration, useAsync));
        Assert.Contains("Duplicate column index", exception.Message);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ReaderWithoutAnyIndexKeepsTheReaderOrder(bool useAsync)
    {
        using var table = CreateTable("a", "b", "c");
        var configuration = new CsvConfiguration
        {
            DynamicColumns = [new DynamicExcelColumn("b") { Name = "Renamed" }]
        };

        Assert.Equal("a,b,c\r\na1,b1,c1\r\na2,b2,c2\r\n", await ExportReaderAsync(table, new CsvConfiguration(), useAsync));
        Assert.Equal("a,Renamed,c\r\na1,b1,c1\r\na2,b2,c2\r\n", await ExportReaderAsync(table, configuration, useAsync));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task IgnoredReaderColumnWithoutAnyIndexKeepsTheReaderOrder(bool useAsync)
    {
        using var table = CreateTable("a", "b", "c");
        var configuration = new CsvConfiguration
        {
            DynamicColumns = [new DynamicExcelColumn("b") { Ignore = true }]
        };

        // Without the header, it still names the ignored column of a reader
        Assert.Equal("a1,c1\r\na2,c2\r\n", await ExportReaderAsync(table, configuration, useAsync, printHeader: false));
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

    private async Task<string> ExportReaderAsync(DataTable table, CsvConfiguration configuration, bool useAsync, bool printHeader = true)
    {
        using var reader = table.CreateDataReader();
        return await ExportAsync(reader, table.Rows.Count, configuration, useAsync, printHeader);
    }

    private async Task<string> ExportDictionariesAsync(DataTable table, CsvConfiguration configuration, bool useAsync, bool printHeader = true)
    {
        var rows = table.Rows
            .Cast<DataRow>()
            .Select(row => table.Columns.Cast<DataColumn>().ToDictionary(column => column.ColumnName, column => row[column]))
            .ToList();

        return await ExportAsync(rows, rows.Count, configuration, useAsync, printHeader);
    }

    private async Task<string> ExportAsync(object value, int expectedRows, CsvConfiguration configuration, bool useAsync, bool printHeader)
    {
        using var path = AutoDeletingPath.Create(ExcelType.Csv);

        var rowsWritten = useAsync
            ? await _csvExporter.ExportAsync(path.FilePath, value, printHeader, configuration: configuration)
            : _csvExporter.Export(path.FilePath, value, printHeader, configuration: configuration);

        Assert.Equal(expectedRows, rowsWritten);
        return await File.ReadAllTextAsync(path.FilePath);
    }
}
