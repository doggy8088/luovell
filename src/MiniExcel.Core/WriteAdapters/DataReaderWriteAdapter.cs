using MiniExcelLib.Core.Exceptions;

namespace MiniExcelLib.Core.WriteAdapters;

internal class DataReaderWriteAdapter(IDataReader reader, MiniExcelBaseConfiguration configuration) : IMiniExcelWriteAdapter
{
    private readonly IDataReader _reader = reader;
    private readonly MiniExcelBaseConfiguration _configuration = configuration;

    // Ordinal in the reader of each mapping that GetColumns returns ahead of the ignored ones, -1 for a gap between indexes.
    // Filled by GetColumns, so that has to be called before GetRows.
    private int[] _ordinals = [];

    public bool TryGetKnownCount(out int count)
    {
        count = 0;
        return false;
    }

    public List<MiniExcelColumnMapping> GetColumns()
    {
        var mappings = new List<MiniExcelColumnMapping?>();
        var ignored = new List<MiniExcelColumnMapping>();
        var ordinals = new Dictionary<MiniExcelColumnMapping, int>();
        var indexes = new HashSet<int>();
        for (var i = 0; i < _reader.FieldCount; i++)
        {
            var columnName = _reader.GetName(i);
            if (!_configuration.DynamicColumnFirst || 
                _configuration.DynamicColumns?.Any(d => string.Equals(d.Key, columnName, StringComparison.OrdinalIgnoreCase)) is true)
            {
                var map = ColumnMappingsProvider.GetColumnMappingFromDynamicConfiguration(columnName, _configuration);
                if (map.ExcelIgnoreColumn)
                {
                    // An ignored column has no place in the output, so its index and width must not claim one
                    map.ExcelColumnIndex = null;
                    map.ExcelColumnWidth = null;
                    ignored.Add(map);
                    continue;
                }

                if (map.ExcelColumnIndex is { } index && !indexes.Add(index))
                    throw new InvalidMappingException($"Duplicate column index in the dynamic columns of the data reader: {index}", null);

                mappings.Add(map);
                ordinals.Add(map, i);
            }
        }

        // Same order as for classes and dictionaries: a column with an index goes there, the others fill the free places in reader order
        var columns = ColumnMappingsProvider.SortMappings(mappings);

        _ordinals = new int[columns.Count];
        for (var i = 0; i < columns.Count; i++)
        {
            _ordinals[i] = columns[i] is { } map ? ordinals[map] : -1;
        }

        // Ignored columns stay in the list, behind all the others, GetRowValues skips them
        columns.AddRange(ignored);
        return columns!;
    }

    public IEnumerable<CellWriteInfo[]> GetRows(List<MiniExcelColumnMapping> mappings, CancellationToken cancellationToken = default)
    {
        while (_reader.Read())
        {
            cancellationToken.ThrowIfCancellationRequested();
            yield return GetRowValues(mappings);
        }
    }

    private CellWriteInfo[] GetRowValues(List<MiniExcelColumnMapping> mappings)
    {
        var column = 1;
        var result = new List<CellWriteInfo>(mappings.Count);
    
        for (int i = 0; i < _reader.FieldCount; i++)
        {
            var map = mappings[i];
            if (map is not { ExcelIgnoreColumn: true })
            {
                result.Add(new CellWriteInfo(GetValue(i), column, map));
                column++;
            }
        }

        // A gap between indexes makes the list longer than the reader has fields, so the loop above can stop before the end.
        // The ignored columns come last, so each entry before them has added one cell and the rest starts at result.Count.
        for (var i = result.Count; i < _ordinals.Length; i++)
        {
            result.Add(new CellWriteInfo(GetValue(i), i + 1, mappings[i]));
        }

        return result.ToArray();
    }

    private object? GetValue(int i) => _ordinals[i] < 0 ? null : _reader.GetValue(_ordinals[i]);
}
