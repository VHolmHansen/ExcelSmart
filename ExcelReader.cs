using ClosedXML.Excel;
using System.Collections.Generic;

namespace ExcelSmart;
public class ExcelReader
{
    // tablelocation type:
    private record TableLocation(
        int? HeaderRow,
        int FirstDataRow,
        int LastDataRow,
        int FirstColumn,
        int LastColumn);
    // column info
    public record ColumnInfo(int Column, XLDataType MainType, bool IsMixed, int EmptyCount);
    
    // generally we require that these tables have at least three columns
    private const int MinFilledCells = 3;
    private const int RowsToConfirm = 3;
    
    // it needs access to the workbook, such that it can find information about it later
    // readonly protects the pointer of the object, not the object itself
    private TableLocation _tableLocation;
    private readonly IXLWorksheet _sheet;
    private readonly Dictionary<string, int> _columnsByHeader =
        new(StringComparer.OrdinalIgnoreCase);
    // all the infos of each column
    private readonly Dictionary<int, ColumnInfo> _columnInfo = new();

    public ExcelReader(XLWorkbook workbook, int sheetNumber)
    {
        _sheet = workbook.Worksheet(sheetNumber);
        _tableLocation = FindTable(sheetNumber) ?? throw new InvalidOperationException($"No table found on sheet {sheetNumber}.");
        BuildHeaderMap();
        BuildColumnInfo();
    }
    public int GetColumn(string header)
    {
        if (_columnsByHeader.TryGetValue(header.Trim(), out int column))
        {
            return column;
        }
        throw new KeyNotFoundException($"No column with header '{header}'.");
    }
    
    public ColumnInfo GetColumnInfo(int column) => _columnInfo[column];

    public ColumnInfo GetColumnInfo(string header) => GetColumnInfo(GetColumn(header));
    
    private void BuildHeaderMap()
    {
        if (_tableLocation.HeaderRow is null)
        {
            return;   // GetHeader() would throw without a header
        }

        List<string> header = GetHeader();

        for (int i = 0; i < header.Count; i++)
        {
            if (header[i].Length == 0)
            {
                continue;
            }
            _columnsByHeader.TryAdd(header[i], GetFirstColumn() + i);
        }
    }
    
    public int GetStartRow()
    {
        return _tableLocation.FirstDataRow;
    }
    public int GetLastRow()
    {
        return _tableLocation.LastDataRow;
    }

    public int GetFirstColumn()
    {
        return _tableLocation.FirstColumn;
    }

    public int GetLastColumn()
    {
        return _tableLocation.LastColumn;
    }

    public int GetHeaderRow()
    {
        return _tableLocation.HeaderRow
               ?? throw new InvalidOperationException("The table has no header row.");
    }

    public List<string> GetHeader()
    {
        var row = _sheet.Row(GetHeaderRow());
        
        return row.Cells(GetFirstColumn(),  GetLastColumn())
            .Select(cell => cell.GetString().Trim())
            .ToList();
    }
    
    private void BuildColumnInfo()
    {
        for (int col = _tableLocation.FirstColumn; col <= _tableLocation.LastColumn; col++)
        {
            var counts = new Dictionary<XLDataType, int>();
            int empty = 0;

            for (int row = _tableLocation.FirstDataRow; row <= _tableLocation.LastDataRow; row++)
            {
                var cell = _sheet.Cell(row, col);

                if (string.IsNullOrWhiteSpace(cell.GetString()))
                {
                    empty++;
                    continue;
                }

                counts[cell.DataType] = counts.GetValueOrDefault(cell.DataType) + 1;
            }

            XLDataType mainType = counts.Count == 0
                ? XLDataType.Blank
                : counts.MaxBy(pair => pair.Value).Key;

            _columnInfo[col] = new ColumnInfo(col, mainType, counts.Count > 1, empty);
        }
    }
    
    // this for a sheet number return a TableLocation record
    private TableLocation FindTable(int sheetNumber)
    {
        
        int lastRow = _sheet.LastRowUsed()?.RowNumber() ?? 0;
        
        for (int row = 1; row <= lastRow; row++)
        {
            if (!IsTableStart(_sheet, row))
            {
                continue;
            }

            int firstColumn = FindFirstColumn(_sheet, row);
            // checks that the head is just above the first row
            int? headerRow = row > 1 && LooksLikeHeader(_sheet.Row(row - 1)) ? row - 1 : null;
            int lastDataRow = FindLastDataRow(_sheet, row);
            int lastColumn = FindLastColumn(_sheet, headerRow ?? row, lastDataRow);

            return new TableLocation(headerRow, row, lastDataRow, firstColumn, lastColumn);
        }

        return null;
    }
    // This checks if the table start here
    private static bool IsTableStart(IXLWorksheet sheet, int startRow)
    {
        for (int i = 0; i < RowsToConfirm; i++)
        {
            if (!LooksLikeDataRow(sheet.Row(startRow + i)))
            {
                return false;
            }
        }
        return true;
    }
    // checks if something is a datarow, we expect it to always have a date, and some number
    private static bool LooksLikeDataRow(IXLRow row)
    {
        var cells = row.CellsUsed().ToList();

        bool hasDate = cells.Any(c => c.DataType == XLDataType.DateTime);
        bool hasNumber = cells.Any(c => c.DataType == XLDataType.Number);

        return cells.Count >= MinFilledCells && hasDate && hasNumber;
    }
    // checks if something is a header, by checking if it has the prespecified amount of cells
    private static bool LooksLikeHeader(IXLRow row)
    {
        var cells = row.CellsUsed().ToList();
        return cells.Count >= MinFilledCells && cells.All(c => c.DataType == XLDataType.Text);
    }
    // finds the first column based on the startrow
    private static int FindFirstColumn(IXLWorksheet sheet, int startRow)
    {
        int min = int.MaxValue;
        for (int i = 0; i < RowsToConfirm; i++)
        {
            foreach (var cell in sheet.Row(startRow + i).CellsUsed())
            {
                min = Math.Min(min, cell.Address.ColumnNumber);
            }
        }
        return min;
    }
    // find the last row, based on the startrow
    private static int FindLastDataRow(IXLWorksheet sheet, int firstDataRow)
    {
        int row = firstDataRow;
        while (LooksLikeDataRow(sheet.Row(row + 1)))
        {
            row++;
        }
        return row;
    }
    // finds the last column
    private static int FindLastColumn(IXLWorksheet sheet, int fromRow, int toRow)
    {
        int max = 0;
        for (int row = fromRow; row <= toRow; row++)
        {
            var lastCell = sheet.Row(row).LastCellUsed();
            if (lastCell != null)
            {
                max = Math.Max(max, lastCell.Address.ColumnNumber);
            }
        }
        return max;
    }
    
}