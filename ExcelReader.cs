using ClosedXML.Excel;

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
    
    
    // generally we require that these tables have at least three columns
    private const int MinFilledCells = 3;
    private const int RowsToConfirm = 3;
    
    // it needs access to the workbook, such that it can find information about it later
    private readonly XLWorkbook _workbook;
    private TableLocation _tableLocation;

    public ExcelReader(XLWorkbook workbook)
    {
        _workbook = workbook;
        _tableLocation = FindTable(1) ?? throw new InvalidOperationException("No table found on sheet 1.");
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
    
    // this for a sheet number return a TableLocation record
    private TableLocation FindTable(int sheetNumber)
    {
        var sheet = _workbook.Worksheet(sheetNumber);
        int lastRow = sheet.LastRowUsed()?.RowNumber() ?? 0;
        
        for (int row = 1; row <= lastRow; row++)
        {
            if (!IsTableStart(sheet, row))
            {
                continue;
            }

            int firstColumn = FindFirstColumn(sheet, row);
            // checks that the head is just above the first row
            int? headerRow = row > 1 && LooksLikeHeader(sheet.Row(row - 1)) ? row - 1 : null;
            int lastDataRow = FindLastDataRow(sheet, row);
            int lastColumn = FindLastColumn(sheet, headerRow ?? row, lastDataRow);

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