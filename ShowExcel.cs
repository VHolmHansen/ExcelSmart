using ClosedXML.Excel;

namespace ExcelSmart;

public class ShowExcel
{
    
    private readonly XLWorkbook _workbook;
    
    public ShowExcel(XLWorkbook workbook)
    {
        _workbook = workbook;
    }

    public string PrintCell(string cellName, int sheet)
    {
        IXLWorksheet worksheet;
        try
        {
            worksheet = _workbook.Worksheet(sheet);
        }
        catch (ArgumentException e)
        {
            Console.WriteLine($"sheet doesnt exist: {e.Message}");
            return "";
        }
        return PrintCellFromWorkSheet(worksheet, cellName);
    }
    private string PrintCellFromWorkSheet(IXLWorksheet worksheet, string cellName)
    {
        var cell = worksheet.Cell(cellName);
        if (cell.IsEmpty())
        {
            Console.WriteLine($"cell {cellName} is empty");
            return "";
        }
        return worksheet.Cell(cellName).GetString();
    }
    
}