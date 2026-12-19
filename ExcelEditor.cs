using ClosedXML.Excel;

namespace ExcelSmart;

public class ExcelEditor : IDisposable
{
    private readonly XLWorkbook _output;
    private readonly IXLWorksheet _sheet;
    
    public ExcelEditor(XLWorkbook source, int sheetNumber)
    {
        _output = new XLWorkbook();
        _sheet = source.Worksheet(sheetNumber).CopyTo(_output, "Processed");
    }
    
    public void SetCell(int row, int column, XLCellValue value)
    {
        _sheet.Cell(row, column).Value = value;
    }

    public void SaveAs(string path)
    {
        var folder = Path.GetDirectoryName(path);
        if (!string.IsNullOrEmpty(folder))
        {
            Directory.CreateDirectory(folder);
        }
        _output.SaveAs(path);
    }

    public void Dispose()
    {
        _output.Dispose();
    }
}