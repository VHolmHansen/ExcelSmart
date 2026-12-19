using ClosedXML.Excel;

namespace ExcelSmart;

public class ExcelHandler: IDisposable
{
    private readonly ExcelReader _reader;
    private readonly ExcelEditor _editor;
    
    public ExcelHandler(XLWorkbook workbook, int sheetNumber)
    {
        _reader = new ExcelReader(workbook, sheetNumber);
        _editor = new ExcelEditor(workbook, sheetNumber);
    }
    
    
    
    public void Dispose()
    {
        _editor.Dispose();
    }
    
}