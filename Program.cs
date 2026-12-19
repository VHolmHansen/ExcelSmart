using ClosedXML.Excel;
using ExcelSmart;

using var workbook = new XLWorkbook("excelSheets/test.xlsx");
var showExcel = new ShowExcel(workbook);

string value = showExcel.PrintCell("A1", 1);
Console.WriteLine(value);

var excelReader = new ExcelReader(workbook, 1);
int headerRow = excelReader.GetHeaderRow();
int firstRow = excelReader.GetStartRow();
int lastRow = excelReader.GetLastRow();
int firstColumn = excelReader.GetFirstColumn();
int lastColumn = excelReader.GetLastColumn();

List<string> header = excelReader.GetHeader();

Console.WriteLine(headerRow);
Console.WriteLine(firstRow);
Console.WriteLine(lastRow);
Console.WriteLine(firstColumn);
Console.WriteLine(lastColumn);
