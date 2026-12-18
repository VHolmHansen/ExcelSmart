using ClosedXML.Excel;
using ExcelSmart;

using var workbook = new XLWorkbook("excelSheets/Kontoudtog.xlsx");
var showExcel = new ShowExcel(workbook);

string value = showExcel.PrintCell("A1", 1);
Console.WriteLine(value);

var excelReader = new ExcelReader(workbook);
int header = excelReader.GetHeaderRow();
int firstRow = excelReader.GetStartRow();
int lastRow = excelReader.GetLastRow();
int firstColumn = excelReader.GetFirstColumn();
int lastColumn = excelReader.GetLastColumn();

Console.WriteLine(header);
Console.WriteLine(firstRow);
Console.WriteLine(lastRow);
Console.WriteLine(firstColumn);
Console.WriteLine(lastColumn);