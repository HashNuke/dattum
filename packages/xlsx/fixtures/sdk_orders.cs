using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using var doc = SpreadsheetDocument.Create(args[0], SpreadsheetDocumentType.Workbook);
var workbook = doc.AddWorkbookPart();
workbook.Workbook = new Workbook();
var sheet = workbook.AddNewPart<WorksheetPart>("sales");
var formats = workbook.AddNewPart<WorkbookStylesPart>("styles");
formats.Stylesheet = new Stylesheet(
 new Fonts(new Font(new FontSize { Val = 11 }, new FontName { Val = "Calibri" })) { Count = 1 },
 new Fills(new Fill(new PatternFill { PatternType = PatternValues.None }), new Fill(new PatternFill { PatternType = PatternValues.Gray125 })) { Count = 2 },
 new Borders(new Border()) { Count = 1 },
 new CellStyleFormats(new CellFormat { NumberFormatId = 0, FontId = 0, FillId = 0, BorderId = 0 }) { Count = 1 },
 new CellFormats(new CellFormat { NumberFormatId = 0, FontId = 0, FillId = 0, BorderId = 0, FormatId = 0 }, new CellFormat { NumberFormatId = 10, FontId = 0, FillId = 0, BorderId = 0, FormatId = 0, ApplyNumberFormat = true }) { Count = 2 },
 new CellStyles(new CellStyle { Name = "Normal", FormatId = 0, BuiltinId = 0 }) { Count = 1 });
sheet.Worksheet = new Worksheet(new SheetData(new Row(
 new Cell(new InlineString(new Text("Coffee"))) { CellReference = "A1", DataType = CellValues.InlineString },
 new Cell(new CellValue(5)) { CellReference = "B1", DataType = CellValues.Number },
 new Cell(new CellFormula("B1*2"), new CellValue(10)) { CellReference = "C1" },
 // MS-OI29500 §2.1.660 specifies a Boolean cell as 1 or 0.
 new Cell(new CellValue("1")) { CellReference = "D1", DataType = CellValues.Boolean },
 new Cell(new CellValue(0.125)) { CellReference = "E1", StyleIndex = 1 }
 )
{ RowIndex = 1 }));
workbook.Workbook.AppendChild(new Sheets(new Sheet() { Name = "Orders", SheetId = 1, Id = "sales" }));
var errors = new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(doc).ToList();
if (errors.Any()) throw new Exception(errors.First().Description);
Console.WriteLine("Verified synthetic SDK source.");
