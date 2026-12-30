using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;

// Validate the package and its relationships as well as each XML part.
// This SDK edits files without running Excel or calculating formulas.
var validator = new OpenXmlValidator(FileFormatVersions.Office2019);
void Validate(SpreadsheetDocument document)
{
    var errors = validator.Validate(document).Take(10).Select(error =>
        $"{error.Part?.Uri} {error.Path?.XPath}: {error.Description}").ToArray();
    if (errors.Length != 0) throw new InvalidDataException(string.Join(Environment.NewLine, errors));
}

if (args.Length == 0) throw new ArgumentException("Expected workbook paths");
foreach (var input in args)
{
    Console.WriteLine($"Checking {Path.GetFileName(input)} with Open XML SDK");
    var output = Path.ChangeExtension(input, "sdk.xlsx");
    File.Copy(input, output);
    using (var doc = SpreadsheetDocument.Open(output, true))
    {
        Validate(doc);
        var sheet = doc.WorkbookPart.WorksheetParts.Single().Worksheet;
        var cells = sheet.Descendants<Cell>().ToDictionary(c => c.CellReference.Value);
        if (cells["C1"].CellValue.Text != "3" || cells["D1"].CellFormula.Text != "B1*C1")
            throw new InvalidDataException("Unexpected quantity or formula");
        cells["C1"].CellValue = new CellValue("5");
        cells["D1"].CellValue = new CellValue("62.5");
        sheet.Save();
    }
    using var reopened = SpreadsheetDocument.Open(output, false);
    Validate(reopened);
}
