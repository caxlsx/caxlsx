#:package DocumentFormat.OpenXml@3.5.1

using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

using var workbook = SpreadsheetDocument.Open(args.Single(), false);
var errors = new OpenXmlValidator().Validate(workbook).ToList();
foreach (var error in errors)
{
  Console.Error.WriteLine($"{error.Part?.Uri} {error.Path?.XPath}: {error.Description}");
}

Console.WriteLine($"OOXML validation errors: {errors.Count}");
return errors.Count == 0 ? 0 : 1;
