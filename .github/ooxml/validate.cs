#:package DocumentFormat.OpenXml@3.5.1

using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

// Match each existing error once so new errors in the same workbook still fail CI.
var knownErrors = File.ReadLines(".github/ooxml/known-errors.txt").ToHashSet();
var validator = new OpenXmlValidator();
var checkedFiles = 0;
var failures = 0;
foreach (var path in args)
{
  var name = Path.GetFileName(path);
  // The password examples also write decrypted.xlsx, which the SDK can open.
  if (name == "encrypted.xlsx") continue;

  using var workbook = SpreadsheetDocument.Open(path, false);
  checkedFiles++;
  foreach (var error in validator.Validate(workbook))
  {
    var message = $"{name} {error.Part?.Uri} {error.Path?.XPath}: {error.Description}";
    if (knownErrors.Remove(message))
    {
      Console.WriteLine($"Known: {message}");
      continue;
    }

    Console.Error.WriteLine(message);
    failures++;
  }
}

Console.WriteLine($"Checked {checkedFiles} workbooks, {failures} new OOXML errors.");
return checkedFiles > 0 && failures == 0 ? 0 : 1;
