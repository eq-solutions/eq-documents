// Runs Microsoft's own Open XML validator over each .docx / .xlsx given.
// Exit code 0: every file is valid. 1: at least one is not, or won't open.
// A valid file can still look wrong: pages.mjs covers how it looks.
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

if (args.Length == 0)
{
    Console.Error.WriteLine("No files given.");
    return 1;
}
var validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
var bad = 0;
foreach (var file in args)
{
    try
    {
        using OpenXmlPackage package = file.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)
            ? SpreadsheetDocument.Open(file, false)
            : WordprocessingDocument.Open(file, false);
        var errors = validator.Validate(package).ToList();
        Console.WriteLine($"{(errors.Count == 0 ? "ok  " : "FAIL")} {Path.GetFileName(file)}: {errors.Count} errors");
        foreach (var group in errors.GroupBy(e => e.Description).Take(10))
            Console.WriteLine($"       {group.Count()} x {group.Key} [{group.First().Part?.Uri} {group.First().Path?.XPath}]");
        if (errors.Count > 0) bad++;
    }
    catch (Exception e)
    {
        Console.WriteLine($"FAIL {Path.GetFileName(file)}: will not open: {e.Message}");
        bad++;
    }
}
return bad == 0 ? 0 : 1;
