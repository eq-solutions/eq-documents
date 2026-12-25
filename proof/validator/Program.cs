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
// Two faults exceljs 4.4.0 writes into every workbook, whatever the kit does: a font's parts in
// the wrong order, and one attribute too many on a picture's anchor. Only these are let through.
static bool IsKnownExceljsFault(ValidationErrorInfo e)
{
    var path = e.Path?.XPath ?? "";
    return (path.Contains("/x:fonts[1]/x:font[") && e.Description.Contains("unexpected child element") && e.Description.Contains("spreadsheetml/2006/main:sz'"))
        || (path.EndsWith("/xdr:oneCellAnchor[1]") && e.Description.Contains("'editAs' attribute is not declared"));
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
        var all = validator.Validate(package).ToList();
        var errors = package is SpreadsheetDocument ? all.Where(e => !IsKnownExceljsFault(e)).ToList() : all;
        var known = all.Count - errors.Count;
        Console.WriteLine($"{(errors.Count == 0 ? "ok  " : "FAIL")} {Path.GetFileName(file)}: {errors.Count} errors{(known > 0 ? $" ({known} known exceljs faults ignored)" : "")}");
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
