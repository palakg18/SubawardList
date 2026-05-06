var baseDirectory = AppContext.BaseDirectory;
var filesFolder = Path.Combine(baseDirectory, "Files");

Console.WriteLine("Subaward List");
Console.WriteLine(new string('=', 60));
Console.WriteLine($"Reading Excel files from: {filesFolder}");
Console.WriteLine();

if (!Directory.Exists(filesFolder))
{
    Console.WriteLine("The Files folder was not found.");
    return;
}

var parser = new SubawardBudgetParser();
var entries = parser.ReadFolder(filesFolder);

if (entries.Count == 0)
{
    Console.WriteLine("No subaward entries were found.");
    return;
}

foreach (var fileGroup in entries
             .GroupBy(e => e.FileName)
             .OrderBy(g => g.Key))
{
    Console.WriteLine(fileGroup.Key);
    Console.WriteLine(new string('-', fileGroup.Key.Length));

    foreach (var entry in fileGroup.OrderBy(e => e.RecipientName))
    {
        Console.WriteLine($"  - {entry.RecipientName}");
    }

    Console.WriteLine();
}

Console.WriteLine("Distinct Subrecipients and Total Subaward Amounts");
Console.WriteLine(new string('=', 60));

foreach (var group in entries
             .GroupBy(e => e.RecipientName, StringComparer.OrdinalIgnoreCase)
             .OrderBy(g => g.Key))
{
    var total = group.Sum(e => e.Amount);
    Console.WriteLine($"{group.Key,-20} {total,15:C0}");
}
