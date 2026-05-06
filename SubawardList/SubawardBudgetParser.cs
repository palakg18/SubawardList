using ClosedXML.Excel;
using SubawardList;

public sealed class SubawardBudgetParser
{
    public IReadOnlyList<SubawardEntry> ReadFolder(string folderPath)
    {
        if (!Directory.Exists(folderPath))
        {
            throw new DirectoryNotFoundException($"Folder not found: {folderPath}");
        }

        return Directory
            .EnumerateFiles(folderPath, "*.xlsx")
            .Where(file => !Path.GetFileName(file).StartsWith("~$"))
            .OrderBy(Path.GetFileName)
            .SelectMany(ReadFile)
            .ToList();
    }

    public IReadOnlyList<SubawardEntry> ReadFile(string filePath)
    {
        using var workbook = new XLWorkbook(filePath);
        var worksheet = workbook.Worksheets.First();
        var usedRange = worksheet.RangeUsed();

        if (usedRange is null)
        {
            return Array.Empty<SubawardEntry>();
        }

        var totalColumns = FindTotalColumns(worksheet, usedRange);
        var results = new List<SubawardEntry>();

        foreach (var row in usedRange.Rows())
        {
            var labelCell = row.Cells().FirstOrDefault(c =>
                c.GetString().Trim().StartsWith("Subaward:", StringComparison.OrdinalIgnoreCase));

            if (labelCell is null)
            {
                continue;
            }

            var recipientName = GetRecipientName(labelCell);

            if (string.IsNullOrWhiteSpace(recipientName))
            {
                continue;
            }

            var amount = SumAmountColumns(worksheet, row.RowNumber(), totalColumns);

            var nextRow = worksheet.Row(row.RowNumber() + 1);
            var nextLabel = nextRow.Cell(labelCell.Address.ColumnNumber).GetString().Trim();

            if (nextLabel.StartsWith("Exempt Subaward Costs", StringComparison.OrdinalIgnoreCase))
            {
                amount += SumAmountColumns(worksheet, nextRow.RowNumber(), totalColumns);
            }

            results.Add(new SubawardEntry(
                Path.GetFileName(filePath),
                recipientName,
                amount));
        }

        return results;
    }

    private static string GetRecipientName(IXLCell labelCell)
    {
        var labelText = labelCell.GetString().Trim();
        var parts = labelText.Split(':', 2);

        if (parts.Length == 2 && !string.IsNullOrWhiteSpace(parts[1]))
        {
            return parts[1].Trim();
        }

        return labelCell.WorksheetRow()
            .Cell(labelCell.Address.ColumnNumber + 1)
            .GetString()
            .Trim();
    }

    private static List<int> FindTotalColumns(IXLWorksheet worksheet, IXLRange usedRange)
    {
        var totalColumns = new List<int>();

        foreach (var cell in usedRange.CellsUsed())
        {
            if (!cell.GetString().Trim().Equals("Total", StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            var column = cell.Address.ColumnNumber;
            var row = cell.Address.RowNumber;

            totalColumns.Add(column);

            var nextColumn = column + 1;

            while (nextColumn <= usedRange.LastColumn().ColumnNumber())
            {
                var subHeader = worksheet.Cell(row + 1, nextColumn).GetString().Trim();

                if (string.IsNullOrWhiteSpace(subHeader))
                {
                    break;
                }

                totalColumns.Add(nextColumn);
                nextColumn++;
            }
        }

        return totalColumns
            .Distinct()
            .OrderBy(c => c)
            .ToList();
    }

    private static decimal SumAmountColumns(
        IXLWorksheet worksheet,
        int rowNumber,
        IReadOnlyList<int> totalColumns)
    {
        decimal amount = 0;

        foreach (var column in totalColumns)
        {
            var cell = worksheet.Cell(rowNumber, column);

            if (cell.TryGetValue<decimal>(out var value))
            {
                amount += value;
            }
        }

        return amount;
    }
}
