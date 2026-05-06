using SubawardList;

namespace Unittest;

public class SubawardBudgetParserTests
{
    [Fact]
    public void ReadExample1_ReturnsExpectedSubrecipients()
    {
        var baseDir = AppContext.BaseDirectory;
        var filePath = Path.Combine(baseDir, "Files", "SubawardBudgetExample1.xlsx");

        var parser = new SubawardBudgetParser();

        var entries = parser.ReadFile(filePath);

        var names = entries
            .Select(e => e.RecipientName)
            .Distinct()
            .ToList();

        Assert.Equal(4, names.Count);
        Assert.Contains("Indiana", names);
        Assert.Contains("Mayo", names);
        Assert.Contains("Purdue", names);
        Assert.Contains("Florida", names);
    }
}