namespace SheetSql.ExcelBridge;

public interface IExcelDiscoverySource
{
    IReadOnlyList<DiscoveredWorkbook> Discover();
}

public sealed record DiscoveredWorkbook(
    string InstanceKey,
    string WorkbookKey,
    string Name,
    bool IsReadOnly,
    IReadOnlyList<DiscoveredWorksheet> Worksheets);

public sealed record DiscoveredWorksheet(string WorksheetKey, string Name, string Visibility);

public sealed class ExcelDiscoveryService(StaDispatcher dispatcher, IExcelDiscoverySource source)
{
    private readonly Dictionary<string, string> _instanceIds = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _workbookIds = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _worksheetIds = new(StringComparer.Ordinal);

    public async Task<ExcelDiscoveryResult> DiscoverAsync(CancellationToken cancellationToken = default)
    {
        var discovered = await dispatcher.InvokeAsync(source.Discover)
            .WaitAsync(BridgeProtocol.ExcelOperationTimeout, cancellationToken);

        if (discovered.Count > BridgeProtocol.MaxWorkbookChoices
            || discovered.Any(workbook => workbook.Worksheets.Count > BridgeProtocol.MaxWorksheetsPerWorkbook))
        {
            throw new ExcelDiscoveryLimitException();
        }

        var instanceOrder = new Dictionary<string, int>(StringComparer.Ordinal);
        var workbooks = new List<WorkbookChoice>(discovered.Count);
        foreach (var workbook in discovered)
        {
            if (!instanceOrder.TryGetValue(workbook.InstanceKey, out var instanceNumber))
            {
                instanceNumber = instanceOrder.Count + 1;
                instanceOrder.Add(workbook.InstanceKey, instanceNumber);
            }

            var instanceId = OpaqueId(_instanceIds, workbook.InstanceKey);
            var workbookId = OpaqueId(_workbookIds, workbook.WorkbookKey);
            var worksheets = workbook.Worksheets.Select(worksheet => new WorksheetChoice(
                OpaqueId(_worksheetIds, workbook.WorkbookKey + "\n" + worksheet.WorksheetKey),
                worksheet.Name,
                worksheet.Visibility)).ToArray();
            workbooks.Add(new WorkbookChoice(
                workbookId,
                instanceId,
                $"Excel instance {instanceNumber}",
                workbook.Name,
                workbook.IsReadOnly,
                worksheets));
        }

        return new ExcelDiscoveryResult(workbooks.Count == 0 ? "not-running" : "ready", workbooks);
    }

    private static string OpaqueId(Dictionary<string, string> identities, string key)
    {
        lock (identities)
        {
            if (!identities.TryGetValue(key, out var id))
            {
                id = Guid.NewGuid().ToString("N");
                identities.Add(key, id);
            }

            return id;
        }
    }
}

public sealed record ExcelDiscoveryResult(string Status, IReadOnlyList<WorkbookChoice> Workbooks);

public sealed record WorkbookChoice(
    string Id,
    string InstanceId,
    string InstanceLabel,
    string Name,
    bool IsReadOnly,
    IReadOnlyList<WorksheetChoice> Worksheets);

public sealed record WorksheetChoice(string Id, string Name, string Visibility);

public sealed class ExcelDiscoveryLimitException : Exception
{
    public ExcelDiscoveryLimitException()
        : base("Excel discovery exceeded the connector safety limit.")
    {
    }
}
