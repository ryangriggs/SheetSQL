namespace SheetSql.ExcelBridge;

public interface IExcelDiscoverySource
{
    IReadOnlyList<DiscoveredWorkbook> Discover();
    DiscoveredWorkbookSnapshot ReadSnapshot(string workbookKey);
}

public sealed record DiscoveredWorkbook(
    string InstanceKey,
    string WorkbookKey,
    string Name,
    bool IsReadOnly,
    IReadOnlyList<DiscoveredWorksheet> Worksheets);

public sealed record DiscoveredWorksheet(string WorksheetKey, string Name, string Visibility);

public sealed record DiscoveredWorkbookSnapshot(
    string WorkbookKey,
    string Name,
    bool IsReadOnly,
    bool Date1904,
    IReadOnlyList<DiscoveredWorksheetSnapshot> Worksheets);

public sealed record DiscoveredWorksheetSnapshot(
    string WorksheetKey,
    string Name,
    string Visibility,
    int StartRow,
    int StartColumn,
    int RowCount,
    int ColumnCount,
    string FormulaMode,
    IReadOnlyList<SnapshotRow> Rows);

public sealed record SnapshotRow(int RowNumber, IReadOnlyList<SnapshotCell> Cells);

public sealed record SnapshotCell(
    int ColumnNumber,
    string Type,
    object? Value,
    string? Formula);

public sealed record WorksheetSnapshot(
    string Id,
    string Name,
    string Visibility,
    int StartRow,
    int StartColumn,
    int RowCount,
    int ColumnCount,
    string FormulaMode,
    IReadOnlyList<SnapshotRow> Rows);

public sealed class ExcelDiscoveryService(StaDispatcher dispatcher, IExcelDiscoverySource source)
{
    private readonly Dictionary<string, string> _instanceIds = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _workbookIds = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _worksheetIds = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _workbookKeysById = new(StringComparer.Ordinal);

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
            lock (_workbookKeysById)
            {
                _workbookKeysById[workbookId] = workbook.WorkbookKey;
            }
            var duplicateWorksheetKeys = DuplicateWorksheetKeys(workbook.Worksheets.Select(worksheet => worksheet.WorksheetKey));
            var worksheets = workbook.Worksheets.Select((worksheet, index) => new WorksheetChoice(
                OpaqueId(_worksheetIds, WorksheetIdentityKey(
                    workbook.WorkbookKey,
                    worksheet.WorksheetKey,
                    index,
                    duplicateWorksheetKeys)),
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

    public async Task<WorkbookSnapshot> ReadSnapshotAsync(
        string workbookId,
        CancellationToken cancellationToken = default)
    {
        string workbookKey;
        lock (_workbookKeysById)
        {
            if (!_workbookKeysById.TryGetValue(workbookId, out workbookKey!))
            {
                throw new ExcelWorkbookNotFoundException();
            }
        }

        var discovered = await dispatcher.InvokeAsync(() => source.ReadSnapshot(workbookKey))
            .WaitAsync(BridgeProtocol.ExcelOperationTimeout, cancellationToken);
        var cellArea = discovered.Worksheets.Sum(sheet => (long)sheet.RowCount * sheet.ColumnCount);
        if (cellArea > BridgeProtocol.MaxSnapshotCells)
        {
            throw new ExcelSnapshotLimitException(cellArea);
        }

        var duplicateWorksheetKeys = DuplicateWorksheetKeys(discovered.Worksheets.Select(sheet => sheet.WorksheetKey));
        var worksheets = discovered.Worksheets.Select((sheet, index) => new WorksheetSnapshot(
            OpaqueId(_worksheetIds, WorksheetIdentityKey(
                discovered.WorkbookKey,
                sheet.WorksheetKey,
                index,
                duplicateWorksheetKeys)),
            sheet.Name,
            sheet.Visibility,
            sheet.StartRow,
            sheet.StartColumn,
            sheet.RowCount,
            sheet.ColumnCount,
            sheet.FormulaMode,
            sheet.Rows)).ToArray();
        return new WorkbookSnapshot(
            workbookId,
            discovered.Name,
            discovered.IsReadOnly,
            discovered.Date1904 ? "1904" : "1900",
            worksheets);
    }

    private static HashSet<string> DuplicateWorksheetKeys(IEnumerable<string> keys) =>
        keys.GroupBy(key => key, StringComparer.Ordinal)
            .Where(group => group.Count() > 1)
            .Select(group => group.Key)
            .ToHashSet(StringComparer.Ordinal);

    private static string WorksheetIdentityKey(
        string workbookKey,
        string worksheetKey,
        int index,
        HashSet<string> duplicateKeys) =>
        workbookKey + "\n" + worksheetKey + (duplicateKeys.Contains(worksheetKey) ? "\nindex:" + index : string.Empty);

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

public sealed record WorkbookSnapshot(
    string WorkbookId,
    string Name,
    bool IsReadOnly,
    string DateSystem,
    IReadOnlyList<WorksheetSnapshot> Worksheets);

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

public sealed class ExcelWorkbookNotFoundException : Exception
{
    public ExcelWorkbookNotFoundException()
        : base("The selected Excel workbook is no longer available.")
    {
    }
}

public sealed class ExcelSnapshotLimitException(long cellCount) : Exception(
    $"The Excel snapshot area contains {cellCount} cells, exceeding the {BridgeProtocol.MaxSnapshotCells} cell safety limit.");
