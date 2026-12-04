namespace SheetSql.ExcelBridge;

public interface IExcelDiscoverySource
{
    IReadOnlyList<DiscoveredWorkbook> Discover();
    DiscoveredWorkbookSnapshot ReadSnapshot(
        string workbookKey,
        IReadOnlyList<int> worksheetIndexes,
        bool allowLargeSnapshot,
        IReadOnlyList<SparseWorksheetRead>? sparseWorksheets = null);
    void ApplyChanges(
        string workbookKey,
        int worksheetIndex,
        string expectedWorksheetName,
        IReadOnlyList<ExcelCellChange> changes,
        IReadOnlyList<ExcelCellExpectation> guards,
        TemplateRowsOperation? templateRows = null);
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
    IReadOnlyList<SnapshotRow> Rows,
    int ExcelUsedStartRow = 1,
    int ExcelUsedStartColumn = 1,
    int ExcelUsedRowCount = 0,
    int ExcelUsedColumnCount = 0,
    int WorksheetIndex = 0,
    long ReadCellCount = 0,
    bool Sparse = false);

public sealed record SparseWorksheetRead(
    int WorksheetIndex,
    int HeaderRow,
    int DataStartRow,
    IReadOnlyList<int> DetectorColumns,
    int TemplateRowLimit = 0);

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
    IReadOnlyList<SnapshotRow> Rows,
    int ExcelUsedStartRow,
    int ExcelUsedStartColumn,
    int ExcelUsedRowCount,
    int ExcelUsedColumnCount,
    bool Sparse = false);

public sealed class ExcelDiscoveryService(StaDispatcher dispatcher, IExcelDiscoverySource source)
{
    private readonly Dictionary<string, string> _instanceIds = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _workbookIds = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _worksheetIds = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _workbookKeysById = new(StringComparer.Ordinal);
    private readonly Dictionary<string, WorksheetLocator> _worksheetLocatorsById = new(StringComparer.Ordinal);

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
            var worksheets = workbook.Worksheets.Select((worksheet, index) =>
            {
                var worksheetId = OpaqueId(_worksheetIds, WorksheetIdentityKey(
                    workbook.WorkbookKey,
                    worksheet.WorksheetKey,
                    index,
                    duplicateWorksheetKeys));
                RememberWorksheet(worksheetId, workbookId, workbook.WorkbookKey, index + 1, worksheet.Name);
                return new WorksheetChoice(worksheetId, worksheet.Name, worksheet.Visibility);
            }).ToArray();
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
        IReadOnlyList<string> worksheetIds,
        bool allowLargeSnapshot = false,
        IReadOnlyList<SparseWorksheetRequest>? sparseWorksheets = null,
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

        if (worksheetIds.Count < 1 || worksheetIds.Count > BridgeProtocol.MaxWorksheetsPerWorkbook)
        {
            throw new ExcelWorksheetNotFoundException();
        }

        var requested = new List<(string Id, WorksheetLocator Locator)>(worksheetIds.Count);
        var seen = new HashSet<string>(StringComparer.Ordinal);
        lock (_worksheetLocatorsById)
        {
            foreach (var worksheetId in worksheetIds)
            {
                if (!seen.Add(worksheetId)
                    || !_worksheetLocatorsById.TryGetValue(worksheetId, out var locator)
                    || !string.Equals(locator.WorkbookId, workbookId, StringComparison.Ordinal))
                {
                    throw new ExcelWorksheetNotFoundException();
                }

                requested.Add((worksheetId, locator));
            }
        }

        var indexes = requested.Select(item => item.Locator.WorksheetIndex).ToArray();
        IReadOnlyList<SparseWorksheetRead>? sparseReads = null;
        if (sparseWorksheets is not null)
        {
            if (sparseWorksheets.Count != requested.Count)
            {
                throw new ExcelSnapshotLayoutException("Sparse snapshot settings must be supplied for every requested worksheet.");
            }
            var requestedById = requested.ToDictionary(item => item.Id, StringComparer.Ordinal);
            var seenSparse = new HashSet<string>(StringComparer.Ordinal);
            var reads = new List<SparseWorksheetRead>(sparseWorksheets.Count);
            foreach (var sparse in sparseWorksheets)
            {
                if (string.IsNullOrWhiteSpace(sparse.WorksheetId)
                    || !seenSparse.Add(sparse.WorksheetId)
                    || !requestedById.TryGetValue(sparse.WorksheetId, out var item)
                    || sparse.HeaderRow is < 1 or > 1_048_576
                    || sparse.DataStartRow is < 1 or > 1_048_576
                    || sparse.DetectorColumns is null
                    || sparse.DetectorColumns.Count < 1
                    || sparse.DetectorColumns.Count > 256
                    || sparse.DetectorColumns.Distinct().Count() != sparse.DetectorColumns.Count
                    || sparse.DetectorColumns.Any(column => column is < 1 or > 16_384)
                    || sparse.TemplateRowLimit is < 0 or > 1_048_576)
                {
                    throw new ExcelSnapshotLayoutException("Sparse snapshot settings contain invalid worksheet rows or detector columns.");
                }
                reads.Add(new SparseWorksheetRead(
                    item.Locator.WorksheetIndex,
                    sparse.HeaderRow,
                    sparse.DataStartRow,
                    sparse.DetectorColumns,
                    sparse.TemplateRowLimit));
            }
            sparseReads = reads;
        }
        var discovered = await dispatcher.InvokeAsync(() => source.ReadSnapshot(workbookKey, indexes, allowLargeSnapshot, sparseReads))
            .WaitAsync(BridgeProtocol.ExcelSnapshotTimeout, cancellationToken);
        var cellArea = discovered.Worksheets.Sum(sheet => sheet.ReadCellCount > 0 ? sheet.ReadCellCount : (long)sheet.RowCount * sheet.ColumnCount);
        if (cellArea > BridgeProtocol.MaxSnapshotCells)
        {
            throw new ExcelSnapshotLimitException(cellArea);
        }

        var requestedIdsByIndex = requested.ToDictionary(item => item.Locator.WorksheetIndex, item => item.Id);
        var worksheets = discovered.Worksheets.Select(sheet =>
        {
            if (!requestedIdsByIndex.TryGetValue(sheet.WorksheetIndex, out var worksheetId))
            {
                throw new ExcelWorksheetNotFoundException();
            }
            RememberWorksheet(worksheetId, workbookId, discovered.WorkbookKey, sheet.WorksheetIndex, sheet.Name);
            return new WorksheetSnapshot(
                worksheetId,
                sheet.Name,
                sheet.Visibility,
                sheet.StartRow,
                sheet.StartColumn,
                sheet.RowCount,
                sheet.ColumnCount,
                sheet.FormulaMode,
                sheet.Rows,
                sheet.ExcelUsedStartRow,
                sheet.ExcelUsedStartColumn,
                sheet.ExcelUsedRowCount,
                sheet.ExcelUsedColumnCount,
                sheet.Sparse);
        }).ToArray();
        return new WorkbookSnapshot(
            workbookId,
            discovered.Name,
            discovered.IsReadOnly,
            discovered.Date1904 ? "1904" : "1900",
            worksheets);
    }

    public async Task ApplyChangesAsync(
        string workbookId,
        string worksheetId,
        IReadOnlyList<ExcelCellChange> changes,
        IReadOnlyList<ExcelCellExpectation>? guards = null,
        TemplateRowsOperation? templateRows = null,
        CancellationToken cancellationToken = default)
    {
        guards ??= [];
        if (changes.Count < 1 || changes.Count + guards.Count > BridgeProtocol.MaxWriteCells)
        {
            throw new ExcelWriteValidationException(
                $"An Excel write must contain at least one change and no more than {BridgeProtocol.MaxWriteCells} changed or guarded cells.");
        }

        WorksheetLocator locator;
        lock (_worksheetLocatorsById)
        {
            if (!_worksheetLocatorsById.TryGetValue(worksheetId, out locator!)
                || !string.Equals(locator.WorkbookId, workbookId, StringComparison.Ordinal))
            {
                throw new ExcelWorksheetNotFoundException();
            }
        }

        var coordinates = new HashSet<(int Row, int Column)>();
        foreach (var change in changes)
        {
            if (change.Row is < 1 or > 1_048_576 || change.Column is < 1 or > 16_384)
            {
                throw new ExcelWriteValidationException("An Excel write contains an invalid cell coordinate.");
            }
            if (!coordinates.Add((change.Row, change.Column)))
            {
                throw new ExcelWriteValidationException("An Excel write contains a duplicate cell coordinate.");
            }
            ValidateEnteredCell(change.Expected);
            ValidateEnteredCell(change.Value);
        }
        foreach (var guard in guards)
        {
            if (guard.Row is < 1 or > 1_048_576 || guard.Column is < 1 or > 16_384)
            {
                throw new ExcelWriteValidationException("An Excel write contains an invalid guard coordinate.");
            }
            if (!coordinates.Add((guard.Row, guard.Column)))
            {
                throw new ExcelWriteValidationException("An Excel write contains a duplicate changed or guarded cell coordinate.");
            }
            ValidateEnteredCell(guard.Expected);
        }

        if (templateRows is not null
            && (templateRows.SourceStartRow is < 1 or > 1_048_576
                || templateRows.PatternRowCount is < 1 or > 100
                || templateRows.DestinationStartRow is < 1 or > 1_048_576
                || templateRows.DestinationRowCount is < 1
                || templateRows.PatternOffset < 0
                || templateRows.PatternOffset >= templateRows.PatternRowCount
                || (long)templateRows.SourceStartRow + templateRows.PatternRowCount - 1 > 1_048_576
                || (long)templateRows.DestinationStartRow + templateRows.DestinationRowCount - 1 > 1_048_576
                || !templateRows.Clear && templateRows.DestinationStartRow <= templateRows.SourceStartRow + templateRows.PatternRowCount - 1))
        {
            throw new ExcelWriteValidationException("Template row copy settings are invalid.");
        }

        await dispatcher.InvokeAsync(() =>
        {
            source.ApplyChanges(
                locator.WorkbookKey,
                locator.WorksheetIndex,
                locator.WorksheetName,
                changes,
                guards,
                templateRows);
            return true;
        })
            .WaitAsync(BridgeProtocol.ExcelWriteTimeout, cancellationToken);
    }

    private void RememberWorksheet(
        string worksheetId,
        string workbookId,
        string workbookKey,
        int worksheetIndex,
        string worksheetName)
    {
        lock (_worksheetLocatorsById)
        {
            _worksheetLocatorsById[worksheetId] = new WorksheetLocator(
                workbookId,
                workbookKey,
                worksheetIndex,
                worksheetName);
        }
    }

    private static void ValidateEnteredCell(EnteredCell? cell)
    {
        if (cell is null)
        {
            return;
        }

        var populated = (cell.NumberValue.HasValue ? 1 : 0)
            + (cell.StringValue is not null ? 1 : 0)
            + (cell.BoolValue.HasValue ? 1 : 0)
            + (cell.FormulaValue is not null ? 1 : 0);
        if (populated != 1 || (cell.NumberValue.HasValue && !double.IsFinite(cell.NumberValue.Value)))
        {
            throw new ExcelWriteValidationException("An Excel cell value must contain exactly one supported finite value.");
        }
        if (cell.FormulaValue is not null
            && (!cell.FormulaValue.StartsWith('=') || cell.FormulaValue.Length < 2))
        {
            throw new ExcelWriteValidationException("An Excel formula must begin with '=' and contain an expression.");
        }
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

internal sealed record WorksheetLocator(
    string WorkbookId,
    string WorkbookKey,
    int WorksheetIndex,
    string WorksheetName);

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

public sealed class ExcelWorksheetNotFoundException : Exception
{
    public ExcelWorksheetNotFoundException()
        : base("The selected Excel worksheet is no longer available.")
    {
    }
}

public sealed class ExcelWriteConflictException(int row, int column) : Exception(
    $"Excel cell {ColumnName(column)}{row} changed after the preview.")
{
    private static string ColumnName(int column)
    {
        var name = string.Empty;
        for (var value = column; value > 0; value = (value - 1) / 26)
        {
            name = (char)('A' + ((value - 1) % 26)) + name;
        }
        return name;
    }
}

public sealed class ExcelWriteValidationException(string message) : Exception(message);

public sealed class ExcelReadOnlyException : Exception
{
    public ExcelReadOnlyException()
        : base("The selected Excel workbook is read-only.")
    {
    }
}

public sealed class ExcelSnapshotLimitException(
    long cellCount,
    int? rowCount = null,
    int? columnCount = null) : Exception(
    rowCount.HasValue && columnCount.HasValue
        ? $"The Excel content rectangle is {rowCount.Value} rows by {columnCount.Value} columns ({cellCount} cells), exceeding the {BridgeProtocol.MaxSnapshotCells} cell safety limit."
        : $"The Excel snapshot area contains {cellCount} cells, exceeding the {BridgeProtocol.MaxSnapshotCells} cell safety limit.");

public sealed class ExcelSnapshotConfirmationRequiredException : Exception
{
    public ExcelSnapshotConfirmationRequiredException(string worksheetName, long cellCount) : base(
        $"The requested sparse read of worksheet '{worksheetName}' requires {cellCount} cells, exceeding the recommended maximum of {BridgeProtocol.RecommendedSnapshotCells} cells. Loading it may reduce performance.")
    {
    }

    public ExcelSnapshotConfirmationRequiredException(
        string worksheetName,
        long cellCount,
        int rowCount,
        int columnCount) : base(
        $"The requested worksheet '{worksheetName}' has a {rowCount} by {columnCount} content rectangle ({cellCount} cells), exceeding the recommended maximum of {BridgeProtocol.RecommendedSnapshotCells} cells. Loading it may reduce performance.")
    {
    }

    public ExcelSnapshotConfirmationRequiredException(long cellCount, int worksheetCount) : base(
        $"The {worksheetCount} requested worksheets contain {cellCount} cells across their content rectangles, exceeding the recommended maximum of {BridgeProtocol.RecommendedSnapshotCells} cells. Loading them may reduce performance.")
    {
    }
}

public sealed class ExcelSnapshotLayoutException(string message) : Exception(message);
