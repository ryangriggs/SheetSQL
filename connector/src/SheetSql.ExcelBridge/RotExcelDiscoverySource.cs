using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

namespace SheetSql.ExcelBridge;

public sealed class RotExcelDiscoverySource : IExcelDiscoverySource
{
    private const uint ObjIdNativeObjectModel = 0xFFFFFFF0;
    private static readonly Guid IidDispatch = new("00020400-0000-0000-C000-000000000046");
    private sealed record CellRangeBlock(int StartRow, int EndRow, int StartColumn, int EndColumn);
    private enum CellWriteKind { Clear, Value, Formula, LiteralFormulaString }

    public IReadOnlyList<DiscoveredWorkbook> Discover()
    {
        Marshal.ThrowExceptionForHR(GetRunningObjectTable(0, out var runningObjects));
        Marshal.ThrowExceptionForHR(CreateBindCtx(0, out var bindContext));
        runningObjects.EnumRunning(out var monikerEnumerator);
        var found = new Dictionary<string, DiscoveredWorkbook>(StringComparer.Ordinal);

        try
        {
            var monikers = new IMoniker[1];
            while (monikerEnumerator.Next(1, monikers, IntPtr.Zero) == 0)
            {
                var moniker = monikers[0];
                object? candidate = null;
                try
                {
                    moniker.GetDisplayName(bindContext, null, out var displayName);
                    if (!LooksLikeExcel(displayName))
                    {
                        continue;
                    }

                    runningObjects.GetObject(moniker, out candidate);
                    DiscoverCandidate(candidate, found);
                }
                catch (COMException)
                {
                    // A workbook can close or Excel can become busy during enumeration.
                }
                catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
                {
                    // The ROT contains many non-Excel automation objects.
                }
                finally
                {
                    Release(candidate);
                    Release(moniker);
                    monikers[0] = null!;
                }
            }
        }
        finally
        {
            Release(monikerEnumerator);
            Release(bindContext);
            Release(runningObjects);
        }

        DiscoverExcelWindows(found);

        return found.Values
            .OrderBy(workbook => workbook.InstanceKey, StringComparer.Ordinal)
            .ThenBy(workbook => workbook.Name, StringComparer.OrdinalIgnoreCase)
            .ToArray();
    }

    public DiscoveredWorkbookSnapshot ReadSnapshot(
        string workbookKey,
        IReadOnlyList<int> worksheetIndexes,
        bool allowLargeSnapshot,
        IReadOnlyList<SparseWorksheetRead>? sparseWorksheets = null)
    {
        var separator = workbookKey.IndexOf('\n');
        if (separator <= 0
            || !long.TryParse(
                workbookKey.AsSpan(0, separator),
                System.Globalization.NumberStyles.Integer,
                System.Globalization.CultureInfo.InvariantCulture,
                out var windowValue))
        {
            throw new ExcelWorkbookNotFoundException();
        }

        var windowHandle = new IntPtr(windowValue);
        var desktopHandle = FindWindowEx(windowHandle, IntPtr.Zero, "XLDESK", null);
        var worksheetHandle = desktopHandle == IntPtr.Zero
            ? IntPtr.Zero
            : FindWindowEx(desktopHandle, IntPtr.Zero, "EXCEL7", null);
        var automationHandle = worksheetHandle == IntPtr.Zero ? windowHandle : worksheetHandle;
        var interfaceId = IidDispatch;
        if (AccessibleObjectFromWindow(automationHandle, ObjIdNativeObjectModel, ref interfaceId, out var nativeObject) < 0)
        {
            throw new ExcelWorkbookNotFoundException();
        }

        try
        {
            var snapshot = ReadSnapshotCandidate(nativeObject, workbookKey, worksheetIndexes, allowLargeSnapshot, sparseWorksheets);
            return snapshot ?? throw new ExcelWorkbookNotFoundException();
        }
        finally
        {
            Release(nativeObject);
        }
    }

    public void ApplyChanges(
        string workbookKey,
        int worksheetIndex,
        string expectedWorksheetName,
        IReadOnlyList<ExcelCellChange> changes,
        IReadOnlyList<ExcelCellExpectation> guards,
        TemplateRowsOperation? templateRows = null)
    {
        var separator = workbookKey.IndexOf('\n');
        if (separator <= 0
            || !long.TryParse(
                workbookKey.AsSpan(0, separator),
                System.Globalization.NumberStyles.Integer,
                System.Globalization.CultureInfo.InvariantCulture,
                out var windowValue))
        {
            throw new ExcelWorkbookNotFoundException();
        }

        var windowHandle = new IntPtr(windowValue);
        var desktopHandle = FindWindowEx(windowHandle, IntPtr.Zero, "XLDESK", null);
        var worksheetHandle = desktopHandle == IntPtr.Zero
            ? IntPtr.Zero
            : FindWindowEx(desktopHandle, IntPtr.Zero, "EXCEL7", null);
        var automationHandle = worksheetHandle == IntPtr.Zero ? windowHandle : worksheetHandle;
        var interfaceId = IidDispatch;
        if (AccessibleObjectFromWindow(automationHandle, ObjIdNativeObjectModel, ref interfaceId, out var nativeObject) < 0)
        {
            throw new ExcelWorkbookNotFoundException();
        }

        try
        {
            if (!ApplyChangesCandidate(
                nativeObject,
                workbookKey,
                worksheetIndex,
                expectedWorksheetName,
                changes,
                guards,
                templateRows))
            {
                throw new ExcelWorkbookNotFoundException();
            }
        }
        finally
        {
            Release(nativeObject);
        }
    }

    private static bool ApplyChangesCandidate(
        object candidate,
        string workbookKey,
        int worksheetIndex,
        string expectedWorksheetName,
        IReadOnlyList<ExcelCellChange> changes,
        IReadOnlyList<ExcelCellExpectation> guards,
        TemplateRowsOperation? templateRows)
    {
        dynamic value = candidate;
        object? applicationObject = null;
        object? workbooksObject = null;
        try
        {
            try
            {
                workbooksObject = value.Workbooks;
            }
            catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
            {
                applicationObject = value.Application;
                dynamic application = applicationObject;
                workbooksObject = application.Workbooks;
            }

            dynamic workbooks = workbooksObject;
            var count = Convert.ToInt32(workbooks.Count, System.Globalization.CultureInfo.InvariantCulture);
            for (var index = 1; index <= count; index++)
            {
                object? workbookObject = null;
                object? workbookApplicationObject = null;
                try
                {
                    workbookObject = workbooks.Item(index);
                    dynamic workbook = workbookObject;
                    workbookApplicationObject = workbook.Application;
                    dynamic workbookApplication = workbookApplicationObject;
                    var handle = Convert.ToInt64(workbookApplication.Hwnd, System.Globalization.CultureInfo.InvariantCulture);
                    var fullName = Convert.ToString(workbook.FullName, System.Globalization.CultureInfo.InvariantCulture)
                        ?? Convert.ToString(workbook.Name, System.Globalization.CultureInfo.InvariantCulture)
                        ?? "Workbook";
                    if (handle.ToString(System.Globalization.CultureInfo.InvariantCulture) + "\n" + fullName != workbookKey)
                    {
                        continue;
                    }

                    ApplyWorkbookChanges(
                        workbookObject,
                        worksheetIndex,
                        expectedWorksheetName,
                        changes,
                        guards,
                        templateRows);
                    return true;
                }
                finally
                {
                    Release(workbookApplicationObject);
                    Release(workbookObject);
                }
            }

            return false;
        }
        finally
        {
            Release(workbooksObject);
            Release(applicationObject);
        }
    }

    private static void ApplyWorkbookChanges(
        object workbookObject,
        int worksheetIndex,
        string expectedWorksheetName,
        IReadOnlyList<ExcelCellChange> changes,
        IReadOnlyList<ExcelCellExpectation> guards,
        TemplateRowsOperation? templateRows)
    {
        dynamic workbook = workbookObject;
        if (Convert.ToBoolean(workbook.ReadOnly, System.Globalization.CultureInfo.InvariantCulture))
        {
            throw new ExcelReadOnlyException();
        }

        object? worksheetsObject = null;
        object? worksheetObject = null;
        object? cellsObject = null;
        try
        {
            worksheetsObject = workbook.Worksheets;
            dynamic worksheets = worksheetsObject;
            var count = Convert.ToInt32(worksheets.Count, System.Globalization.CultureInfo.InvariantCulture);
            if (worksheetIndex < 1 || worksheetIndex > count)
            {
                throw new ExcelWorksheetNotFoundException();
            }

            worksheetObject = worksheets.Item(worksheetIndex);
            dynamic worksheet = worksheetObject;
            var name = Convert.ToString(worksheet.Name, System.Globalization.CultureInfo.InvariantCulture) ?? string.Empty;
            if (!string.Equals(name, expectedWorksheetName, StringComparison.Ordinal))
            {
                throw new ExcelWorksheetNotFoundException();
            }

            cellsObject = worksheet.Cells;
            ValidateExpectedRanges(worksheet, cellsObject, changes, guards);
            if (templateRows is { Clear: false }) CopyTemplateRows(worksheet, cellsObject, templateRows);
            WriteChangedRanges(worksheet, cellsObject, changes);
            if (templateRows is { Clear: true }) ClearTemplateRows(worksheet, cellsObject, templateRows);
        }
        finally
        {
            Release(cellsObject);
            Release(worksheetObject);
            Release(worksheetsObject);
        }
    }

    private static void CopyTemplateRows(dynamic worksheet, object cellsObject, TemplateRowsOperation operation)
    {
        dynamic cells = cellsObject;
        var lastColumn = TemplateLastColumn(worksheet);
        var destinationRow = operation.DestinationStartRow;
        var remaining = operation.DestinationRowCount;
        if (operation.PatternOffset > 0)
        {
            var prefix = Math.Min(remaining, operation.PatternRowCount - operation.PatternOffset);
            CopyRows(worksheet, cells, operation.SourceStartRow + operation.PatternOffset, prefix, destinationRow, prefix, lastColumn);
            destinationRow += prefix;
            remaining -= prefix;
        }
        var full = remaining - remaining % operation.PatternRowCount;
        if (full > 0) CopyRows(worksheet, cells, operation.SourceStartRow, operation.PatternRowCount, destinationRow, full, lastColumn);
        var remainder = remaining - full;
        if (remainder > 0) CopyRows(worksheet, cells, operation.SourceStartRow, remainder, destinationRow + full, remainder, lastColumn);
    }

    private static int TemplateLastColumn(dynamic worksheet)
    {
        object? usedRangeObject = null, columnsObject = null;
        try
        {
            usedRangeObject = worksheet.UsedRange;
            dynamic usedRange = usedRangeObject;
            columnsObject = usedRange.Columns;
            dynamic columns = columnsObject;
            var firstColumn = Convert.ToInt32(usedRange.Column, System.Globalization.CultureInfo.InvariantCulture);
            var columnCount = Convert.ToInt32(columns.Count, System.Globalization.CultureInfo.InvariantCulture);
            return Math.Clamp(checked(firstColumn + columnCount - 1), 1, 16_384);
        }
        finally
        {
            ReleaseDistinct(columnsObject, usedRangeObject);
        }
    }

    private static void CopyRows(dynamic worksheet, dynamic cells, int sourceRow, int sourceCount, int destinationRow, int destinationCount, int lastColumn)
    {
        object? sourceFirst = null, sourceLast = null, sourceRange = null, destinationFirst = null, destinationLast = null, destinationRange = null;
        object? seedLast = null, seedRange = null, found = null;
        try
        {
            sourceFirst = cells.Item(sourceRow, 1);
            sourceLast = cells.Item(sourceRow + sourceCount - 1, lastColumn);
            sourceRange = worksheet.Range[sourceFirst, sourceLast];
            destinationFirst = cells.Item(destinationRow, 1);
            destinationLast = cells.Item(destinationRow + destinationCount - 1, lastColumn);
            destinationRange = worksheet.Range[destinationFirst, destinationLast];
            found = FindContentCell(destinationRange, destinationFirst, searchByRows: true, findFirst: true);
            if (found is not null) throw new ExcelWriteConflictException(destinationRow, 1);
            dynamic source = sourceRange;
            if (sourceCount == destinationCount)
            {
                source.Copy(destinationRange);
                return;
            }

            // Excel Range.Copy does not reliably repeat a smaller source into a
            // larger destination. Seed one equal-sized pattern, then ask Excel to
            // repeat it natively, preserving formulas, values, and formatting.
            seedLast = cells.Item(destinationRow + sourceCount - 1, lastColumn);
            seedRange = worksheet.Range[destinationFirst, seedLast];
            source.Copy(seedRange);
            dynamic seed = seedRange;
            seed.AutoFill(destinationRange, 1); // xlFillCopy
        }
        finally
        {
            ReleaseDistinct(found, seedRange, seedLast, destinationRange, destinationLast, destinationFirst, sourceRange, sourceLast, sourceFirst);
        }
    }

    private static void ClearTemplateRows(dynamic worksheet, object cellsObject, TemplateRowsOperation operation)
    {
        dynamic cells = cellsObject;
        object? first = null, last = null, rangeObject = null;
        try
        {
            first = cells.Item(operation.DestinationStartRow, 1);
            last = cells.Item(operation.DestinationStartRow + operation.DestinationRowCount - 1, 16_384);
            rangeObject = worksheet.Range[first, last];
            dynamic range = rangeObject;
            range.Clear();
        }
        finally
        {
            ReleaseDistinct(rangeObject, last, first);
        }
    }

    private static void ValidateExpectedRanges(
        dynamic worksheet,
        object cellsObject,
        IReadOnlyList<ExcelCellChange> changes,
        IReadOnlyList<ExcelCellExpectation> guards)
    {
        var expected = new Dictionary<(int Row, int Column), EnteredCell?>();
        foreach (var guard in guards) expected[(guard.Row, guard.Column)] = guard.Expected;
        foreach (var change in changes) expected[(change.Row, change.Column)] = change.Expected;

        dynamic cells = cellsObject;
        foreach (var block in BuildRangeBlocks(expected.Keys))
        {
            object? firstCellObject = null;
            object? lastCellObject = null;
            object? rangeObject = null;
            try
            {
                firstCellObject = cells.Item(block.StartRow, block.StartColumn);
                lastCellObject = cells.Item(block.EndRow, block.EndColumn);
                rangeObject = worksheet.Range[firstCellObject, lastCellObject];
                dynamic range = rangeObject;
                object? values = range.Value2;
                object? formulas;
                try { formulas = range.Formula2; }
                catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { formulas = range.Formula; }
                catch (COMException) { formulas = range.Formula; }

                var rowCount = block.EndRow - block.StartRow + 1;
                var columnCount = block.EndColumn - block.StartColumn + 1;
                for (var rowOffset = 0; rowOffset < rowCount; rowOffset++)
                for (var columnOffset = 0; columnOffset < columnCount; columnOffset++)
                {
                    var coordinate = (block.StartRow + rowOffset, block.StartColumn + columnOffset);
                    if (!expected.TryGetValue(coordinate, out var expectedValue)) continue;
                    var actual = EnteredCellFromRaw(
                        MatrixValue(formulas, rowOffset, columnOffset, rowCount, columnCount),
                        MatrixValue(values, rowOffset, columnOffset, rowCount, columnCount));
                    if (!Equals(actual, expectedValue))
                    {
                        throw new ExcelWriteConflictException(coordinate.Item1, coordinate.Item2);
                    }
                }
            }
            finally
            {
                ReleaseDistinct(rangeObject, lastCellObject, firstCellObject);
            }
        }
    }

    private static void WriteChangedRanges(
        dynamic worksheet,
        object cellsObject,
        IReadOnlyList<ExcelCellChange> changes)
    {
        dynamic cells = cellsObject;
        foreach (var kindGroup in changes.GroupBy(change => WriteKind(change.Value)))
        {
            var byCoordinate = kindGroup.ToDictionary(change => (change.Row, change.Column));
            foreach (var block in BuildRangeBlocks(byCoordinate.Keys))
            {
                object? firstCellObject = null;
                object? lastCellObject = null;
                object? rangeObject = null;
                try
                {
                    firstCellObject = cells.Item(block.StartRow, block.StartColumn);
                    lastCellObject = cells.Item(block.EndRow, block.EndColumn);
                    rangeObject = worksheet.Range[firstCellObject, lastCellObject];
                    dynamic range = rangeObject;
                    if (kindGroup.Key == CellWriteKind.Clear)
                    {
                        range.ClearContents();
                        continue;
                    }

                    var rowCount = block.EndRow - block.StartRow + 1;
                    var columnCount = block.EndColumn - block.StartColumn + 1;
                    object assigned;
                    if (rowCount == 1 && columnCount == 1)
                    {
                        assigned = WriteValue(byCoordinate[(block.StartRow, block.StartColumn)].Value, kindGroup.Key)!;
                    }
                    else
                    {
                        var matrix = Array.CreateInstance(typeof(object), [rowCount, columnCount], [1, 1]);
                        for (var rowOffset = 0; rowOffset < rowCount; rowOffset++)
                        for (var columnOffset = 0; columnOffset < columnCount; columnOffset++)
                        {
                            var change = byCoordinate[(block.StartRow + rowOffset, block.StartColumn + columnOffset)];
                            matrix.SetValue(WriteValue(change.Value, kindGroup.Key), rowOffset + 1, columnOffset + 1);
                        }
                        assigned = matrix;
                    }

                    if (kindGroup.Key == CellWriteKind.Value) range.Value2 = assigned;
                    else
                    {
                        try { range.Formula2 = assigned; }
                        catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { range.Formula = assigned; }
                        catch (COMException) { range.Formula = assigned; }
                    }
                }
                finally
                {
                    ReleaseDistinct(rangeObject, lastCellObject, firstCellObject);
                }
            }
        }
    }

    private static IReadOnlyList<CellRangeBlock> BuildRangeBlocks(IEnumerable<(int Row, int Column)> coordinates)
    {
        var runs = new List<(int Row, int StartColumn, int EndColumn)>();
        foreach (var rowGroup in coordinates.GroupBy(item => item.Row).OrderBy(group => group.Key))
        {
            var columns = rowGroup.Select(item => item.Column).Order().ToArray();
            for (var index = 0; index < columns.Length;)
            {
                var start = columns[index];
                var end = start;
                while (++index < columns.Length && columns[index] == end + 1) end = columns[index];
                runs.Add((rowGroup.Key, start, end));
            }
        }

        var blocks = new List<CellRangeBlock>();
        foreach (var spanGroup in runs.GroupBy(run => (run.StartColumn, run.EndColumn)))
        {
            var rows = spanGroup.Select(run => run.Row).Order().ToArray();
            for (var index = 0; index < rows.Length;)
            {
                var start = rows[index];
                var end = start;
                while (++index < rows.Length && rows[index] == end + 1) end = rows[index];
                blocks.Add(new CellRangeBlock(start, end, spanGroup.Key.StartColumn, spanGroup.Key.EndColumn));
            }
        }
        return blocks.OrderBy(block => block.StartRow).ThenBy(block => block.StartColumn).ToArray();
    }

    private static CellWriteKind WriteKind(EnteredCell? value) => value switch
    {
        null => CellWriteKind.Clear,
        { FormulaValue: not null } => CellWriteKind.Formula,
        { StringValue: not null } when value.StringValue.StartsWith('=') => CellWriteKind.LiteralFormulaString,
        _ => CellWriteKind.Value
    };

    private static object? WriteValue(EnteredCell? value, CellWriteKind kind) => kind switch
    {
        CellWriteKind.Formula => value!.FormulaValue,
        CellWriteKind.LiteralFormulaString => "'" + value!.StringValue,
        CellWriteKind.Value => value!.NumberValue ?? (object?)value.StringValue ?? value.BoolValue,
        _ => null
    };

    private static EnteredCell? EnteredCellFromRaw(object? formula, object? rawValue)
    {
        var formulaText = FormulaText(formula, rawValue);
        if (formulaText is not null) return new EnteredCell(FormulaValue: formulaText);
        return NormalizeValue(rawValue) switch
        {
            null => null,
            double number => new EnteredCell(NumberValue: number),
            bool boolean => new EnteredCell(BoolValue: boolean),
            string text => new EnteredCell(StringValue: text),
            var other => new EnteredCell(StringValue: Convert.ToString(other, System.Globalization.CultureInfo.InvariantCulture))
        };
    }

    private static EnteredCell? ReadEnteredCell(object cellObject)
    {
        dynamic cell = cellObject;
        object? formula;
        try
        {
            formula = cell.Formula2;
        }
        catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
        {
            formula = cell.Formula;
        }
        catch (COMException)
        {
            formula = cell.Formula;
        }

        object? rawValue = cell.Value2;
        return EnteredCellFromRaw(formula, rawValue);
    }

    private static void WriteEnteredCell(object cellObject, EnteredCell? value)
    {
        dynamic cell = cellObject;
        if (value is null)
        {
            cell.ClearContents();
            return;
        }

        if (value.FormulaValue is not null)
        {
            try
            {
                cell.Formula2 = value.FormulaValue;
            }
            catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
            {
                cell.Formula = value.FormulaValue;
            }
            catch (COMException)
            {
                cell.Formula = value.FormulaValue;
            }
            return;
        }

        if (value.StringValue?.StartsWith('=') == true)
        {
            // Formula is the only explicit formula path. Prefixing an apostrophe
            // makes a leading '=' an entered literal without changing cell format.
            cell.Formula = "'" + value.StringValue;
            return;
        }

        cell.Value2 = value.NumberValue
            ?? (object?)value.StringValue
            ?? value.BoolValue;
    }

    private static DiscoveredWorkbookSnapshot? ReadSnapshotCandidate(
        object candidate,
        string workbookKey,
        IReadOnlyList<int> worksheetIndexes,
        bool allowLargeSnapshot,
        IReadOnlyList<SparseWorksheetRead>? sparseWorksheets)
    {
        dynamic value = candidate;
        object? applicationObject = null;
        object? workbooksObject = null;
        try
        {
            try
            {
                workbooksObject = value.Workbooks;
            }
            catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
            {
                applicationObject = value.Application;
                dynamic application = applicationObject;
                workbooksObject = application.Workbooks;
            }

            dynamic workbooks = workbooksObject;
            var count = Convert.ToInt32(workbooks.Count, System.Globalization.CultureInfo.InvariantCulture);
            for (var index = 1; index <= count; index++)
            {
                object? workbookObject = null;
                try
                {
                    workbookObject = workbooks.Item(index);
                    dynamic workbook = workbookObject;
                    object? workbookApplicationObject = null;
                    try
                    {
                        workbookApplicationObject = workbook.Application;
                        dynamic workbookApplication = workbookApplicationObject;
                        var handle = Convert.ToInt64(workbookApplication.Hwnd, System.Globalization.CultureInfo.InvariantCulture);
                        var fullName = Convert.ToString(workbook.FullName, System.Globalization.CultureInfo.InvariantCulture)
                            ?? Convert.ToString(workbook.Name, System.Globalization.CultureInfo.InvariantCulture)
                            ?? "Workbook";
                        if (handle.ToString(System.Globalization.CultureInfo.InvariantCulture) + "\n" + fullName == workbookKey)
                        {
                            return ReadWorkbookSnapshot(workbookObject, workbookKey, worksheetIndexes, allowLargeSnapshot, sparseWorksheets);
                        }
                    }
                    finally
                    {
                        Release(workbookApplicationObject);
                    }
                }
                finally
                {
                    Release(workbookObject);
                }
            }

            return null;
        }
        finally
        {
            Release(workbooksObject);
            Release(applicationObject);
        }
    }

    private static DiscoveredWorkbookSnapshot ReadWorkbookSnapshot(
        object workbookObject,
        string workbookKey,
        IReadOnlyList<int> worksheetIndexes,
        bool allowLargeSnapshot,
        IReadOnlyList<SparseWorksheetRead>? sparseWorksheets)
    {
        dynamic workbook = workbookObject;
        object? worksheetsObject = null;
        try
        {
            var name = Convert.ToString(workbook.Name, System.Globalization.CultureInfo.InvariantCulture) ?? "Workbook";
            var readOnly = Convert.ToBoolean(workbook.ReadOnly, System.Globalization.CultureInfo.InvariantCulture);
            var date1904 = Convert.ToBoolean(workbook.Date1904, System.Globalization.CultureInfo.InvariantCulture);
            worksheetsObject = workbook.Worksheets;
            dynamic worksheets = worksheetsObject;
            var count = Convert.ToInt32(worksheets.Count, System.Globalization.CultureInfo.InvariantCulture);
            var selected = worksheetIndexes.ToHashSet();
            if (selected.Count != worksheetIndexes.Count || selected.Any(index => index < 1 || index > count))
            {
                throw new ExcelWorksheetNotFoundException();
            }
            var snapshots = new List<DiscoveredWorksheetSnapshot>(count);
            long cellArea = 0;
            for (var index = 1; index <= count; index++)
            {
                if (!selected.Contains(index))
                {
                    continue;
                }
                object? worksheetObject = null;
                try
                {
                    worksheetObject = worksheets.Item(index);
                    var sparse = sparseWorksheets?.SingleOrDefault(item => item.WorksheetIndex == index);
                    var snapshot = ReadWorksheetSnapshot(worksheetObject, index, allowLargeSnapshot, sparse);
                    cellArea += snapshot.ReadCellCount > 0 ? snapshot.ReadCellCount : (long)snapshot.RowCount * snapshot.ColumnCount;
                    if (cellArea > BridgeProtocol.MaxSnapshotCells)
                    {
                        throw new ExcelSnapshotLimitException(cellArea);
                    }
                    if (!allowLargeSnapshot && cellArea > BridgeProtocol.RecommendedSnapshotCells)
                    {
                        throw new ExcelSnapshotConfirmationRequiredException(cellArea, selected.Count);
                    }

                    snapshots.Add(snapshot);
                }
                finally
                {
                    Release(worksheetObject);
                }
            }

            return new DiscoveredWorkbookSnapshot(workbookKey, name, readOnly, date1904, snapshots);
        }
        finally
        {
            Release(worksheetsObject);
        }
    }

    private static DiscoveredWorksheetSnapshot ReadWorksheetSnapshot(
        object worksheetObject,
        int index,
        bool allowLargeSnapshot,
        SparseWorksheetRead? sparse)
    {
        dynamic worksheet = worksheetObject;
        object? usedRangeObject = null;
        object? worksheetCellsObject = null;
        object? firstUsedCellObject = null;
        object? lastUsedCellObject = null;
        object? firstRowCellObject = null;
        object? lastRowCellObject = null;
        object? firstColumnCellObject = null;
        object? lastColumnCellObject = null;
        object? rowsObject = null;
        object? columnsObject = null;
        try
        {
            var name = Convert.ToString(worksheet.Name, System.Globalization.CultureInfo.InvariantCulture) ?? $"Sheet {index}";
            var codeName = Convert.ToString(worksheet.CodeName, System.Globalization.CultureInfo.InvariantCulture) ?? name;
            var visibility = Visibility(Convert.ToInt32(worksheet.Visible, System.Globalization.CultureInfo.InvariantCulture));
            usedRangeObject = worksheet.UsedRange;
            dynamic usedRange = usedRangeObject;
            var startRow = Convert.ToInt32(usedRange.Row, System.Globalization.CultureInfo.InvariantCulture);
            var startColumn = Convert.ToInt32(usedRange.Column, System.Globalization.CultureInfo.InvariantCulture);
            rowsObject = usedRange.Rows;
            columnsObject = usedRange.Columns;
            dynamic rangeRows = rowsObject;
            dynamic rangeColumns = columnsObject;
            var excelUsedRowCount = Convert.ToInt32(rangeRows.Count, System.Globalization.CultureInfo.InvariantCulture);
            var excelUsedColumnCount = Convert.ToInt32(rangeColumns.Count, System.Globalization.CultureInfo.InvariantCulture);
            var excelUsedLastRow = checked(startRow + excelUsedRowCount - 1);
            var excelUsedLastColumn = checked(startColumn + excelUsedColumnCount - 1);

            worksheetCellsObject = worksheet.Cells;
            dynamic worksheetCells = worksheetCellsObject;
            firstUsedCellObject = worksheetCells.Item(startRow, startColumn);
            lastUsedCellObject = worksheetCells.Item(excelUsedLastRow, excelUsedLastColumn);
            firstRowCellObject = FindContentCell(usedRangeObject, lastUsedCellObject, searchByRows: true, findFirst: true);
            if (firstRowCellObject is null)
            {
                return new DiscoveredWorksheetSnapshot(
                    codeName,
                    name,
                    visibility,
                    1,
                    1,
                    0,
                    0,
                    "formula2",
                    Array.Empty<SnapshotRow>(),
                    startRow,
                    startColumn,
                    excelUsedRowCount,
                    excelUsedColumnCount,
                    index);
            }

            lastRowCellObject = FindContentCell(usedRangeObject, firstUsedCellObject, searchByRows: true, findFirst: false);
            firstColumnCellObject = FindContentCell(usedRangeObject, lastUsedCellObject, searchByRows: false, findFirst: true);
            lastColumnCellObject = FindContentCell(usedRangeObject, firstUsedCellObject, searchByRows: false, findFirst: false);
            if (lastRowCellObject is null || firstColumnCellObject is null || lastColumnCellObject is null)
            {
                throw new COMException("Excel returned inconsistent content bounds for the worksheet.");
            }

            startRow = Coordinate(firstRowCellObject, "Row");
            startColumn = Coordinate(firstColumnCellObject, "Column");
            var lastRow = Coordinate(lastRowCellObject, "Row");
            var lastColumn = Coordinate(lastColumnCellObject, "Column");
            var rowCount = checked(lastRow - startRow + 1);
            var columnCount = checked(lastColumn - startColumn + 1);
            string formulaMode;
            IReadOnlyList<SnapshotRow> rows;
            long readCellCount;
            if (sparse is null)
            {
                readCellCount = (long)rowCount * columnCount;
                ValidateSnapshotSize(name, readCellCount, rowCount, columnCount, allowLargeSnapshot);
                rows = ReadWorksheetRows(
                    worksheetObject,
                    worksheetCellsObject,
                    startRow,
                    startColumn,
                    rowCount,
                    columnCount,
                    out formulaMode);
            }
            else
            {
                rows = ReadSparseWorksheetRows(
                    worksheetObject,
                    worksheetCellsObject,
                    name,
                    startRow,
                    startColumn,
                    rowCount,
                    columnCount,
                    sparse,
                    allowLargeSnapshot,
                    out formulaMode,
                    out readCellCount);
            }

            return new DiscoveredWorksheetSnapshot(
                codeName,
                name,
                visibility,
                startRow,
                startColumn,
                rowCount,
                columnCount,
                formulaMode,
                rows,
                Convert.ToInt32(usedRange.Row, System.Globalization.CultureInfo.InvariantCulture),
                Convert.ToInt32(usedRange.Column, System.Globalization.CultureInfo.InvariantCulture),
                excelUsedRowCount,
                excelUsedColumnCount,
                index,
                readCellCount,
                sparse is not null);
        }
        finally
        {
            ReleaseDistinct(
                lastColumnCellObject,
                firstColumnCellObject,
                lastRowCellObject,
                firstRowCellObject,
                lastUsedCellObject,
                firstUsedCellObject,
                columnsObject,
                rowsObject,
                worksheetCellsObject,
                usedRangeObject);
        }
    }

    private static IReadOnlyList<SnapshotRow> ReadWorksheetRows(
        object worksheetObject,
        object worksheetCellsObject,
        int startRow,
        int startColumn,
        int rowCount,
        int columnCount,
        out string formulaMode)
    {
        dynamic worksheet = worksheetObject;
        dynamic worksheetCells = worksheetCellsObject;
        formulaMode = "formula2";
        var rows = new List<SnapshotRow>();
        var rowsPerChunk = Math.Max(1, BridgeProtocol.MaxSnapshotChunkCells / columnCount);
        for (var chunkOffset = 0; chunkOffset < rowCount; chunkOffset += rowsPerChunk)
        {
            var chunkRowCount = Math.Min(rowsPerChunk, rowCount - chunkOffset);
            var chunkStartRow = startRow + chunkOffset;
            object? firstCellObject = null;
            object? lastCellObject = null;
            object? rangeObject = null;
            try
            {
                firstCellObject = worksheetCells.Item(chunkStartRow, startColumn);
                lastCellObject = worksheetCells.Item(chunkStartRow + chunkRowCount - 1, startColumn + columnCount - 1);
                rangeObject = worksheet.Range[firstCellObject, lastCellObject];
                dynamic range = rangeObject;
                object? values = range.Value2;
                object? formulas;
                if (formulaMode == "formula")
                {
                    formulas = range.Formula;
                }
                else
                {
                    try
                    {
                        formulas = range.Formula2;
                    }
                    catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
                    {
                        formulas = range.Formula;
                        formulaMode = "formula";
                    }
                    catch (COMException)
                    {
                        formulas = range.Formula;
                        formulaMode = "formula";
                    }
                }

                var inspectSpills = formulaMode == "formula2" && MayContainSpill(rangeObject);
                for (var rowOffset = 0; rowOffset < chunkRowCount; rowOffset++)
                {
                    var cells = new List<SnapshotCell>();
                    for (var columnOffset = 0; columnOffset < columnCount; columnOffset++)
                    {
                        var rawValue = MatrixValue(values, rowOffset, columnOffset, chunkRowCount, columnCount);
                        var rawFormula = MatrixValue(formulas, rowOffset, columnOffset, chunkRowCount, columnCount);
                        var value = NormalizeValue(rawValue);
                        if (value is null && (rawFormula is null || string.Equals(Convert.ToString(rawFormula), string.Empty, StringComparison.Ordinal)))
                        {
                            continue;
                        }

                        var rowNumber = chunkStartRow + rowOffset;
                        var columnNumber = startColumn + columnOffset;
                        var formula = FormulaText(rawFormula, rawValue);
                        var type = formula is null ? "value" : "formula";
                        if (inspectSpills && IsSpillResult(worksheetObject, rowNumber, columnNumber, formula is not null))
                        {
                            type = "computed";
                            formula = null;
                        }

                        cells.Add(new SnapshotCell(columnNumber, type, value, formula));
                    }

                    if (cells.Count > 0)
                    {
                        rows.Add(new SnapshotRow(chunkStartRow + rowOffset, cells));
                    }
                }
            }
            finally
            {
                ReleaseDistinct(rangeObject, lastCellObject, firstCellObject);
            }
        }

        return rows;
    }

    private static IReadOnlyList<SnapshotRow> ReadSparseWorksheetRows(
        object worksheetObject,
        object worksheetCellsObject,
        string worksheetName,
        int startRow,
        int startColumn,
        int rowCount,
        int columnCount,
        SparseWorksheetRead sparse,
        bool allowLargeSnapshot,
        out string formulaMode,
        out long readCellCount)
    {
        var lastRow = checked(startRow + rowCount - 1);
        var lastColumn = checked(startColumn + columnCount - 1);
        if (sparse.HeaderRow > lastRow
            || sparse.DataStartRow < startRow
            || sparse.DetectorColumns.Any(column => column < startColumn || column > lastColumn))
        {
            throw new ExcelSnapshotLayoutException(
                $"The saved table layout for '{worksheetName}' no longer matches its content rectangle. Reload the table schema.");
        }

        var merged = new SortedDictionary<int, SortedDictionary<int, SnapshotCell>>();
        var resultingFormulaMode = "formula2";
        void ReadAndMerge(int rangeStartRow, int rangeStartColumn, int rangeRowCount, int rangeColumnCount)
        {
            if (rangeRowCount < 1 || rangeColumnCount < 1)
            {
                return;
            }
            var part = ReadWorksheetRows(
                worksheetObject,
                worksheetCellsObject,
                rangeStartRow,
                rangeStartColumn,
                rangeRowCount,
                rangeColumnCount,
                out var partFormulaMode);
            if (partFormulaMode == "formula")
            {
                resultingFormulaMode = "formula";
            }
            foreach (var row in part)
            {
                if (!merged.TryGetValue(row.RowNumber, out var cells))
                {
                    cells = new SortedDictionary<int, SnapshotCell>();
                    merged.Add(row.RowNumber, cells);
                }
                foreach (var cell in row.Cells)
                {
                    cells[cell.ColumnNumber] = cell;
                }
            }
        }

        ReadAndMerge(sparse.HeaderRow, startColumn, 1, columnCount);
        var scanStartRow = Math.Max(sparse.DataStartRow, startRow);
        var scanRowCount = scanStartRow > lastRow ? 0 : lastRow - scanStartRow + 1;
        var activeRows = new SortedSet<int>();
        foreach (var detectorColumn in sparse.DetectorColumns)
        {
            ReadAndMerge(scanStartRow, detectorColumn, scanRowCount, 1);
            foreach (var row in merged.Keys)
            {
                if (row >= scanStartRow
                    && row <= lastRow
                    && merged[row].ContainsKey(detectorColumn))
                {
                    activeRows.Add(row);
                }
            }
        }

        var templateRows = new SortedSet<int>();
        if (sparse.TemplateRowLimit > 0)
        {
            for (var row = scanStartRow; row <= lastRow && templateRows.Count < sparse.TemplateRowLimit; row++)
            {
                if (!activeRows.Contains(row))
                {
                    templateRows.Add(row);
                }
            }
        }

        var selectedRows = new SortedSet<int>(activeRows);
        selectedRows.UnionWith(templateRows);

        readCellCount = columnCount
            + (long)scanRowCount * sparse.DetectorColumns.Count
            + (long)selectedRows.Count * columnCount;
        ValidateSparseSnapshotSize(worksheetName, readCellCount, allowLargeSnapshot);

        var runStart = 0;
        var previous = 0;
        foreach (var row in selectedRows)
        {
            if (runStart == 0)
            {
                runStart = previous = row;
                continue;
            }
            if (row == previous + 1)
            {
                previous = row;
                continue;
            }
            ReadAndMerge(runStart, startColumn, previous - runStart + 1, columnCount);
            runStart = previous = row;
        }
        if (runStart != 0)
        {
            ReadAndMerge(runStart, startColumn, previous - runStart + 1, columnCount);
        }

        // Entirely blank template slots produce no SnapshotCell values, but the
        // browser still needs their physical row numbers for INSERT allocation.
        foreach (var row in templateRows)
        {
            merged.TryAdd(row, new SortedDictionary<int, SnapshotCell>());
        }

        formulaMode = resultingFormulaMode;
        return merged.Select(item => new SnapshotRow(item.Key, item.Value.Values.ToArray())).ToArray();
    }

    private static void ValidateSnapshotSize(
        string worksheetName,
        long cellCount,
        int rowCount,
        int columnCount,
        bool allowLargeSnapshot)
    {
        if (cellCount > BridgeProtocol.MaxSnapshotCells)
        {
            throw new ExcelSnapshotLimitException(cellCount, rowCount, columnCount);
        }
        if (!allowLargeSnapshot && cellCount > BridgeProtocol.RecommendedSnapshotCells)
        {
            throw new ExcelSnapshotConfirmationRequiredException(worksheetName, cellCount, rowCount, columnCount);
        }
    }

    private static void ValidateSparseSnapshotSize(string worksheetName, long cellCount, bool allowLargeSnapshot)
    {
        if (cellCount > BridgeProtocol.MaxSnapshotCells)
        {
            throw new ExcelSnapshotLimitException(cellCount);
        }
        if (!allowLargeSnapshot && cellCount > BridgeProtocol.RecommendedSnapshotCells)
        {
            throw new ExcelSnapshotConfirmationRequiredException(worksheetName, cellCount);
        }
    }

    private static object? FindContentCell(
        object rangeObject,
        object afterCellObject,
        bool searchByRows,
        bool findFirst)
    {
        const int xlFormulas = -4123;
        const int xlPart = 2;
        const int xlByRows = 1;
        const int xlByColumns = 2;
        const int xlNext = 1;
        const int xlPrevious = 2;
        dynamic range = rangeObject;
        return range.Find(
            "*",
            afterCellObject,
            xlFormulas,
            xlPart,
            searchByRows ? xlByRows : xlByColumns,
            findFirst ? xlNext : xlPrevious,
            false,
            false,
            false);
    }

    private static int Coordinate(object cellObject, string property)
    {
        dynamic cell = cellObject;
        return property == "Row"
            ? Convert.ToInt32(cell.Row, System.Globalization.CultureInfo.InvariantCulture)
            : Convert.ToInt32(cell.Column, System.Globalization.CultureInfo.InvariantCulture);
    }

    private static object? MatrixValue(object? value, int row, int column, int rowCount, int columnCount)
    {
        if (value is not Array array)
        {
            return row == 0 && column == 0 ? value : null;
        }

        return array.GetValue(array.GetLowerBound(0) + row, array.GetLowerBound(1) + column);
    }

    private static string? FormulaText(object? formula, object? value)
    {
        if (formula is not string text || !text.StartsWith('=') || Equals(formula, value))
        {
            return null;
        }

        return text;
    }

    private static object? NormalizeValue(object? value) => value switch
    {
        null => null,
        string text => text,
        bool boolean => boolean,
        byte number => (double)number,
        short number => (double)number,
        int number => (double)number,
        long number => (double)number,
        float number when float.IsFinite(number) => (double)number,
        double number when double.IsFinite(number) => number,
        decimal number => (double)number,
        ErrorWrapper error => ExcelError(error.ErrorCode & 0xFFFF),
        _ => Convert.ToString(value, System.Globalization.CultureInfo.InvariantCulture)
    };

    private static string ExcelError(int errorCode) => errorCode switch
    {
        2000 => "#NULL!",
        2007 => "#DIV/0!",
        2015 => "#VALUE!",
        2023 => "#REF!",
        2029 => "#NAME?",
        2036 => "#NUM!",
        2042 => "#N/A",
        2043 => "#GETTING_DATA",
        _ => "#ERROR!"
    };

    private static bool MayContainSpill(object rangeObject)
    {
        try
        {
            dynamic range = rangeObject;
            object? value = range.HasSpill;
            return value is not bool boolean || boolean;
        }
        catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
        {
            return false;
        }
        catch (COMException)
        {
            return false;
        }
    }

    private static bool IsSpillResult(object worksheetObject, int row, int column, bool ownsFormula)
    {
        object? cellsObject = null;
        object? cellObject = null;
        object? parentObject = null;
        try
        {
            dynamic worksheet = worksheetObject;
            cellsObject = worksheet.Cells;
            dynamic cells = cellsObject;
            cellObject = cells.Item(row, column);
            dynamic cell = cellObject;
            object? hasSpill = cell.HasSpill;
            if (hasSpill is not bool boolean || !boolean)
            {
                return false;
            }

            if (!ownsFormula)
            {
                return true;
            }

            parentObject = cell.SpillParent;
            dynamic parent = parentObject;
            var parentRow = Convert.ToInt32(parent.Row, System.Globalization.CultureInfo.InvariantCulture);
            var parentColumn = Convert.ToInt32(parent.Column, System.Globalization.CultureInfo.InvariantCulture);
            return parentRow != row || parentColumn != column;
        }
        catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
        {
            return false;
        }
        catch (COMException)
        {
            return false;
        }
        finally
        {
            Release(parentObject);
            Release(cellObject);
            Release(cellsObject);
        }
    }

    private static bool LooksLikeExcel(string? displayName) =>
        displayName?.Contains("Excel", StringComparison.OrdinalIgnoreCase) == true
        || displayName?.Contains("00024500", StringComparison.OrdinalIgnoreCase) == true
        || displayName?.Contains("000208", StringComparison.OrdinalIgnoreCase) == true
        || displayName?.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) == true
        || displayName?.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase) == true
        || displayName?.EndsWith(".xlsb", StringComparison.OrdinalIgnoreCase) == true
        || displayName?.EndsWith(".xls", StringComparison.OrdinalIgnoreCase) == true;

    private static void DiscoverCandidate(object candidate, Dictionary<string, DiscoveredWorkbook> found)
    {
        if (TryDiscoverApplication(candidate, found))
        {
            return;
        }

        dynamic value = candidate;
        object? application = null;
        try
        {
            application = value.Application;
            if (TryDiscoverApplication(application, found))
            {
                return;
            }
        }
        finally
        {
            Release(application);
        }

        AddWorkbook(candidate, found);
    }

    private static bool TryDiscoverApplication(object candidate, Dictionary<string, DiscoveredWorkbook> found)
    {
        dynamic value = candidate;
        object? workbooks = null;
        try
        {
            workbooks = value.Workbooks;
            dynamic collection = workbooks;
            var count = Convert.ToInt32(collection.Count, System.Globalization.CultureInfo.InvariantCulture);
            for (var index = 1; index <= count; index++)
            {
                object? workbook = null;
                try
                {
                    workbook = collection.Item(index);
                    AddWorkbook(workbook, found);
                }
                finally
                {
                    Release(workbook);
                }
            }

            return true;
        }
        catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
        {
            return false;
        }
        finally
        {
            Release(workbooks);
        }
    }

    private static void DiscoverExcelWindows(Dictionary<string, DiscoveredWorkbook> found)
    {
        EnumWindows((windowHandle, _) =>
        {
            try
            {
                var className = new char[32];
                var length = GetClassName(windowHandle, className, className.Length);
                if (length <= 0 || !new string(className, 0, length).Equals("XLMAIN", StringComparison.Ordinal))
                {
                    return true;
                }

                var desktopHandle = FindWindowEx(windowHandle, IntPtr.Zero, "XLDESK", null);
                var worksheetHandle = desktopHandle == IntPtr.Zero
                    ? IntPtr.Zero
                    : FindWindowEx(desktopHandle, IntPtr.Zero, "EXCEL7", null);
                var automationHandle = worksheetHandle == IntPtr.Zero ? windowHandle : worksheetHandle;
                var interfaceId = IidDispatch;
                if (AccessibleObjectFromWindow(automationHandle, ObjIdNativeObjectModel, ref interfaceId, out var nativeObject) >= 0)
                {
                    try
                    {
                        DiscoverCandidate(nativeObject, found);
                    }
                    finally
                    {
                        Release(nativeObject);
                    }
                }
            }
            catch (COMException)
            {
                // Excel can be busy or closing while its top-level window exists.
            }
            catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
            {
                // Ignore windows that do not expose the expected native object model.
            }

            return true;
        }, IntPtr.Zero);
    }

    private static void AddWorkbook(object workbookObject, Dictionary<string, DiscoveredWorkbook> found)
    {
        dynamic workbook = workbookObject;
        object? applicationObject = null;
        object? worksheetsObject = null;
        try
        {
            applicationObject = workbook.Application;
            dynamic application = applicationObject;
            var windowHandle = Convert.ToInt64(application.Hwnd, System.Globalization.CultureInfo.InvariantCulture);
            var name = Convert.ToString(workbook.Name, System.Globalization.CultureInfo.InvariantCulture) ?? "Workbook";
            var fullName = Convert.ToString(workbook.FullName, System.Globalization.CultureInfo.InvariantCulture) ?? name;
            var readOnly = Convert.ToBoolean(workbook.ReadOnly, System.Globalization.CultureInfo.InvariantCulture);
            var instanceKey = windowHandle.ToString(System.Globalization.CultureInfo.InvariantCulture);
            var workbookKey = instanceKey + "\n" + fullName;

            worksheetsObject = workbook.Worksheets;
            dynamic worksheets = worksheetsObject;
            var worksheetCount = Convert.ToInt32(worksheets.Count, System.Globalization.CultureInfo.InvariantCulture);
            var discoveredSheets = new List<DiscoveredWorksheet>(worksheetCount);
            for (var index = 1; index <= worksheetCount; index++)
            {
                object? worksheetObject = null;
                try
                {
                    worksheetObject = worksheets.Item(index);
                    dynamic worksheet = worksheetObject;
                    var sheetName = Convert.ToString(worksheet.Name, System.Globalization.CultureInfo.InvariantCulture) ?? $"Sheet {index}";
                    var codeName = Convert.ToString(worksheet.CodeName, System.Globalization.CultureInfo.InvariantCulture) ?? sheetName;
                    var visibility = Visibility(Convert.ToInt32(worksheet.Visible, System.Globalization.CultureInfo.InvariantCulture));
                    discoveredSheets.Add(new DiscoveredWorksheet(codeName, sheetName, visibility));
                }
                finally
                {
                    Release(worksheetObject);
                }
            }

            found[workbookKey] = new DiscoveredWorkbook(instanceKey, workbookKey, name, readOnly, discoveredSheets);
        }
        finally
        {
            Release(worksheetsObject);
            Release(applicationObject);
        }
    }

    private static string Visibility(int value) => value switch
    {
        -1 => "visible",
        0 => "hidden",
        2 => "very-hidden",
        _ => "unknown"
    };

    private static void Release(object? value)
    {
        if (value is not null && Marshal.IsComObject(value))
        {
            Marshal.FinalReleaseComObject(value);
        }
    }

    private static void ReleaseDistinct(params object?[] values)
    {
        var released = new HashSet<object>(ReferenceEqualityComparer.Instance);
        foreach (var value in values)
        {
            if (value is not null && released.Add(value))
            {
                Release(value);
            }
        }
    }

    private delegate bool EnumWindowsCallback(IntPtr windowHandle, IntPtr parameter);

    [DllImport("ole32.dll")]
    private static extern int GetRunningObjectTable(uint reserved, out IRunningObjectTable runningObjectTable);

    [DllImport("ole32.dll")]
    private static extern int CreateBindCtx(uint reserved, out IBindCtx bindContext);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool EnumWindows(EnumWindowsCallback callback, IntPtr parameter);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetClassName(IntPtr windowHandle, [Out] char[] className, int maximumCount);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr FindWindowEx(
        IntPtr parentHandle,
        IntPtr childAfter,
        string className,
        string? windowName);

    [DllImport("oleacc.dll")]
    private static extern int AccessibleObjectFromWindow(
        IntPtr windowHandle,
        uint objectId,
        ref Guid interfaceId,
        [MarshalAs(UnmanagedType.IUnknown)] out object nativeObject);
}
