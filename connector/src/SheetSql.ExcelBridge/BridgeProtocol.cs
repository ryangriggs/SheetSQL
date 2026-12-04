using System.Reflection;

namespace SheetSql.ExcelBridge;

public static class BridgeProtocol
{
    public const string Version = "1";
    public const int Port = 55443;
    public const int MaxRequestBytes = 2 * 1024 * 1024;
    public const int MaxPairingFailures = 10;
    public const int MaxWorkbookChoices = 100;
    public const int MaxWorksheetsPerWorkbook = 500;
    public const int RecommendedSnapshotCells = 250_000;
    public const int MaxSnapshotCells = 2_000_000;
    public const int MaxSnapshotChunkCells = 100_000;
    public const int MaxWriteCells = 10_000;
    public static readonly TimeSpan PairingLifetime = TimeSpan.FromMinutes(5);
    public static readonly TimeSpan ApprovalLifetime = TimeSpan.FromMinutes(2);
    public static readonly TimeSpan SessionLifetime = TimeSpan.FromHours(12);
    public static readonly TimeSpan ExcelOperationTimeout = TimeSpan.FromSeconds(8);
    public static readonly TimeSpan ExcelSnapshotTimeout = TimeSpan.FromSeconds(60);
    public static readonly TimeSpan ExcelWriteTimeout = TimeSpan.FromSeconds(90);

    public static string ConnectorVersion =>
        Assembly.GetExecutingAssembly().GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion
        ?? Assembly.GetExecutingAssembly().GetName().Version?.ToString()
        ?? "unknown";
}

public sealed record HealthResponse(
    string ProtocolVersion,
    string ConnectorVersion,
    string InstanceId,
    string ExcelStatus);

public sealed record PairRequest(string? Code);

public sealed record PairApprovalResponse(
    string ProtocolVersion,
    string InstanceId,
    string RequestId,
    string Status,
    DateTimeOffset ExpiresAt);

public sealed record PairResponse(
    string ProtocolVersion,
    string InstanceId,
    string TokenType,
    string AccessToken,
    DateTimeOffset ExpiresAt);

public sealed record SessionResponse(
    string ProtocolVersion,
    string InstanceId,
    string Origin,
    DateTimeOffset ExpiresAt);

public sealed record WorkbooksResponse(
    string ProtocolVersion,
    string InstanceId,
    string ExcelStatus,
    IReadOnlyList<WorkbookChoice> Workbooks);

public sealed record WorkbookSnapshotResponse(
    string ProtocolVersion,
    string InstanceId,
    string WorkbookId,
    string Name,
    bool IsReadOnly,
    string DateSystem,
    IReadOnlyList<WorksheetSnapshot> Worksheets);

public sealed record SparseSnapshotRequest(
    IReadOnlyList<SparseWorksheetRequest>? Worksheets,
    bool AllowLarge = false);

public sealed record SparseWorksheetRequest(
    string WorksheetId,
    int HeaderRow,
    int DataStartRow,
    IReadOnlyList<int>? DetectorColumns,
    int TemplateRowLimit = 0);

public sealed record ApplyCellsRequest(
    string? WorksheetId,
    IReadOnlyList<ExcelCellChange>? Changes,
    IReadOnlyList<ExcelCellExpectation>? Guards = null,
    TemplateRowsOperation? TemplateRows = null);

public sealed record TemplateRowsOperation(
    int SourceStartRow,
    int PatternRowCount,
    int DestinationStartRow,
    int DestinationRowCount,
    int PatternOffset = 0,
    bool Clear = false);

public sealed record ExcelCellExpectation(
    int Row,
    int Column,
    EnteredCell? Expected);

public sealed record ExcelCellChange(
    int Row,
    int Column,
    EnteredCell? Expected,
    EnteredCell? Value);

public sealed record EnteredCell(
    double? NumberValue = null,
    string? StringValue = null,
    bool? BoolValue = null,
    string? FormulaValue = null);

public sealed record ApplyCellsResponse(
    string ProtocolVersion,
    string InstanceId,
    string WorkbookId,
    string WorksheetId,
    int CellsWritten);

public sealed record ErrorResponse(string ProtocolVersion, ApiError Error);

public sealed record ApiError(string Code, string Message);
