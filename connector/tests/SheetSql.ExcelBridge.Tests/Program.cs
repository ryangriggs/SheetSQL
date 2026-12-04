using SheetSql.ExcelBridge;
using System.Net;
using System.Net.Http.Headers;
using System.Net.Http.Json;

if (args is ["--live", var pairingCode])
{
    return await RunLiveProtocolSmoke(pairingCode);
}

if (args is ["--inspect"])
{
    return await InspectLiveExcelSchema();
}

var tests = new (string Name, Action Run)[]
{
    ("origins are normalized and unsafe forms rejected", TestOrigins),
    ("bearer authorization is parsed strictly", TestBearerTokens),
    ("pairing creates one origin-bound session", TestPairing),
    ("pairing expires and locks after repeated failures", TestPairingLimits),
    ("local approval creates repeated origin-bound sessions and handles denial", TestConnectionApproval),
    ("sessions expire", TestSessionExpiry),
    ("Excel work is serialized on a dedicated STA thread", TestStaDispatcher),
    ("workbook discovery exposes stable opaque identities without paths", TestDiscoveryIdentities),
    ("workbook discovery enforces response limits", TestDiscoveryLimits),
    ("workbook snapshots resolve opaque identities and expose typed cells", TestSnapshots),
    ("workbook snapshots enforce cell-area limits", TestSnapshotLimits),
    ("Excel writes resolve opaque worksheet identities and validate cells", TestWrites)
};

var failures = 0;
foreach (var test in tests)
{
    try
    {
        test.Run();
        Console.WriteLine($"PASS {test.Name}");
    }
    catch (Exception exception)
    {
        failures++;
        Console.Error.WriteLine($"FAIL {test.Name}: {exception.Message}");
    }
}

Console.WriteLine($"{tests.Length - failures}/{tests.Length} connector tests passed.");
return failures == 0 ? 0 : 1;

static async Task<int> InspectLiveExcelSchema()
{
    using var dispatcher = new StaDispatcher();
    var service = new ExcelDiscoveryService(dispatcher, new RotExcelDiscoverySource());
    var discovery = await service.DiscoverAsync();
    Console.WriteLine($"Found {discovery.Workbooks.Count} workbook(s).");
    foreach (var workbook in discovery.Workbooks)
    {
        var snapshot = await service.ReadSnapshotAsync(workbook.Id, workbook.Worksheets.Select(sheet => sheet.Id).ToArray());
        Console.WriteLine($"Workbook {snapshot.Name}: {snapshot.Worksheets.Count} worksheet(s), date system {snapshot.DateSystem}.");
        foreach (var sheet in snapshot.Worksheets)
        {
            var populatedCells = sheet.Rows.Sum(row => row.Cells.Count);
            var formulas = sheet.Rows.Sum(row => row.Cells.Count(cell => cell.Type == "formula"));
            var computed = sheet.Rows.Sum(row => row.Cells.Count(cell => cell.Type == "computed"));
            Console.WriteLine($"  {sheet.Name}: content R{sheet.StartRow}C{sheet.StartColumn} {sheet.RowCount}x{sheet.ColumnCount}, Excel UsedRange R{sheet.ExcelUsedStartRow}C{sheet.ExcelUsedStartColumn} {sheet.ExcelUsedRowCount}x{sheet.ExcelUsedColumnCount}, {sheet.Rows.Count} populated row(s), {populatedCells} populated cell(s), {formulas} formula(s), {computed} computed cell(s), {sheet.FormulaMode}.");
        }
    }

    return 0;
}

static async Task<int> RunLiveProtocolSmoke(string pairingCode)
{
    const string origin = "http://127.0.0.1:5173";
    using var client = new HttpClient { BaseAddress = new Uri("http://127.0.0.1:55443") };

    using var healthRequest = new HttpRequestMessage(HttpMethod.Get, "/v1/health");
    healthRequest.Headers.Add("Origin", origin);
    using var healthResponse = await client.SendAsync(healthRequest);
    Equal(origin, healthResponse.Headers.GetValues("Access-Control-Allow-Origin").Single());
    var health = await healthResponse.Content.ReadFromJsonAsync<HealthResponse>();
    Equal(BridgeProtocol.Version, health?.ProtocolVersion);
    Equal("discovery-ready", health?.ExcelStatus);

    using var pairRequest = new HttpRequestMessage(HttpMethod.Post, "/v1/pair")
    {
        Content = JsonContent.Create(new PairRequest(pairingCode))
    };
    pairRequest.Headers.Add("Origin", origin);
    using var pairResponse = await client.SendAsync(pairRequest);
    Equal(HttpStatusCode.OK, pairResponse.StatusCode);
    var pair = await pairResponse.Content.ReadFromJsonAsync<PairResponse>();
    True(!string.IsNullOrWhiteSpace(pair?.AccessToken));

    using var sessionRequest = new HttpRequestMessage(HttpMethod.Get, "/v1/session");
    sessionRequest.Headers.Add("Origin", origin);
    sessionRequest.Headers.Authorization = new AuthenticationHeaderValue("Bearer", pair!.AccessToken);
    using var sessionResponse = await client.SendAsync(sessionRequest);
    Equal(HttpStatusCode.OK, sessionResponse.StatusCode);
    var session = await sessionResponse.Content.ReadFromJsonAsync<SessionResponse>();
    Equal(origin, session?.Origin);

    using var workbooksRequest = new HttpRequestMessage(HttpMethod.Get, "/v1/workbooks");
    workbooksRequest.Headers.Add("Origin", origin);
    workbooksRequest.Headers.Authorization = new AuthenticationHeaderValue("Bearer", pair.AccessToken);
    using var workbooksResponse = await client.SendAsync(workbooksRequest);
    Equal(HttpStatusCode.OK, workbooksResponse.StatusCode);
    var workbooks = await workbooksResponse.Content.ReadFromJsonAsync<WorkbooksResponse>();
    True(workbooks?.ExcelStatus is "ready" or "not-running");

    var snapshotSummary = "no workbook open";
    if (workbooks!.Workbooks.Count > 0 && workbooks.Workbooks[0].Worksheets.Count > 0)
    {
        using var snapshotRequest = new HttpRequestMessage(
            HttpMethod.Get,
            $"/v1/workbooks/{workbooks.Workbooks[0].Id}/snapshot?worksheetId={workbooks.Workbooks[0].Worksheets[0].Id}");
        snapshotRequest.Headers.Add("Origin", origin);
        snapshotRequest.Headers.Authorization = new AuthenticationHeaderValue("Bearer", pair.AccessToken);
        using var snapshotResponse = await client.SendAsync(snapshotRequest);
        Equal(HttpStatusCode.OK, snapshotResponse.StatusCode);
        var snapshot = await snapshotResponse.Content.ReadFromJsonAsync<WorkbookSnapshotResponse>();
        Equal(workbooks.Workbooks[0].Id, snapshot?.WorkbookId);
        True(snapshot?.DateSystem is "1900" or "1904");
        snapshotSummary = $"{snapshot!.Worksheets.Count} worksheet snapshot(s)";
    }

    using var wrongOriginRequest = new HttpRequestMessage(HttpMethod.Get, "/v1/session");
    wrongOriginRequest.Headers.Add("Origin", "https://attacker.example");
    wrongOriginRequest.Headers.Authorization = new AuthenticationHeaderValue("Bearer", pair.AccessToken);
    using var wrongOriginResponse = await client.SendAsync(wrongOriginRequest);
    Equal(HttpStatusCode.Unauthorized, wrongOriginResponse.StatusCode);
    Equal("https://attacker.example", wrongOriginResponse.Headers.GetValues("Access-Control-Allow-Origin").Single());

    Console.WriteLine($"PASS live health, pairing, session, origin binding, Excel discovery and snapshot ({workbooks.ExcelStatus}; {workbooks.Workbooks.Count} workbook(s); {snapshotSummary})");
    return 0;
}

static void TestOrigins()
{
    True(OriginPolicy.TryNormalize("https://example.com", out var https));
    Equal("https://example.com", https);
    True(OriginPolicy.TryNormalize("http://127.0.0.1:5173", out var local));
    Equal("http://127.0.0.1:5173", local);
    False(OriginPolicy.TryNormalize("null", out _));
    False(OriginPolicy.TryNormalize("file:///tmp/app.html", out _));
    False(OriginPolicy.TryNormalize("https://user@example.com", out _));
    False(OriginPolicy.TryNormalize("https://example.com/path", out _));
    False(OriginPolicy.TryNormalize("https://example.com?query=1", out _));
}

static void TestBearerTokens()
{
    True(BearerToken.TryParse("Bearer abc-123", out var token));
    Equal("abc-123", token);
    True(BearerToken.TryParse("bearer value", out token));
    Equal("value", token);
    False(BearerToken.TryParse("Basic abc", out _));
    False(BearerToken.TryParse("Bearer", out _));
    False(BearerToken.TryParse("Bearer two values", out _));
}

static void TestPairing()
{
    var clock = new ManualTimeProvider(DateTimeOffset.Parse("2026-12-02T12:00:00Z"));
    var service = new PairingService(clock, () => "12345678", () => "test-token");
    Equal(0, service.ActiveSessionCount);
    True(service.TryPair("12345678", "https://app.example", out var result, out var failure));
    Equal(1, service.ActiveSessionCount);
    Equal(PairingFailure.None, failure);
    Equal("test-token", result!.AccessToken);
    True(service.TryValidate("test-token", "https://app.example", out var session));
    Equal("https://app.example", session!.Origin);
    False(service.TryValidate("test-token", "https://attacker.example", out _));
    False(service.TryValidate("wrong-token", "https://app.example", out _));
    False(service.TryPair("00000000", "https://app.example", out _, out failure));
    Equal(PairingFailure.InvalidCode, failure);
    False(service.TryPair("12345678", "https://app.example", out _, out failure));
    Equal(PairingFailure.AlreadyUsed, failure);
}

static void TestPairingLimits()
{
    var clock = new ManualTimeProvider(DateTimeOffset.Parse("2026-12-02T12:00:00Z"));
    var expired = new PairingService(clock, () => "12345678", () => "token");
    clock.Advance(BridgeProtocol.PairingLifetime);
    False(expired.TryPair("12345678", "https://app.example", out _, out var failure));
    Equal(PairingFailure.Expired, failure);

    var locked = new PairingService(clock, () => "87654321", () => "token");
    for (var index = 0; index < BridgeProtocol.MaxPairingFailures; index++)
    {
        False(locked.TryPair("00000000", "https://app.example", out _, out failure));
    }

    Equal(PairingFailure.Locked, failure);
    False(locked.TryPair("87654321", "https://app.example", out _, out failure));
    Equal(PairingFailure.Locked, failure);
}

static void TestConnectionApproval()
{
    var clock = new ManualTimeProvider(DateTimeOffset.Parse("2026-12-02T12:00:00Z"));
    var tokens = new Queue<string>(["approved-token-1", "approved-token-2", "other-origin-token"]);
    var pairing = new PairingService(clock, () => "12345678", () => tokens.Dequeue());
    var approvals = new ConnectionApprovalService(clock, pairing, new FakeApprovalPrompt(true));
    var started = approvals.Start("https://app.example");
    Equal(ConnectionApprovalStatus.Pending, started.Status);
    True(!string.IsNullOrWhiteSpace(started.RequestId));
    Equal(ConnectionApprovalStatus.NotFound, approvals.Poll(started.RequestId!, "https://attacker.example").Status);
    ConnectionApprovalResult? approved = null;
    True(SpinWait.SpinUntil(() =>
    {
        approved = approvals.Poll(started.RequestId!, "https://app.example");
        return approved.Status is not ConnectionApprovalStatus.Pending;
    }, TimeSpan.FromSeconds(2)));
    Equal(ConnectionApprovalStatus.Approved, approved!.Status);
    Equal("approved-token-1", approved.Pairing!.AccessToken);
    True(pairing.TryValidate("approved-token-1", "https://app.example", out _));
    False(pairing.TryValidate("approved-token-1", "https://attacker.example", out _));

    var restarted = approvals.Start("https://app.example");
    Equal(ConnectionApprovalStatus.Pending, restarted.Status);
    ConnectionApprovalResult? reapproved = null;
    True(SpinWait.SpinUntil(() =>
    {
        reapproved = approvals.Poll(restarted.RequestId!, "https://app.example");
        return reapproved.Status is not ConnectionApprovalStatus.Pending;
    }, TimeSpan.FromSeconds(2)));
    Equal(ConnectionApprovalStatus.Approved, reapproved!.Status);
    Equal("approved-token-2", reapproved.Pairing!.AccessToken);
    True(pairing.TryValidate("approved-token-1", "https://app.example", out _));
    True(pairing.TryValidate("approved-token-2", "https://app.example", out _));

    var otherOriginStart = approvals.Start("https://other.example");
    ConnectionApprovalResult? otherOriginApproved = null;
    True(SpinWait.SpinUntil(() =>
    {
        otherOriginApproved = approvals.Poll(otherOriginStart.RequestId!, "https://other.example");
        return otherOriginApproved.Status is not ConnectionApprovalStatus.Pending;
    }, TimeSpan.FromSeconds(2)));
    Equal(ConnectionApprovalStatus.Approved, otherOriginApproved!.Status);
    Equal("other-origin-token", otherOriginApproved.Pairing!.AccessToken);
    True(pairing.TryValidate("other-origin-token", "https://other.example", out _));
    False(pairing.TryValidate("other-origin-token", "https://app.example", out _));

    var deniedPairing = new PairingService(clock, () => "87654321", () => "denied-token");
    var deniedApprovals = new ConnectionApprovalService(clock, deniedPairing, new FakeApprovalPrompt(false));
    var deniedStart = deniedApprovals.Start("https://app.example");
    ConnectionApprovalResult? denied = null;
    True(SpinWait.SpinUntil(() =>
    {
        denied = deniedApprovals.Poll(deniedStart.RequestId!, "https://app.example");
        return denied.Status is not ConnectionApprovalStatus.Pending;
    }, TimeSpan.FromSeconds(2)));
    Equal(ConnectionApprovalStatus.Denied, denied!.Status);
    False(deniedPairing.TryValidate("denied-token", "https://app.example", out _));
}

static void TestSessionExpiry()
{
    var clock = new ManualTimeProvider(DateTimeOffset.Parse("2026-12-02T12:00:00Z"));
    var service = new PairingService(clock, () => "12345678", () => "token");
    True(service.TryPair("12345678", "https://app.example", out _, out _));
    Equal(1, service.ActiveSessionCount);
    clock.Advance(BridgeProtocol.SessionLifetime);
    Equal(0, service.ActiveSessionCount);
    False(service.TryValidate("token", "https://app.example", out _));
}

static void TestStaDispatcher()
{
    using var dispatcher = new StaDispatcher();
    var callerThread = Environment.CurrentManagedThreadId;
    var first = dispatcher.InvokeAsync(() => (Environment.CurrentManagedThreadId, Thread.CurrentThread.GetApartmentState())).GetAwaiter().GetResult();
    var second = dispatcher.InvokeAsync(() => Environment.CurrentManagedThreadId).GetAwaiter().GetResult();
    False(first.Item1 == callerThread);
    Equal(ApartmentState.STA, first.Item2);
    Equal(first.Item1, second);
}

static void TestDiscoveryIdentities()
{
    using var dispatcher = new StaDispatcher();
    var source = new FakeDiscoverySource([
        new DiscoveredWorkbook("process-1", @"C:\private\Budget.xlsx", "Budget.xlsx", false, [
            new DiscoveredWorksheet("", "Summary", "visible"),
            new DiscoveredWorksheet("", "Hidden data", "hidden")]),
        new DiscoveredWorkbook("process-2", @"C:\private\Other.xlsx", "Other.xlsx", true, [
            new DiscoveredWorksheet("SheetCode1", "Sheet1", "visible")])
    ]);
    var service = new ExcelDiscoveryService(dispatcher, source);
    var first = service.DiscoverAsync().GetAwaiter().GetResult();
    var second = service.DiscoverAsync().GetAwaiter().GetResult();

    Equal("ready", first.Status);
    Equal(2, first.Workbooks.Count);
    Equal(first.Workbooks[0].Id, second.Workbooks[0].Id);
    Equal(first.Workbooks[0].Worksheets[0].Id, second.Workbooks[0].Worksheets[0].Id);
    Equal(first.Workbooks[0].Worksheets[1].Id, second.Workbooks[0].Worksheets[1].Id);
    False(first.Workbooks[0].Worksheets[0].Id == first.Workbooks[0].Worksheets[1].Id);
    False(first.Workbooks[0].Id == first.Workbooks[1].Id);
    True(first.Workbooks[1].IsReadOnly);
    Equal("hidden", first.Workbooks[0].Worksheets[1].Visibility);
    False(System.Text.Json.JsonSerializer.Serialize(first).Contains(@"C:\private", StringComparison.OrdinalIgnoreCase));
    Equal(ApartmentState.STA, source.ApartmentState);
}

static void TestDiscoveryLimits()
{
    using var dispatcher = new StaDispatcher();
    var workbooks = Enumerable.Range(1, BridgeProtocol.MaxWorkbookChoices + 1)
        .Select(index => new DiscoveredWorkbook("process", $"book-{index}", $"Book {index}", false, []))
        .ToArray();
    var service = new ExcelDiscoveryService(dispatcher, new FakeDiscoverySource(workbooks));
    Throws<ExcelDiscoveryLimitException>(() => service.DiscoverAsync().GetAwaiter().GetResult());
}

static void TestSnapshots()
{
    using var dispatcher = new StaDispatcher();
    var discovered = new DiscoveredWorkbook("process-1", "book-1", "Book.xlsx", false, [
        new DiscoveredWorksheet("", "Data", "visible"),
        new DiscoveredWorksheet("", "Other", "visible")]);
    var source = new FakeDiscoverySource([discovered], new DiscoveredWorkbookSnapshot(
        "book-1",
        "Book.xlsx",
        false,
        true,
        [new DiscoveredWorksheetSnapshot(
            "",
            "Data",
            "visible",
            1,
            1,
            2,
            2,
            "formula2",
            [
                new SnapshotRow(1, [new SnapshotCell(1, "value", "Name", null)]),
                new SnapshotRow(2, [
                    new SnapshotCell(1, "value", "Alpha", null),
                    new SnapshotCell(2, "formula", 3d, "=1+2")])
            ],
            1,
            1,
            600_000,
            2),
        new DiscoveredWorksheetSnapshot(
            "",
            "Other",
            "visible",
            1,
            1,
            0,
            0,
            "formula2",
            [])]));
    var service = new ExcelDiscoveryService(dispatcher, source);
    var choices = service.DiscoverAsync().GetAwaiter().GetResult();
    var selectedWorkbook = choices.Workbooks.Single();
    var result = service.ReadSnapshotAsync(
        selectedWorkbook.Id,
        selectedWorkbook.Worksheets.Select(sheet => sheet.Id).ToArray()).GetAwaiter().GetResult();

    Equal("1904", result.DateSystem);
    Equal("Book.xlsx", result.Name);
    Equal(choices.Workbooks[0].Worksheets[0].Id, result.Worksheets[0].Id);
    Equal(choices.Workbooks[0].Worksheets[1].Id, result.Worksheets[1].Id);
    False(result.Worksheets[0].Id == result.Worksheets[1].Id);
    Equal("=1+2", result.Worksheets[0].Rows[1].Cells[1].Formula);
    Equal(2, result.Worksheets[0].RowCount);
    Equal(600_000, result.Worksheets[0].ExcelUsedRowCount);
    Equal(2, result.Worksheets[0].ExcelUsedColumnCount);
    False(result.WorkbookId == "book-1");
    var targeted = service.ReadSnapshotAsync(
        selectedWorkbook.Id,
        [selectedWorkbook.Worksheets[1].Id]).GetAwaiter().GetResult();
    Equal(1, targeted.Worksheets.Count);
    Equal("Other", targeted.Worksheets[0].Name);
    Equal(selectedWorkbook.Worksheets[1].Id, targeted.Worksheets[0].Id);
    var sparse = service.ReadSnapshotAsync(
        selectedWorkbook.Id,
        [selectedWorkbook.Worksheets[0].Id],
        sparseWorksheets: [new SparseWorksheetRequest(
            selectedWorkbook.Worksheets[0].Id,
            1,
            2,
            [1],
            3)]).GetAwaiter().GetResult();
    Equal(1, source.LastSparseWorksheets?.Count);
    Equal(1, source.LastSparseWorksheets?[0].DetectorColumns.Single());
    Equal(3, source.LastSparseWorksheets?[0].TemplateRowLimit);
    True(sparse.Worksheets[0].Sparse);
    Throws<ExcelWorkbookNotFoundException>(() => service.ReadSnapshotAsync("unknown", [selectedWorkbook.Worksheets[0].Id]).GetAwaiter().GetResult());
}

static void TestSnapshotLimits()
{
    using var dispatcher = new StaDispatcher();
    var discovered = new DiscoveredWorkbook("process-1", "book-1", "Large.xlsx", false, [
        new DiscoveredWorksheet("SheetCode1", "Data", "visible")]);
    var confirmationSource = new FakeDiscoverySource([discovered], new DiscoveredWorkbookSnapshot(
        "book-1",
        "Large.xlsx",
        false,
        false,
        [new DiscoveredWorksheetSnapshot(
            "SheetCode1",
            "Data",
            "visible",
            1,
            1,
            BridgeProtocol.RecommendedSnapshotCells + 1,
            1,
            "formula2",
            [])]));
    var service = new ExcelDiscoveryService(dispatcher, confirmationSource);
    var choices = service.DiscoverAsync().GetAwaiter().GetResult();
    Throws<ExcelSnapshotConfirmationRequiredException>(() => service.ReadSnapshotAsync(
        choices.Workbooks[0].Id,
        [choices.Workbooks[0].Worksheets[0].Id]).GetAwaiter().GetResult());
    var approved = service.ReadSnapshotAsync(
        choices.Workbooks[0].Id,
        [choices.Workbooks[0].Worksheets[0].Id],
        allowLargeSnapshot: true).GetAwaiter().GetResult();
    Equal(BridgeProtocol.RecommendedSnapshotCells + 1, approved.Worksheets[0].RowCount);

    var hardSource = new FakeDiscoverySource([discovered], new DiscoveredWorkbookSnapshot(
        "book-1",
        "Large.xlsx",
        false,
        false,
        [new DiscoveredWorksheetSnapshot(
            "SheetCode1",
            "Data",
            "visible",
            1,
            1,
            BridgeProtocol.MaxSnapshotCells + 1,
            1,
            "formula2",
            [])]));
    var hardService = new ExcelDiscoveryService(dispatcher, hardSource);
    var hardChoices = hardService.DiscoverAsync().GetAwaiter().GetResult();
    Throws<ExcelSnapshotLimitException>(() => hardService.ReadSnapshotAsync(
        hardChoices.Workbooks[0].Id,
        [hardChoices.Workbooks[0].Worksheets[0].Id],
        allowLargeSnapshot: true).GetAwaiter().GetResult());
}

static void TestWrites()
{
    using var dispatcher = new StaDispatcher();
    var discovered = new DiscoveredWorkbook("process-1", "book-1", "Book.xlsx", false, [
        new DiscoveredWorksheet("", "Data", "visible"),
        new DiscoveredWorksheet("", "Other", "visible")]);
    var source = new FakeDiscoverySource([discovered]);
    var service = new ExcelDiscoveryService(dispatcher, source);
    var choices = service.DiscoverAsync().GetAwaiter().GetResult();
    var workbook = choices.Workbooks.Single();
    var worksheet = workbook.Worksheets[1];
    var changes = new[]
    {
        new ExcelCellChange(2, 3, new EnteredCell(StringValue: "before"), new EnteredCell(NumberValue: 42)),
        new ExcelCellChange(3, 4, null, new EnteredCell(FormulaValue: "=C3*2"))
    };

    service.ApplyChangesAsync(workbook.Id, worksheet.Id, changes).GetAwaiter().GetResult();
    Equal("book-1", source.AppliedWorkbookKey);
    Equal(2, source.AppliedWorksheetIndex);
    Equal("Other", source.AppliedWorksheetName);
    Equal(2, source.AppliedChanges?.Count);
    Equal(ApartmentState.STA, source.ApartmentState);

    var guards = new[] { new ExcelCellExpectation(4, 5, null) };
    service.ApplyChangesAsync(workbook.Id, worksheet.Id, changes, guards).GetAwaiter().GetResult();
    Equal(1, source.AppliedGuards?.Count);

    Throws<ExcelWorksheetNotFoundException>(() => service.ApplyChangesAsync(workbook.Id, new string('0', 32), changes).GetAwaiter().GetResult());
    Throws<ExcelWriteValidationException>(() => service.ApplyChangesAsync(workbook.Id, worksheet.Id, [
        new ExcelCellChange(2, 3, null, new EnteredCell(StringValue: "one")),
        new ExcelCellChange(2, 3, null, new EnteredCell(StringValue: "two"))
    ]).GetAwaiter().GetResult());
    Throws<ExcelWriteValidationException>(() => service.ApplyChangesAsync(workbook.Id, worksheet.Id, [
        new ExcelCellChange(2, 3, null, new EnteredCell(FormulaValue: "not-a-formula"))
    ]).GetAwaiter().GetResult());
    Throws<ExcelWriteValidationException>(() => service.ApplyChangesAsync(workbook.Id, worksheet.Id, [
        new ExcelCellChange(2, 3, null, new EnteredCell(StringValue: "value"))
    ], [new ExcelCellExpectation(2, 3, null)]).GetAwaiter().GetResult());
}

static void True(bool value)
{
    if (!value)
    {
        throw new InvalidOperationException("Expected true.");
    }
}

static void False(bool value) => True(!value);

static void Equal<T>(T expected, T actual)
{
    if (!EqualityComparer<T>.Default.Equals(expected, actual))
    {
        throw new InvalidOperationException($"Expected {expected}; received {actual}.");
    }
}

static void Throws<T>(Action action) where T : Exception
{
    try
    {
        action();
    }
    catch (T)
    {
        return;
    }

    throw new InvalidOperationException($"Expected {typeof(T).Name}.");
}

sealed class ManualTimeProvider(DateTimeOffset now) : TimeProvider
{
    private DateTimeOffset _now = now;

    public override DateTimeOffset GetUtcNow() => _now;

    public void Advance(TimeSpan duration) => _now += duration;
}

sealed class FakeApprovalPrompt(bool result) : IConnectionApprovalPrompt
{
    public bool Confirm(string origin) => result;
}

sealed class FakeDiscoverySource(
    IReadOnlyList<DiscoveredWorkbook> workbooks,
    DiscoveredWorkbookSnapshot? snapshot = null) : IExcelDiscoverySource
{
    public ApartmentState ApartmentState { get; private set; }
    public string? AppliedWorkbookKey { get; private set; }
    public int AppliedWorksheetIndex { get; private set; }
    public string? AppliedWorksheetName { get; private set; }
    public IReadOnlyList<ExcelCellChange>? AppliedChanges { get; private set; }
    public IReadOnlyList<ExcelCellExpectation>? AppliedGuards { get; private set; }
    public IReadOnlyList<SparseWorksheetRead>? LastSparseWorksheets { get; private set; }

    public IReadOnlyList<DiscoveredWorkbook> Discover()
    {
        ApartmentState = Thread.CurrentThread.GetApartmentState();
        return workbooks;
    }

    public DiscoveredWorkbookSnapshot ReadSnapshot(
        string workbookKey,
        IReadOnlyList<int> worksheetIndexes,
        bool allowLargeSnapshot,
        IReadOnlyList<SparseWorksheetRead>? sparseWorksheets = null)
    {
        ApartmentState = Thread.CurrentThread.GetApartmentState();
        LastSparseWorksheets = sparseWorksheets;
        if (snapshot is not null && snapshot.WorkbookKey == workbookKey)
        {
            var selected = snapshot with
            {
                Worksheets = snapshot.Worksheets
                    .Select((sheet, index) => sheet with
                    {
                        WorksheetIndex = index + 1,
                        Sparse = sparseWorksheets?.Any(item => item.WorksheetIndex == index + 1) == true,
                        ReadCellCount = sparseWorksheets?.Any(item => item.WorksheetIndex == index + 1) == true
                            ? Math.Max(1, sheet.Rows.Sum(row => row.Cells.Count))
                            : sheet.ReadCellCount
                    })
                    .Where(sheet => worksheetIndexes.Contains(sheet.WorksheetIndex))
                    .ToArray()
            };
            var oversized = selected.Worksheets.FirstOrDefault(sheet => (long)sheet.RowCount * sheet.ColumnCount > BridgeProtocol.RecommendedSnapshotCells);
            if (oversized is not null)
            {
                var area = (long)oversized.RowCount * oversized.ColumnCount;
                if (area > BridgeProtocol.MaxSnapshotCells)
                {
                    throw new ExcelSnapshotLimitException(area, oversized.RowCount, oversized.ColumnCount);
                }
                if (!allowLargeSnapshot)
                {
                    throw new ExcelSnapshotConfirmationRequiredException(oversized.Name, area, oversized.RowCount, oversized.ColumnCount);
                }
            }
            return selected;
        }

        var workbook = workbooks.SingleOrDefault(item => item.WorkbookKey == workbookKey)
            ?? throw new ExcelWorkbookNotFoundException();
        return new DiscoveredWorkbookSnapshot(
            workbook.WorkbookKey,
            workbook.Name,
            workbook.IsReadOnly,
            false,
            workbook.Worksheets.Select((sheet, index) => new DiscoveredWorksheetSnapshot(
                sheet.WorksheetKey,
                sheet.Name,
                sheet.Visibility,
                1,
                1,
                1,
                1,
                "formula2",
                [],
                WorksheetIndex: index + 1))
                .Where(sheet => worksheetIndexes.Contains(sheet.WorksheetIndex))
                .ToArray());
    }

    public void ApplyChanges(
        string workbookKey,
        int worksheetIndex,
        string expectedWorksheetName,
        IReadOnlyList<ExcelCellChange> changes,
        IReadOnlyList<ExcelCellExpectation> guards,
        TemplateRowsOperation? templateRows = null)
    {
        ApartmentState = Thread.CurrentThread.GetApartmentState();
        AppliedWorkbookKey = workbookKey;
        AppliedWorksheetIndex = worksheetIndex;
        AppliedWorksheetName = expectedWorksheetName;
        AppliedChanges = changes;
        AppliedGuards = guards;
    }
}
