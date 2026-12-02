using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

namespace SheetSql.ExcelBridge;

public sealed class RotExcelDiscoverySource : IExcelDiscoverySource
{
    private const uint ObjIdNativeObjectModel = 0xFFFFFFF0;
    private static readonly Guid IidDispatch = new("00020400-0000-0000-C000-000000000046");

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
