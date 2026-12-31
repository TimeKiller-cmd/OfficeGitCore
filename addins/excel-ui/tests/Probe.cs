using System;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Linq.Expressions;
using System.Xml.Linq;

public static class Probe
{
    [ComVisible(true), Guid("CC37B8C0-8695-45BF-9002-7A4D5B529C6E"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IProbeApplication
    {
        object ActiveWindow { [DispId(1)] [return: MarshalAs(UnmanagedType.IDispatch)] get; }
        object ActiveWorkbook { [DispId(2)] [return: MarshalAs(UnmanagedType.IDispatch)] get; }
    }

    [ComVisible(true), Guid("18727F67-1C02-4C09-99E6-1262776B756D"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IProbeWindow
    {
        [DispId(1)] int Hwnd { get; }
    }

    [ComVisible(true), Guid("9512A97E-7706-49CA-A8B1-5B0AB63B6144"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IProbeWorkbook
    {
        string FullName { [DispId(1)] [return: MarshalAs(UnmanagedType.BStr)] get; }
        [DispId(2)] bool Saved { get; }
    }

    [ComVisible(true), ClassInterface(ClassInterfaceType.None)]
    public sealed class ProbeApplication : IProbeApplication
    {
        public object ActiveWindow { get; set; }
        private object activeWorkbook;
        public object ActiveWorkbook
        {
            get
            {
                if (ThrowComException) throw new COMException("Expected probe COM exception.");
                return activeWorkbook;
            }
            set { activeWorkbook = value; }
        }
        public bool ThrowComException { get; set; }
    }

    [ComVisible(true), ClassInterface(ClassInterfaceType.None)]
    public sealed class ProbeWindow : IProbeWindow
    {
        public int Hwnd { get; set; }
    }

    [ComVisible(true), ClassInterface(ClassInterfaceType.None)]
    public sealed class ProbeWorkbook : IProbeWorkbook
    {
        public string FullName { get; set; }
        public bool Saved { get; set; }
    }

    [UnmanagedFunctionPointer(CallingConvention.StdCall)]
    private delegate int GetNames(IntPtr self, ref Guid iid,
        [MarshalAs(UnmanagedType.LPArray, ArraySubType = UnmanagedType.LPWStr)] string[] names,
        uint count, uint lcid, out int dispid);

    [UnmanagedFunctionPointer(CallingConvention.StdCall)]
    private delegate int RibbonUi(IntPtr self, [MarshalAs(UnmanagedType.BStr)] string ribbonId, out IntPtr xml);

    [UnmanagedFunctionPointer(CallingConvention.StdCall)]
    private delegate int StartupComplete(IntPtr self, ref IntPtr custom);

    [UnmanagedFunctionPointer(CallingConvention.StdCall)]
    private delegate int FactoryAvailable(IntPtr self, IntPtr factory);

    [UnmanagedFunctionPointer(CallingConvention.StdCall)]
    private delegate int ConnectApplication(IntPtr self, [MarshalAs(UnmanagedType.IDispatch)] object application,
        int mode, [MarshalAs(UnmanagedType.IDispatch)] object addin, ref IntPtr custom);

    private static void Require(bool passed, string operation)
    {
        if (!passed) throw new InvalidOperationException(operation);
    }

    private static void CheckHResult(int hr, string operation)
    {
        Require(hr == 0, string.Format("{0}: HRESULT 0x{1:X8}", operation, hr));
    }

    private static IntPtr Query(IntPtr unknown, Guid iid, string operation)
    {
        IntPtr result;
        CheckHResult(Marshal.QueryInterface(unknown, ref iid, out result), operation);
        Require(result != IntPtr.Zero, operation + " returned null");
        return result;
    }

    private static IntPtr Slot(IntPtr ptr, int index)
    {
        return Marshal.ReadIntPtr(Marshal.ReadIntPtr(ptr), index * IntPtr.Size);
    }

    private static void CheckName(IntPtr dispatch, string name, int expectedId)
    {
        var lookup = (GetNames)Marshal.GetDelegateForFunctionPointer(Slot(dispatch, 5), typeof(GetNames));
        Guid iid = Guid.Empty;
        int dispid;
        CheckHResult(lookup(dispatch, ref iid, new[] { name }, 1, 0, out dispid), "GetIDsOfNames " + name);
        Require(dispid == expectedId, string.Format("{0}: expected DISPID {1}, got {2}", name, expectedId, dispid));
    }

    private static T AttributeOf<T>(ICustomAttributeProvider provider) where T : Attribute
    {
        return (T)provider.GetCustomAttributes(typeof(T), false).SingleOrDefault();
    }

    private static bool SameType(Type expected, Type actual)
    {
        if (expected == actual) return true;
        if (expected.IsInterface && actual.IsInterface) return expected.GUID == actual.GUID;
        return expected.IsEnum && actual.IsEnum && expected.Name == actual.Name &&
            Enum.GetUnderlyingType(expected) == Enum.GetUnderlyingType(actual) &&
            Enum.GetNames(expected).SequenceEqual(Enum.GetNames(actual)) &&
            Enum.GetValues(expected).Cast<object>().Select(value => Convert.ToInt64(value)).SequenceEqual(
                Enum.GetValues(actual).Cast<object>().Select(value => Convert.ToInt64(value)));
    }

    private static void CheckParameter(ParameterInfo expected, ParameterInfo actual, string label)
    {
        Require(SameType(expected.ParameterType, actual.ParameterType), label + " type");
        Require(expected.IsIn == actual.IsIn && expected.IsOut == actual.IsOut &&
            expected.IsOptional == actual.IsOptional, label + " flags");
        var left = AttributeOf<MarshalAsAttribute>(expected);
        var right = AttributeOf<MarshalAsAttribute>(actual);
        Require(left == null ? right == null : right != null && left.Value == right.Value &&
            left.SafeArraySubType == right.SafeArraySubType, label + " marshaling");
    }

    private static MethodInfo[] CheckContract(Type expected, Type actual)
    {
        Require(expected.GUID == actual.GUID, expected.Name + " IID");
        Require((AttributeOf<TypeLibTypeAttribute>(expected).Value & TypeLibTypeFlags.FDual) != 0 &&
            AttributeOf<InterfaceTypeAttribute>(actual).Value == ComInterfaceType.InterfaceIsDual,
            expected.Name + " interface type");
        var expectedMethods = expected.GetMethods().OrderBy(method => method.MetadataToken).ToArray();
        var actualMethods = actual.GetMethods().OrderBy(method => method.MetadataToken).ToArray();
        Require(expectedMethods.Length == actualMethods.Length, expected.Name + " method count");
        for (int index = 0; index < expectedMethods.Length; index++)
        {
            var expectedMethod = expectedMethods[index];
            var actualMethod = actualMethods[index];
            string label = expected.Name + "." + expectedMethod.Name;
            Require(expectedMethod.Name == actualMethod.Name, label + " vtable order");
            Require(AttributeOf<DispIdAttribute>(expectedMethod).Value == AttributeOf<DispIdAttribute>(actualMethod).Value,
                label + " DISPID");
            Require((actualMethod.MethodImplementationFlags & MethodImplAttributes.PreserveSig) == 0,
                label + " HRESULT translation");
            CheckParameter(expectedMethod.ReturnParameter, actualMethod.ReturnParameter, label + " return");
            var expectedParams = expectedMethod.GetParameters();
            var actualParams = actualMethod.GetParameters();
            Require(expectedParams.Length == actualParams.Length, label + " parameter count");
            for (int parameter = 0; parameter < expectedParams.Length; parameter++)
                CheckParameter(expectedParams[parameter], actualParams[parameter], label + " argument " + parameter);
        }
        Console.WriteLine("ABI: {0} {1}", expected.Name, expected.GUID);
        return expectedMethods;
    }

    private static void CheckDispatch(object connect, MethodInfo[] lifecycle, Type ribbon, Type consumer)
    {
        var unknown = Marshal.GetIUnknownForObject(connect);
        try
        {
            var lifetime = Query(unknown, lifecycle[0].DeclaringType.GUID, "IDTExtensibility2");
            try
            {
                foreach (var method in lifecycle)
                    CheckName(lifetime, method.Name, AttributeOf<DispIdAttribute>(method).Value);
                var onConnection = (ConnectApplication)Marshal.GetDelegateForFunctionPointer(Slot(lifetime, 7), typeof(ConnectApplication));
                var application = new ProbeApplication
                {
                    ActiveWindow = new ProbeWindow { Hwnd = 27 },
                    ActiveWorkbook = new ProbeWorkbook { FullName = @"C:\probe\saved.xlsx", Saved = true }
                };
                IntPtr custom = IntPtr.Zero;
                Console.WriteLine("Probe: calling OnConnection with managed mock IDispatch.");
                CheckHResult(onConnection(lifetime, application, 1, null, ref custom), "OnConnection vtable and IDispatch marshalling");
                Console.WriteLine("Probe: OnConnection passed.");
                CheckWorkbookState(connect, 27, @"C:\probe\saved.xlsx", true, "Excel 已保存");
                ((ProbeWorkbook)application.ActiveWorkbook).Saved = false;
                CheckWorkbookState(connect, 27, @"C:\probe\saved.xlsx", false, "Excel 有未保存修改");
                CheckUnsavedCommitGuard(connect.GetType().Assembly);
                ((ProbeApplication)application).ThrowComException = true;
                CheckWorkbookState(connect, 27, null, false, "暂时无法读取工作簿状态");
                ((ProbeApplication)application).ThrowComException = false;
                ((ProbeApplication)application).ActiveWorkbook = null;
                CheckWorkbookState(connect, 27, null, false, "没有活动工作簿");
                ((ProbeApplication)application).ActiveWindow = new ProbeWindow { Hwnd = 28 };
                CheckWorkbookState(connect, 27, null, false, "请激活此窗格所在的工作簿窗口");

                var startup = (StartupComplete)Marshal.GetDelegateForFunctionPointer(Slot(lifetime, 10), typeof(StartupComplete));
                CheckHResult(startup(lifetime, ref custom), "OnStartupComplete vtable call");
            }
            finally { Marshal.Release(lifetime); }

            var factoryConsumer = Query(unknown, consumer.GUID, "ICustomTaskPaneConsumer");
            try
            {
                CheckName(factoryConsumer, "CTPFactoryAvailable", 1);
                var available = (FactoryAvailable)Marshal.GetDelegateForFunctionPointer(Slot(factoryConsumer, 7), typeof(FactoryAvailable));
                CheckHResult(available(factoryConsumer, IntPtr.Zero), "CTPFactoryAvailable vtable call");
            }
            finally { Marshal.Release(factoryConsumer); }

            var ribbonEntry = Query(unknown, ribbon.GUID, "IRibbonExtensibility");
            string[] callbacks;
            try
            {
                CheckName(ribbonEntry, "GetCustomUI", 1);
                var getUI = (RibbonUi)Marshal.GetDelegateForFunctionPointer(Slot(ribbonEntry, 7), typeof(RibbonUi));
                IntPtr xml;
                CheckHResult(getUI(ribbonEntry, "Microsoft.Excel.Workbook", out xml), "GetCustomUI vtable call");
                try
                {
                    XNamespace ns = "http://schemas.microsoft.com/office/2006/01/customui";
                    callbacks = XDocument.Parse(Marshal.PtrToStringBSTR(xml)).Descendants(ns + "button")
                        .Select(button => (string)button.Attribute("onAction")).ToArray();
                }
                finally { Marshal.FreeBSTR(xml); }
            }
            finally { Marshal.Release(ribbonEntry); }

            var expected = new[] { "OnCommit", "OnHistory", "OnRefresh" };
            Require(callbacks.SequenceEqual(expected), "Ribbon XML button actions");
            var dispatch = Query(unknown, new Guid("00020400-0000-0000-C000-000000000046"), "default IDispatch");
            try
            {
                for (int index = 0; index < expected.Length; index++) CheckName(dispatch, expected[index], index + 1);
            }
            finally { Marshal.Release(dispatch); }
        }
        finally { Marshal.Release(unknown); }
    }

    private static void CheckWorkbookState(object connect, int windowId, string expectedPath, bool expectedSaved, string expectedLabel)
    {
        var method = connect.GetType().GetMethod("ReadWorkbook", BindingFlags.Instance | BindingFlags.NonPublic);
        var state = method.Invoke(connect, new object[] { windowId });
        var type = state.GetType();
        var path = (string)type.GetField("Path", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(state);
        var saved = (bool)type.GetField("Saved", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(state);
        var label = (string)type.GetField("Label", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(state);
        Require(path == expectedPath && saved == expectedSaved && label.IndexOf(expectedLabel, StringComparison.Ordinal) >= 0,
            "Workbook state: " + label);
        Console.WriteLine("Workbook: {0}", label);
    }

    private static object CreateUnsavedWorkbookState()
    {
        var state = Activator.CreateInstance(workbookStateType, true);
        workbookStateType.GetField("Path", BindingFlags.Instance | BindingFlags.NonPublic).SetValue(state, @"C:\probe\unsaved.xlsx");
        workbookStateType.GetField("Label", BindingFlags.Instance | BindingFlags.NonPublic).SetValue(state, "unsaved.xlsx · Excel 有未保存修改");
        workbookStateType.GetField("Saved", BindingFlags.Instance | BindingFlags.NonPublic).SetValue(state, false);
        return state;
    }

    private static Type workbookStateType;

    private static void CheckUnsavedCommitGuard(Assembly addin)
    {
        workbookStateType = addin.GetType("OfficeGit.ExcelAddin.WorkbookState", true);
        var paneType = addin.GetType("OfficeGit.ExcelAddin.HistoryPaneControl", true);
        var pane = Activator.CreateInstance(paneType, true);
        var readerType = typeof(Func<>).MakeGenericType(workbookStateType);
        var stateFactory = Expression.Lambda(readerType, Expression.Convert(
            Expression.Call(typeof(Probe).GetMethod("CreateUnsavedWorkbookState", BindingFlags.Static | BindingFlags.NonPublic)),
            workbookStateType)).Compile();
        paneType.GetMethod("Bind", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(pane, new[] { stateFactory });
        paneType.GetField("displayedPath", BindingFlags.Instance | BindingFlags.NonPublic)
            .SetValue(pane, @"C:\probe\unsaved.xlsx");
        ((Task)paneType.GetMethod("RefreshAsync", BindingFlags.Instance | BindingFlags.NonPublic)
            .Invoke(pane, new object[] { true })).GetAwaiter().GetResult();
        var state = (System.Windows.Forms.Label)paneType.GetField("state", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(pane);
        Require(state.Text.IndexOf("请先在 Excel 中保存工作簿", StringComparison.Ordinal) >= 0,
            "unsaved workbook commit guard");
        Console.WriteLine("PASS: unsaved workbook rejected before OfficeGit status or commit calls.");
        ((IDisposable)pane).Dispose();
    }

    [STAThread]
    private static int Main(string[] args)
    {
        try
        {
            Require(args.Length == 3, "Usage: Probe.exe Extensibility.dll office.dll OfficeGit.ExcelAddin.dll");
            var vendor = Assembly.LoadFrom(args[0]);
            var office = Assembly.LoadFrom(args[1]);
            var addin = Assembly.LoadFrom(args[2]);
            Func<string, Type> local = name => addin.GetType("OfficeGit.ExcelAddin." + name, true);
            Func<string, Type> pia = name => office.GetType("Microsoft.Office.Core." + name, true);
            var lifecycle = CheckContract(vendor.GetType("Extensibility.IDTExtensibility2", true), local("IDTExtensibility2"));
            var ribbon = pia("IRibbonExtensibility");
            var consumer = pia("ICustomTaskPaneConsumer");
            foreach (var type in new[] { ribbon, consumer, pia("ICTPFactory"), pia("_CustomTaskPane") })
                CheckContract(type, local(type.Name));
            CheckDispatch(Activator.CreateInstance(local("Connect")), lifecycle, ribbon, consumer);
            Console.WriteLine("PASS: COM ABI and Ribbon DISPIDs OnCommit=1, OnHistory=2, OnRefresh=3 (no Excel host).");
            return 0;
        }
        catch (Exception error)
        {
            Console.Error.WriteLine(error);
            return 1;
        }
    }
}
