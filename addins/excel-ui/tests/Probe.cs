using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Linq.Expressions;
using System.Web.Script.Serialization;
using System.Xml.Linq;
using OfficeGit.ExcelAddin;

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

    [ComVisible(true), Guid("6B941E04-80E9-4EAE-A747-2575DF4BD2C4"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IProbeRibbonControl
    {
        string Id { [DispId(1)] [return: MarshalAs(UnmanagedType.BStr)] get; }
    }

    [ComVisible(true), ClassInterface(ClassInterfaceType.None)]
    public sealed class ProbeRibbonControl : IProbeRibbonControl
    {
        public ProbeRibbonControl(string id) { Id = id; }
        public string Id { get; private set; }
    }

    [ComVisible(true), ClassInterface(ClassInterfaceType.None), ComDefaultInterface(typeof(_CustomTaskPane))]
    public sealed class ProbeTaskPane : _CustomTaskPane
    {
        public ProbeTaskPane(object window, HistoryPaneControl content)
        {
            Window = window;
            ContentControl = content;
        }

        public string Title { get; set; }
        public object Application { get { return null; } }
        public object Window { get; private set; }
        public bool Visible { get; set; }
        public object ContentControl { get; private set; }
        public int Height { get; set; }
        public int Width { get; set; }
        public MsoCTPDockPosition DockPosition { get; set; }
        public MsoCTPDockPositionRestrict DockPositionRestrict { get; set; }
        public bool Deleted { get; private set; }
        public void Delete() { Deleted = true; }
    }

    [ComVisible(true), ClassInterface(ClassInterfaceType.None), ComDefaultInterface(typeof(ICTPFactory))]
    public sealed class ProbeTaskPaneFactory : ICTPFactory
    {
        public readonly List<ProbeTaskPane> Panes = new List<ProbeTaskPane>();
        public readonly List<string> Calls = new List<string>();

        public _CustomTaskPane CreateCTP(string progId, string title, object parent)
        {
            Require(progId == "OfficeGit.ExcelAddin.HistoryPane", "CTP ProgID marshaling");
            Require(title == "OfficeGit 提交历史", "CTP title marshaling");
            Require(parent != null, "CTP parent marshaling");
            Calls.Add(progId + "|" + title);
            var pane = new ProbeTaskPane(parent, new HistoryPaneControl()) { Title = title };
            Panes.Add(pane);
            return pane;
        }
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

    [StructLayout(LayoutKind.Sequential)]
    private struct DispatchParameters
    {
        internal IntPtr Arguments;
        internal IntPtr NamedArgumentIds;
        internal uint ArgumentCount;
        internal uint NamedArgumentCount;
    }

    [UnmanagedFunctionPointer(CallingConvention.StdCall)]
    private delegate int DispatchInvoke(IntPtr self, int memberId, ref Guid iid, uint localeId,
        ushort flags, ref DispatchParameters parameters, IntPtr result, IntPtr exceptionInfo, out uint argumentError);

    private sealed class FakeCoreCall
    {
        public string[] Args { get; set; }
    }

    private static string coreLogPath;
    private static readonly JavaScriptSerializer Serializer = new JavaScriptSerializer();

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

    private static int InvokeDispatch(IntPtr dispatch, int memberId, params object[] arguments)
    {
        var nativeArguments = IntPtr.Zero;
        try
        {
            if (arguments.Length != 0)
            {
                nativeArguments = Marshal.AllocCoTaskMem(16 * arguments.Length);
                for (int index = 0; index < arguments.Length; index++)
                    Marshal.GetNativeVariantForObject(arguments[arguments.Length - index - 1],
                        IntPtr.Add(nativeArguments, index * 16));
            }
            var parameters = new DispatchParameters
            {
                Arguments = nativeArguments,
                ArgumentCount = (uint)arguments.Length
            };
            Guid iid = Guid.Empty;
            uint argumentError;
            var invoke = (DispatchInvoke)Marshal.GetDelegateForFunctionPointer(Slot(dispatch, 6), typeof(DispatchInvoke));
            int hr = invoke(dispatch, memberId, ref iid, 0, 1, ref parameters, IntPtr.Zero, IntPtr.Zero, out argumentError);
            Console.WriteLine("IDispatch.Invoke DISPID={0} argc={1} HRESULT=0x{2:X8} argerr={3}",
                memberId, arguments.Length, hr, argumentError);
            return hr;
        }
        finally
        {
            if (nativeArguments != IntPtr.Zero)
            {
                for (int index = 0; index < arguments.Length; index++) VariantClear(IntPtr.Add(nativeArguments, index * 16));
                Marshal.FreeCoTaskMem(nativeArguments);
            }
        }
    }

    [DllImport("oleaut32.dll")]
    private static extern int VariantClear(IntPtr variant);

    private static List<FakeCoreCall> ReadCoreCalls()
    {
        var calls = new List<FakeCoreCall>();
        if (!File.Exists(coreLogPath)) return calls;
        foreach (string line in File.ReadAllLines(coreLogPath))
            calls.Add(Serializer.Deserialize<FakeCoreCall>(line));
        return calls;
    }

    private static List<FakeCoreCall> WaitForCoreCalls(int count)
    {
        var limit = DateTime.UtcNow.AddSeconds(20);
        List<FakeCoreCall> calls;
        do
        {
            calls = ReadCoreCalls();
            if (calls.Count >= count) return calls;
            System.Windows.Forms.Application.DoEvents();
            Thread.Sleep(25);
        }
        while (DateTime.UtcNow < limit);
        throw new TimeoutException(string.Format("Fake Core received {0} calls; expected at least {1}.", calls.Count, count));
    }

    private static void WaitForPaneIdle(object pane)
    {
        var busy = pane.GetType().GetField("busy", BindingFlags.Instance | BindingFlags.NonPublic);
        var limit = DateTime.UtcNow.AddSeconds(20);
        while ((bool)busy.GetValue(pane) && DateTime.UtcNow < limit)
        {
            System.Windows.Forms.Application.DoEvents();
            Thread.Sleep(10);
        }
        Require(!(bool)busy.GetValue(pane), "history pane async operation completed");
    }

    private static void WaitForTaskWithMessagePump(Task task)
    {
        var limit = DateTime.UtcNow.AddSeconds(20);
        while (!task.IsCompleted && DateTime.UtcNow < limit)
        {
            System.Windows.Forms.Application.DoEvents();
            Thread.Sleep(10);
        }
        Require(task.IsCompleted, "asynchronous test task completed");
        task.GetAwaiter().GetResult();
    }

    private static void RequireCall(FakeCoreCall call, string command, string path)
    {
        Require(call.Args.Length >= 2 && call.Args[0] == command && call.Args[1] == path,
            "Fake Core command/path: " + string.Join(" ", call.Args));
        Require(call.Args.Contains("--workspace") && call.Args.Contains(Path.GetDirectoryName(path)),
            "Fake Core workspace identity: " + string.Join(" ", call.Args));
        Require(call.Args.Contains("--json"), "Fake Core JSON mode");
    }

    private static void CheckOfflineHost(string probeExe, Assembly addin)
    {
        string scenario = Path.Combine(Path.GetDirectoryName(probeExe), "ctpfactory-scenario-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(scenario);
        coreLogPath = Path.Combine(scenario, "fake-core.jsonl");
        string savedPath = Path.Combine(scenario, "synthetic workspace", "saved identity.xlsx");
        string otherPath = Path.Combine(scenario, "synthetic workspace", "second identity.xlsx");
        string workspace = Path.GetDirectoryName(savedPath);
        Directory.CreateDirectory(Path.Combine(workspace, ".officegit"));
        File.WriteAllText(savedPath, "synthetic offline workbook one");
        File.WriteAllText(otherPath, "synthetic offline workbook two");
        Environment.SetEnvironmentVariable("OFFICEGIT_BIN", probeExe);
        string directLog = Path.Combine(scenario, "fake-core-direct.jsonl");
        Environment.SetEnvironmentVariable("OFFICEGIT_FAKE_LOG", directLog);
        var bridgeType = addin.GetType("OfficeGit.ExcelAddin.OfficeGitBridge", true);
        var bridge = Activator.CreateInstance(bridgeType, true);
        var directStatus = ((Task<Dictionary<string, object>>)bridgeType.GetMethod("StatusAsync",
            BindingFlags.Instance | BindingFlags.NonPublic).Invoke(bridge, new object[] { savedPath })).GetAwaiter().GetResult();
        Require(directStatus["documentId"].ToString() == "document-saved", "fake Core bridge status response");
        Require(ReadCoreCalls().Count == 0, "fake Core logging isolation");
        Require(File.Exists(directLog), "fake Core direct execution log");
        Console.WriteLine("PASS: production OfficeGitBridge launched the local fake Core and parsed synthetic status JSON.");
        Environment.SetEnvironmentVariable("OFFICEGIT_FAKE_LOG", coreLogPath);

        var application = new ProbeApplication
        {
            ActiveWindow = new ProbeWindow { Hwnd = 7001 },
            ActiveWorkbook = new ProbeWorkbook { FullName = savedPath, Saved = true }
        };
        var connect = Activator.CreateInstance(addin.GetType("OfficeGit.ExcelAddin.Connect", true));
        Array empty = new object[0];
        ((IDTExtensibility2)connect).OnConnection(application, ext_ConnectMode.ext_cm_Startup, null, ref empty);
        var factory = new ProbeTaskPaneFactory();
        ((ICustomTaskPaneConsumer)connect).CTPFactoryAvailable(factory);
        IntPtr connectUnknown = Marshal.GetIUnknownForObject(connect);
        try
        {
            var callback = Query(connectUnknown, new Guid("00020400-0000-0000-C000-000000000046"), "offline callback IDispatch");
            try
            {
                Require(InvokeDispatch(callback, 1, new ProbeRibbonControl("OfficeGitCommit")) == 0, "OnCommit HRESULT");
                var initialState = (System.Windows.Forms.Label)addin.GetType("OfficeGit.ExcelAddin.HistoryPaneControl", true)
                    .GetField("state", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(factory.Panes[0].ContentControl);
                List<FakeCoreCall> calls;
                try { calls = WaitForCoreCalls(2); }
                catch
                {
                    Console.WriteLine("OnCommit pane after timeout: " + initialState.Text);
                    throw;
                }
                WaitForPaneIdle(factory.Panes[0].ContentControl);
                Require(factory.Panes.Count == 1 && factory.Calls.Count == 1, "OnCommit CTP create count");
                Require(factory.Panes[0].Visible && factory.Panes[0].Width == 410, "OnCommit CTP visible and width");
                Require(((ProbeWindow)factory.Panes[0].Window).Hwnd == 7001, "OnCommit CTP parent window identity");
                RequireCall(calls[0], "status", savedPath);
                RequireCall(calls[1], "log", savedPath);
                Console.WriteLine("PASS: OnCommit Invoke created one visible 410px pane for window 7001; status/log carried the exact saved identity.");

                Require(InvokeDispatch(callback, 2, new ProbeRibbonControl("OfficeGitHistory")) == 0, "OnHistory HRESULT");
                calls = WaitForCoreCalls(4);
                WaitForPaneIdle(factory.Panes[0].ContentControl);
                Require(factory.Panes.Count == 1 && factory.Calls.Count == 1, "same-window CTP reuse");
                Require(factory.Panes[0].Visible, "same-window CTP remains visible");
                RequireCall(calls[2], "status", savedPath);
                RequireCall(calls[3], "log", savedPath);
                Console.WriteLine("PASS: OnHistory Invoke reused the same CTP and status/log sequence.");

                application.ActiveWindow = new ProbeWindow { Hwnd = 7002 };
                application.ActiveWorkbook = new ProbeWorkbook { FullName = otherPath, Saved = true };
                Require(InvokeDispatch(callback, 3, new ProbeRibbonControl("OfficeGitRefresh")) == 0, "OnRefresh HRESULT");
                calls = WaitForCoreCalls(6);
                WaitForPaneIdle(factory.Panes[1].ContentControl);
                Require(factory.Panes.Count == 2 && factory.Calls.Count == 2, "cross-window CTP isolation");
                Require(factory.Panes[1].Visible && factory.Panes[1].Width == 410 &&
                    ((ProbeWindow)factory.Panes[1].Window).Hwnd == 7002, "second window CTP properties");
                RequireCall(calls[4], "status", otherPath);
                RequireCall(calls[5], "log", otherPath);
                Console.WriteLine("PASS: OnRefresh Invoke created an independent CTP for window 7002 and workbook two.");

                var paneType = addin.GetType("OfficeGit.ExcelAddin.HistoryPaneControl", true);
                var stateField = paneType.GetField("state", BindingFlags.Instance | BindingFlags.NonPublic);
                var stateLabel = (System.Windows.Forms.Label)stateField.GetValue(factory.Panes[1].ContentControl);
                Require(stateLabel.Text.Contains("dirty") || stateLabel.Text.Contains("有变更"),
                    "saved workbook fake Core status reached the pane");
                var message = (System.Windows.Forms.TextBox)paneType.GetField("message", BindingFlags.Instance | BindingFlags.NonPublic)
                    .GetValue(factory.Panes[0].ContentControl);
                var tracked = (bool)paneType.GetField("tracked", BindingFlags.Instance | BindingFlags.NonPublic)
                    .GetValue(factory.Panes[0].ContentControl);
                Require(tracked, "saved workbook is tracked before commit");
                message.Text = "synthetic offline commit";
                application.ActiveWindow = factory.Panes[0].Window;
                application.ActiveWorkbook = new ProbeWorkbook { FullName = savedPath, Saved = false };
                var refresh = paneType.GetMethod("RefreshAsync", BindingFlags.Instance | BindingFlags.NonPublic);
                WaitForTaskWithMessagePump((Task)refresh.Invoke(factory.Panes[0].ContentControl, new object[] { true }));
                WaitForPaneIdle(factory.Panes[0].ContentControl);
                calls = ReadCoreCalls();
                Require(calls.Count == 6, "unsaved workbook invoked fake Core status/commit");
                stateLabel = (System.Windows.Forms.Label)stateField.GetValue(factory.Panes[0].ContentControl);
                Require(stateLabel.Text.Contains("请先在 Excel 中保存工作簿"), "unsaved workbook commit rejection");
                Console.WriteLine("PASS: unsaved synthetic workbook was rejected before any additional fake Core status/commit call.");

                application.ActiveWorkbook = new ProbeWorkbook { FullName = savedPath, Saved = true };
                WaitForTaskWithMessagePump((Task)refresh.Invoke(factory.Panes[0].ContentControl, new object[] { true }));
                calls = WaitForCoreCalls(10);
                WaitForPaneIdle(factory.Panes[0].ContentControl);
                RequireCall(calls[6], "status", savedPath);
                RequireCall(calls[7], "commit", savedPath);
                RequireCall(calls[8], "status", savedPath);
                RequireCall(calls[9], "log", savedPath);
                Require(Array.IndexOf(calls[7].Args, "synthetic offline commit") > 0 &&
                    Array.IndexOf(calls[7].Args, "head-saved") > 0,
                    "saved synthetic workbook commit message/expected-head identity");
                Console.WriteLine("PASS: saved synthetic workbook used the exact expected identity and status/commit/status/log order; calls=10.");
            }
            finally { Marshal.Release(callback); }
        }
        finally { Marshal.Release(connectUnknown); }
        foreach (var pane in factory.Panes)
        {
            ((IDisposable)pane.ContentControl).Dispose();
            pane.Delete();
        }
        Environment.SetEnvironmentVariable("OFFICEGIT_BIN", null);
        Environment.SetEnvironmentVariable("OFFICEGIT_FAKE_LOG", null);
    }

    private static int RunFakeCore(string[] args)
    {
        Require(args.Length >= 3, "fake Core usage");
        string log = Environment.GetEnvironmentVariable("OFFICEGIT_FAKE_LOG");
        Require(!string.IsNullOrEmpty(log), "fake Core log environment");
        File.AppendAllText(log, Serializer.Serialize(new FakeCoreCall { Args = args }) + Environment.NewLine, new UTF8Encoding(false));
        string command = args[0];
        var data = new Dictionary<string, object>();
        if (command == "status")
        {
            data["documentId"] = "document-saved";
            data["head"] = "head-saved";
            data["diskState"] = "dirty";
        }
        else if (command == "log") data["revisions"] = new object[0];
        else if (command != "commit") return 2;
        Console.WriteLine(Serializer.Serialize(new Dictionary<string, object>
        {
            { "v", 1 }, { "ok", true }, { "data", data }
        }));
        return 0;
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
            if (args.Length != 0 && (args[0] == "status" || args[0] == "log" || args[0] == "commit"))
                return RunFakeCore(args);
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
            CheckOfflineHost(Path.GetFullPath(Environment.GetCommandLineArgs()[0]), addin);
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
