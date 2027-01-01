using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Linq.Expressions;
using System.Web.Script.Serialization;
using System.Windows.Forms;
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
            content.ParentChanged += (sender, args) =>
            {
                var control = (HistoryPaneControl)sender;
                if (control.Parent != null) OwnerForm = control.FindForm();
            };
        }

        public string Title { get; set; }
        public object Application { get { return null; } }
        public object Window { get; private set; }
        public Form OwnerForm { get; set; }
        private bool visible;
        public bool Visible
        {
            get { return visible; }
            set
            {
                TracePia("pane-visible-enter=" + value);
                visible = value;
                if (OwnerForm != null && OwnerForm.Visible != value) OwnerForm.Visible = value;
                TracePia("pane-visible-exit=" + value);
            }
        }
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
        public object LastParent { get; private set; }

        public _CustomTaskPane CreateCTP(string progId, string title, object parent)
        {
            Require(progId == "OfficeGit.ExcelAddin.HistoryPane", "CTP ProgID marshaling");
            Require(title == "OfficeGit 提交历史", "CTP title marshaling");
            Require(parent != null, "CTP parent marshaling");
            LastParent = parent;
            Calls.Add(progId + "|" + title);
            var pane = new ProbeTaskPane(parent, new HistoryPaneControl()) { Title = title };
            pane.OwnerForm = new Form { Text = title, Width = 460, Height = 360, ShowInTaskbar = false };
            pane.OwnerForm.Controls.Add((Control)pane.ContentControl);
            pane.OwnerForm.Show();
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
        public int ProcessId { get; set; }
        public int Sequence { get; set; }
        public string Stdout { get; set; }
        public string Stderr { get; set; }
        public int ExitCode { get; set; }
    }

    private sealed class FakeCoreStartup
    {
        public int ProcessId { get; set; }
        public bool Is64Bit { get; set; }
        public string[] Args { get; set; }
    }

    [DllImport("ole32.dll")]
    private static extern int CreateStreamOnHGlobal(IntPtr memory, bool deleteOnRelease,
        out System.Runtime.InteropServices.ComTypes.IStream stream);

    [DllImport("ole32.dll")]
    private static extern int GetHGlobalFromStream(System.Runtime.InteropServices.ComTypes.IStream stream, out IntPtr memory);

    [DllImport("kernel32.dll")]
    private static extern IntPtr GlobalLock(IntPtr memory);

    [DllImport("kernel32.dll")]
    private static extern bool GlobalUnlock(IntPtr memory);

    [DllImport("kernel32.dll", EntryPoint = "GlobalSize")]
    private static extern UIntPtr GlobalSizeNative(IntPtr memory);

    [DllImport("ole32.dll")]
    private static extern int CoMarshalInterface(System.Runtime.InteropServices.ComTypes.IStream stream,
        ref Guid iid, IntPtr unknown, int destinationContext, IntPtr destinationContextData, int marshalFlags);

    [DllImport("ole32.dll")]
    private static extern int CoReleaseMarshalData(System.Runtime.InteropServices.ComTypes.IStream stream);

    [DllImport("ole32.dll")]
    private static extern int CoUnmarshalInterface(System.Runtime.InteropServices.ComTypes.IStream stream,
        ref Guid iid, out IntPtr value);

    [DllImport("ole32.dll")]
    private static extern int CoWaitForMultipleHandles(uint flags, uint timeoutMilliseconds, uint handleCount,
        IntPtr[] handles, out uint signaledIndex);

    private static string coreLogPath;
    private static string bridgeLogPath;
    private static readonly JavaScriptSerializer Serializer = new JavaScriptSerializer();
    private static void TracePia(string entry)
    {
        string path = Environment.GetEnvironmentVariable("OFFICEGIT_PIA_PARENT_TRACE");
        if (!string.IsNullOrEmpty(path)) File.AppendAllText(path, entry + Environment.NewLine, new UTF8Encoding(false));
    }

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

    private static void CheckRejectedQuery(object value, string label)
    {
        var unknown = Marshal.GetIUnknownForObject(value);
        IntPtr queried = IntPtr.Zero;
        try
        {
            Guid iid = new Guid("7C88D1A7-73B5-4244-B907-1AF0DCE8468B");
            int hr = Marshal.QueryInterface(unknown, ref iid, out queried);
            Console.WriteLine("IUnknown::QueryInterface {0} unsupported IID={1} HRESULT=0x{2:X8} ptr={3}.",
                label, iid, hr, queried != IntPtr.Zero);
            Require(hr == unchecked((int)0x80004002) && queried == IntPtr.Zero,
                label + " must reject an unsupported IID with E_NOINTERFACE and a null pointer");
        }
        finally
        {
            if (queried != IntPtr.Zero) Marshal.Release(queried);
            Marshal.Release(unknown);
        }
    }

    private static void CheckPiaFactoryPane(Assembly office)
    {
        var piaFactoryType = office.GetType("Microsoft.Office.Core.ICTPFactory", true);
        var piaFactory = new ProbeTaskPaneFactory();
        CheckRejectedQuery(piaFactory, "nonempty ICTPFactory");
        string marshalPath = Path.Combine(Path.GetDirectoryName(Environment.GetCommandLineArgs()[0]),
            "pia-factory-" + Guid.NewGuid().ToString("N") + ".bin");
        string resultPath = Path.Combine(Path.GetDirectoryName(Environment.GetCommandLineArgs()[0]),
            "pia-result-" + Guid.NewGuid().ToString("N") + ".txt");
        string parentTrace = resultPath + ".parenttrace";
        Environment.SetEnvironmentVariable("OFFICEGIT_PIA_PARENT_TRACE", parentTrace);
        var unknown = Marshal.GetIUnknownForObject(piaFactory);
        IntPtr queried = IntPtr.Zero;
        System.Runtime.InteropServices.ComTypes.IStream stream = null;
        try
        {
            Guid iid = piaFactoryType.GUID;
            int hr = Marshal.QueryInterface(unknown, ref iid, out queried);
            Console.WriteLine("IUnknown::QueryInterface nonempty ICTPFactory IID={0} HRESULT=0x{1:X8} ptr={2}.",
                iid, hr, queried != IntPtr.Zero);
            CheckHResult(hr, "nonempty ICTPFactory PIA IID QueryInterface");
            Require(queried != IntPtr.Zero, "factory QI returned null");
            CheckHResult(CreateStreamOnHGlobal(IntPtr.Zero, true, out stream), "CreateStreamOnHGlobal factory");
            CheckHResult(CoMarshalInterface(stream, ref iid, queried, 2, IntPtr.Zero, 0), "CoMarshalInterface factory");
            IntPtr memory;
            CheckHResult(GetHGlobalFromStream(stream, out memory), "GetHGlobalFromStream factory");
            int length = checked((int)GlobalSizeNative(memory).ToUInt64());
            IntPtr locked = GlobalLock(memory);
            Require(locked != IntPtr.Zero && length > 0, "marshaled factory COM stream data");
            try
            {
                var bytes = new byte[length];
                Marshal.Copy(locked, bytes, 0, length);
                File.WriteAllBytes(marshalPath, bytes);
            }
            finally { GlobalUnlock(memory); }
            Console.WriteLine("PASS: nonempty factory passed explicit QI and marshaled to an isolated PIA client process.");
        }
        finally
        {
            if (queried != IntPtr.Zero) Marshal.Release(queried);
            Marshal.Release(unknown);
        }

        var start = new ProcessStartInfo(Environment.GetCommandLineArgs()[0],
            Quote("pia-factory") + " " + Quote(marshalPath) + " " + Quote(resultPath) + " " +
            Quote(office.Location))
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true
        };
        using (var process = Process.Start(start))
        {
            Task<string> stdout = process.StandardOutput.ReadToEndAsync();
            Task<string> stderr = process.StandardError.ReadToEndAsync();
            DateTime limit = DateTime.UtcNow.AddSeconds(60);
            var waitHandles = new[] { process.Handle };
            while (!process.HasExited && DateTime.UtcNow < limit)
            {
                uint signaledIndex;
                int hr = CoWaitForMultipleHandles(10, 100, 1, waitHandles, out signaledIndex);
                System.Windows.Forms.Application.DoEvents();
                if (hr != 0 && hr != unchecked((int)0x80010115))
                    CheckHResult(hr, "COM-aware STA wait for PIA RCW client");
            }
            if (!process.HasExited)
            {
                string stage = resultPath + ".stage";
                if (File.Exists(stage)) Console.WriteLine("PIA client stage: " + File.ReadAllText(stage));
                if (File.Exists(parentTrace)) Console.WriteLine("PIA parent trace: " + File.ReadAllText(parentTrace));
                process.Kill();
                throw new TimeoutException("PIA factory client process did not finish.");
            }
            Console.Write(stdout.GetAwaiter().GetResult());
            Console.Error.Write(stderr.GetAwaiter().GetResult());
            Require(process.ExitCode == 0, "PIA factory client exit " + process.ExitCode);
        }
        var clientResult = Serializer.Deserialize<Dictionary<string, object>>(File.ReadAllText(resultPath));
        Require((string)clientResult["parent"] == "7117" && (string)clientResult["title"] == "OfficeGit 提交历史" &&
            (string)clientResult["width"] == "437" && (string)clientResult["visible"] == "True" &&
            (string)clientResult["deleted"] == "True", "PIA client RCW member values and Delete");
        Require(piaFactory.Calls.Count == 1 && piaFactory.Panes.Count == 1 &&
            piaFactory.Panes[0].Width == 437 && piaFactory.Panes[0].Visible && piaFactory.Panes[0].Deleted,
            "marshaled PIA factory/pane calls reached nonempty fake COM objects");
        CheckRejectedQuery(piaFactory.Panes[0], "nonempty _CustomTaskPane");
        Console.WriteLine("PASS: isolated PIA RCW called CreateCTP and pane Title/Width/Visible/Delete with verified HRESULTs and parameters.");
        if (stream != null) Marshal.ReleaseComObject(stream);
        Console.WriteLine("PIA probe: marshal stream released.");
        Require(piaFactory.LastParent != null, "PIA CreateCTP parent COM parameter was received by the fake factory");
        ((IDisposable)piaFactory.Panes[0].ContentControl).Dispose();
        Console.WriteLine("PIA probe: pane control disposed.");
        piaFactory.Panes[0].OwnerForm.Dispose();
        File.Delete(marshalPath);
        File.Delete(resultPath);
        Environment.SetEnvironmentVariable("OFFICEGIT_PIA_PARENT_TRACE", null);
        Console.WriteLine("PASS: PIA RCW Delete reached the fake pane; both successful QI references were released.");
    }

    private static string Quote(string value)
    {
        return "\"" + value.Replace("\"", "\\\"") + "\"";
    }

    private static int RunPiaFactoryClient(string marshalPath, string resultPath, string officePath)
    {
        File.WriteAllText(resultPath + ".stage", "client-start");
        var office = Assembly.LoadFrom(officePath);
        var piaFactoryType = office.GetType("Microsoft.Office.Core.ICTPFactory", true);
        var piaPaneType = office.GetType("Microsoft.Office.Core._CustomTaskPane", true);
        byte[] bytes = File.ReadAllBytes(marshalPath);
        IntPtr memory = Marshal.AllocHGlobal(bytes.Length);
        try
        {
            Marshal.Copy(bytes, 0, memory, bytes.Length);
            System.Runtime.InteropServices.ComTypes.IStream stream;
            CheckHResult(CreateStreamOnHGlobal(memory, true, out stream), "CreateStreamOnHGlobal client");
            memory = IntPtr.Zero;
            IntPtr marshaledFactory = IntPtr.Zero;
            Guid iid = piaFactoryType.GUID;
            try
            {
                CheckHResult(CoUnmarshalInterface(stream, ref iid, out marshaledFactory), "CoUnmarshalInterface factory PIA IID");
                File.WriteAllText(resultPath + ".stage", "factory-unmarshaled");
                var factoryRcw = Marshal.GetTypedObjectForIUnknown(marshaledFactory, piaFactoryType);
                Require(piaFactoryType.IsInstanceOfType(factoryRcw), "unmarshaled factory is the official PIA RCW");
                File.WriteAllText(resultPath + ".stage", "factory-rcw-created");
                var parent = new ProbeWindow { Hwnd = 7117 };
                File.WriteAllText(resultPath + ".stage", "before-create-ctp");
                var returnedPane = piaFactoryType.GetMethod("CreateCTP").Invoke(factoryRcw,
                    new object[] { "OfficeGit.ExcelAddin.HistoryPane", "OfficeGit 提交历史", parent });
                File.WriteAllText(resultPath + ".stage", "after-create-ctp");
                Require(piaPaneType.IsInstanceOfType(returnedPane), "CreateCTP returned official PIA CustomTaskPane RCW");
                File.WriteAllText(resultPath + ".stage", "pane-return-type-checked");
                var paneUnknown = Marshal.GetIUnknownForObject(returnedPane);
                File.WriteAllText(resultPath + ".stage", "pane-iunknown-acquired");
                IntPtr paneQuery = IntPtr.Zero;
                try
                {
                    iid = piaPaneType.GUID;
                    int hr = Marshal.QueryInterface(paneUnknown, ref iid, out paneQuery);
                    Console.WriteLine("IUnknown::QueryInterface nonempty returned _CustomTaskPane IID={0} HRESULT=0x{1:X8} ptr={2}.",
                        iid, hr, paneQuery != IntPtr.Zero);
                    CheckHResult(hr, "nonempty returned _CustomTaskPane PIA IID QueryInterface");
                    File.WriteAllText(resultPath + ".stage", "pane-qi-succeeded");
                    var paneRcw = Marshal.GetTypedObjectForIUnknown(paneQuery, piaPaneType);
                    Require(piaPaneType.IsInstanceOfType(paneRcw), "queried pane is the official PIA RCW");
                    File.WriteAllText(resultPath + ".stage", "pane-rcw-created");
                    var title = (string)piaPaneType.GetProperty("Title").GetValue(paneRcw, null);
                    File.WriteAllText(resultPath + ".stage", "pane-title-read");
                    var width = piaPaneType.GetProperty("Width");
                    var visible = piaPaneType.GetProperty("Visible");
                    Require(title == "OfficeGit 提交历史", "PIA RCW pane title getter");
                    width.SetValue(paneRcw, 437, null);
                    File.WriteAllText(resultPath + ".stage", "pane-width-set");
                    visible.SetValue(paneRcw, true, null);
                    File.WriteAllText(resultPath + ".stage", "pane-visible-set");
                    var deleteHr = piaPaneType.GetMethod("Delete").Invoke(paneRcw, null);
                    File.WriteAllText(resultPath + ".stage", "pane-delete-invoked");
                    Require(deleteHr == null, "PIA _CustomTaskPane.Delete void HRESULT translation");
                    var response = new Dictionary<string, object>
                    {
                        { "parent", parent.Hwnd.ToString() }, { "title", title },
                        { "width", width.GetValue(paneRcw, null).ToString() },
                        { "visible", visible.GetValue(paneRcw, null).ToString() }, { "deleted", "True" }
                    };
                    File.WriteAllText(resultPath, Serializer.Serialize(response));
                    Console.WriteLine("PASS: PIA CreateCTP and pane Title/Width/Visible/Delete calls completed through RCWs.");
                }
                finally
                {
                    if (paneQuery != IntPtr.Zero) Marshal.Release(paneQuery);
                    Marshal.Release(paneUnknown);
                }
            }
            finally
            {
                if (marshaledFactory != IntPtr.Zero) Marshal.Release(marshaledFactory);
                Marshal.ReleaseComObject(stream);
            }
        }
        finally { if (memory != IntPtr.Zero) Marshal.FreeHGlobal(memory); }
        return 0;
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
                    var ribbonXml = XDocument.Parse(Marshal.PtrToStringBSTR(xml));
                    Require(ribbonXml.Descendants(ns + "group").Select(group => (string)group.Attribute("label"))
                        .SequenceEqual(new[] { "提交与审阅", "分支", "历史旧版", "项目管理", "远程协作", "设置" }), "Ribbon XML group labels");
                    callbacks = ribbonXml.Descendants(ns + "button")
                        .Select(button => (string)button.Attribute("onAction")).ToArray();
                }
                finally { Marshal.FreeBSTR(xml); }
            }
            finally { Marshal.Release(ribbonEntry); }

            var expected = new[] { "OnCommit", "OnHistory", "OnRefresh", "OnOpenGraph", "OnRemote", "OnSettings" };
            Require(callbacks.SequenceEqual(new[] { "OnCommit", "OnHistory", "OnHistory", "OnOpenGraph", "OnRefresh", "OnRemote", "OnSettings" }),
                "Ribbon XML button actions");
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
        var childCalls = ReadCoreCallsFrom(coreLogPath);
        var bridgeCalls = ReadBridgeCalls();
        if (bridgeCalls.Count == 0) return childCalls;
        var byProcessId = childCalls.ToDictionary(call => call.ProcessId);
        return bridgeCalls.Where(call => byProcessId.ContainsKey(call.ProcessId))
            .Select(call => byProcessId[call.ProcessId]).ToList();
    }

    private static List<FakeCoreCall> ReadBridgeCalls()
    {
        var calls = new List<FakeCoreCall>();
        if (!Directory.Exists(bridgeLogPath)) return calls;
        foreach (string record in Directory.GetFiles(bridgeLogPath, "*.json"))
            calls.Add(Serializer.Deserialize<FakeCoreCall>(File.ReadAllText(record)));
        return calls.OrderBy(call => call.Sequence).ToList();
    }

    private static List<FakeCoreCall> ReadCoreCallsFrom(string path)
    {
        var calls = new List<FakeCoreCall>();
        if (!Directory.Exists(path)) return calls;
        foreach (string record in Directory.GetFiles(path, "*.json"))
            calls.Add(Serializer.Deserialize<FakeCoreCall>(File.ReadAllText(record)));
        return calls;
    }

    private static void WriteFakeCoreRecord(string directory, FakeCoreCall call)
    {
        Directory.CreateDirectory(directory);
        string name = "fake-core-" + call.ProcessId + "-" + Guid.NewGuid().ToString("N") + ".json";
        string completed = Path.Combine(directory, name);
        string temporary = completed + ".tmp";
        File.WriteAllText(temporary, Serializer.Serialize(call), new UTF8Encoding(false));
        File.Move(temporary, completed);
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

    private static List<FakeCoreCall> WaitForBridgeCalls(int count)
    {
        var limit = DateTime.UtcNow.AddSeconds(20);
        List<FakeCoreCall> calls;
        do
        {
            calls = ReadBridgeCalls();
            if (calls.Count >= count) return calls;
            System.Windows.Forms.Application.DoEvents();
            Thread.Sleep(25);
        }
        while (DateTime.UtcNow < limit);
        throw new TimeoutException(string.Format("OfficeGitBridge captured {0} child results; expected at least {1}.", calls.Count, count));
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

    private static void RequireCall(FakeCoreCall call, string command, string path)
    {
        Require(call.Args.Length >= 2 && call.Args[0] == command && call.Args[1] == path,
            "Fake Core command/path: " + string.Join(" ", call.Args));
        Require(call.Args.Contains("--workspace") && call.Args.Contains(Path.GetDirectoryName(path)),
            "Fake Core workspace identity: " + string.Join(" ", call.Args));
        Require(call.Args.Contains("--json"), "Fake Core JSON mode");
        Require(call.ExitCode == 0 && string.IsNullOrEmpty(call.Stderr),
            "Fake Core exit/stderr: exit=" + call.ExitCode + " stderr=" + call.Stderr);
        Dictionary<string, object> envelope;
        try { envelope = Serializer.DeserializeObject(call.Stdout) as Dictionary<string, object>; }
        catch (ArgumentException error)
        {
            throw new InvalidDataException("Captured fake Core stdout was not valid JSON: " + call.Stdout, error);
        }
        Require(envelope != null && Equals(envelope["v"], 1) && Equals(envelope["ok"], true) &&
            envelope["data"] is Dictionary<string, object>, "Captured fake Core stdout/JSON: " + call.Stdout);
    }

    private static void RequireMatchingCoreCall(FakeCoreCall fake, FakeCoreCall bridge, string command, string path)
    {
        RequireCall(fake, command, path);
        RequireCall(bridge, command, path);
        Require(fake.ExitCode == bridge.ExitCode && fake.Stdout == bridge.Stdout && fake.Stderr == bridge.Stderr,
            "fake Core vs OfficeGitBridge child output mismatch for " + command + " " + path +
            " | fake exit=" + fake.ExitCode + " bridge exit=" + bridge.ExitCode +
            " | fake stderr=" + fake.Stderr + " bridge stderr=" + bridge.Stderr +
            " | fake pid=" + fake.ProcessId + " bridge pid=" + bridge.ProcessId +
            " | fake stdout=" + fake.Stdout + " bridge stdout=" + bridge.Stdout);
        Require(fake.ProcessId == bridge.ProcessId, "fake child PID correlation");
    }

    private static void CheckOfflineHost(string probeExe, Assembly addin)
    {
        string scenario = Path.Combine(Path.GetDirectoryName(probeExe), "ctpfactory-scenario-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(scenario);
        coreLogPath = Path.Combine(scenario, "fake-core-records");
        Directory.CreateDirectory(coreLogPath);
        string startupDirectory = Path.Combine(scenario, "fake-core-startup");
        Directory.CreateDirectory(startupDirectory);
        Environment.SetEnvironmentVariable("OFFICEGIT_FAKE_STARTUP_DIR", startupDirectory);
        int expectedProcessStarts = 0;
        string savedPath = Path.Combine(scenario, "synthetic workspace", "saved identity.xlsx");
        string otherPath = Path.Combine(scenario, "synthetic workspace", "second identity.xlsx");
        string workspace = Path.GetDirectoryName(savedPath);
        Directory.CreateDirectory(Path.Combine(workspace, ".officegit"));
        File.WriteAllText(savedPath, "synthetic offline workbook one");
        File.WriteAllText(otherPath, "synthetic offline workbook two");
        Environment.SetEnvironmentVariable("OFFICEGIT_BIN", probeExe);
        string directLog = Path.Combine(scenario, "fake-core-direct-records");
        Directory.CreateDirectory(directLog);
        string directBridgeLog = Path.Combine(scenario, "fake-core-direct-process-records");
        Environment.SetEnvironmentVariable("OFFICEGIT_FAKE_LOG", directLog);
        bridgeLogPath = directBridgeLog;
        Environment.SetEnvironmentVariable("OFFICEGIT_PROCESS_LOG", directBridgeLog);
        var bridgeType = addin.GetType("OfficeGit.ExcelAddin.OfficeGitBridge", true);
        var bridge = Activator.CreateInstance(bridgeType, true);
        var directStatus = ((Task<Dictionary<string, object>>)bridgeType.GetMethod("StatusAsync",
            BindingFlags.Instance | BindingFlags.NonPublic).Invoke(bridge, new object[] { savedPath })).GetAwaiter().GetResult();
        Require(directStatus["documentId"].ToString() == "document-saved", "fake Core bridge status response");
        Require(ReadCoreCalls().Count == 0, "fake Core logging isolation");
        Require(ReadCoreCallsFrom(directLog).Count == 1 && ReadBridgeCalls().Count == 1,
            "direct fake Core child/process stdout-stderr-exit logs");
        RequireMatchingCoreCall(ReadCoreCallsFrom(directLog)[0], ReadBridgeCalls()[0], "status", savedPath);
        expectedProcessStarts++;
        Console.WriteLine("PASS: production OfficeGitBridge launched the local fake Core and parsed synthetic status JSON.");
        Environment.SetEnvironmentVariable("OFFICEGIT_FAKE_LOG", coreLogPath);
        bridgeLogPath = Path.Combine(scenario, "fake-core-process-records");
        Environment.SetEnvironmentVariable("OFFICEGIT_PROCESS_LOG", bridgeLogPath);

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
                    foreach (var call in ReadCoreCalls())
                        Console.WriteLine("fake Core command={0} exitCode={1} stdout=[{2}] stderr=[{3}]",
                            string.Join(" ", call.Args), call.ExitCode, call.Stdout, call.Stderr);
                    foreach (var call in ReadBridgeCalls())
                        Console.WriteLine("OfficeGitBridge child command={0} exitCode={1} stdout=[{2}] stderr=[{3}]",
                            string.Join(" ", call.Args), call.ExitCode, call.Stdout, call.Stderr);
                    foreach (string startup in Directory.GetFiles(startupDirectory, "*.json"))
                        Console.WriteLine("fake Core startup {0}: {1}", Path.GetFileName(startup), File.ReadAllText(startup));
                    throw;
                }
                WaitForPaneIdle(factory.Panes[0].ContentControl);
                var bridgeCalls = WaitForBridgeCalls(2);
                Require(factory.Panes.Count == 1 && factory.Calls.Count == 1, "OnCommit CTP create count");
                Require(factory.Panes[0].Visible && factory.Panes[0].Width == 410, "OnCommit CTP visible and width");
                Require(((ProbeWindow)factory.Panes[0].Window).Hwnd == 7001, "OnCommit CTP parent window identity");
                RequireMatchingCoreCall(calls[0], bridgeCalls[0], "status", savedPath);
                RequireMatchingCoreCall(calls[1], bridgeCalls[1], "log", savedPath);
                Console.WriteLine("PASS: OnCommit Invoke created one visible 410px pane for window 7001; status/log carried the exact saved identity.");

                Require(InvokeDispatch(callback, 2, new ProbeRibbonControl("OfficeGitHistory")) == 0, "OnHistory HRESULT");
                calls = WaitForCoreCalls(4);
                WaitForPaneIdle(factory.Panes[0].ContentControl);
                bridgeCalls = WaitForBridgeCalls(4);
                Require(factory.Panes.Count == 1 && factory.Calls.Count == 1, "same-window CTP reuse");
                Require(factory.Panes[0].Visible, "same-window CTP remains visible");
                RequireMatchingCoreCall(calls[2], bridgeCalls[2], "status", savedPath);
                RequireMatchingCoreCall(calls[3], bridgeCalls[3], "log", savedPath);
                Console.WriteLine("PASS: OnHistory Invoke reused the same CTP and status/log sequence.");

                application.ActiveWindow = new ProbeWindow { Hwnd = 7002 };
                application.ActiveWorkbook = new ProbeWorkbook { FullName = otherPath, Saved = true };
                Require(InvokeDispatch(callback, 3, new ProbeRibbonControl("OfficeGitRefresh")) == 0, "OnRefresh HRESULT");
                calls = WaitForCoreCalls(6);
                WaitForPaneIdle(factory.Panes[1].ContentControl);
                bridgeCalls = WaitForBridgeCalls(6);
                Require(factory.Panes.Count == 2 && factory.Calls.Count == 2, "cross-window CTP isolation");
                Require(factory.Panes[1].Visible && factory.Panes[1].Width == 410 &&
                    ((ProbeWindow)factory.Panes[1].Window).Hwnd == 7002, "second window CTP properties");
                RequireMatchingCoreCall(calls[4], bridgeCalls[4], "status", otherPath);
                RequireMatchingCoreCall(calls[5], bridgeCalls[5], "log", otherPath);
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
                factory.Panes[0].OwnerForm.Activate();
                System.Windows.Forms.Application.DoEvents();
                Require(factory.Panes[0].OwnerForm.Visible && message.Visible, "unsaved-submit test pane is visible");
                var commitButton = (System.Windows.Forms.Button)paneType.GetField("commit", BindingFlags.Instance | BindingFlags.NonPublic)
                    .GetValue(factory.Panes[0].ContentControl);
                Require(commitButton.Visible && commitButton.Enabled, "unsaved-submit internal commit button ready");
                commitButton.PerformClick();
                WaitForPaneIdle(factory.Panes[0].ContentControl);
                calls = ReadCoreCalls();
                Require(calls.Count == 6, "unsaved workbook invoked fake Core status/commit");
                stateLabel = (System.Windows.Forms.Label)stateField.GetValue(factory.Panes[0].ContentControl);
                Require(stateLabel.Text.Contains("请先在 Excel 中保存工作簿"), "unsaved workbook commit rejection");
                Console.WriteLine("PASS: unsaved synthetic workbook was rejected before any additional fake Core status/commit call.");

                application.ActiveWorkbook = new ProbeWorkbook { FullName = savedPath, Saved = true };
                Require(factory.Panes[0].OwnerForm.Visible && commitButton.Enabled, "saved-submit test pane is visible and enabled");
                commitButton.PerformClick();
                calls = WaitForCoreCalls(10);
                WaitForPaneIdle(factory.Panes[0].ContentControl);
                bridgeCalls = WaitForBridgeCalls(10);
                RequireMatchingCoreCall(calls[6], bridgeCalls[6], "status", savedPath);
                RequireMatchingCoreCall(calls[7], bridgeCalls[7], "commit", savedPath);
                RequireMatchingCoreCall(calls[8], bridgeCalls[8], "status", savedPath);
                RequireMatchingCoreCall(calls[9], bridgeCalls[9], "log", savedPath);
                Require(Array.IndexOf(calls[7].Args, "synthetic offline commit") > 0 &&
                    Array.IndexOf(calls[7].Args, "head-saved") > 0,
                    "saved synthetic workbook commit message/expected-head identity");
                expectedProcessStarts += bridgeCalls.Count;
                Console.WriteLine("PASS: visible HistoryPaneControl commit Button.PerformClick triggered status/commit/status/log; calls=10.");
            }
            finally { Marshal.Release(callback); }
        }
        finally { Marshal.Release(connectUnknown); }
        foreach (var pane in factory.Panes)
        {
            ((IDisposable)pane.ContentControl).Dispose();
            pane.Delete();
            pane.OwnerForm.Dispose();
        }
        Environment.SetEnvironmentVariable("OFFICEGIT_BIN", null);
        Environment.SetEnvironmentVariable("OFFICEGIT_FAKE_LOG", null);
        Environment.SetEnvironmentVariable("OFFICEGIT_PROCESS_LOG", null);
        Environment.SetEnvironmentVariable("OFFICEGIT_FAKE_STARTUP_DIR", null);
        var starts = Directory.GetFiles(startupDirectory, "*.json");
        Require(starts.Length == expectedProcessStarts,
            "fake Core startup record count: expected=" + expectedProcessStarts + " actual=" + starts.Length);
        var pids = new HashSet<int>();
        foreach (string startup in starts)
        {
            var record = Serializer.Deserialize<FakeCoreStartup>(File.ReadAllText(startup));
            Require(pids.Add(record.ProcessId), "duplicate fake Core PID startup log");
            Require(record.Is64Bit == Environment.Is64BitProcess, "fake Core child architecture differs from Probe");
        }
        Console.WriteLine("PASS: captured {0} fake Core child startup records with unique PIDs and matching bitness.", starts.Length);
    }

    private static int RunFakeCore(string[] args)
    {
        Require(args.Length >= 3, "fake Core usage");
        string log = Environment.GetEnvironmentVariable("OFFICEGIT_FAKE_LOG");
        Require(!string.IsNullOrEmpty(log), "fake Core log environment");
        string command = args[0];
        var data = new Dictionary<string, object>();
        int exitCode = 0;
        if (command == "status")
        {
            data["documentId"] = "document-saved";
            data["head"] = "head-saved";
            data["diskState"] = "dirty";
        }
        else if (command == "log") data["revisions"] = new object[0];
        else if (command != "commit")
        {
            exitCode = 2;
            var failed = new FakeCoreCall { Args = args, Stdout = "", Stderr = "unsupported fake Core command", ExitCode = exitCode };
            failed.ProcessId = Process.GetCurrentProcess().Id;
            WriteFakeCoreRecord(log, failed);
            Console.Error.WriteLine(failed.Stderr);
            return exitCode;
        }
        string stdout = Serializer.Serialize(new Dictionary<string, object>
        {
            { "v", 1 }, { "ok", true }, { "data", data }
        }) + Environment.NewLine;
        var call = new FakeCoreCall
        {
            Args = args,
            ProcessId = Process.GetCurrentProcess().Id,
            Stdout = stdout,
            Stderr = "",
            ExitCode = exitCode
        };
        WriteFakeCoreRecord(log, call);
        Console.Write(stdout);
        return exitCode;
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
        var form = new Form { Text = "离线合成提交测试", Width = 460, Height = 360, ShowInTaskbar = false };
        form.Controls.Add((Control)pane);
        form.Show();
        var readerType = typeof(Func<>).MakeGenericType(workbookStateType);
        var stateFactory = Expression.Lambda(readerType, Expression.Convert(
            Expression.Call(typeof(Probe).GetMethod("CreateUnsavedWorkbookState", BindingFlags.Static | BindingFlags.NonPublic)),
            workbookStateType)).Compile();
        paneType.GetMethod("Bind", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(pane, new[] { stateFactory });
        paneType.GetField("displayedPath", BindingFlags.Instance | BindingFlags.NonPublic)
            .SetValue(pane, @"C:\probe\unsaved.xlsx");
        paneType.GetField("tracked", BindingFlags.Instance | BindingFlags.NonPublic).SetValue(pane, true);
        var commitButton = (System.Windows.Forms.Button)paneType.GetField("commit", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(pane);
        commitButton.Enabled = true;
        System.Windows.Forms.Application.DoEvents();
        Require(form.Visible && commitButton.Visible && commitButton.Enabled, "unsaved rejection pane and button visible");
        commitButton.PerformClick();
        WaitForPaneIdle(pane);
        var state = (System.Windows.Forms.Label)paneType.GetField("state", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(pane);
        Require(state.Text.IndexOf("请先在 Excel 中保存工作簿", StringComparison.Ordinal) >= 0,
            "unsaved workbook commit guard");
        Console.WriteLine("PASS: visible unsaved synthetic pane Button.PerformClick rejected submit before OfficeGit calls.");
        ((IDisposable)pane).Dispose();
        form.Dispose();
    }

    [STAThread]
    private static int Main(string[] args)
    {
        try
        {
            string startupDirectory = Environment.GetEnvironmentVariable("OFFICEGIT_FAKE_STARTUP_DIR");
            if (!string.IsNullOrEmpty(startupDirectory))
            {
                int processId = Process.GetCurrentProcess().Id;
                var startup = new FakeCoreStartup
                {
                    ProcessId = processId,
                    Is64Bit = Environment.Is64BitProcess,
                    Args = args
                };
                File.WriteAllText(Path.Combine(startupDirectory, processId.ToString() + ".json"),
                    Serializer.Serialize(startup), new UTF8Encoding(false));
            }
            if (args.Length == 4 && args[0] == "pia-factory")
                return RunPiaFactoryClient(args[1], args[2], args[3]);
            if (args.Length != 0 && (args[0] == "status" || args[0] == "log" || args[0] == "commit"))
                return RunFakeCore(args);
            Require(args.Length == 3, "Usage: Probe.exe Extensibility.dll office.dll OfficeGit.ExcelAddin.dll");
            AppDomain.CurrentDomain.SetData("OfficeGit.DisableWebView2", true);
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
            CheckPiaFactoryPane(office);
            int runCount = Environment.Is64BitProcess ? 10 : 3;
            for (int run = 1; run <= runCount; run++)
            {
                Console.WriteLine("Offline callback/PerformClick run {0}/{1}.", run, runCount);
                CheckOfflineHost(Path.GetFullPath(Environment.GetCommandLineArgs()[0]), addin);
            }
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
