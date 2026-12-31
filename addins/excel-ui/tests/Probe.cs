using System;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Xml.Linq;

internal static class Probe
{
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
                var startup = (StartupComplete)Marshal.GetDelegateForFunctionPointer(Slot(lifetime, 10), typeof(StartupComplete));
                IntPtr custom = IntPtr.Zero;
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
