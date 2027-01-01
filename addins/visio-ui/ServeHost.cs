using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using Microsoft.Win32.SafeHandles;

namespace OfficeGit.VisioAddin
{
    internal sealed class ServeHost : IDisposable
    {
        private readonly Process process;
        private readonly SafeFileHandle job;
        private readonly TaskCompletionSource<string> firstLine = new TaskCompletionSource<string>(TaskCreationOptions.RunContinuationsAsynchronously);
        private bool disposed;

        internal string Workspace { get; private set; }
        internal bool IsRunning { get { return !disposed && !process.HasExited; } }

        internal ServeHost(string workspace)
        {
            Workspace = workspace;
            string uiDir = FindUiDirectory();
            string cmdArgs = "serve --workspace " + OfficeGitBridge.Quote(workspace) + " --port 0"
                + (uiDir != null ? " --ui-dir " + OfficeGitBridge.Quote(uiDir) : "");
            var start = new ProcessStartInfo(OfficeGitBridge.FindExecutable(), cmdArgs)
            {
                WorkingDirectory = workspace, UseShellExecute = false, CreateNoWindow = true,
                RedirectStandardOutput = true, RedirectStandardError = true,
                StandardOutputEncoding = Encoding.UTF8, StandardErrorEncoding = Encoding.UTF8
            };
            job = CreateJobObject(IntPtr.Zero, null);
            process = new Process { StartInfo = start };
            bool started = false;
            try
            {
                if (job.IsInvalid) throw new Win32Exception();
                var limits = new JobLimits { Basic = new BasicLimits { Flags = 0x2000 } };
                if (!SetInformationJobObject(job, 9, ref limits, Marshal.SizeOf(typeof(JobLimits))))
                    throw new Win32Exception();
                var handshake = firstLine;
                process.OutputDataReceived += (sender, args) => handshake.TrySetResult(args.Data);
                process.ErrorDataReceived += (sender, args) => { };
                started = process.Start();
                if (!started) throw new InvalidOperationException("无法启动 OfficeGit 本地桥接。");
                if (!AssignProcessToJobObject(job, process.Handle)) throw new Win32Exception();
                process.BeginOutputReadLine();
                process.BeginErrorReadLine();
            }
            catch
            {
                try { if (started) Dispose(); }
                finally { job.Dispose(); process.Dispose(); }
                throw;
            }
        }

        private static string FindUiDirectory()
        {
            string envDir = Environment.GetEnvironmentVariable("OFFICEGIT_UI_DIR");
            if (!string.IsNullOrWhiteSpace(envDir) && File.Exists(Path.Combine(envDir, "index.html"))) return envDir;
            string dllDir = Path.GetDirectoryName(typeof(ServeHost).Assembly.Location) ?? "";
            foreach (string rel in new[] { "ui", "..\\..\\..\\ui", "..\\..\\ui" })
            {
                string cand = Path.GetFullPath(Path.Combine(dllDir, rel));
                if (File.Exists(Path.Combine(cand, "index.html"))) return cand;
            }
            return null;
        }

        internal async Task<Uri> GetGraphUrlAsync(string path)
        {
            using (var timeout = new System.Threading.CancellationTokenSource())
            {
                var delay = Task.Delay(10000, timeout.Token);
                if (await Task.WhenAny(firstLine.Task, delay).ConfigureAwait(false) != firstLine.Task)
                    throw new TimeoutException("OfficeGit 本地桥接启动超时。");
                timeout.Cancel();
            }
            string line = await firstLine.Task.ConfigureAwait(false);
            if (string.IsNullOrWhiteSpace(line)) throw new InvalidDataException("OfficeGit 本地桥接未返回启动信息。");
            Dictionary<string, object> info;
            try { info = new JavaScriptSerializer().Deserialize<Dictionary<string, object>>(line); }
            catch (ArgumentException) { throw new InvalidDataException("OfficeGit 本地桥接返回了无效的启动信息。"); }
            catch (InvalidOperationException) { throw new InvalidDataException("OfficeGit 本地桥接返回了无效的启动信息。"); }
            object address, secret;
            Uri endpoint;
            if (info == null || !info.TryGetValue("url", out address) || !info.TryGetValue("token", out secret) ||
                !Uri.TryCreate(address as string, UriKind.Absolute, out endpoint) || endpoint.Scheme != Uri.UriSchemeHttp ||
                endpoint.Host != "127.0.0.1" || endpoint.AbsolutePath != "/" || endpoint.UserInfo.Length != 0 ||
                endpoint.Query.Length != 0 || endpoint.Fragment.Length != 0 ||
                string.IsNullOrWhiteSpace(secret as string))
                throw new InvalidDataException("OfficeGit 本地桥接未返回有效的回环地址和令牌。");
            return new UriBuilder(endpoint)
            {
                Query = "path=" + Uri.EscapeDataString(path) + "&embed=pane"
            }.Uri;
        }

        public void Dispose()
        {
            if (disposed) return;
            disposed = true;
            firstLine.TrySetCanceled();
            job.Dispose();
            try
            {
                if (!process.WaitForExit(1000))
                {
                    try { process.Kill(); }
                    catch (InvalidOperationException) { if (!process.HasExited) throw; }
                    process.WaitForExit();
                }
            }
            finally { process.Dispose(); }
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct BasicLimits
        {
            internal long PerProcess, PerJob;
            internal uint Flags;
            internal UIntPtr Minimum, Maximum;
            internal uint ActiveProcesses;
            internal UIntPtr Affinity;
            internal uint Priority, Scheduling;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct JobLimits
        {
            internal BasicLimits Basic;
            internal ulong ReadOperations, WriteOperations, OtherOperations, ReadBytes, WriteBytes, OtherBytes;
            internal UIntPtr ProcessMemory, JobMemory, PeakProcessMemory, PeakJobMemory;
        }

        [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
        private static extern SafeFileHandle CreateJobObject(IntPtr attributes, string name);
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool SetInformationJobObject(SafeFileHandle handle, int informationClass, ref JobLimits info, int length);
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool AssignProcessToJobObject(SafeFileHandle handle, IntPtr processHandle);
    }
}
