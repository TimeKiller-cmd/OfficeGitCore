using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;

namespace OfficeGit.WordAddin
{
    internal sealed class OfficeGitBridge
    {
        private static int processLogSequence;

        internal Task<Dictionary<string, object>> StatusAsync(string path)
        {
            return RunAsync("status", path);
        }

        internal Task<Dictionary<string, object>> LogAsync(string path)
        {
            return RunAsync("log", path);
        }

        internal Task<Dictionary<string, object>> CommitAsync(string path, string message, string head)
        {
            return RunAsync("commit", path, "-m", message, "--expected-head", head ?? "null");
        }

        private static Task<Dictionary<string, object>> RunAsync(string command, string path, params string[] options)
        {
            return Task.Run(async () =>
            {
                string workspace = FindWorkspace(path);
                var args = new List<string> { command, path, "--workspace", workspace, "--json" };
                args.AddRange(options);
                var start = new ProcessStartInfo(FindExecutable(), string.Join(" ", args.ConvertAll(Quote)))
                {
                    WorkingDirectory = workspace,
                    UseShellExecute = false,
                    CreateNoWindow = true,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    StandardOutputEncoding = Encoding.UTF8,
                    StandardErrorEncoding = Encoding.UTF8
                };
                using (var process = Process.Start(start))
                {
                    var stdout = process.StandardOutput.ReadToEndAsync();
                    var stderr = process.StandardError.ReadToEndAsync();
                    if (!process.WaitForExit(60000))
                    {
                        throw new TimeoutException("OfficeGit 在 60 秒内未完成，进程可能仍在运行。请等待其结束并刷新后再试。");
                    }
                    string output = await stdout.ConfigureAwait(false);
                    string diagnostic = await stderr.ConfigureAwait(false);
                    string tracePath = Environment.GetEnvironmentVariable("OFFICEGIT_PROCESS_LOG");
                    if (!string.IsNullOrEmpty(tracePath))
                    {
                        Directory.CreateDirectory(tracePath);
                        int sequence = Interlocked.Increment(ref processLogSequence);
                        var trace = new Dictionary<string, object>
                        {
                            { "Args", args.ToArray() },
                            { "ProcessId", process.Id },
                            { "Sequence", sequence },
                            { "ExitCode", process.ExitCode },
                            { "Stdout", output },
                            { "Stderr", diagnostic }
                        };
                        string record = Path.Combine(tracePath,
                            "officegit-child-" + sequence.ToString("D6") + "-" + process.Id + ".json");
                        string temporary = record + ".tmp";
                        File.WriteAllText(temporary,
                            new JavaScriptSerializer { MaxJsonLength = 32 * 1024 * 1024 }.Serialize(trace),
                            new UTF8Encoding(false));
                        File.Move(temporary, record);
                    }
                    return Parse(output, diagnostic, process.ExitCode);
                }
            });
        }

        private static Dictionary<string, object> Parse(string output, string diagnostic, int exitCode)
        {
            Dictionary<string, object> envelope;
            try
            {
                envelope = new JavaScriptSerializer { MaxJsonLength = 32 * 1024 * 1024 }
                    .DeserializeObject(output) as Dictionary<string, object>;
            }
            catch (ArgumentException error)
            {
                throw new InvalidDataException("OfficeGit 未返回有效 JSON（退出码 " + exitCode + "）。" + diagnostic.Trim(), error);
            }
            if (envelope == null || !Equals(envelope["v"], 1) || !(envelope["ok"] is bool))
                throw new InvalidDataException("OfficeGit 返回了不支持的 JSON 协议。");
            if (!(bool)envelope["ok"])
            {
                var error = (Dictionary<string, object>)envelope["error"];
                throw new InvalidOperationException(error["code"] + "：" + error["message"]);
            }
            var data = envelope["data"] as Dictionary<string, object>;
            if (exitCode != 0 || data == null) throw new InvalidDataException("OfficeGit 返回了不一致的结果。");
            return data;
        }

        internal static string FindWorkspace(string path)
        {
            string workspace = TryFindWorkspace(path, false);
            if (workspace != null) return workspace;
            throw new DirectoryNotFoundException("未找到 OfficeGit 工作区。请先初始化工作区并登记文档。");
        }

        internal static string TryFindWorkspace(string path, bool allowUninitialized = true)
        {
            for (var directory = new DirectoryInfo(Path.GetDirectoryName(path)); directory != null; directory = directory.Parent)
                if (Directory.Exists(Path.Combine(directory.FullName, ".officegit"))) return directory.FullName;
            return allowUninitialized ? Path.GetDirectoryName(path) : null;
        }

        internal static string FindExecutable()
        {
            string configured = Environment.GetEnvironmentVariable("OFFICEGIT_BIN");
            if (!string.IsNullOrWhiteSpace(configured))
            {
                if (!IsAbsolutePath(configured) || !File.Exists(configured))
                    throw new FileNotFoundException("OFFICEGIT_BIN 必须指向实际存在的可执行文件（绝对路径）。");
                return configured;
            }
            foreach (var target in new[] { EnvironmentVariableTarget.User, EnvironmentVariableTarget.Machine })
            {
                string regBin = Environment.GetEnvironmentVariable("OFFICEGIT_BIN", target);
                if (!string.IsNullOrWhiteSpace(regBin) && IsAbsolutePath(regBin) && File.Exists(regBin))
                    return regBin;
            }
            foreach (string entry in (Environment.GetEnvironmentVariable("PATH") ?? "").Split(';'))
            {
                string directory = Environment.ExpandEnvironmentVariables(entry.Trim().Trim('"'));
                if (!IsAbsolutePath(directory)) continue;
                string candidate = Path.Combine(directory, "officegit.exe");
                if (File.Exists(candidate)) return candidate;
            }
            string dllDir = Path.GetDirectoryName(typeof(OfficeGitBridge).Assembly.Location) ?? "";
            foreach (string rel in new[] { "officegit.exe", "..\\..\\..\\target\\release\\officegit.exe", "..\\..\\target\\release\\officegit.exe" })
            {
                string candidate = Path.GetFullPath(Path.Combine(dllDir, rel));
                if (File.Exists(candidate)) return candidate;
            }
            throw new FileNotFoundException("找不到 officegit.exe。请设置 OFFICEGIT_BIN 或将其目录加入 PATH。");
        }

        internal static bool IsAbsolutePath(string path)
        {
            if (string.IsNullOrEmpty(path)) return false;
            return path.StartsWith(@"\\", StringComparison.Ordinal) ||
                (path.Length >= 3 && char.IsLetter(path[0]) && path[1] == ':' &&
                    (path[2] == '\\' || path[2] == '/'));
        }

        internal static string Quote(string value)
        {
            var result = new StringBuilder().Append('"');
            int slashes = 0;
            foreach (char character in value)
            {
                if (character == '\\') { slashes++; continue; }
                result.Append('\\', character == '"' ? slashes * 2 + 1 : slashes).Append(character);
                slashes = 0;
            }
            return result.Append('\\', slashes * 2).Append('"').ToString();
        }
    }
}
