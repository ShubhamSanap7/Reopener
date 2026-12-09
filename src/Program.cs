using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;

namespace ReopenerApp
{
    internal static class Program
    {
        private static readonly HashSet<string> IgnoredClasses = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "Progman",
            "WorkerW",
            "Shell_TrayWnd",
            "Shell_SecondaryTrayWnd",
            "NotifyIconOverflowWindow",
            "TaskListThumbnailWnd",
            "ForegroundStaging",
            "MultitaskingViewFrame",
            "EdgeUiInputTopWndClass",
            "EdgeUiInputWndClass",
            "DummyDWMListenerWindow",
            "Windows.UI.Core.CoreWindow"
        };

        private static readonly HashSet<string> IgnoredProcesses = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "ShellExperienceHost",
            "StartMenuExperienceHost",
            "SearchHost",
            "SearchApp",
            "SearchUI",
            "TextInputHost",
            "WindowsInternal.ComposableShell.Experiences.TextInput.InputApp",
            "LockApp",
            "SystemSettingsBroker",
            "GameBar",
            "GameBarFTServer",
            "XboxGameBarWidgets",
            "ScreenClippingHost",
            "SecurityHealthSystray",
            "Widgets",
            "WidgetService"
        };

        private static readonly HashSet<string> ShellWrapperProcesses = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "cmd",
            "conhost",
            "powershell",
            "pwsh",
            "OpenConsole"
        };

        private static readonly HashSet<string> ReservedDeviceNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "CON", "PRN", "AUX", "NUL",
            "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9",
            "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9"
        };

        [STAThread]
        private static int Main(string[] args)
        {
            Console.OutputEncoding = Encoding.UTF8;
            Console.InputEncoding = Encoding.UTF8;

            bool listOnly = false;
            bool saveOnly = false;
            bool forceOverwrite = false;
            bool noPause = false;
            bool browseSessions = false;
            bool autoOpen = false;
            bool autoLegacyOpen = false;
            bool autoEdit = false;
            string sessionFilePath = null;
            string sessionName = null;
            HashSet<uint> onlyPids = null;

            for (int i = 0; i < args.Length; i++)
            {
                string a = args[i];
                if (a.Equals("--help", StringComparison.OrdinalIgnoreCase) || a.Equals("-h", StringComparison.OrdinalIgnoreCase) || a.Equals("/?"))
                {
                    PrintHelp();
                    return 0;
                }
                if (a.Equals("--list", StringComparison.OrdinalIgnoreCase) || a.Equals("-l", StringComparison.OrdinalIgnoreCase))
                {
                    listOnly = true;
                }
                else if (a.Equals("--save-only", StringComparison.OrdinalIgnoreCase) || a.Equals("-s", StringComparison.OrdinalIgnoreCase))
                {
                    saveOnly = true;
                }
                else if (a.Equals("--force", StringComparison.OrdinalIgnoreCase) || a.Equals("-f", StringComparison.OrdinalIgnoreCase))
                {
                    forceOverwrite = true;
                }
                else if (a.Equals("--no-pause", StringComparison.OrdinalIgnoreCase))
                {
                    noPause = true;
                }
                else if (a.Equals("--sessions", StringComparison.OrdinalIgnoreCase))
                {
                    browseSessions = true;
                }
                else if (a.Equals("--session", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length)
                {
                    sessionFilePath = args[++i];
                }
                else if (a.Equals("--open", StringComparison.OrdinalIgnoreCase))
                {
                    autoOpen = true;
                }
                else if (a.Equals("--legacy", StringComparison.OrdinalIgnoreCase))
                {
                    autoLegacyOpen = true;
                }
                else if (a.Equals("--edit", StringComparison.OrdinalIgnoreCase))
                {
                    autoEdit = true;
                }
                else if (a.Equals("--only-pids", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length)
                {
                    onlyPids = new HashSet<uint>();
                    foreach (string part in args[++i].Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries))
                    {
                        uint pid;
                        if (uint.TryParse(part.Trim(), out pid)) onlyPids.Add(pid);
                    }
                }
                else if (!a.StartsWith("-") && sessionName == null)
                {
                    sessionName = a;
                }
                else
                {
                    Console.Error.WriteLine("Unknown argument: " + a);
                    PrintHelp();
                    return 2;
                }
            }

            string baseDir = ResolveBaseDirectory();
            string sessionsDir = Path.Combine(baseDir, "sessions");

            HashSet<IntPtr> excludedHwnds;
            HashSet<uint> excludedPids;
            CollectSelfExclusions(out excludedHwnds, out excludedPids);

            if (!string.IsNullOrEmpty(sessionFilePath))
            {
                return SessionManager.RunSessionInteractive(
                    sessionFilePath, autoOpen, autoLegacyOpen, autoEdit, noPause,
                    excludedHwnds, excludedPids, onlyPids);
            }

            if (browseSessions)
            {
                SessionManager.BrowseSessionsMenu(sessionsDir, excludedHwnds, excludedPids, onlyPids);
                return 0;
            }

            if (listOnly)
            {
                List<CapturedWindow> preview = CaptureOpenWindows(excludedHwnds, excludedPids, onlyPids);
                PrintDetectedWindows(preview);
                if (!noPause && !Console.IsInputRedirected && Environment.UserInteractive && args.Length == 0)
                {
                    WaitForAnyKey();
                }
                return 0;
            }

            if (string.IsNullOrEmpty(sessionName))
            {
                Console.WriteLine("============================================");
                Console.WriteLine("  REOPENER - Save & Close Open Windows");
                Console.WriteLine("============================================");
                Console.WriteLine();
                Console.WriteLine("Scanning open windows...");
                Console.WriteLine();

                List<CapturedWindow> initialSnapshot = CaptureOpenWindows(excludedHwnds, excludedPids, onlyPids);
                PrintDetectedWindows(initialSnapshot);

                Console.WriteLine();
                if (initialSnapshot.Count == 0)
                {
                    Console.Write("Press 's' to browse saved sessions, or Enter to exit: ");
                    string emptyChoice = (Console.ReadLine() ?? "").Trim();
                    if (emptyChoice.Equals("s", StringComparison.OrdinalIgnoreCase))
                    {
                        SessionManager.BrowseSessionsMenu(sessionsDir, excludedHwnds, excludedPids, onlyPids);
                    }
                    return 0;
                }

                bool openSessions;
                sessionName = PromptSessionName(sessionsDir, forceOverwrite, out openSessions);
                if (openSessions)
                {
                    SessionManager.BrowseSessionsMenu(sessionsDir, excludedHwnds, excludedPids, onlyPids);
                    return 0;
                }
                if (string.IsNullOrEmpty(sessionName))
                {
                    Console.WriteLine("Cancelled.");
                    return 0;
                }
            }
            else
            {
                sessionName = ValidateAndResolveName(sessionName, sessionsDir, forceOverwrite);
                if (string.IsNullOrEmpty(sessionName))
                {
                    return 1;
                }
            }

            // Capture fresh state right after user confirms session name.
            List<CapturedWindow> captured = CaptureOpenWindows(excludedHwnds, excludedPids, onlyPids);
            if (captured.Count == 0)
            {
                Console.WriteLine("No open user windows were found to save.");
                if (!noPause) WaitForAnyKey();
                return 0;
            }

            string autosaveDir = Path.Combine(sessionsDir, "_autosave", sessionName);
            var warnings = new List<string>();

            // 1) Save unsaved Office docs, Notepads, WordPads, & Paint files BEFORE closing so no Save dialog blocks shutdown.
            List<OfficeCapturedDoc> officeDocs = DocumentHandler.PrepareOfficeDocuments(captured, autosaveDir, saveOnly, warnings);
            if (!saveOnly)
            {
                DocumentHandler.SaveUnsavedTextAndPaintApps(captured, autosaveDir, warnings);
            }

            // Snapshot VS Code / Cursor workspaces before closing windows sequentially.
            var editorWorkspaces = CaptureCodeEditorWorkspaces(captured);

            int closedCount = 0;
            var remaining = new List<CapturedWindow>();

            // 2) Close windows cleanly (allowing Chromium browsers to release Session_* locks & flush tabs).
            if (!saveOnly)
            {
                Console.WriteLine();
                Console.WriteLine("Saving documents and closing " + captured.Count + " window(s)...");
                remaining = CloseCapturedWindows(captured, out closedCount);
            }

            // 3) Resolve Chromium browser profiles + all tab URLs now that Session_* files are unlocked & flushed.
            BrowserInspector.ResolveBrowsersAfterClose(captured);

            // 4) Build launch list and write self-contained session batch file.
            List<LaunchItem> launchItems = BuildLaunchItems(captured, officeDocs, editorWorkspaces);
            Directory.CreateDirectory(sessionsDir);
            string outputPath = Path.Combine(sessionsDir, sessionName + ".bat");
            SessionManager.WriteSessionFile(outputPath, sessionName, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"), launchItems);

            Console.WriteLine();
            Console.WriteLine("Created launcher: " + outputPath + " (" + launchItems.Count + " item(s))");

            if (!saveOnly)
            {
                Console.WriteLine("Closed " + closedCount + " of " + captured.Count + " window(s).");
                if (remaining.Count > 0)
                {
                    Console.WriteLine();
                    Console.ForegroundColor = ConsoleColor.Yellow;
                    Console.WriteLine("Still open (unsaved dialog, busy, or requires Administrator):");
                    Console.ResetColor();
                    foreach (CapturedWindow w in remaining)
                    {
                        Console.WriteLine("  - " + Truncate(w.Title, 70));
                    }
                }
            }
            else
            {
                Console.WriteLine("Save-only mode: windows were left open.");
            }

            if (warnings.Count > 0)
            {
                Console.WriteLine();
                Console.ForegroundColor = ConsoleColor.Yellow;
                foreach (string warn in warnings)
                {
                    Console.WriteLine("  [!] " + warn);
                }
                Console.ResetColor();
            }

            if (!noPause && !Console.IsInputRedirected)
            {
                Console.WriteLine();
                Console.Write("Press [O] to open Sessions folder, or any other key to exit... ");
                ConsoleKeyInfo key = Console.ReadKey(true);
                Console.WriteLine();
                if (key.Key == ConsoleKey.O)
                {
                    try
                    {
                        Process.Start(new ProcessStartInfo
                        {
                            FileName = "explorer.exe",
                            Arguments = "/select,\"" + outputPath + "\"",
                            UseShellExecute = true
                        });
                    }
                    catch { }
                }
            }

            return 0;
        }

        private static void PrintHelp()
        {
            Console.WriteLine("Reopener - Capture, save unsaved docs, close windows, and create a launcher.");
            Console.WriteLine();
            Console.WriteLine("Usage:");
            Console.WriteLine("  Reopener.bat                     Interactive mode (preview, prompt name, save & close)");
            Console.WriteLine("  Reopener.bat <name>              Quick mode using <name>");
            Console.WriteLine("  Reopener.bat --sessions          Browse, open, edit, or delete saved sessions");
            Console.WriteLine("  Reopener.bat --list              List currently detected windows");
            Console.WriteLine("  Reopener.bat --save-only <name>  Save launcher without closing windows");
            Console.WriteLine("  Reopener.bat --force             Overwrite existing <name>.bat without prompting");
            Console.WriteLine("  Reopener.bat --no-pause          Exit immediately without waiting for keypress");
        }

        internal static string ResolveBaseDirectory()
        {
            string exeDir = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
            if (!string.IsNullOrEmpty(exeDir))
            {
                string dirName = Path.GetFileName(exeDir.TrimEnd(Path.DirectorySeparatorChar));
                if (dirName.Equals("bin", StringComparison.OrdinalIgnoreCase))
                {
                    string parent = Path.GetDirectoryName(exeDir);
                    if (!string.IsNullOrEmpty(parent)) return parent;
                }
                return exeDir;
            }
            return Environment.CurrentDirectory;
        }

        private static void CollectSelfExclusions(out HashSet<IntPtr> excludedHwnds, out HashSet<uint> excludedPids)
        {
            excludedHwnds = new HashSet<IntPtr>();
            excludedPids = new HashSet<uint>();

            uint selfPid = (uint)Process.GetCurrentProcess().Id;
            excludedPids.Add(selfPid);

            IntPtr consoleHwnd = NativeMethods.GetConsoleWindow();
            if (consoleHwnd != IntPtr.Zero) excludedHwnds.Add(consoleHwnd);

            string marker = "Reopener_" + Guid.NewGuid().ToString("N").Substring(0, 8);
            try
            {
                Console.Title = marker;
                Thread.Sleep(40);
                var matchedTerminalHwnds = new List<IntPtr>();
                NativeMethods.EnumWindows((hWnd, lParam) =>
                {
                    if (!NativeMethods.IsWindowVisible(hWnd)) return true;
                    string cls = NativeMethods.GetClassNameSafe(hWnd);
                    if (!cls.Equals("CASCADIA_HOSTING_WINDOW_CLASS", StringComparison.Ordinal)) return true;
                    string title = NativeMethods.GetWindowTextSafe(hWnd);
                    if (title.IndexOf(marker, StringComparison.Ordinal) >= 0)
                    {
                        matchedTerminalHwnds.Add(hWnd);
                    }
                    return true;
                }, IntPtr.Zero);

                foreach (IntPtr h in matchedTerminalHwnds) excludedHwnds.Add(h);
                Console.Title = "Reopener";
            }
            catch { }

            Dictionary<uint, uint> parentMap;
            Dictionary<uint, string> nameMap;
            NativeMethods.ReadProcessTreeSnapshot(out parentMap, out nameMap);

            uint cur = selfPid;
            for (int depth = 0; depth < 6; depth++)
            {
                uint parent;
                if (!parentMap.TryGetValue(cur, out parent) || parent == 0 || parent == cur) break;
                string pname;
                if (!nameMap.TryGetValue(parent, out pname)) break;
                string stem = Path.GetFileNameWithoutExtension(pname);
                if (!ShellWrapperProcesses.Contains(stem)) break;
                excludedPids.Add(parent);
                cur = parent;
            }
        }

        private static Dictionary<IntPtr, string> GetExplorerWindowPaths()
        {
            var result = new Dictionary<IntPtr, string>();
            object shell = null;
            object windows = null;

            try
            {
                Type shellType = Type.GetTypeFromProgID("Shell.Application");
                if (shellType == null) return result;

                shell = Activator.CreateInstance(shellType);
                windows = shellType.InvokeMember("Windows", BindingFlags.InvokeMethod, null, shell, null);
                if (windows == null) return result;

                var enumerable = windows as IEnumerable;
                if (enumerable == null) return result;

                foreach (object win in enumerable)
                {
                    if (win == null) continue;
                    try
                    {
                        object hwndObj = win.GetType().InvokeMember("HWND", BindingFlags.GetProperty, null, win, null);
                        if (hwndObj == null) continue;
                        IntPtr hwnd = new IntPtr(Convert.ToInt64(hwndObj));

                        string folderPath = null;
                        try
                        {
                            object doc = win.GetType().InvokeMember("Document", BindingFlags.GetProperty, null, win, null);
                            if (doc != null)
                            {
                                object folder = doc.GetType().InvokeMember("Folder", BindingFlags.GetProperty, null, doc, null);
                                if (folder != null)
                                {
                                    object self = folder.GetType().InvokeMember("Self", BindingFlags.GetProperty, null, folder, null);
                                    if (self != null)
                                    {
                                        object pathObj = self.GetType().InvokeMember("Path", BindingFlags.GetProperty, null, self, null);
                                        if (pathObj != null) folderPath = pathObj.ToString();
                                        Marshal.ReleaseComObject(self);
                                    }
                                    Marshal.ReleaseComObject(folder);
                                }
                                Marshal.ReleaseComObject(doc);
                            }
                        }
                        catch { }

                        if (string.IsNullOrEmpty(folderPath))
                        {
                            try
                            {
                                object urlObj = win.GetType().InvokeMember("LocationURL", BindingFlags.GetProperty, null, win, null);
                                string url = urlObj != null ? urlObj.ToString() : "";
                                if (url.StartsWith("file://", StringComparison.OrdinalIgnoreCase))
                                {
                                    folderPath = new Uri(url).LocalPath;
                                }
                            }
                            catch { }
                        }

                        if (!string.IsNullOrEmpty(folderPath))
                        {
                            result[hwnd] = folderPath;
                        }
                    }
                    catch { }
                    finally
                    {
                        try { Marshal.ReleaseComObject(win); } catch { }
                    }
                }
            }
            catch { }
            finally
            {
                if (windows != null) { try { Marshal.ReleaseComObject(windows); } catch { } }
                if (shell != null) { try { Marshal.ReleaseComObject(shell); } catch { } }
            }

            return result;
        }

        internal static List<CapturedWindow> CaptureOpenWindows(
            HashSet<IntPtr> excludedHwnds,
            HashSet<uint> excludedPids,
            HashSet<uint> onlyPids)
        {
            var candidates = new List<CapturedWindow>();
            var pidsNeedingCmdLine = new HashSet<uint>();
            bool hasExplorerWindows = false;

            NativeMethods.EnumWindows((hWnd, lParam) =>
            {
                if (excludedHwnds.Contains(hWnd)) return true;
                if (!NativeMethods.IsWindowVisible(hWnd)) return true;

                string className = NativeMethods.GetClassNameSafe(hWnd);

                bool isIconic = NativeMethods.IsIconic(hWnd);
                int cloaked = 0;
                NativeMethods.DwmGetWindowAttribute(hWnd, NativeMethods.DWMWA_CLOAKED, out cloaked, sizeof(int));
                if (cloaked != 0 && !(isIconic && className.Equals("ApplicationFrameWindow", StringComparison.Ordinal)))
                {
                    return true;
                }

                if (!isIconic)
                {
                    NativeMethods.RECT rect;
                    if (NativeMethods.GetWindowRect(hWnd, out rect))
                    {
                        if (rect.Right - rect.Left <= 0 || rect.Bottom - rect.Top <= 0) return true;
                    }
                }

                string title = NativeMethods.GetWindowTextSafe(hWnd).Trim();
                if (string.IsNullOrEmpty(title)) return true;

                int exStyle = NativeMethods.GetWindowLong(hWnd, NativeMethods.GWL_EXSTYLE);
                bool hasAppWindow = (exStyle & NativeMethods.WS_EX_APPWINDOW) != 0;
                if ((exStyle & NativeMethods.WS_EX_TOOLWINDOW) != 0 && !hasAppWindow) return true;
                if ((exStyle & NativeMethods.WS_EX_NOACTIVATE) != 0 && !hasAppWindow) return true;

                IntPtr owner = NativeMethods.GetWindow(hWnd, NativeMethods.GW_OWNER);
                if (owner != IntPtr.Zero && !hasAppWindow)
                {
                    if (NativeMethods.IsWindowVisible(owner) && NativeMethods.GetWindowTextLength(owner) > 0)
                    {
                        return true;
                    }
                }

                if (IgnoredClasses.Contains(className)) return true;

                uint pid;
                NativeMethods.GetWindowThreadProcessId(hWnd, out pid);
                if (pid == 0 || excludedPids.Contains(pid)) return true;
                if (onlyPids != null && !onlyPids.Contains(pid)) return true;

                string exePath = NativeMethods.GetProcessExePath(pid);
                if (string.IsNullOrEmpty(exePath)) return true;
                string procName = Path.GetFileNameWithoutExtension(exePath);
                if (IgnoredProcesses.Contains(procName)) return true;

                if (procName.Equals("explorer", StringComparison.OrdinalIgnoreCase))
                {
                    if (!className.Equals("CabinetWClass", StringComparison.Ordinal) &&
                        !className.Equals("ExploreWClass", StringComparison.Ordinal))
                    {
                        return true;
                    }

                    hasExplorerWindows = true;
                    candidates.Add(new CapturedWindow
                    {
                        Hwnd = hWnd,
                        Pid = pid,
                        ProcessName = procName,
                        ClassName = className,
                        Title = title,
                        Kind = ItemKind.Explorer,
                        ExePath = exePath,
                        ExplorerPath = ""
                    });
                    return true;
                }

                if (className.Equals("ApplicationFrameWindow", StringComparison.Ordinal) ||
                    procName.Equals("ApplicationFrameHost", StringComparison.OrdinalIgnoreCase))
                {
                    uint childPid = FindHostedUwpChildPid(hWnd, pid);
                    if (childPid == 0) return true;

                    string childAumid = NativeMethods.GetProcessAumid(childPid);
                    if (!string.IsNullOrEmpty(childAumid))
                    {
                        candidates.Add(new CapturedWindow
                        {
                            Hwnd = hWnd,
                            Pid = pid,
                            ProcessName = procName,
                            ClassName = className,
                            Title = title,
                            Kind = ItemKind.Uwp,
                            Aumid = childAumid
                        });
                        return true;
                    }

                    string childExe = NativeMethods.GetProcessExePath(childPid);
                    if (!string.IsNullOrEmpty(childExe))
                    {
                        pidsNeedingCmdLine.Add(childPid);
                        candidates.Add(new CapturedWindow
                        {
                            Hwnd = hWnd,
                            Pid = childPid,
                            ProcessName = Path.GetFileNameWithoutExtension(childExe),
                            ClassName = className,
                            Title = title,
                            Kind = ItemKind.App,
                            ExePath = childExe
                        });
                    }
                    return true;
                }

                if (BrowserInspector.IsChromiumProcess(procName))
                {
                    pidsNeedingCmdLine.Add(pid);
                    candidates.Add(new CapturedWindow
                    {
                        Hwnd = hWnd,
                        Pid = pid,
                        ProcessName = procName,
                        ClassName = className,
                        Title = title,
                        Kind = ItemKind.Browser,
                        ExePath = exePath
                    });
                    return true;
                }

                pidsNeedingCmdLine.Add(pid);
                candidates.Add(new CapturedWindow
                {
                    Hwnd = hWnd,
                    Pid = pid,
                    ProcessName = procName,
                    ClassName = className,
                    Title = title,
                    Kind = ItemKind.App,
                    ExePath = exePath,
                    Aumid = NativeMethods.GetProcessAumid(pid)
                });
                return true;
            }, IntPtr.Zero);

            if (hasExplorerWindows)
            {
                Dictionary<IntPtr, string> explorerPaths = GetExplorerWindowPaths();
                foreach (CapturedWindow w in candidates)
                {
                    if (w.Kind != ItemKind.Explorer) continue;
                    string folderPath;
                    if (explorerPaths.TryGetValue(w.Hwnd, out folderPath))
                    {
                        w.ExplorerPath = folderPath ?? "";
                    }
                }
            }

            Dictionary<uint, string> cmdLines = NativeMethods.QueryCommandLines(pidsNeedingCmdLine);
            foreach (CapturedWindow w in candidates)
            {
                string fullCmd;
                cmdLines.TryGetValue(w.Pid, out fullCmd);

                if (w.Kind == ItemKind.Browser)
                {
                    w.BrowserInfo = BrowserInspector.CapturePreCloseInfo(w.Hwnd, w.ProcessName, w.Title, fullCmd);
                    continue;
                }

                if (w.Kind != ItemKind.App) continue;

                string parsedArgs = SplitCommandLineArgs(fullCmd, w.ExePath);
                parsedArgs = StripNoiseArgs(parsedArgs);

                bool isWindowsApps = w.ExePath.IndexOf("\\WindowsApps\\", StringComparison.OrdinalIgnoreCase) >= 0;
                if (isWindowsApps && !string.IsNullOrEmpty(w.Aumid))
                {
                    if (string.IsNullOrEmpty(parsedArgs))
                    {
                        w.Kind = ItemKind.Uwp;
                        continue;
                    }

                    string aliasExe = Path.Combine(
                        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                        "Microsoft",
                        "WindowsApps",
                        Path.GetFileName(w.ExePath));
                    if (File.Exists(aliasExe))
                    {
                        w.ExePath = aliasExe;
                    }
                    else
                    {
                        w.Kind = ItemKind.Uwp;
                        continue;
                    }
                }

                w.Args = parsedArgs;
                w.WorkingDir = SuggestWorkingDir(w.ExePath);
            }

            return candidates;
        }

        private static uint FindHostedUwpChildPid(IntPtr frameHwnd, uint hostPid)
        {
            uint corePid = 0;
            uint fallbackPid = 0;

            NativeMethods.EnumChildWindows(frameHwnd, (child, lParam) =>
            {
                uint cPid;
                NativeMethods.GetWindowThreadProcessId(child, out cPid);
                if (cPid == 0 || cPid == hostPid) return true;

                string cls = NativeMethods.GetClassNameSafe(child);
                if (cls.Equals("Windows.UI.Core.CoreWindow", StringComparison.Ordinal))
                {
                    corePid = cPid;
                    return false;
                }
                if (fallbackPid == 0) fallbackPid = cPid;
                return true;
            }, IntPtr.Zero);

            return corePid != 0 ? corePid : fallbackPid;
        }

        private static string SplitCommandLineArgs(string cmdLine, string exePath)
        {
            if (string.IsNullOrEmpty(cmdLine)) return "";
            string trimmed = cmdLine.Trim();
            if (trimmed.Length == 0) return "";

            if (trimmed[0] == '"')
            {
                int closeIdx = trimmed.IndexOf('"', 1);
                if (closeIdx >= 1) return trimmed.Substring(closeIdx + 1).Trim();
                return "";
            }

            if (!string.IsNullOrEmpty(exePath) && trimmed.StartsWith(exePath, StringComparison.OrdinalIgnoreCase))
            {
                if (trimmed.Length == exePath.Length) return "";
                if (char.IsWhiteSpace(trimmed[exePath.Length]))
                {
                    return trimmed.Substring(exePath.Length).Trim();
                }
            }

            int spaceIdx = trimmed.IndexOfAny(new[] { ' ', '\t' });
            return spaceIdx > 0 ? trimmed.Substring(spaceIdx + 1).Trim() : "";
        }

        private static string StripNoiseArgs(string args)
        {
            if (string.IsNullOrEmpty(args)) return "";
            string s = args.Trim();
            string[] tokens = s.Split(new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
            var kept = new List<string>();
            foreach (string t in tokens)
            {
                if (t.Equals("-Embedding", StringComparison.OrdinalIgnoreCase) ||
                    t.Equals("/Embedding", StringComparison.OrdinalIgnoreCase) ||
                    t.Equals("-Automation", StringComparison.OrdinalIgnoreCase) ||
                    t.Equals("/Automation", StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }
                kept.Add(t);
            }
            return kept.Count == 0 ? "" : (kept.Count == tokens.Length ? s : string.Join(" ", kept.ToArray()));
        }

        private static string SuggestWorkingDir(string exePath)
        {
            if (string.IsNullOrEmpty(exePath)) return "";
            string winDir = Environment.GetFolderPath(Environment.SpecialFolder.Windows);
            if (exePath.StartsWith(winDir, StringComparison.OrdinalIgnoreCase)) return "";
            return Path.GetDirectoryName(exePath) ?? "";
        }

        internal static Dictionary<string, List<string>> CaptureCodeEditorWorkspaces(List<CapturedWindow> captured)
        {
            var map = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);
            foreach (CapturedWindow w in captured)
            {
                if (w.Kind != ItemKind.App || !BrowserInspector.IsCodeEditorProcess(w.ProcessName)) continue;
                if (map.ContainsKey(w.ProcessName)) continue;
                map[w.ProcessName] = BrowserInspector.GetEditorOpenWorkspaces(w.ProcessName);
            }
            return map;
        }

        internal static List<LaunchItem> BuildLaunchItems(
            List<CapturedWindow> captured,
            List<OfficeCapturedDoc> officeDocs,
            Dictionary<string, List<string>> editorWorkspaces)
        {
            var items = new List<LaunchItem>();
            var seenAppPids = new HashSet<uint>();
            var handledOfficeProcs = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            // Reverse Z-order so reopening restores frontmost windows last (on top).
            for (int i = captured.Count - 1; i >= 0; i--)
            {
                CapturedWindow w = captured[i];
                if (w.Kind == ItemKind.Explorer)
                {
                    items.Add(new LaunchItem
                    {
                        kind = "explorer",
                        title = w.Title,
                        path = w.ExplorerPath ?? ""
                    });
                }
                else if (w.Kind == ItemKind.Uwp)
                {
                    items.Add(new LaunchItem
                    {
                        kind = "uwp",
                        title = w.Title,
                        aumid = w.Aumid ?? ""
                    });
                }
                else if (w.Kind == ItemKind.Browser && w.BrowserInfo != null)
                {
                    string[] urlArr = string.IsNullOrEmpty(w.UriTarget)
                        ? new string[0]
                        : w.UriTarget.Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries);

                    items.Add(new LaunchItem
                    {
                        kind = "browser",
                        title = w.Title,
                        exe = w.ExePath ?? "",
                        userDataDir = w.BrowserInfo.IsCustomUserDataDir ? (w.BrowserInfo.UserDataDir ?? "") : "",
                        profileDir = w.BrowserInfo.ProfileDirHint ?? "",
                        incognito = w.BrowserInfo.IsIncognito,
                        urls = urlArr
                    });
                }
                else if (DocumentHandler.IsOfficeProcess(w.ProcessName))
                {
                    if (!seenAppPids.Add(w.Pid)) continue;

                    if (handledOfficeProcs.Add(w.ProcessName))
                    {
                        bool anyDocAdded = false;
                        foreach (OfficeCapturedDoc doc in officeDocs)
                        {
                            if (!doc.ProcessName.Equals(w.ProcessName, StringComparison.OrdinalIgnoreCase)) continue;
                            anyDocAdded = true;
                            if (doc.Target.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
                                doc.Target.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
                            {
                                string prefix = doc.ProcessName.Equals("EXCEL", StringComparison.OrdinalIgnoreCase) ? "ms-excel:ofe|u|"
                                              : doc.ProcessName.Equals("WINWORD", StringComparison.OrdinalIgnoreCase) ? "ms-word:ofe|u|"
                                              : "ms-powerpoint:ofe|u|";
                                items.Add(new LaunchItem
                                {
                                    kind = "uri",
                                    title = doc.Title,
                                    uri = prefix + doc.Target
                                });
                            }
                            else
                            {
                                items.Add(new LaunchItem
                                {
                                    kind = "app",
                                    title = doc.Title,
                                    exe = doc.ExePath ?? w.ExePath ?? "",
                                    args = "\"" + doc.Target + "\"",
                                    cwd = ""
                                });
                            }
                        }

                        if (!anyDocAdded)
                        {
                            items.Add(new LaunchItem
                            {
                                kind = "app",
                                title = w.Title,
                                exe = w.ExePath ?? "",
                                args = w.Args ?? "",
                                cwd = w.WorkingDir ?? ""
                            });
                        }
                    }
                }
                else if (BrowserInspector.IsCodeEditorProcess(w.ProcessName))
                {
                    if (!seenAppPids.Add(w.Pid)) continue;
                    List<string> folders;
                    if (string.IsNullOrEmpty(w.Args) &&
                        editorWorkspaces.TryGetValue(w.ProcessName, out folders) &&
                        folders.Count > 0)
                    {
                        foreach (string f in folders)
                        {
                            items.Add(new LaunchItem
                            {
                                kind = "app",
                                title = Path.GetFileName(f) + " - " + w.ProcessName,
                                exe = w.ExePath ?? "",
                                args = "\"" + f + "\"",
                                cwd = ""
                            });
                        }
                    }
                    else
                    {
                        items.Add(new LaunchItem
                        {
                            kind = "app",
                            title = w.Title,
                            exe = w.ExePath ?? "",
                            args = w.Args ?? "",
                            cwd = w.WorkingDir ?? ""
                        });
                    }
                }
                else
                {
                    if (!seenAppPids.Add(w.Pid)) continue;
                    items.Add(new LaunchItem
                    {
                        kind = "app",
                        title = w.Title,
                        exe = w.ExePath ?? "",
                        args = w.Args ?? "",
                        cwd = w.WorkingDir ?? ""
                    });
                }
            }

            return items;
        }

        internal static void PrintDetectedWindows(List<CapturedWindow> windows)
        {
            if (windows.Count == 0)
            {
                Console.WriteLine("No open user windows detected.");
                return;
            }

            Console.WriteLine("Found " + windows.Count + " open window(s):");
            for (int i = 0; i < windows.Count; i++)
            {
                CapturedWindow w = windows[i];
                string tag;
                string detail;

                if (w.Kind == ItemKind.Explorer)
                {
                    tag = "[Folder] ";
                    detail = string.IsNullOrEmpty(w.ExplorerPath) ? "Explorer" : w.ExplorerPath;
                }
                else if (w.Kind == ItemKind.Uwp)
                {
                    tag = "[App]    ";
                    detail = w.ProcessName;
                }
                else if (w.Kind == ItemKind.Browser && w.BrowserInfo != null)
                {
                    tag = "[Browser]";
                    string prof = string.IsNullOrEmpty(w.BrowserInfo.ProfileDirHint) ? "auto-profile" : w.BrowserInfo.ProfileDirHint;
                    if (w.BrowserInfo.IsIncognito) prof = "Incognito";
                    int tc = w.BrowserInfo.TabTitles.Count;
                    detail = w.ProcessName + " (" + prof + (tc > 0 ? ", " + tc + " tab(s)" : "") + ")";
                }
                else if (DocumentHandler.IsOfficeProcess(w.ProcessName))
                {
                    tag = "[Office] ";
                    detail = w.ProcessName + ".exe";
                }
                else
                {
                    tag = "[Win32]  ";
                    detail = w.ProcessName + ".exe";
                }

                Console.WriteLine(string.Format("  {0,2}. {1} {2} ({3})", i + 1, tag, Truncate(w.Title, 42), Truncate(detail, 36)));
            }
        }

        private static string PromptSessionName(string sessionsDir, bool forceOverwrite, out bool openSessions)
        {
            openSessions = false;
            while (true)
            {
                Console.Write("Enter session name (or 's' for saved sessions, 'q' to cancel): ");
                string raw = Console.ReadLine();
                if (raw == null) return null;
                raw = raw.Trim();
                if (raw.Equals("s", StringComparison.OrdinalIgnoreCase) || raw.Equals("sessions", StringComparison.OrdinalIgnoreCase))
                {
                    openSessions = true;
                    return null;
                }
                if (raw.Equals("q", StringComparison.OrdinalIgnoreCase) || raw.Equals("quit", StringComparison.OrdinalIgnoreCase))
                {
                    return null;
                }
                if (raw.Length == 0)
                {
                    Console.WriteLine("Name cannot be empty.");
                    continue;
                }

                string cleaned = SanitizeSessionName(raw);
                if (cleaned == null)
                {
                    Console.WriteLine("Invalid name (avoid \\ / : * ? \" < > | and reserved device names).");
                    continue;
                }

                string target = Path.Combine(sessionsDir, cleaned + ".bat");
                if (!forceOverwrite && File.Exists(target))
                {
                    Console.Write("'" + cleaned + ".bat' already exists. [O]verwrite, [R]ename, or [C]ancel? ");
                    string choice = (Console.ReadLine() ?? "").Trim();
                    if (choice.Equals("O", StringComparison.OrdinalIgnoreCase) || choice.Equals("Y", StringComparison.OrdinalIgnoreCase))
                    {
                        return cleaned;
                    }
                    if (choice.Equals("C", StringComparison.OrdinalIgnoreCase))
                    {
                        return null;
                    }
                    continue;
                }

                return cleaned;
            }
        }

        private static string ValidateAndResolveName(string rawName, string sessionsDir, bool forceOverwrite)
        {
            string cleaned = SanitizeSessionName(rawName.Trim());
            if (cleaned == null)
            {
                Console.Error.WriteLine("Invalid session name: " + rawName);
                return null;
            }

            string target = Path.Combine(sessionsDir, cleaned + ".bat");
            if (!forceOverwrite && File.Exists(target))
            {
                Console.Write("'" + cleaned + ".bat' already exists. Overwrite? [y/N]: ");
                string ans = (Console.ReadLine() ?? "").Trim();
                if (!ans.Equals("y", StringComparison.OrdinalIgnoreCase) && !ans.Equals("yes", StringComparison.OrdinalIgnoreCase))
                {
                    Console.WriteLine("Cancelled.");
                    return null;
                }
            }

            return cleaned;
        }

        internal static string SanitizeSessionName(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return null;
            if (raw.EndsWith(".bat", StringComparison.OrdinalIgnoreCase) || raw.EndsWith(".cmd", StringComparison.OrdinalIgnoreCase))
            {
                raw = raw.Substring(0, raw.Length - 4).Trim();
            }

            raw = raw.TrimEnd('.', ' ');
            if (raw.Length == 0) return null;

            char[] invalid = Path.GetInvalidFileNameChars();
            if (raw.IndexOfAny(invalid) >= 0) return null;
            if (ReservedDeviceNames.Contains(raw)) return null;
            return raw;
        }

        internal static List<CapturedWindow> CloseCapturedWindows(List<CapturedWindow> windows, out int closedCount)
        {
            var browserPids = new HashSet<uint>();
            foreach (CapturedWindow w in windows)
            {
                if (w.Kind == ItemKind.Browser) browserPids.Add(w.Pid);
                NativeMethods.PostMessage(w.Hwnd, NativeMethods.WM_CLOSE, IntPtr.Zero, IntPtr.Zero);
            }

            var remaining = new List<CapturedWindow>(windows);
            int elapsedMs = 0;
            const int pollMs = 100;
            const int maxWaitMs = 4500;

            while (elapsedMs < maxWaitMs)
            {
                remaining.RemoveAll(w => !NativeMethods.IsWindow(w.Hwnd) || !NativeMethods.IsWindowVisible(w.Hwnd));
                bool browsersExited = AllProcessesExited(browserPids);
                if (remaining.Count == 0 && browsersExited) break;
                Thread.Sleep(pollMs);
                elapsedMs += pollMs;
            }

            remaining.RemoveAll(w => !NativeMethods.IsWindow(w.Hwnd) || !NativeMethods.IsWindowVisible(w.Hwnd));
            closedCount = windows.Count - remaining.Count;
            return remaining;
        }

        private static bool AllProcessesExited(HashSet<uint> pids)
        {
            foreach (uint pid in pids)
            {
                try
                {
                    Process p = Process.GetProcessById((int)pid);
                    if (!p.HasExited) return false;
                }
                catch
                {
                    // Process already exited
                }
            }
            return true;
        }

        internal static void WaitForAnyKey()
        {
            if (Console.IsInputRedirected) return;
            Console.WriteLine();
            Console.Write("Press any key to exit... ");
            Console.ReadKey(true);
            Console.WriteLine();
        }

        internal static string TruncateText(string s, int maxLen)
        {
            return Truncate(s, maxLen);
        }

        private static string Truncate(string s, int maxLen)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return s.Length <= maxLen ? s : s.Substring(0, maxLen - 3) + "...";
        }
    }
}
