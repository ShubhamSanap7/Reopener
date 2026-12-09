using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;

namespace ReopenerApp
{
    internal static class SessionManager
    {
        public static bool ParseSessionFile(
            string batPath,
            out string sessionName,
            out string createdStr,
            out List<LaunchItem> items)
        {
            sessionName = Path.GetFileNameWithoutExtension(batPath);
            createdStr = "";
            items = new List<LaunchItem>();

            if (!File.Exists(batPath)) return false;

            var serializer = new JavaScriptSerializer();
            string[] lines = File.ReadAllLines(batPath, Encoding.UTF8);
            foreach (string line in lines)
            {
                if (line.StartsWith("#SESSION:", StringComparison.Ordinal))
                {
                    string n = line.Substring(9).Trim();
                    if (!string.IsNullOrEmpty(n)) sessionName = n;
                }
                else if (line.StartsWith("#CREATED:", StringComparison.Ordinal))
                {
                    createdStr = line.Substring(9).Trim();
                }
                else if (line.StartsWith("#ITEM:", StringComparison.Ordinal))
                {
                    try
                    {
                        LaunchItem item = serializer.Deserialize<LaunchItem>(line.Substring(6));
                        if (item != null) items.Add(item);
                    }
                    catch { }
                }
            }

            if (string.IsNullOrEmpty(createdStr))
            {
                createdStr = File.GetLastWriteTime(batPath).ToString("yyyy-MM-dd HH:mm:ss");
            }
            return true;
        }

        public static void WriteSessionFile(
            string batPath,
            string sessionName,
            string createdStr,
            List<LaunchItem> items)
        {
            if (string.IsNullOrEmpty(createdStr))
            {
                createdStr = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
            }

            string exePath = Assembly.GetExecutingAssembly().Location;
            var serializer = new JavaScriptSerializer();
            var sb = new StringBuilder();

            sb.Append("@echo off\r\n");
            sb.Append("set \"REOPENER_BAT=%~f0\"\r\n");
            sb.Append("set \"REOPENER_EXE=" + exePath + "\"\r\n");
            sb.Append("if exist \"%REOPENER_EXE%\" (\r\n");
            sb.Append("    \"%REOPENER_EXE%\" --session \"%REOPENER_BAT%\" %*\r\n");
            sb.Append("    exit /b %errorlevel%\r\n");
            sb.Append(")\r\n");
            sb.Append("powershell -NoProfile -ExecutionPolicy Bypass -Command \"& { $ErrorActionPreference='Continue'; $q=[char]34; $all=[System.IO.File]::ReadAllLines($env:REOPENER_BAT,[System.Text.Encoding]::UTF8); $hdr=$all|Where-Object{$_.StartsWith('#SESSION:')}|Select-Object -First 1; $sname=if($hdr){$hdr.Substring(9)}else{'Session'}; try{$Host.UI.RawUI.WindowTitle=('Reopening: '+$sname)}catch{}; $lines=$all|Where-Object{$_.StartsWith('#ITEM:')}; Write-Host ('Reopening '+$sname+' ('+$lines.Count+' items)...'); $errs=0; foreach($l in $lines){ try{ $it=$l.Substring(6)|ConvertFrom-Json; if($it.kind -eq 'explorer'){ if($it.path -and (Test-Path -LiteralPath $it.path)){ Write-Host ('  [+] Folder: '+$it.path); Start-Process 'explorer.exe' -ArgumentList ($q+$it.path+$q) } elseif($it.path -and $it.path.StartsWith('::')){ Write-Host ('  [+] Shell Folder: '+$it.title); Start-Process 'explorer.exe' -ArgumentList ($q+'shell:'+$it.path+$q) } elseif($it.path -and $it.path.StartsWith('shell:',[StringComparison]::OrdinalIgnoreCase)){ Write-Host ('  [+] Shell Folder: '+$it.title); Start-Process 'explorer.exe' -ArgumentList ($q+$it.path+$q) } else { Write-Host '  [+] File Explorer'; Start-Process 'explorer.exe' } } elseif($it.kind -eq 'uwp'){ Write-Host ('  [+] App: '+$it.title); Start-Process 'explorer.exe' -ArgumentList ($q+'shell:AppsFolder\\'+$it.aumid+$q) } elseif($it.kind -eq 'uri'){ Write-Host ('  [+] '+$it.title); Start-Process $it.uri } elseif($it.kind -eq 'browser'){ if(Test-Path -LiteralPath $it.exe){ $bArgs=@(); if($it.userDataDir){$bArgs+=($q+'--user-data-dir='+$it.userDataDir+$q)}; if($it.profileDir){$bArgs+=($q+'--profile-directory='+$it.profileDir+$q)}; if($it.incognito){ if($it.exe -like '*msedge.exe'){$bArgs+='--inprivate'}else{$bArgs+='--incognito'} }; $bArgs+='--new-window'; if($it.urls){ foreach($u in $it.urls){ if($u){ $bArgs+=($q+$u+$q) } } }; $pLabel=if($it.profileDir){$it.profileDir}else{'default'}; $uCount=if($it.urls){$it.urls.Count}else{0}; Write-Host ('  [+] Browser ['+$pLabel+'] ('+$uCount+' tab(s))'); Start-Process -FilePath $it.exe -ArgumentList ($bArgs -join ' '); Start-Sleep -Milliseconds 450 } else { Write-Host ('  [!] Missing: '+$it.exe) -ForegroundColor Yellow; $errs++ } } elseif($it.kind -eq 'app'){ if(Test-Path -LiteralPath $it.exe){ Write-Host ('  [+] '+$it.title); $sp=@{FilePath=$it.exe}; if($it.args){$sp['ArgumentList']=$it.args}; if($it.cwd -and (Test-Path -LiteralPath $it.cwd)){$sp['WorkingDirectory']=$it.cwd}; Start-Process @sp; if($it.exe -match '(EXCEL|WINWORD|POWERPNT)\\.EXE$'){ Start-Sleep -Milliseconds 350 } } else { Write-Host ('  [!] Missing: '+$it.exe) -ForegroundColor Yellow; $errs++ } } Start-Sleep -Milliseconds 150 } catch { Write-Host ('  [!] Failed: '+$_.Exception.Message) -ForegroundColor Red; $errs++ } }; if($errs -gt 0){ Write-Host ''; Write-Host 'Some items could not be reopened.' -ForegroundColor Yellow; Start-Sleep -Seconds 3 } }\"\r\n");
            sb.Append("exit /b\r\n");
            sb.Append(":: Generated by Reopener\r\n");
            sb.Append("#SESSION:" + sessionName + "\r\n");
            sb.Append("#CREATED:" + createdStr + "\r\n");
            foreach (LaunchItem item in items)
            {
                sb.Append("#ITEM:" + serializer.Serialize(item) + "\r\n");
            }

            File.WriteAllText(batPath, sb.ToString(), new UTF8Encoding(false));
        }

        public static int RunSessionInteractive(
            string batPath,
            bool autoOpen,
            bool autoLegacyOpen,
            bool autoEdit,
            bool noPause,
            HashSet<IntPtr> excludedHwnds,
            HashSet<uint> excludedPids,
            HashSet<uint> onlyPids)
        {
            string sessionName;
            string createdStr;
            List<LaunchItem> items;

            if (!ParseSessionFile(batPath, out sessionName, out createdStr, out items))
            {
                Console.Error.WriteLine("Session file not found: " + batPath);
                if (!noPause) Program.WaitForAnyKey();
                return 1;
            }

            if (autoOpen)
            {
                int errs = LaunchItems(sessionName, items);
                if (errs > 0 && !noPause) Program.WaitForAnyKey();
                return errs > 0 ? 1 : 0;
            }

            if (autoLegacyOpen)
            {
                int errs = ExecuteLegacyOpen(sessionName, items, excludedHwnds, excludedPids, onlyPids);
                if (errs > 0 && !noPause) Program.WaitForAnyKey();
                return errs > 0 ? 1 : 0;
            }

            if (autoEdit)
            {
                RunEditMenu(batPath, sessionName, createdStr, items, excludedHwnds, excludedPids, onlyPids);
                return 0;
            }

            while (true)
            {
                try { Console.Title = "Reopener - " + sessionName; } catch { }
                Console.WriteLine();
                Console.WriteLine("====================================================");
                Console.WriteLine("  SESSION: " + sessionName);
                Console.WriteLine("  Created: " + createdStr + "  |  Items: " + items.Count);
                Console.WriteLine("  File:    " + batPath);
                Console.WriteLine("====================================================");
                Console.WriteLine();

                PrintLaunchItems(items);

                Console.WriteLine();
                Console.WriteLine("Options:");
                Console.WriteLine("  [1 / O] Open Session        (reopen items, keep current apps open)");
                Console.WriteLine("  [2 / L] Legacy Open         (save & close current apps first, then open)");
                Console.WriteLine("  [3 / E] Edit Session        (add, edit, remove, or reorder items)");
                Console.WriteLine("  [4 / R] Rename Session      (rename this session)");
                Console.WriteLine("  [5 / D] Delete Session      (delete this session file)");
                Console.WriteLine("  [Q]     Quit");
                Console.WriteLine();
                Console.Write("Choose option [1]: ");

                string choice = Console.ReadLine();
                if (choice == null) return 0;
                choice = choice.Trim();

                if (choice.Equals("Q", StringComparison.OrdinalIgnoreCase) || choice.Equals("0", StringComparison.Ordinal))
                {
                    return 0;
                }
                if (choice.Length == 0 || choice.Equals("1", StringComparison.Ordinal) || choice.Equals("O", StringComparison.OrdinalIgnoreCase))
                {
                    int errs = LaunchItems(sessionName, items);
                    if (errs > 0 && !noPause) Program.WaitForAnyKey();
                    return errs > 0 ? 1 : 0;
                }
                if (choice.Equals("2", StringComparison.Ordinal) || choice.Equals("L", StringComparison.OrdinalIgnoreCase))
                {
                    int errs = ExecuteLegacyOpen(sessionName, items, excludedHwnds, excludedPids, onlyPids);
                    if (errs > 0 && !noPause) Program.WaitForAnyKey();
                    return errs > 0 ? 1 : 0;
                }
                if (choice.Equals("3", StringComparison.Ordinal) || choice.Equals("E", StringComparison.OrdinalIgnoreCase))
                {
                    RunEditMenu(batPath, sessionName, createdStr, items, excludedHwnds, excludedPids, onlyPids);
                    ParseSessionFile(batPath, out sessionName, out createdStr, out items);
                    continue;
                }
                if (choice.Equals("4", StringComparison.Ordinal) || choice.Equals("R", StringComparison.OrdinalIgnoreCase))
                {
                    string renamedPath = RenameSessionFlow(batPath, sessionName, createdStr, items);
                    if (!string.IsNullOrEmpty(renamedPath))
                    {
                        batPath = renamedPath;
                        ParseSessionFile(batPath, out sessionName, out createdStr, out items);
                    }
                    continue;
                }
                if (choice.Equals("5", StringComparison.Ordinal) || choice.Equals("D", StringComparison.OrdinalIgnoreCase))
                {
                    if (DeleteSessionFlow(batPath, sessionName)) return 0;
                    continue;
                }

                Console.WriteLine("Invalid option.");
            }
        }

        public static void BrowseSessionsMenu(
            string sessionsDir,
            HashSet<IntPtr> excludedHwnds,
            HashSet<uint> excludedPids,
            HashSet<uint> onlyPids)
        {
            while (true)
            {
                Console.WriteLine();
                Console.WriteLine("============================================");
                Console.WriteLine("  REOPENER - Saved Sessions");
                Console.WriteLine("============================================");
                Console.WriteLine();

                string[] files = Directory.Exists(sessionsDir)
                    ? Directory.GetFiles(sessionsDir, "*.bat")
                    : new string[0];

                if (files.Length == 0)
                {
                    Console.WriteLine("No saved sessions found in " + sessionsDir);
                    return;
                }

                Array.Sort(files, (a, b) => File.GetLastWriteTimeUtc(b).CompareTo(File.GetLastWriteTimeUtc(a)));

                for (int i = 0; i < files.Length; i++)
                {
                    string sName, sCreated;
                    List<LaunchItem> sItems;
                    ParseSessionFile(files[i], out sName, out sCreated, out sItems);
                    Console.WriteLine(string.Format("  {0,2}. {1,-24} ({2,2} item(s))  {3}",
                        i + 1,
                        Program.TruncateText(sName, 24),
                        sItems.Count,
                        sCreated));
                }

                Console.WriteLine();
                Console.Write("Select session # to open/edit (or 'b' to go back): ");
                string raw = Console.ReadLine();
                if (raw == null) return;
                raw = raw.Trim();
                if (raw.Length == 0 || raw.Equals("b", StringComparison.OrdinalIgnoreCase) || raw.Equals("q", StringComparison.OrdinalIgnoreCase))
                {
                    return;
                }

                int idx;
                if (int.TryParse(raw, out idx) && idx >= 1 && idx <= files.Length)
                {
                    RunSessionInteractive(files[idx - 1], false, false, false, false, excludedHwnds, excludedPids, onlyPids);
                }
                else
                {
                    Console.WriteLine("Invalid selection.");
                }
            }
        }

        private static int ExecuteLegacyOpen(
            string sessionName,
            List<LaunchItem> items,
            HashSet<IntPtr> excludedHwnds,
            HashSet<uint> excludedPids,
            HashSet<uint> onlyPids)
        {
            Console.WriteLine();
            Console.WriteLine("[Legacy Open] Capturing & closing current open windows first...");

            List<CapturedWindow> current = Program.CaptureOpenWindows(excludedHwnds, excludedPids, onlyPids);
            if (current.Count > 0)
            {
                string sessionsDir = Path.Combine(Program.ResolveBaseDirectory(), "sessions");
                string backupDir = Path.Combine(sessionsDir, "_autosave", "_legacy_backup_" + DateTime.Now.ToString("yyyyMMdd_HHmmss"));
                var warnings = new List<string>();

                DocumentHandler.PrepareOfficeDocuments(current, backupDir, false, warnings);
                DocumentHandler.SaveUnsavedTextAndPaintApps(current, backupDir, warnings);

                int closedCount;
                List<CapturedWindow> remaining = Program.CloseCapturedWindows(current, out closedCount);
                Console.WriteLine("Closed " + closedCount + " of " + current.Count + " current window(s).");

                foreach (string w in warnings)
                {
                    Console.ForegroundColor = ConsoleColor.Yellow;
                    Console.WriteLine("  [!] " + w);
                    Console.ResetColor();
                }
                if (remaining.Count > 0)
                {
                    Console.ForegroundColor = ConsoleColor.Yellow;
                    Console.WriteLine("  [!] " + remaining.Count + " window(s) stayed open (dialog or elevated).");
                    Console.ResetColor();
                }
            }
            else
            {
                Console.WriteLine("No current windows to close.");
            }

            Console.WriteLine();
            return LaunchItems(sessionName, items);
        }

        private static void RunEditMenu(
            string batPath,
            string sessionName,
            string createdStr,
            List<LaunchItem> items,
            HashSet<IntPtr> excludedHwnds,
            HashSet<uint> excludedPids,
            HashSet<uint> onlyPids)
        {
            var working = new List<LaunchItem>(items);
            bool dirty = false;

            while (true)
            {
                Console.WriteLine();
                Console.WriteLine("--- Edit Session: " + sessionName + (dirty ? " *" : "") + " ---");
                PrintLaunchItems(working);
                Console.WriteLine();
                Console.WriteLine("Edit Actions:");
                Console.WriteLine("  [A] Add item (live window, app/file, folder, or URL)");
                Console.WriteLine("  [E] Edit an item");
                Console.WriteLine("  [R] Remove item(s)");
                Console.WriteLine("  [M] Move / reorder an item");
                Console.WriteLine("  [S] Save & return");
                Console.WriteLine("  [C] Cancel");
                Console.Write("Action: ");

                string act = Console.ReadLine();
                if (act == null) return;
                act = act.Trim();

                if (act.Equals("C", StringComparison.OrdinalIgnoreCase))
                {
                    return;
                }
                if (act.Equals("S", StringComparison.OrdinalIgnoreCase))
                {
                    WriteSessionFile(batPath, sessionName, createdStr, working);
                    Console.WriteLine("Saved changes to " + batPath);
                    return;
                }
                if (act.Equals("A", StringComparison.OrdinalIgnoreCase))
                {
                    if (AddItemFlow(working, excludedHwnds, excludedPids, onlyPids)) dirty = true;
                }
                else if (act.Equals("E", StringComparison.OrdinalIgnoreCase))
                {
                    if (EditItemFlow(working)) dirty = true;
                }
                else if (act.Equals("R", StringComparison.OrdinalIgnoreCase))
                {
                    if (RemoveItemsFlow(working)) dirty = true;
                }
                else if (act.Equals("M", StringComparison.OrdinalIgnoreCase))
                {
                    if (MoveItemFlow(working)) dirty = true;
                }
                else
                {
                    Console.WriteLine("Unknown action.");
                }
            }
        }

        private static bool AddItemFlow(
            List<LaunchItem> working,
            HashSet<IntPtr> excludedHwnds,
            HashSet<uint> excludedPids,
            HashSet<uint> onlyPids)
        {
            Console.WriteLine();
            Console.WriteLine("Add item type:");
            Console.WriteLine("  [1] Capture a currently open window");
            Console.WriteLine("  [2] Add App / File (.exe or document)");
            Console.WriteLine("  [3] Add Folder");
            Console.WriteLine("  [4] Add Browser URL(s)");
            Console.Write("Choice: ");
            string ch = (Console.ReadLine() ?? "").Trim();

            if (ch == "1")
            {
                List<CapturedWindow> live = Program.CaptureOpenWindows(excludedHwnds, excludedPids, onlyPids);
                if (live.Count == 0)
                {
                    Console.WriteLine("No open user windows detected.");
                    return false;
                }
                Program.PrintDetectedWindows(live);
                Console.Write("Pick window # to add (or Enter to cancel): ");
                int idx;
                if (!int.TryParse((Console.ReadLine() ?? "").Trim(), out idx) || idx < 1 || idx > live.Count) return false;

                var single = new List<CapturedWindow> { live[idx - 1] };
                if (single[0].Kind == ItemKind.Browser && single[0].BrowserInfo != null)
                {
                    BrowserInspector.ResolveBrowsersAfterClose(single);
                }
                var officeDocs = DocumentHandler.PrepareOfficeDocuments(single, "", true, new List<string>());
                var edWs = Program.CaptureCodeEditorWorkspaces(single);
                List<LaunchItem> built = Program.BuildLaunchItems(single, officeDocs, edWs);
                if (built.Count > 0)
                {
                    working.AddRange(built);
                    Console.WriteLine("Added " + built.Count + " item(s).");
                    return true;
                }
                return false;
            }
            if (ch == "2")
            {
                Console.Write("Exe or file path: ");
                string exe = Unquote((Console.ReadLine() ?? "").Trim());
                if (string.IsNullOrEmpty(exe)) return false;
                Console.Write("Arguments (optional): ");
                string args = (Console.ReadLine() ?? "").Trim();
                Console.Write("Title (optional): ");
                string title = (Console.ReadLine() ?? "").Trim();
                if (string.IsNullOrEmpty(title)) title = Path.GetFileName(exe);
                working.Add(new LaunchItem { kind = "app", title = title, exe = exe, args = args, cwd = "" });
                return true;
            }
            if (ch == "3")
            {
                Console.Write("Folder path: ");
                string path = Unquote((Console.ReadLine() ?? "").Trim());
                if (string.IsNullOrEmpty(path)) return false;
                working.Add(new LaunchItem { kind = "explorer", title = Path.GetFileName(path.TrimEnd('\\', '/')), path = path });
                return true;
            }
            if (ch == "4")
            {
                string defaultChrome = FindDefaultChromeExe();
                Console.Write("Browser exe [" + (string.IsNullOrEmpty(defaultChrome) ? "chrome.exe" : defaultChrome) + "]: ");
                string exe = Unquote((Console.ReadLine() ?? "").Trim());
                if (string.IsNullOrEmpty(exe)) exe = defaultChrome;
                if (string.IsNullOrEmpty(exe)) return false;

                Console.Write("Profile folder (e.g. Default, Profile 1 — Enter for default): ");
                string prof = (Console.ReadLine() ?? "").Trim();
                Console.Write("URL(s) separated by comma: ");
                string rawUrls = (Console.ReadLine() ?? "").Trim();
                var urlList = new List<string>();
                foreach (string u in rawUrls.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries))
                {
                    string t = u.Trim();
                    if (!string.IsNullOrEmpty(t)) urlList.Add(t);
                }

                working.Add(new LaunchItem
                {
                    kind = "browser",
                    title = "Browser" + (string.IsNullOrEmpty(prof) ? "" : " (" + prof + ")"),
                    exe = exe,
                    profileDir = prof,
                    userDataDir = "",
                    incognito = false,
                    urls = urlList.ToArray()
                });
                return true;
            }
            return false;
        }

        private static bool EditItemFlow(List<LaunchItem> working)
        {
            if (working.Count == 0) return false;
            Console.Write("Item # to edit: ");
            int idx;
            if (!int.TryParse((Console.ReadLine() ?? "").Trim(), out idx) || idx < 1 || idx > working.Count)
            {
                Console.WriteLine("Invalid item #.");
                return false;
            }

            LaunchItem it = working[idx - 1];
            Console.WriteLine("Editing #" + idx + " (" + it.kind + "). Press Enter to keep current value.");

            it.title = PromptEditField("Title", it.title);

            if (it.kind == "explorer")
            {
                it.path = Unquote(PromptEditField("Folder path", it.path));
            }
            else if (it.kind == "app")
            {
                it.exe = Unquote(PromptEditField("Executable", it.exe));
                it.args = PromptEditField("Arguments", it.args);
                it.cwd = Unquote(PromptEditField("WorkingDir", it.cwd));
            }
            else if (it.kind == "uwp")
            {
                it.aumid = PromptEditField("AUMID", it.aumid);
            }
            else if (it.kind == "uri")
            {
                it.uri = PromptEditField("URI", it.uri);
            }
            else if (it.kind == "browser")
            {
                it.exe = Unquote(PromptEditField("Browser Exe", it.exe));
                it.profileDir = PromptEditField("Profile Folder", it.profileDir);
                string incStr = PromptEditField("Incognito (true/false)", it.incognito ? "true" : "false");
                it.incognito = incStr.Equals("true", StringComparison.OrdinalIgnoreCase);

                var urlList = new List<string>(it.urls ?? new string[0]);
                Console.WriteLine("Current URLs (" + urlList.Count + "):");
                for (int u = 0; u < urlList.Count; u++)
                {
                    Console.WriteLine("  " + (u + 1) + ". " + urlList[u]);
                }
                Console.Write("URLs: [K]eep, [A]dd URL, [D]elete URL #, or [R]eplace all? [K]: ");
                string uAct = (Console.ReadLine() ?? "").Trim();
                if (uAct.Equals("A", StringComparison.OrdinalIgnoreCase))
                {
                    Console.Write("New URL: ");
                    string nu = (Console.ReadLine() ?? "").Trim();
                    if (!string.IsNullOrEmpty(nu)) urlList.Add(nu);
                    it.urls = urlList.ToArray();
                }
                else if (uAct.Equals("D", StringComparison.OrdinalIgnoreCase))
                {
                    Console.Write("URL # to remove: ");
                    int uidx;
                    if (int.TryParse((Console.ReadLine() ?? "").Trim(), out uidx) && uidx >= 1 && uidx <= urlList.Count)
                    {
                        urlList.RemoveAt(uidx - 1);
                        it.urls = urlList.ToArray();
                    }
                }
                else if (uAct.Equals("R", StringComparison.OrdinalIgnoreCase))
                {
                    Console.Write("Enter URLs separated by comma: ");
                    string raw = (Console.ReadLine() ?? "").Trim();
                    var rep = new List<string>();
                    foreach (string s in raw.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries))
                    {
                        string t = s.Trim();
                        if (!string.IsNullOrEmpty(t)) rep.Add(t);
                    }
                    it.urls = rep.ToArray();
                }
            }

            return true;
        }

        private static bool RemoveItemsFlow(List<LaunchItem> working)
        {
            if (working.Count == 0) return false;
            Console.Write("Item #(s) to remove (e.g. 2 or 1,3): ");
            string raw = (Console.ReadLine() ?? "").Trim();
            if (string.IsNullOrEmpty(raw)) return false;

            var toRemove = new SortedSet<int>();
            foreach (string part in raw.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries))
            {
                int idx;
                if (int.TryParse(part.Trim(), out idx) && idx >= 1 && idx <= working.Count)
                {
                    toRemove.Add(idx - 1);
                }
            }
            if (toRemove.Count == 0) return false;

            var desc = new List<int>(toRemove);
            desc.Sort((a, b) => b.CompareTo(a));
            foreach (int i in desc) working.RemoveAt(i);
            Console.WriteLine("Removed " + desc.Count + " item(s).");
            return true;
        }

        private static bool MoveItemFlow(List<LaunchItem> working)
        {
            if (working.Count < 2) return false;
            Console.Write("Move item # from: ");
            int from;
            if (!int.TryParse((Console.ReadLine() ?? "").Trim(), out from) || from < 1 || from > working.Count) return false;
            Console.Write("To position #: ");
            int to;
            if (!int.TryParse((Console.ReadLine() ?? "").Trim(), out to) || to < 1 || to > working.Count) return false;

            LaunchItem item = working[from - 1];
            working.RemoveAt(from - 1);
            working.Insert(to - 1, item);
            return true;
        }

        private static string RenameSessionFlow(string batPath, string oldName, string createdStr, List<LaunchItem> items)
        {
            string dir = Path.GetDirectoryName(batPath);
            Console.Write("New session name: ");
            string raw = (Console.ReadLine() ?? "").Trim();
            string cleaned = Program.SanitizeSessionName(raw);
            if (string.IsNullOrEmpty(cleaned))
            {
                Console.WriteLine("Invalid name.");
                return null;
            }
            if (cleaned.Equals(oldName, StringComparison.OrdinalIgnoreCase)) return null;

            string newBat = Path.Combine(dir, cleaned + ".bat");
            if (File.Exists(newBat))
            {
                Console.WriteLine("'" + cleaned + ".bat' already exists.");
                return null;
            }

            string oldAuto = Path.Combine(dir, "_autosave", oldName);
            string newAuto = Path.Combine(dir, "_autosave", cleaned);
            if (Directory.Exists(oldAuto) && !Directory.Exists(newAuto))
            {
                try
                {
                    Directory.Move(oldAuto, newAuto);
                    foreach (LaunchItem it in items)
                    {
                        if (!string.IsNullOrEmpty(it.args) && it.args.IndexOf(oldAuto, StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            it.args = ReplaceCaseInsensitive(it.args, oldAuto, newAuto);
                        }
                    }
                }
                catch { }
            }

            WriteSessionFile(newBat, cleaned, createdStr, items);
            try { File.Delete(batPath); } catch { }
            Console.WriteLine("Renamed to " + newBat);
            return newBat;
        }

        private static bool DeleteSessionFlow(string batPath, string sessionName)
        {
            Console.Write("Delete '" + sessionName + ".bat'? [y/N]: ");
            string ans = (Console.ReadLine() ?? "").Trim();
            if (!ans.Equals("y", StringComparison.OrdinalIgnoreCase) && !ans.Equals("yes", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }
            try { File.Delete(batPath); } catch { }
            string autoDir = Path.Combine(Path.GetDirectoryName(batPath), "_autosave", sessionName);
            if (Directory.Exists(autoDir))
            {
                try { Directory.Delete(autoDir, true); } catch { }
            }
            Console.WriteLine("Deleted " + sessionName + ".");
            return true;
        }

        public static int LaunchItems(string sessionName, List<LaunchItem> items)
        {
            Console.WriteLine("Reopening " + sessionName + " (" + items.Count + " item(s))...");
            int errors = 0;

            foreach (LaunchItem it in items)
            {
                try
                {
                    if (it.kind == "explorer")
                    {
                        if (!string.IsNullOrEmpty(it.path) && (Directory.Exists(it.path) || File.Exists(it.path)))
                        {
                            Console.WriteLine("  [+] Folder: " + it.path);
                            Process.Start("explorer.exe", "\"" + it.path + "\"");
                        }
                        else if (!string.IsNullOrEmpty(it.path) && it.path.StartsWith("::", StringComparison.Ordinal))
                        {
                            Console.WriteLine("  [+] Shell Folder: " + it.title);
                            Process.Start("explorer.exe", "\"shell:" + it.path + "\"");
                        }
                        else if (!string.IsNullOrEmpty(it.path) && it.path.StartsWith("shell:", StringComparison.OrdinalIgnoreCase))
                        {
                            Console.WriteLine("  [+] Shell Folder: " + it.title);
                            Process.Start("explorer.exe", "\"" + it.path + "\"");
                        }
                        else
                        {
                            Console.WriteLine("  [+] File Explorer");
                            Process.Start("explorer.exe");
                        }
                    }
                    else if (it.kind == "uwp")
                    {
                        Console.WriteLine("  [+] App: " + it.title);
                        Process.Start("explorer.exe", "\"shell:AppsFolder\\" + it.aumid + "\"");
                    }
                    else if (it.kind == "uri")
                    {
                        Console.WriteLine("  [+] " + it.title);
                        Process.Start(new ProcessStartInfo { FileName = it.uri, UseShellExecute = true });
                    }
                    else if (it.kind == "browser")
                    {
                        if (!string.IsNullOrEmpty(it.exe) && File.Exists(it.exe))
                        {
                            var bArgs = new List<string>();
                            if (!string.IsNullOrEmpty(it.userDataDir)) bArgs.Add("\"--user-data-dir=" + it.userDataDir + "\"");
                            if (!string.IsNullOrEmpty(it.profileDir)) bArgs.Add("\"--profile-directory=" + it.profileDir + "\"");
                            if (it.incognito)
                            {
                                bArgs.Add(it.exe.EndsWith("msedge.exe", StringComparison.OrdinalIgnoreCase) ? "--inprivate" : "--incognito");
                            }
                            bArgs.Add("--new-window");
                            if (it.urls != null)
                            {
                                foreach (string u in it.urls)
                                {
                                    if (!string.IsNullOrEmpty(u)) bArgs.Add("\"" + u + "\"");
                                }
                            }

                            string pLabel = string.IsNullOrEmpty(it.profileDir) ? "default" : it.profileDir;
                            int uCount = it.urls != null ? it.urls.Length : 0;
                            Console.WriteLine("  [+] Browser [" + pLabel + "] (" + uCount + " tab(s))");
                            Process.Start(new ProcessStartInfo
                            {
                                FileName = it.exe,
                                Arguments = string.Join(" ", bArgs.ToArray()),
                                UseShellExecute = true
                            });
                            Thread.Sleep(450);
                        }
                        else
                        {
                            Console.ForegroundColor = ConsoleColor.Yellow;
                            Console.WriteLine("  [!] Missing: " + it.exe);
                            Console.ResetColor();
                            errors++;
                        }
                    }
                    else if (it.kind == "app")
                    {
                        if (!string.IsNullOrEmpty(it.exe) && File.Exists(it.exe))
                        {
                            Console.WriteLine("  [+] " + it.title);
                            var psi = new ProcessStartInfo
                            {
                                FileName = it.exe,
                                Arguments = it.args ?? "",
                                UseShellExecute = true
                            };
                            if (!string.IsNullOrEmpty(it.cwd) && Directory.Exists(it.cwd))
                            {
                                psi.WorkingDirectory = it.cwd;
                            }
                            Process.Start(psi);
                            if (it.exe.EndsWith("EXCEL.EXE", StringComparison.OrdinalIgnoreCase) ||
                                it.exe.EndsWith("WINWORD.EXE", StringComparison.OrdinalIgnoreCase) ||
                                it.exe.EndsWith("POWERPNT.EXE", StringComparison.OrdinalIgnoreCase))
                            {
                                Thread.Sleep(350);
                            }
                        }
                        else
                        {
                            Console.ForegroundColor = ConsoleColor.Yellow;
                            Console.WriteLine("  [!] Missing: " + it.exe);
                            Console.ResetColor();
                            errors++;
                        }
                    }

                    Thread.Sleep(150);
                }
                catch (Exception ex)
                {
                    Console.ForegroundColor = ConsoleColor.Red;
                    Console.WriteLine("  [!] Failed (" + it.title + "): " + ex.Message);
                    Console.ResetColor();
                    errors++;
                }
            }

            return errors;
        }

        private static void PrintLaunchItems(List<LaunchItem> items)
        {
            if (items.Count == 0)
            {
                Console.WriteLine("  (No items in this session)");
                return;
            }

            for (int i = 0; i < items.Count; i++)
            {
                LaunchItem it = items[i];
                string tag;
                string detail;

                if (it.kind == "browser")
                {
                    tag = "[Browser]";
                    string prof = string.IsNullOrEmpty(it.profileDir) ? "default" : it.profileDir;
                    if (it.incognito) prof += ", Incognito";
                    int uc = it.urls != null ? it.urls.Length : 0;
                    detail = Path.GetFileName(it.exe ?? "browser") + " | " + prof + " | " + uc + " tab(s)";
                }
                else if (it.kind == "explorer")
                {
                    tag = "[Folder] ";
                    detail = string.IsNullOrEmpty(it.path) ? "File Explorer" : it.path;
                }
                else if (it.kind == "uwp")
                {
                    tag = "[App]    ";
                    detail = it.aumid ?? "";
                }
                else if (it.kind == "uri")
                {
                    tag = "[Link]   ";
                    detail = it.uri ?? "";
                }
                else
                {
                    tag = "[Win32]  ";
                    string exeName = string.IsNullOrEmpty(it.exe) ? "" : Path.GetFileName(it.exe);
                    detail = string.IsNullOrEmpty(it.args) ? exeName : exeName + " " + it.args;
                }

                Console.WriteLine(string.Format("  {0,2}. {1} {2} ({3})",
                    i + 1,
                    tag,
                    Program.TruncateText(it.title ?? "", 34),
                    Program.TruncateText(detail, 42)));
            }
        }

        private static string PromptEditField(string label, string current)
        {
            Console.Write("  " + label + " [" + (current ?? "") + "]: ");
            string input = Console.ReadLine();
            if (input == null) return current ?? "";
            input = input.Trim();
            return input.Length == 0 ? (current ?? "") : input;
        }

        private static string Unquote(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            s = s.Trim();
            if (s.Length >= 2 && s[0] == '"' && s[s.Length - 1] == '"')
            {
                return s.Substring(1, s.Length - 2);
            }
            return s;
        }

        private static string FindDefaultChromeExe()
        {
            string[] candidates =
            {
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "Google", "Chrome", "Application", "chrome.exe"),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), "Google", "Chrome", "Application", "chrome.exe"),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Google", "Chrome", "Application", "chrome.exe")
            };
            foreach (string c in candidates)
            {
                if (File.Exists(c)) return c;
            }
            return "";
        }

        private static string ReplaceCaseInsensitive(string input, string search, string replacement)
        {
            int idx = input.IndexOf(search, StringComparison.OrdinalIgnoreCase);
            if (idx < 0) return input;
            return input.Substring(0, idx) + replacement + input.Substring(idx + search.Length);
        }
    }
}
