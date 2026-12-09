using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;
using System.Windows.Automation;

namespace ReopenerApp
{
    internal sealed class ProfileMeta
    {
        public string DirName;
        public string DisplayName;
        public string GaiaName;
        public string UserName;
        public string ShortcutName;
    }

    internal sealed class SnssTab
    {
        public int TabId;
        public int WinId;
        public int IndexInWindow;
        public string Url;
        public string Title;
        public bool IsClosed;
    }

    internal sealed class SnssWindow
    {
        public int WinId;
        public bool IsWindowClosed;
        public List<SnssTab> OpenTabs = new List<SnssTab>();
        public List<SnssTab> AllTabs = new List<SnssTab>();
    }

    internal static class BrowserInspector
    {
        private static readonly HashSet<string> ChromiumExes = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "chrome",
            "msedge",
            "brave",
            "vivaldi",
            "opera"
        };

        private static readonly Dictionary<string, string> CodeEditorStorageFolders = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            { "Code", "Code" },
            { "Cursor", "Cursor" },
            { "Windsurf", "Windsurf" },
            { "VSCodium", "VSCodium" }
        };

        public static bool IsChromiumProcess(string procName)
        {
            return !string.IsNullOrEmpty(procName) && ChromiumExes.Contains(procName);
        }

        public static bool IsCodeEditorProcess(string procName)
        {
            return !string.IsNullOrEmpty(procName) && CodeEditorStorageFolders.ContainsKey(procName);
        }

        public static string GetDefaultUserDataDir(string procName)
        {
            string local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            string roaming = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);

            if (procName.Equals("chrome", StringComparison.OrdinalIgnoreCase))
                return Path.Combine(local, "Google", "Chrome", "User Data");
            if (procName.Equals("msedge", StringComparison.OrdinalIgnoreCase))
                return Path.Combine(local, "Microsoft", "Edge", "User Data");
            if (procName.Equals("brave", StringComparison.OrdinalIgnoreCase))
                return Path.Combine(local, "BraveSoftware", "Brave-Browser", "User Data");
            if (procName.Equals("vivaldi", StringComparison.OrdinalIgnoreCase))
                return Path.Combine(local, "Vivaldi", "User Data");
            if (procName.Equals("opera", StringComparison.OrdinalIgnoreCase))
                return Path.Combine(roaming, "Opera Software", "Opera Stable");

            return "";
        }

        public static BrowserPreCloseInfo CapturePreCloseInfo(IntPtr hWnd, string procName, string windowTitle, string cmdLine)
        {
            var info = new BrowserPreCloseInfo();
            info.BrowserId = procName.ToLowerInvariant();

            string customUd = ExtractFlagValue(cmdLine, "--user-data-dir");
            if (!string.IsNullOrEmpty(customUd))
            {
                info.UserDataDir = customUd;
                info.IsCustomUserDataDir = true;
            }
            else
            {
                info.UserDataDir = GetDefaultUserDataDir(procName);
                info.IsCustomUserDataDir = false;
            }

            info.IsIncognito = windowTitle.IndexOf("(Incognito)", StringComparison.OrdinalIgnoreCase) >= 0 ||
                               windowTitle.IndexOf("(InPrivate)", StringComparison.OrdinalIgnoreCase) >= 0 ||
                               windowTitle.IndexOf("(Private)", StringComparison.OrdinalIgnoreCase) >= 0;

            if (!string.IsNullOrEmpty(info.UserDataDir) && Directory.Exists(info.UserDataDir))
            {
                info.LockedProfilesAtCapture = FindLockedSessionProfiles(info.UserDataDir);
            }

            Dictionary<string, ProfileMeta> profiles = LoadLocalStateProfiles(info.UserDataDir);
            InspectWindowUia(hWnd, procName, windowTitle, profiles, info);

            // Only trust --profile-directory from CommandLine when no UIA hint was found and at most 1 profile is active,
            // because multi-profile windows share the first instance's PID and CommandLine.
            if (string.IsNullOrEmpty(info.ProfileDirHint) && info.LockedProfilesAtCapture.Count <= 1)
            {
                string cmdProf = ExtractFlagValue(cmdLine, "--profile-directory");
                if (!string.IsNullOrEmpty(cmdProf))
                {
                    info.ProfileDirHint = cmdProf;
                }
            }

            return info;
        }

        public static void ResolveBrowsersAfterClose(List<CapturedWindow> windows)
        {
            var browserGroups = new Dictionary<string, List<CapturedWindow>>(StringComparer.OrdinalIgnoreCase);
            foreach (CapturedWindow w in windows)
            {
                if (w.Kind != ItemKind.Browser || w.BrowserInfo == null) continue;
                string key = w.BrowserInfo.BrowserId + "|" + (w.BrowserInfo.UserDataDir ?? "");
                List<CapturedWindow> group;
                if (!browserGroups.TryGetValue(key, out group))
                {
                    group = new List<CapturedWindow>();
                    browserGroups[key] = group;
                }
                group.Add(w);
            }

            foreach (KeyValuePair<string, List<CapturedWindow>> kv in browserGroups)
            {
                ResolveBrowserGroup(kv.Value);
            }
        }

        private static void ResolveBrowserGroup(List<CapturedWindow> group)
        {
            if (group.Count == 0) return;
            BrowserPreCloseInfo sample = group[0].BrowserInfo;
            string ud = sample.UserDataDir;

            if (string.IsNullOrEmpty(ud) || !Directory.Exists(ud))
            {
                foreach (CapturedWindow w in group)
                {
                    SetFallbackUrls(w);
                }
                return;
            }

            var lockedSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (CapturedWindow w in group)
            {
                foreach (string p in w.BrowserInfo.LockedProfilesAtCapture)
                {
                    lockedSet.Add(p);
                }
            }

            List<string> lastActive;
            Dictionary<string, ProfileMeta> profiles = LoadLocalStateProfiles(ud, out lastActive);

            var candidateProfiles = new List<string>();
            var seenProfiles = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            Action<string> addCandidate = p =>
            {
                if (!string.IsNullOrEmpty(p) && seenProfiles.Add(p))
                {
                    candidateProfiles.Add(p);
                }
            };

            foreach (string p in lockedSet) addCandidate(p);
            foreach (CapturedWindow w in group) addCandidate(w.BrowserInfo.ProfileDirHint);
            foreach (string p in lastActive) addCandidate(p);
            foreach (string p in profiles.Keys) addCandidate(p);
            addCandidate("Default");

            // Load SNSS snapshots for active/candidate profiles (skip unused profiles with stale sessions if we already have locked ones).
            var parsedProfiles = new Dictionary<string, List<SnssWindow>>(StringComparer.OrdinalIgnoreCase);
            DateTime cutoffUtc = DateTime.UtcNow.AddDays(-2);

            foreach (string profDir in candidateProfiles)
            {
                string profPath = profDir == "." ? ud : Path.Combine(ud, profDir);
                string sessDir = Path.Combine(profPath, "Sessions");
                if (!Directory.Exists(sessDir)) continue;

                // If we already know which profiles were locked when running, don't waste time parsing dozens of closed profiles
                // unless this profile was hinted or locked.
                if (lockedSet.Count > 0 && !lockedSet.Contains(profDir) && !IsHintedByAny(group, profDir))
                {
                    continue;
                }

                string newest = FindNewestSessionFile(sessDir);
                if (string.IsNullOrEmpty(newest)) continue;
                if (lockedSet.Count == 0 && File.GetLastWriteTimeUtc(newest) < cutoffUtc && !IsHintedByAny(group, profDir))
                {
                    continue;
                }

                List<SnssWindow> snssWins = ParseSnssSessionFile(newest);
                if (snssWins.Count > 0)
                {
                    parsedProfiles[profDir] = snssWins;
                }
            }

            var claimedWindows = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (CapturedWindow w in group)
            {
                BrowserPreCloseInfo bi = w.BrowserInfo;
                if (bi.IsIncognito)
                {
                    SetFallbackUrls(w);
                    continue;
                }

                string bestProf = bi.ProfileDirHint;
                SnssWindow bestSnssWin = null;
                int bestScore = int.MinValue;

                foreach (KeyValuePair<string, List<SnssWindow>> pk in parsedProfiles)
                {
                    string profDir = pk.Key;
                    foreach (SnssWindow sw in pk.Value)
                    {
                        string claimKey = profDir + "|" + sw.WinId;
                        if (claimedWindows.Contains(claimKey)) continue;

                        List<SnssTab> candidateTabs = sw.OpenTabs.Count > 0 ? sw.OpenTabs : sw.AllTabs;
                        if (candidateTabs.Count == 0) continue;

                        int score = ScoreWindowMatch(bi, profDir, sw, candidateTabs, lockedSet);
                        if (score > bestScore)
                        {
                            bestScore = score;
                            bestProf = profDir;
                            bestSnssWin = sw;
                        }
                    }
                }

                if (bestSnssWin != null && bestScore > 0)
                {
                    claimedWindows.Add(bestProf + "|" + bestSnssWin.WinId);
                    bi.ProfileDirHint = bestProf;
                    List<string> urls = ExtractOrderedUrls(bi, bestSnssWin);
                    if (urls.Count == 0)
                    {
                        SetFallbackUrls(w);
                    }
                    else
                    {
                        bi.ActiveUrl = urls[0];
                        w.UriTarget = string.Join("\n", urls.ToArray());
                    }
                }
                else
                {
                    if (string.IsNullOrEmpty(bi.ProfileDirHint))
                    {
                        if (lockedSet.Count == 1)
                        {
                            foreach (string p in lockedSet) bi.ProfileDirHint = p;
                        }
                        else if (lastActive.Count > 0)
                        {
                            bi.ProfileDirHint = lastActive[0];
                        }
                    }
                    SetFallbackUrls(w);
                }
            }
        }

        private static bool IsHintedByAny(List<CapturedWindow> group, string profDir)
        {
            foreach (CapturedWindow w in group)
            {
                if (profDir.Equals(w.BrowserInfo.ProfileDirHint, StringComparison.OrdinalIgnoreCase)) return true;
            }
            return false;
        }

        private static int ScoreWindowMatch(
            BrowserPreCloseInfo bi,
            string profDir,
            SnssWindow sw,
            List<SnssTab> tabs,
            HashSet<string> lockedSet)
        {
            int score = 0;

            if (!string.IsNullOrEmpty(bi.ProfileDirHint))
            {
                if (profDir.Equals(bi.ProfileDirHint, StringComparison.OrdinalIgnoreCase)) score += 1000;
                else score -= 400;
            }
            else if (lockedSet.Contains(profDir))
            {
                score += 150;
            }

            if (sw.OpenTabs.Count > 0) score += 80;

            int matchedTitles = 0;
            foreach (string uiTitle in bi.TabTitles)
            {
                foreach (SnssTab t in tabs)
                {
                    if (TitlesMatch(uiTitle, t.Title))
                    {
                        matchedTitles++;
                        break;
                    }
                }
            }
            score += matchedTitles * 120;

            if (bi.TabTitles.Count > 0 && tabs.Count == bi.TabTitles.Count)
            {
                score += 40;
            }

            if (!string.IsNullOrEmpty(bi.ActiveUrl))
            {
                foreach (SnssTab t in tabs)
                {
                    if (UrlsRoughlyMatch(bi.ActiveUrl, t.Url))
                    {
                        score += 200;
                        break;
                    }
                }
            }

            return score;
        }

        private static List<string> ExtractOrderedUrls(BrowserPreCloseInfo bi, SnssWindow sw)
        {
            List<SnssTab> pool = sw.OpenTabs.Count > 0 ? new List<SnssTab>(sw.OpenTabs) : new List<SnssTab>(sw.AllTabs);
            if (bi.TabTitles.Count == 0 || pool.Count == 0)
            {
                var simple = new List<string>();
                foreach (SnssTab t in pool)
                {
                    if (!string.IsNullOrEmpty(t.Url)) simple.Add(t.Url);
                }
                return CleanUrlList(simple);
            }

            // Preserve left-to-right IndexInWindow order when titles are missing in SNSS (e.g. recently opened tabs)
            var ordered = new List<string>();
            var usedTabIds = new HashSet<int>();

            foreach (string uiTitle in bi.TabTitles)
            {
                SnssTab match = null;
                foreach (SnssTab t in pool)
                {
                    if (usedTabIds.Contains(t.TabId)) continue;
                    if (TitlesMatch(uiTitle, t.Title))
                    {
                        match = t;
                        break;
                    }
                }

                if (match != null)
                {
                    usedTabIds.Add(match.TabId);
                    if (!string.IsNullOrEmpty(match.Url)) ordered.Add(match.Url);
                }
            }

            foreach (SnssTab t in pool)
            {
                if (usedTabIds.Contains(t.TabId)) continue;
                if (!string.IsNullOrEmpty(t.Url)) ordered.Add(t.Url);
            }

            return CleanUrlList(ordered);
        }

        private static void SetFallbackUrls(CapturedWindow w)
        {
            var urls = new List<string>();
            if (!string.IsNullOrEmpty(w.BrowserInfo.ActiveUrl))
            {
                urls.Add(NormalizeOmniboxUrl(w.BrowserInfo.ActiveUrl));
            }
            urls = CleanUrlList(urls);
            w.UriTarget = string.Join("\n", urls.ToArray());
        }

        private static List<string> CleanUrlList(List<string> rawUrls)
        {
            var real = new List<string>();
            foreach (string u in rawUrls)
            {
                if (string.IsNullOrEmpty(u)) continue;
                if (IsNewTabUrl(u)) continue;
                if (u.StartsWith("javascript:", StringComparison.OrdinalIgnoreCase)) continue;
                real.Add(u);
            }
            return real;
        }

        private static bool IsNewTabUrl(string url)
        {
            return url.Equals("chrome://newtab/", StringComparison.OrdinalIgnoreCase) ||
                   url.Equals("chrome://new-tab-page/", StringComparison.OrdinalIgnoreCase) ||
                   url.Equals("edge://newtab/", StringComparison.OrdinalIgnoreCase) ||
                   url.Equals("about:blank", StringComparison.OrdinalIgnoreCase) ||
                   url.Equals("chrome://startpage/", StringComparison.OrdinalIgnoreCase);
        }

        private static string NormalizeOmniboxUrl(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return "";
            string s = raw.Trim();
            if (s.Contains("://") || s.StartsWith("about:", StringComparison.OrdinalIgnoreCase) || s.StartsWith("data:", StringComparison.OrdinalIgnoreCase))
            {
                return s;
            }
            if (s.Length >= 3 && char.IsLetter(s[0]) && s[1] == ':' && (s[2] == '/' || s[2] == '\\'))
            {
                try { return new Uri(s).AbsoluteUri; } catch { return s; }
            }
            if (s.Contains(" ") || !s.Contains(".")) return "";
            return "https://" + s;
        }

        private static bool TitlesMatch(string uiTitle, string snssTitle)
        {
            if (string.IsNullOrEmpty(uiTitle) || string.IsNullOrEmpty(snssTitle)) return false;
            string a = uiTitle.Trim();
            string b = snssTitle.Trim();
            if (a.Equals(b, StringComparison.OrdinalIgnoreCase)) return true;
            if (a.StartsWith(b, StringComparison.OrdinalIgnoreCase) || b.StartsWith(a, StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        private static bool UrlsRoughlyMatch(string activeUrl, string snssUrl)
        {
            if (string.IsNullOrEmpty(activeUrl) || string.IsNullOrEmpty(snssUrl)) return false;
            string a = NormalizeOmniboxUrl(activeUrl).TrimEnd('/');
            string b = snssUrl.TrimEnd('/');
            if (a.Equals(b, StringComparison.OrdinalIgnoreCase)) return true;
            return b.IndexOf(activeUrl.TrimEnd('/'), StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static void InspectWindowUia(
            IntPtr hWnd,
            string procName,
            string windowTitle,
            Dictionary<string, ProfileMeta> profiles,
            BrowserPreCloseInfo info)
        {
            try
            {
                AutomationElement root = AutomationElement.FromHandle(hWnd);
                if (root == null) return;

                AutomationElementCollection tabs = root.FindAll(
                    TreeScope.Descendants,
                    new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.TabItem));

                if (tabs != null)
                {
                    foreach (AutomationElement tab in tabs)
                    {
                        try
                        {
                            string rawName = tab.Current.Name;
                            if (!string.IsNullOrEmpty(rawName))
                            {
                                string cleaned = CleanBrowserTabTitle(rawName);
                                if (!string.IsNullOrEmpty(cleaned)) info.TabTitles.Add(cleaned);
                            }
                        }
                        catch { }
                    }
                }

                if (info.TabTitles.Count == 0 && !string.IsNullOrEmpty(windowTitle))
                {
                    string stripped = StripBrowserTitleSuffix(windowTitle, procName);
                    if (!string.IsNullOrEmpty(stripped)) info.TabTitles.Add(stripped);
                }

                AutomationElementCollection edits = root.FindAll(
                    TreeScope.Descendants,
                    new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Edit));

                if (edits != null)
                {
                    foreach (AutomationElement edit in edits)
                    {
                        try
                        {
                            object patObj;
                            if (edit.TryGetCurrentPattern(ValuePattern.Pattern, out patObj))
                            {
                                string val = ((ValuePattern)patObj).Current.Value;
                                if (!string.IsNullOrEmpty(val))
                                {
                                    info.ActiveUrl = val.Trim();
                                    break;
                                }
                            }
                        }
                        catch { }
                    }
                }

                if (profiles != null && profiles.Count > 0)
                {
                    AutomationElementCollection buttons = root.FindAll(
                        TreeScope.Descendants,
                        new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Button));

                    if (buttons != null)
                    {
                        string matched = MatchProfileButton(buttons, profiles);
                        if (!string.IsNullOrEmpty(matched))
                        {
                            info.ProfileDirHint = matched;
                        }
                    }
                }
            }
            catch
            {
                if (info.TabTitles.Count == 0 && !string.IsNullOrEmpty(windowTitle))
                {
                    string stripped = StripBrowserTitleSuffix(windowTitle, procName);
                    if (!string.IsNullOrEmpty(stripped)) info.TabTitles.Add(stripped);
                }
            }
        }

        private static string MatchProfileButton(AutomationElementCollection buttons, Dictionary<string, ProfileMeta> profiles)
        {
            var buttonTexts = new List<string>();
            foreach (AutomationElement btn in buttons)
            {
                try
                {
                    string name = btn.Current.Name;
                    if (!string.IsNullOrEmpty(name)) buttonTexts.Add(name.Trim());
                }
                catch { }
            }

            // Pass 1: exact match against profile display name, gaia name, email, or shortcut name
            foreach (string btnText in buttonTexts)
            {
                foreach (KeyValuePair<string, ProfileMeta> kv in profiles)
                {
                    ProfileMeta m = kv.Value;
                    if (EqualsAnyNonEmpty(btnText, m.DisplayName, m.GaiaName, m.UserName, m.ShortcutName))
                    {
                        return kv.Key;
                    }
                }
            }

            // Pass 2: unique substring match (e.g. "You - Work" or "Profile 8 (Work)")
            string uniqueMatch = null;
            int hitCount = 0;
            foreach (KeyValuePair<string, ProfileMeta> kv in profiles)
            {
                ProfileMeta m = kv.Value;
                bool hit = false;
                foreach (string btnText in buttonTexts)
                {
                    if (ContainsAnyNonEmpty(btnText, m.DisplayName, m.GaiaName, m.UserName))
                    {
                        hit = true;
                        break;
                    }
                }
                if (hit)
                {
                    uniqueMatch = kv.Key;
                    hitCount++;
                }
            }

            return hitCount == 1 ? uniqueMatch : null;
        }

        private static bool EqualsAnyNonEmpty(string value, params string[] candidates)
        {
            foreach (string c in candidates)
            {
                if (!string.IsNullOrEmpty(c) && value.Equals(c, StringComparison.OrdinalIgnoreCase)) return true;
            }
            return false;
        }

        private static bool ContainsAnyNonEmpty(string haystack, params string[] needles)
        {
            foreach (string n in needles)
            {
                if (!string.IsNullOrEmpty(n) && n.Length >= 3 && haystack.IndexOf(n, StringComparison.OrdinalIgnoreCase) >= 0) return true;
            }
            return false;
        }

        private static string CleanBrowserTabTitle(string raw)
        {
            string s = raw.Trim();
            s = Regex.Replace(s, @"\s+-\s+(Memory usage|High memory usage|Audio playing|Audio muted|Tab sleeping).*$", "", RegexOptions.IgnoreCase);
            return s.Trim();
        }

        private static string StripBrowserTitleSuffix(string title, string procName)
        {
            string s = title.Trim();
            string[] suffixes =
            {
                " - Google Chrome (Incognito)",
                " - Google Chrome",
                " - Microsoft\u200B Edge (InPrivate)",
                " - Microsoft Edge (InPrivate)",
                " - Microsoft\u200B Edge",
                " - Microsoft Edge",
                " - Brave",
                " - Vivaldi",
                " - Opera"
            };
            foreach (string suf in suffixes)
            {
                if (s.EndsWith(suf, StringComparison.OrdinalIgnoreCase))
                {
                    return s.Substring(0, s.Length - suf.Length).Trim();
                }
            }
            return s;
        }

        private static HashSet<string> FindLockedSessionProfiles(string userDataDir)
        {
            var locked = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            try
            {
                if (string.IsNullOrEmpty(userDataDir) || userDataDir.IndexOfAny(Path.GetInvalidPathChars()) >= 0 || !Directory.Exists(userDataDir))
                {
                    return locked;
                }
                var dirs = new List<string>(Directory.GetDirectories(userDataDir));
                dirs.Add(userDataDir); // Also check root for Opera Stable

                foreach (string dir in dirs)
                {
                    string sessDir = Path.Combine(dir, "Sessions");
                    if (!Directory.Exists(sessDir)) continue;
                    string newest = FindNewestSessionFile(sessDir);
                    if (string.IsNullOrEmpty(newest)) continue;

                    if (IsFileLocked(newest))
                    {
                        string name = dir.Equals(userDataDir, StringComparison.OrdinalIgnoreCase) ? "." : Path.GetFileName(dir);
                        locked.Add(name);
                    }
                }
            }
            catch { }
            return locked;
        }

        private static bool IsFileLocked(string path)
        {
            try
            {
                using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
                {
                    return false;
                }
            }
            catch (IOException)
            {
                return true;
            }
            catch
            {
                return false;
            }
        }

        private static string FindNewestSessionFile(string sessDir)
        {
            try
            {
                string[] files = Directory.GetFiles(sessDir, "Session_*");
                if (files.Length == 0) return null;
                string newest = files[0];
                DateTime newestTime = File.GetLastWriteTimeUtc(newest);
                for (int i = 1; i < files.Length; i++)
                {
                    DateTime t = File.GetLastWriteTimeUtc(files[i]);
                    if (t > newestTime)
                    {
                        newestTime = t;
                        newest = files[i];
                    }
                }
                return newest;
            }
            catch
            {
                return null;
            }
        }

        private static Dictionary<string, ProfileMeta> LoadLocalStateProfiles(string userDataDir)
        {
            List<string> dummy;
            return LoadLocalStateProfiles(userDataDir, out dummy);
        }

        private static Dictionary<string, ProfileMeta> LoadLocalStateProfiles(string userDataDir, out List<string> lastActive)
        {
            var result = new Dictionary<string, ProfileMeta>(StringComparer.OrdinalIgnoreCase);
            lastActive = new List<string>();
            if (string.IsNullOrEmpty(userDataDir) || userDataDir.IndexOfAny(Path.GetInvalidPathChars()) >= 0) return result;

            string localState = Path.Combine(userDataDir, "Local State");
            if (!File.Exists(localState)) return result;

            try
            {
                string raw = File.ReadAllText(localState, Encoding.UTF8);
                var ser = new JavaScriptSerializer();
                ser.MaxJsonLength = 67108864;
                var root = ser.DeserializeObject(raw) as Dictionary<string, object>;
                if (root == null) return result;

                object profObj;
                if (!root.TryGetValue("profile", out profObj)) return result;
                var profDict = profObj as Dictionary<string, object>;
                if (profDict == null) return result;

                object activeObj;
                if (profDict.TryGetValue("last_active_profiles", out activeObj) && activeObj is ArrayList)
                {
                    foreach (object item in (ArrayList)activeObj)
                    {
                        if (item != null) lastActive.Add(item.ToString());
                    }
                }

                object cacheObj;
                if (profDict.TryGetValue("info_cache", out cacheObj))
                {
                    var cache = cacheObj as Dictionary<string, object>;
                    if (cache != null)
                    {
                        foreach (KeyValuePair<string, object> kv in cache)
                        {
                            var metaDict = kv.Value as Dictionary<string, object>;
                            if (metaDict == null) continue;
                            result[kv.Key] = new ProfileMeta
                            {
                                DirName = kv.Key,
                                DisplayName = GetDictString(metaDict, "name"),
                                GaiaName = GetDictString(metaDict, "gaia_name"),
                                UserName = GetDictString(metaDict, "user_name"),
                                ShortcutName = GetDictString(metaDict, "shortcut_name")
                            };
                        }
                    }
                }
            }
            catch { }

            return result;
        }

        private static string GetDictString(Dictionary<string, object> dict, string key)
        {
            object val;
            return dict.TryGetValue(key, out val) && val != null ? val.ToString() : "";
        }

        public static List<SnssWindow> ParseSnssSessionFile(string filePath)
        {
            var windowsById = new Dictionary<int, SnssWindow>();
            var tabToWin = new Dictionary<int, int>();
            var tabIndex = new Dictionary<int, int>();
            var tabSelNav = new Dictionary<int, int>();
            var tabNavs = new Dictionary<int, Dictionary<int, KeyValuePair<string, string>>>();
            var closedTabs = new HashSet<int>();
            var closedWins = new HashSet<int>();

            try
            {
                using (var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
                using (var br = new BinaryReader(fs))
                {
                    if (fs.Length < 8) return new List<SnssWindow>();
                    byte[] magic = br.ReadBytes(4);
                    if (magic[0] != 'S' || magic[1] != 'N' || magic[2] != 'S' || magic[3] != 'S')
                    {
                        return new List<SnssWindow>();
                    }
                    br.ReadInt32(); // version

                    while (fs.Position + 2 <= fs.Length)
                    {
                        ushort sz = br.ReadUInt16();
                        if (sz == 0 || fs.Position + sz > fs.Length) break;
                        byte cmd = br.ReadByte();
                        byte[] payload = br.ReadBytes(sz - 1);

                        if (cmd == 0 && payload.Length >= 8) // SetTabWindow
                        {
                            int winId = BitConverter.ToInt32(payload, 0);
                            int tabId = BitConverter.ToInt32(payload, 4);
                            tabToWin[tabId] = winId;
                        }
                        else if (cmd == 2 && payload.Length >= 8) // SetTabIndexInWindow
                        {
                            int tabId = BitConverter.ToInt32(payload, 0);
                            int idx = BitConverter.ToInt32(payload, 4);
                            tabIndex[tabId] = idx;
                        }
                        else if (cmd == 7 && payload.Length >= 8) // SetSelectedNavigationIndex
                        {
                            int tabId = BitConverter.ToInt32(payload, 0);
                            int navIdx = BitConverter.ToInt32(payload, 4);
                            tabSelNav[tabId] = navIdx;
                        }
                        else if (cmd == 16 && payload.Length >= 4) // kCommandTabClosed
                        {
                            int tabId = BitConverter.ToInt32(payload, 0);
                            closedTabs.Add(tabId);
                        }
                        else if (cmd == 17 && payload.Length >= 4) // kCommandWindowClosed
                        {
                            int winId = BitConverter.ToInt32(payload, 0);
                            closedWins.Add(winId);
                        }
                        else if (cmd == 6 && payload.Length >= 16) // UpdateTabNavigation (Pickle)
                        {
                            int off = 4; // pickle payload byte size
                            int tabId = BitConverter.ToInt32(payload, off); off += 4;
                            int navIdx = BitConverter.ToInt32(payload, off); off += 4;
                            int urlLen = BitConverter.ToInt32(payload, off); off += 4;
                            if (urlLen < 0 || off + urlLen > payload.Length) continue;

                            string url = Encoding.UTF8.GetString(payload, off, urlLen);
                            off += (urlLen + 3) & ~3;

                            string title = "";
                            if (off + 4 <= payload.Length)
                            {
                                int titleChars = BitConverter.ToInt32(payload, off); off += 4;
                                if (titleChars >= 0 && off + titleChars * 2 <= payload.Length)
                                {
                                    title = Encoding.Unicode.GetString(payload, off, titleChars * 2);
                                }
                            }

                            Dictionary<int, KeyValuePair<string, string>> navMap;
                            if (!tabNavs.TryGetValue(tabId, out navMap))
                            {
                                navMap = new Dictionary<int, KeyValuePair<string, string>>();
                                tabNavs[tabId] = navMap;
                            }
                            navMap[navIdx] = new KeyValuePair<string, string>(url, title);
                        }
                    }
                }
            }
            catch
            {
                return new List<SnssWindow>();
            }

            foreach (KeyValuePair<int, int> kv in tabToWin)
            {
                int tabId = kv.Key;
                int winId = kv.Value;

                SnssWindow win;
                if (!windowsById.TryGetValue(winId, out win))
                {
                    win = new SnssWindow
                    {
                        WinId = winId,
                        IsWindowClosed = closedWins.Contains(winId)
                    };
                    windowsById[winId] = win;
                }

                string url = "";
                string title = "";
                Dictionary<int, KeyValuePair<string, string>> navMap;
                if (tabNavs.TryGetValue(tabId, out navMap) && navMap.Count > 0)
                {
                    int sel;
                    if (tabSelNav.TryGetValue(tabId, out sel) && navMap.ContainsKey(sel))
                    {
                        url = navMap[sel].Key;
                        title = navMap[sel].Value;
                    }
                    else
                    {
                        int maxIdx = int.MinValue;
                        foreach (KeyValuePair<int, KeyValuePair<string, string>> nk in navMap)
                        {
                            if (nk.Key > maxIdx)
                            {
                                maxIdx = nk.Key;
                                url = nk.Value.Key;
                                title = nk.Value.Value;
                            }
                        }
                    }
                }

                int idxInWin;
                if (!tabIndex.TryGetValue(tabId, out idxInWin)) idxInWin = int.MaxValue;

                bool tabIndividuallyClosed = closedTabs.Contains(tabId);
                bool tabClosed = tabIndividuallyClosed || win.IsWindowClosed;
                var tab = new SnssTab
                {
                    TabId = tabId,
                    WinId = winId,
                    IndexInWindow = idxInWin,
                    Url = url,
                    Title = title,
                    IsClosed = tabClosed
                };

                if (!tabIndividuallyClosed) win.AllTabs.Add(tab);
                if (!tabClosed) win.OpenTabs.Add(tab);
            }

            var result = new List<SnssWindow>(windowsById.Values);
            foreach (SnssWindow w in result)
            {
                w.OpenTabs.Sort((a, b) => a.IndexInWindow.CompareTo(b.IndexInWindow));
                w.AllTabs.Sort((a, b) => a.IndexInWindow.CompareTo(b.IndexInWindow));
            }
            return result;
        }

        public static List<string> GetEditorOpenWorkspaces(string procName)
        {
            var paths = new List<string>();
            string folderName;
            if (!CodeEditorStorageFolders.TryGetValue(procName, out folderName)) return paths;

            string storagePath = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                folderName,
                "User",
                "globalStorage",
                "storage.json");

            if (!File.Exists(storagePath)) return paths;

            try
            {
                string raw = File.ReadAllText(storagePath, Encoding.UTF8);
                var ser = new JavaScriptSerializer();
                ser.MaxJsonLength = 67108864;
                var root = ser.DeserializeObject(raw) as Dictionary<string, object>;
                if (root == null) return paths;

                object wsObj;
                if (!root.TryGetValue("windowsState", out wsObj)) return paths;
                var ws = wsObj as Dictionary<string, object>;
                if (ws == null) return paths;

                var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                object openedObj;
                if (ws.TryGetValue("openedWindows", out openedObj) && openedObj is ArrayList)
                {
                    foreach (object item in (ArrayList)openedObj)
                    {
                        ExtractWorkspaceFromEntry(item as Dictionary<string, object>, paths, seen);
                    }
                }

                if (paths.Count == 0)
                {
                    object lastObj;
                    if (ws.TryGetValue("lastActiveWindow", out lastObj))
                    {
                        ExtractWorkspaceFromEntry(lastObj as Dictionary<string, object>, paths, seen);
                    }
                }
            }
            catch { }

            return paths;
        }

        private static void ExtractWorkspaceFromEntry(Dictionary<string, object> entry, List<string> paths, HashSet<string> seen)
        {
            if (entry == null) return;
            string uriStr = GetDictString(entry, "folder");
            if (string.IsNullOrEmpty(uriStr))
            {
                object wsIdObj;
                if (entry.TryGetValue("workspaceIdentifier", out wsIdObj))
                {
                    var wsId = wsIdObj as Dictionary<string, object>;
                    if (wsId != null) uriStr = GetDictString(wsId, "configURIPath");
                }
            }
            if (string.IsNullOrEmpty(uriStr)) return;

            try
            {
                if (uriStr.StartsWith("file://", StringComparison.OrdinalIgnoreCase))
                {
                    string localPath = Uri.UnescapeDataString(new Uri(uriStr).LocalPath);
                    if ((Directory.Exists(localPath) || File.Exists(localPath)) && seen.Add(localPath))
                    {
                        paths.Add(localPath);
                    }
                }
            }
            catch { }
        }

        public static string ExtractFlagValue(string cmdLine, string flagName)
        {
            if (string.IsNullOrEmpty(cmdLine)) return null;
            string escaped = Regex.Escape(flagName);
            // Require whitespace or start-of-string before the flag so we never match a preceding argument's closing quote.
            string pattern = @"(?:^|\s)(?:""" + escaped + @"\s*=\s*([^""]*)""|" + escaped + @"\s*=\s*(?:""([^""]*)""|([^\s""]+)))";
            Match m = Regex.Match(cmdLine, pattern, RegexOptions.IgnoreCase);
            if (!m.Success) return null;
            for (int g = 1; g <= 3; g++)
            {
                if (!string.IsNullOrEmpty(m.Groups[g].Value))
                {
                    return m.Groups[g].Value.Trim('"', ' ');
                }
            }
            return null;
        }
    }
}
