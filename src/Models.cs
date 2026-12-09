using System;
using System.Collections.Generic;

namespace ReopenerApp
{
    internal enum ItemKind
    {
        App,
        Explorer,
        Uwp,
        Browser,
        Uri
    }

    internal sealed class BrowserPreCloseInfo
    {
        public string BrowserId;       // chrome, msedge, brave, vivaldi, opera
        public string UserDataDir;     // resolved User Data folder
        public bool IsCustomUserDataDir;
        public string ProfileDirHint;  // from --profile-directory or UIA profile button
        public bool IsIncognito;
        public string ActiveUrl;       // from UIA address bar
        public List<string> TabTitles = new List<string>();
        public HashSet<string> LockedProfilesAtCapture = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
    }

    internal sealed class CapturedWindow
    {
        public IntPtr Hwnd;
        public uint Pid;
        public string ProcessName;
        public string ClassName;
        public string Title;
        public ItemKind Kind;
        public string ExePath;
        public string Args;
        public string WorkingDir;
        public string ExplorerPath;
        public string Aumid;
        public string UriTarget;
        public BrowserPreCloseInfo BrowserInfo;
    }

    internal sealed class LaunchItem
    {
        public string kind { get; set; }
        public string title { get; set; }
        public string exe { get; set; }
        public string args { get; set; }
        public string cwd { get; set; }
        public string path { get; set; }
        public string aumid { get; set; }
        public string userDataDir { get; set; }
        public string profileDir { get; set; }
        public bool incognito { get; set; }
        public string[] urls { get; set; }
        public string uri { get; set; }
    }
}
