using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text;
using System.Threading;

namespace ReopenerApp
{
    internal sealed class OfficeCapturedDoc
    {
        public string ProcessName;
        public string ExePath;
        public string Target; // Local file path or https:// URL
        public string Title;
        public bool IsBlankOnly;
    }

    internal static class DocumentHandler
    {
        private static readonly HashSet<string> OfficeProcesses = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "EXCEL",
            "WINWORD",
            "POWERPNT"
        };

        public static bool IsOfficeProcess(string procName)
        {
            return !string.IsNullOrEmpty(procName) && OfficeProcesses.Contains(procName);
        }

        public static List<OfficeCapturedDoc> PrepareOfficeDocuments(
            List<CapturedWindow> capturedWindows,
            string autosaveDir,
            bool saveOnly,
            List<string> warnings)
        {
            var docs = new List<OfficeCapturedDoc>();

            var excelPids = new HashSet<uint>();
            var wordPids = new HashSet<uint>();
            var pptPids = new HashSet<uint>();
            string excelExe = null, wordExe = null, pptExe = null;

            foreach (CapturedWindow w in capturedWindows)
            {
                if (w.ProcessName.Equals("EXCEL", StringComparison.OrdinalIgnoreCase))
                {
                    excelPids.Add(w.Pid);
                    excelExe = w.ExePath;
                }
                else if (w.ProcessName.Equals("WINWORD", StringComparison.OrdinalIgnoreCase))
                {
                    wordPids.Add(w.Pid);
                    wordExe = w.ExePath;
                }
                else if (w.ProcessName.Equals("POWERPNT", StringComparison.OrdinalIgnoreCase))
                {
                    pptPids.Add(w.Pid);
                    pptExe = w.ExePath;
                }
            }

            if (excelPids.Count == 0 && wordPids.Count == 0 && pptPids.Count == 0)
            {
                return docs;
            }

            List<object> excelApps = new List<object>();
            List<object> wordApps = new List<object>();
            List<object> pptApps = new List<object>();

            CollectOfficeAppsFromHwnds(capturedWindows, excelApps, wordApps, pptApps);
            CollectOfficeApplications(
                excelPids.Count > 0 && excelApps.Count == 0,
                wordPids.Count > 0 && wordApps.Count == 0,
                pptPids.Count > 0 && pptApps.Count == 0,
                excelApps, wordApps, pptApps);

            if (excelPids.Count > 0)
            {
                ProcessExcelInstances(excelApps, excelPids, excelExe, autosaveDir, saveOnly, docs, warnings);
            }
            if (wordPids.Count > 0)
            {
                ProcessWordInstances(wordApps, wordPids, wordExe, autosaveDir, saveOnly, docs, warnings);
            }
            if (pptPids.Count > 0)
            {
                ProcessPowerPointInstances(pptApps, pptPids, pptExe, autosaveDir, saveOnly, docs, warnings);
            }

            ReleaseComList(excelApps);
            ReleaseComList(wordApps);
            ReleaseComList(pptApps);

            return docs;
        }

        private static void CollectOfficeAppsFromHwnds(
            List<CapturedWindow> capturedWindows,
            List<object> excelApps,
            List<object> wordApps,
            List<object> pptApps)
        {
            var seenExcelHwnds = new HashSet<long>();
            var seenWord = new HashSet<object>();
            var seenPpt = new HashSet<object>();
            Guid iidDispatch = new Guid("00020400-0000-0000-C000-000000000046");

            foreach (CapturedWindow w in capturedWindows)
            {
                string targetChildClass = null;
                if (w.ProcessName.Equals("EXCEL", StringComparison.OrdinalIgnoreCase)) targetChildClass = "EXCEL7";
                else if (w.ProcessName.Equals("WINWORD", StringComparison.OrdinalIgnoreCase)) targetChildClass = "_WwG";
                else if (w.ProcessName.Equals("POWERPNT", StringComparison.OrdinalIgnoreCase)) targetChildClass = "paneClassDC";
                else continue;

                IntPtr childHwnd = FindChildByClassRecursive(w.Hwnd, targetChildClass);
                if (childHwnd == IntPtr.Zero) continue;

                object nativeObj = null;
                object app = null;
                try
                {
                    if (NativeMethods.AccessibleObjectFromWindow(childHwnd, NativeMethods.OBJID_NATIVEOM, ref iidDispatch, out nativeObj) == 0 &&
                        nativeObj != null)
                    {
                        try { app = GetProp(nativeObj, "Application"); } catch { app = nativeObj; }
                        if (app == null) continue;

                        if (targetChildClass == "EXCEL7")
                        {
                            long hwnd = 0;
                            try { hwnd = Convert.ToInt64(GetProp(app, "Hwnd")); } catch { }
                            if (hwnd != 0 && seenExcelHwnds.Add(hwnd)) { excelApps.Add(app); app = null; }
                        }
                        else if (targetChildClass == "_WwG")
                        {
                            if (seenWord.Add(app)) { wordApps.Add(app); app = null; }
                        }
                        else
                        {
                            if (seenPpt.Add(app)) { pptApps.Add(app); app = null; }
                        }
                    }
                }
                catch { }
                finally
                {
                    if (app != null && !ReferenceEquals(app, nativeObj)) { try { Marshal.ReleaseComObject(app); } catch { } }
                    if (nativeObj != null) { try { Marshal.ReleaseComObject(nativeObj); } catch { } }
                }
            }
        }

        private static IntPtr FindChildByClassRecursive(IntPtr parent, string className)
        {
            IntPtr found = IntPtr.Zero;
            NativeMethods.EnumChildWindows(parent, (h, l) =>
            {
                if (NativeMethods.GetClassNameSafe(h).Equals(className, StringComparison.Ordinal))
                {
                    found = h;
                    return false;
                }
                return true;
            }, IntPtr.Zero);
            return found;
        }

        private static void CollectOfficeApplications(
            bool needExcel, bool needWord, bool needPpt,
            List<object> excelApps, List<object> wordApps, List<object> pptApps)
        {
            var seenExcelHwnds = new HashSet<long>();
            var seenWord = new HashSet<object>();
            var seenPpt = new HashSet<object>();

            // 1) Scan ROT so multiple instances (e.g. excel /x) are all discovered
            IRunningObjectTable rot = null;
            IBindCtx bindCtx = null;
            IEnumMoniker enumMoniker = null;
            try
            {
                if (NativeMethods.GetRunningObjectTable(0, out rot) == 0 &&
                    NativeMethods.CreateBindCtx(0, out bindCtx) == 0 &&
                    rot != null && bindCtx != null)
                {
                    rot.EnumRunning(out enumMoniker);
                    if (enumMoniker != null)
                    {
                        var monikers = new IMoniker[1];
                        IntPtr fetched = IntPtr.Zero;
                        while (enumMoniker.Next(1, monikers, fetched) == 0)
                        {
                            IMoniker m = monikers[0];
                            if (m == null) continue;
                            try
                            {
                                string dispName;
                                m.GetDisplayName(bindCtx, null, out dispName);
                                if (!LooksLikeOfficeMoniker(dispName, needExcel, needWord, needPpt)) continue;

                                object itemObj;
                                if (rot.GetObject(m, out itemObj) == 0 && itemObj != null)
                                {
                                    TryRegisterOfficeAppFromComObject(
                                        itemObj, needExcel, needWord, needPpt,
                                        excelApps, wordApps, pptApps,
                                        seenExcelHwnds, seenWord, seenPpt);
                                    try { Marshal.ReleaseComObject(itemObj); } catch { }
                                }
                            }
                            catch { }
                            finally
                            {
                                try { Marshal.ReleaseComObject(m); } catch { }
                            }
                        }
                    }
                }
            }
            catch { }
            finally
            {
                if (enumMoniker != null) { try { Marshal.ReleaseComObject(enumMoniker); } catch { } }
                if (bindCtx != null) { try { Marshal.ReleaseComObject(bindCtx); } catch { } }
                if (rot != null) { try { Marshal.ReleaseComObject(rot); } catch { } }
            }

            // 2) Fallback GetActiveObject (catches freshly opened blank instances without doc monikers yet)
            if (needExcel) TryAddActiveObject("Excel.Application", excelApps, seenExcelHwnds, true);
            if (needWord) TryAddActiveObject("Word.Application", wordApps, null, false, seenWord);
            if (needPpt) TryAddActiveObject("PowerPoint.Application", pptApps, null, false, seenPpt);
        }

        private static bool LooksLikeOfficeMoniker(string dispName, bool needExcel, bool needWord, bool needPpt)
        {
            if (string.IsNullOrEmpty(dispName)) return false;
            string lower = dispName.ToLowerInvariant();
            if (needExcel && (lower.Contains(".xls") || lower.Contains(".csv") || lower.StartsWith("book") || lower.Contains("00024500-0000-0000-c000-000000000046")))
                return true;
            if (needWord && (lower.Contains(".doc") || lower.Contains(".rtf") || lower.StartsWith("document") || lower.Contains("000209ff-0000-0000-c000-000000000046")))
                return true;
            if (needPpt && (lower.Contains(".ppt") || lower.StartsWith("presentation") || lower.Contains("91493441-5a91-11cf-8700-00aa0060263b")))
                return true;
            return false;
        }

        private static void TryRegisterOfficeAppFromComObject(
            object comObj,
            bool needExcel, bool needWord, bool needPpt,
            List<object> excelApps, List<object> wordApps, List<object> pptApps,
            HashSet<long> seenExcelHwnds, HashSet<object> seenWord, HashSet<object> seenPpt)
        {
            object app = null;
            try
            {
                app = GetProp(comObj, "Application");
            }
            catch
            {
                app = comObj;
            }
            if (app == null) return;

            string appName = "";
            try { appName = GetStr(app, "Name"); } catch { }
            if (string.IsNullOrEmpty(appName)) return;

            if (needExcel && appName.IndexOf("Excel", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                long hwnd = 0;
                try { hwnd = Convert.ToInt64(GetProp(app, "Hwnd")); } catch { }
                if (hwnd != 0 && seenExcelHwnds.Add(hwnd))
                {
                    excelApps.Add(app);
                    return;
                }
            }
            else if (needWord && appName.IndexOf("Word", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                if (seenWord.Add(app))
                {
                    wordApps.Add(app);
                    return;
                }
            }
            else if (needPpt && appName.IndexOf("PowerPoint", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                if (seenPpt.Add(app))
                {
                    pptApps.Add(app);
                    return;
                }
            }

            if (!ReferenceEquals(app, comObj))
            {
                try { Marshal.ReleaseComObject(app); } catch { }
            }
        }

        private static void TryAddActiveObject(
            string progId,
            List<object> list,
            HashSet<long> seenHwnds,
            bool trackByHwnd,
            HashSet<object> seenObjs = null)
        {
            try
            {
                object app = Marshal.GetActiveObject(progId);
                if (app == null) return;

                if (trackByHwnd && seenHwnds != null)
                {
                    long hwnd = 0;
                    try { hwnd = Convert.ToInt64(GetProp(app, "Hwnd")); } catch { }
                    if (hwnd != 0 && seenHwnds.Add(hwnd))
                    {
                        list.Add(app);
                        return;
                    }
                    try { Marshal.ReleaseComObject(app); } catch { }
                }
                else if (seenObjs != null)
                {
                    if (seenObjs.Add(app))
                    {
                        list.Add(app);
                        return;
                    }
                    try { Marshal.ReleaseComObject(app); } catch { }
                }
            }
            catch { }
        }

        private static void ProcessExcelInstances(
            List<object> excelApps,
            HashSet<uint> targetPids,
            string excelExe,
            string autosaveDir,
            bool saveOnly,
            List<OfficeCapturedDoc> docs,
            List<string> warnings)
        {
            var seenTargets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (object app in excelApps)
            {
                uint appPid = GetExcelAppPid(app);
                if (appPid != 0 && !targetPids.Contains(appPid)) continue;

                object workbooks = null;
                try
                {
                    workbooks = RetryCom(() => GetProp(app, "Workbooks"));
                    if (workbooks == null) continue;
                    int count = Convert.ToInt32(GetProp(workbooks, "Count"));

                    for (int i = 1; i <= count; i++)
                    {
                        object wb = null;
                        try
                        {
                            wb = GetIndexedItem(workbooks, i);
                            if (wb == null) continue;

                            string name = GetStr(wb, "Name");
                            string path = GetStr(wb, "Path");
                            string fullName = GetStr(wb, "FullName");
                            bool saved = GetBool(wb, "Saved");
                            bool readOnly = GetBool(wb, "ReadOnly");

                            if (!saveOnly && !saved)
                            {
                                try
                                {
                                    if (!string.IsNullOrEmpty(path) && !readOnly && !IsHttpUrl(fullName))
                                    {
                                        RetryCom(() => { Call(wb, "Save"); return 0; });
                                    }
                                    else if (string.IsNullOrEmpty(path))
                                    {
                                        bool hasVba = false;
                                        try { hasVba = GetBool(wb, "HasVBProject"); } catch { }
                                        string ext = hasVba ? ".xlsm" : ".xlsx";
                                        int fmt = hasVba ? 52 : 51;
                                        string savePath = MakeUniqueAutosavePath(autosaveDir, name, ext);
                                        Directory.CreateDirectory(autosaveDir);

                                        bool prevAlerts = true;
                                        try { prevAlerts = GetBool(app, "DisplayAlerts"); SetProp(app, "DisplayAlerts", false); } catch { }
                                        try
                                        {
                                            RetryCom(() => { Call(wb, "SaveAs", savePath, fmt); return 0; });
                                        }
                                        finally
                                        {
                                            try { SetProp(app, "DisplayAlerts", prevAlerts); } catch { }
                                        }
                                        fullName = GetStr(wb, "FullName");
                                        if (string.IsNullOrEmpty(fullName)) fullName = savePath;
                                        path = Path.GetDirectoryName(fullName);
                                    }
                                    else if (readOnly)
                                    {
                                        string ext = Path.GetExtension(fullName);
                                        if (string.IsNullOrEmpty(ext)) ext = ".xlsx";
                                        string savePath = MakeUniqueAutosavePath(autosaveDir, Path.GetFileNameWithoutExtension(name) + "_copy", ext);
                                        Directory.CreateDirectory(autosaveDir);
                                        RetryCom(() => { Call(wb, "SaveCopyAs", savePath); return 0; });
                                        try { SetProp(wb, "Saved", true); } catch { }
                                        fullName = savePath;
                                        path = autosaveDir;
                                    }
                                }
                                catch (Exception ex)
                                {
                                    warnings.Add("Could not auto-save Excel workbook '" + name + "': " + DescribeEx(ex));
                                }
                            }

                            if (!string.IsNullOrEmpty(path) && !string.IsNullOrEmpty(fullName) && seenTargets.Add(fullName))
                            {
                                docs.Add(new OfficeCapturedDoc
                                {
                                    ProcessName = "EXCEL",
                                    ExePath = excelExe,
                                    Target = fullName,
                                    Title = name,
                                    IsBlankOnly = false
                                });
                            }
                        }
                        finally
                        {
                            if (wb != null) { try { Marshal.ReleaseComObject(wb); } catch { } }
                        }
                    }
                }
                catch (Exception ex)
                {
                    warnings.Add("Excel inspection warning: " + DescribeEx(ex));
                }
                finally
                {
                    if (workbooks != null) { try { Marshal.ReleaseComObject(workbooks); } catch { } }
                }
            }
        }

        private static void ProcessWordInstances(
            List<object> wordApps,
            HashSet<uint> targetPids,
            string wordExe,
            string autosaveDir,
            bool saveOnly,
            List<OfficeCapturedDoc> docs,
            List<string> warnings)
        {
            var seenTargets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (object app in wordApps)
            {
                uint appPid = GetWindowHolderPid(app, "ActiveWindow", "Hwnd");
                if (appPid != 0 && !targetPids.Contains(appPid)) continue;

                object documents = null;
                try
                {
                    documents = RetryCom(() => GetProp(app, "Documents"));
                    if (documents == null) continue;
                    int count = Convert.ToInt32(GetProp(documents, "Count"));

                    for (int i = 1; i <= count; i++)
                    {
                        object doc = null;
                        try
                        {
                            doc = GetIndexedItem(documents, i);
                            if (doc == null) continue;

                            string name = GetStr(doc, "Name");
                            string path = GetStr(doc, "Path");
                            string fullName = GetStr(doc, "FullName");
                            bool saved = GetBool(doc, "Saved");
                            bool readOnly = GetBool(doc, "ReadOnly");

                            if (!saveOnly && !saved)
                            {
                                try
                                {
                                    if (!string.IsNullOrEmpty(path) && !readOnly && !IsHttpUrl(fullName))
                                    {
                                        RetryCom(() => { Call(doc, "Save"); return 0; });
                                    }
                                    else
                                    {
                                        string baseName = string.IsNullOrEmpty(path)
                                            ? name
                                            : Path.GetFileNameWithoutExtension(name) + "_copy";
                                        string savePath = MakeUniqueAutosavePath(autosaveDir, baseName, ".docx");
                                        Directory.CreateDirectory(autosaveDir);

                                        RetryCom(() =>
                                        {
                                            try { Call(doc, "SaveAs2", savePath, 16); }
                                            catch { Call(doc, "SaveAs", savePath, 16); }
                                            return 0;
                                        });

                                        fullName = GetStr(doc, "FullName");
                                        if (string.IsNullOrEmpty(fullName)) fullName = savePath;
                                        path = Path.GetDirectoryName(fullName);
                                    }
                                }
                                catch (Exception ex)
                                {
                                    warnings.Add("Could not auto-save Word document '" + name + "': " + DescribeEx(ex));
                                }
                            }

                            if (!string.IsNullOrEmpty(path) && !string.IsNullOrEmpty(fullName) && seenTargets.Add(fullName))
                            {
                                docs.Add(new OfficeCapturedDoc
                                {
                                    ProcessName = "WINWORD",
                                    ExePath = wordExe,
                                    Target = fullName,
                                    Title = name,
                                    IsBlankOnly = false
                                });
                            }
                        }
                        finally
                        {
                            if (doc != null) { try { Marshal.ReleaseComObject(doc); } catch { } }
                        }
                    }
                }
                catch (Exception ex)
                {
                    warnings.Add("Word inspection warning: " + DescribeEx(ex));
                }
                finally
                {
                    if (documents != null) { try { Marshal.ReleaseComObject(documents); } catch { } }
                }
            }
        }

        private static void ProcessPowerPointInstances(
            List<object> pptApps,
            HashSet<uint> targetPids,
            string pptExe,
            string autosaveDir,
            bool saveOnly,
            List<OfficeCapturedDoc> docs,
            List<string> warnings)
        {
            var seenTargets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (object app in pptApps)
            {
                uint appPid = GetWindowHolderPid(app, "ActiveWindow", "HWND");
                if (appPid != 0 && !targetPids.Contains(appPid)) continue;

                object presentations = null;
                try
                {
                    presentations = RetryCom(() => GetProp(app, "Presentations"));
                    if (presentations == null) continue;
                    int count = Convert.ToInt32(GetProp(presentations, "Count"));

                    for (int i = 1; i <= count; i++)
                    {
                        object pres = null;
                        try
                        {
                            pres = GetIndexedItem(presentations, i);
                            if (pres == null) continue;

                            string name = GetStr(pres, "Name");
                            string path = GetStr(pres, "Path");
                            string fullName = GetStr(pres, "FullName");
                            bool saved = Convert.ToInt32(GetProp(pres, "Saved")) != 0;
                            bool readOnly = Convert.ToInt32(GetProp(pres, "ReadOnly")) != 0;

                            if (!saveOnly && !saved)
                            {
                                try
                                {
                                    if (!string.IsNullOrEmpty(path) && !readOnly && !IsHttpUrl(fullName))
                                    {
                                        RetryCom(() => { Call(pres, "Save"); return 0; });
                                    }
                                    else
                                    {
                                        string baseName = string.IsNullOrEmpty(path)
                                            ? name
                                            : Path.GetFileNameWithoutExtension(name) + "_copy";
                                        string savePath = MakeUniqueAutosavePath(autosaveDir, baseName, ".pptx");
                                        Directory.CreateDirectory(autosaveDir);
                                        RetryCom(() => { Call(pres, "SaveAs", savePath); return 0; });
                                        fullName = GetStr(pres, "FullName");
                                        if (string.IsNullOrEmpty(fullName)) fullName = savePath;
                                        path = Path.GetDirectoryName(fullName);
                                    }
                                }
                                catch (Exception ex)
                                {
                                    warnings.Add("Could not auto-save PowerPoint '" + name + "': " + DescribeEx(ex));
                                }
                            }

                            if (!string.IsNullOrEmpty(path) && !string.IsNullOrEmpty(fullName) && seenTargets.Add(fullName))
                            {
                                docs.Add(new OfficeCapturedDoc
                                {
                                    ProcessName = "POWERPNT",
                                    ExePath = pptExe,
                                    Target = fullName,
                                    Title = name,
                                    IsBlankOnly = false
                                });
                            }
                        }
                        finally
                        {
                            if (pres != null) { try { Marshal.ReleaseComObject(pres); } catch { } }
                        }
                    }
                }
                catch (Exception ex)
                {
                    warnings.Add("PowerPoint inspection warning: " + DescribeEx(ex));
                }
                finally
                {
                    if (presentations != null) { try { Marshal.ReleaseComObject(presentations); } catch { } }
                }
            }
        }

        public static void SaveUnsavedTextAndPaintApps(List<CapturedWindow> windows, string autosaveDir, List<string> warnings)
        {
            int notepadIdx = 1;
            int wordpadIdx = 1;

            foreach (CapturedWindow w in windows)
            {
                if (w.Kind != ItemKind.App) continue;

                if (w.ProcessName.Equals("notepad", StringComparison.OrdinalIgnoreCase))
                {
                    if (SaveModifyTrackedTextWindow(w, "Edit", "Notepad_" + notepadIdx, ".txt", autosaveDir, warnings))
                    {
                        notepadIdx++;
                    }
                }
                else if (w.ProcessName.Equals("wordpad", StringComparison.OrdinalIgnoreCase))
                {
                    if (SaveModifyTrackedTextWindow(w, "RICHEDIT50W", "WordPad_" + wordpadIdx, ".txt", autosaveDir, warnings))
                    {
                        wordpadIdx++;
                    }
                }
                else if (w.ProcessName.Equals("mspaint", StringComparison.OrdinalIgnoreCase))
                {
                    SaveExistingPaintFile(w);
                }
            }
        }

        private static bool SaveModifyTrackedTextWindow(
            CapturedWindow w,
            string childClass,
            string fallbackStem,
            string fallbackExt,
            string autosaveDir,
            List<string> warnings)
        {
            IntPtr editHwnd = NativeMethods.FindWindowEx(w.Hwnd, IntPtr.Zero, childClass, null);
            if (editHwnd == IntPtr.Zero) return false;

            IntPtr modified = NativeMethods.SendMessage(editHwnd, NativeMethods.EM_GETMODIFY, IntPtr.Zero, IntPtr.Zero);
            if (modified == IntPtr.Zero) return false;

            int textLen = NativeMethods.SendMessage(editHwnd, NativeMethods.WM_GETTEXTLENGTH, IntPtr.Zero, IntPtr.Zero).ToInt32();
            if (textLen <= 0)
            {
                NativeMethods.SendMessage(editHwnd, NativeMethods.EM_SETMODIFY, IntPtr.Zero, IntPtr.Zero);
                return false;
            }

            var sb = new StringBuilder(textLen + 2);
            NativeMethods.SendMessage(editHwnd, NativeMethods.WM_GETTEXT, new IntPtr(sb.Capacity), sb);
            string content = sb.ToString();

            string existingPath = UnquotePath(w.Args);
            try
            {
                if (!string.IsNullOrEmpty(existingPath) && File.Exists(existingPath))
                {
                    // For WordPad existing .rtf files, avoid overwriting rich formatting with plain text.
                    string ext = Path.GetExtension(existingPath);
                    bool isPlainText = !ext.Equals(".rtf", StringComparison.OrdinalIgnoreCase) &&
                                       !ext.Equals(".docx", StringComparison.OrdinalIgnoreCase) &&
                                       !ext.Equals(".odt", StringComparison.OrdinalIgnoreCase);
                    FileAttributes attrs = File.GetAttributes(existingPath);
                    if (isPlainText && (attrs & FileAttributes.ReadOnly) == 0)
                    {
                        File.WriteAllText(existingPath, content, new UTF8Encoding(false));
                        NativeMethods.SendMessage(editHwnd, NativeMethods.EM_SETMODIFY, IntPtr.Zero, IntPtr.Zero);
                        return false;
                    }
                }

                Directory.CreateDirectory(autosaveDir);
                string savePath = MakeUniqueAutosavePath(autosaveDir, fallbackStem, fallbackExt);
                File.WriteAllText(savePath, content, new UTF8Encoding(false));
                NativeMethods.SendMessage(editHwnd, NativeMethods.EM_SETMODIFY, IntPtr.Zero, IntPtr.Zero);
                w.Args = "\"" + savePath + "\"";
                w.Title = Path.GetFileName(savePath) + " - " + w.ProcessName;
                return true;
            }
            catch (Exception ex)
            {
                warnings.Add("Could not auto-save " + w.ProcessName + " '" + w.Title + "': " + ex.Message);
                return false;
            }
        }

        private static void SaveExistingPaintFile(CapturedWindow w)
        {
            string existingPath = UnquotePath(w.Args);
            if (string.IsNullOrEmpty(existingPath) || !File.Exists(existingPath)) return;
            try
            {
                FileAttributes attrs = File.GetAttributes(existingPath);
                if ((attrs & FileAttributes.ReadOnly) != 0) return;
                // Standard MFC ID_FILE_SAVE = 57603; only safe when backing file already exists (no Save As popup).
                NativeMethods.SendMessage(w.Hwnd, NativeMethods.WM_COMMAND, new IntPtr(57603), IntPtr.Zero);
            }
            catch { }
        }

        private static string UnquotePath(string args)
        {
            if (string.IsNullOrEmpty(args)) return "";
            string s = args.Trim();
            if (s.Length >= 2 && s[0] == '"' && s[s.Length - 1] == '"')
            {
                s = s.Substring(1, s.Length - 2);
            }
            return s;
        }

        private static string MakeUniqueAutosavePath(string dir, string baseName, string ext)
        {
            string clean = SanitizeFileStem(baseName);
            if (string.IsNullOrEmpty(clean)) clean = "Document";
            if (!clean.EndsWith(ext, StringComparison.OrdinalIgnoreCase)) clean += ext;

            string candidate = Path.Combine(dir, clean);
            if (!File.Exists(candidate)) return candidate;

            string stem = Path.GetFileNameWithoutExtension(clean);
            for (int n = 2; n < 1000; n++)
            {
                candidate = Path.Combine(dir, stem + "_" + n + ext);
                if (!File.Exists(candidate)) return candidate;
            }
            return Path.Combine(dir, stem + "_" + Guid.NewGuid().ToString("N").Substring(0, 6) + ext);
        }

        private static string SanitizeFileStem(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return "Document";
            char[] invalid = Path.GetInvalidFileNameChars();
            var sb = new StringBuilder(raw.Length);
            foreach (char c in raw)
            {
                sb.Append(Array.IndexOf(invalid, c) >= 0 ? '_' : c);
            }
            return sb.ToString().Trim('.', ' ');
        }

        private static bool IsHttpUrl(string s)
        {
            return !string.IsNullOrEmpty(s) &&
                   (s.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
                    s.StartsWith("https://", StringComparison.OrdinalIgnoreCase));
        }

        private static uint GetExcelAppPid(object app)
        {
            try
            {
                IntPtr hwnd = new IntPtr(Convert.ToInt64(GetProp(app, "Hwnd")));
                if (hwnd == IntPtr.Zero) return 0;
                uint pid;
                NativeMethods.GetWindowThreadProcessId(hwnd, out pid);
                return pid;
            }
            catch
            {
                return 0;
            }
        }

        private static uint GetWindowHolderPid(object app, string winProp, string hwndProp)
        {
            object win = null;
            try
            {
                win = GetProp(app, winProp);
                if (win == null) return 0;
                IntPtr hwnd = new IntPtr(Convert.ToInt64(GetProp(win, hwndProp)));
                if (hwnd == IntPtr.Zero) return 0;
                uint pid;
                NativeMethods.GetWindowThreadProcessId(hwnd, out pid);
                return pid;
            }
            catch
            {
                return 0;
            }
            finally
            {
                if (win != null) { try { Marshal.ReleaseComObject(win); } catch { } }
            }
        }

        private static T RetryCom<T>(Func<T> action)
        {
            for (int attempt = 0; attempt < 4; attempt++)
            {
                try
                {
                    return action();
                }
                catch (COMException ex)
                {
                    uint code = (uint)ex.ErrorCode;
                    if ((code != 0x80010001 && code != 0x800AC472) || attempt == 3) throw;
                    Thread.Sleep(150);
                }
            }
            return default(T);
        }

        private static void ReleaseComList(List<object> list)
        {
            foreach (object o in list)
            {
                if (o != null) { try { Marshal.ReleaseComObject(o); } catch { } }
            }
        }

        private static object GetProp(object target, string name)
        {
            return target.GetType().InvokeMember(name, BindingFlags.GetProperty, null, target, null);
        }

        private static object GetIndexedItem(object collection, int index)
        {
            return collection.GetType().InvokeMember(
                "Item",
                BindingFlags.GetProperty | BindingFlags.InvokeMethod,
                null,
                collection,
                new object[] { index });
        }

        private static string DescribeEx(Exception ex)
        {
            if (ex is TargetInvocationException && ex.InnerException != null)
            {
                return ex.InnerException.Message;
            }
            return ex.Message;
        }

        private static void SetProp(object target, string name, object val)
        {
            target.GetType().InvokeMember(name, BindingFlags.SetProperty, null, target, new[] { val });
        }

        private static object Call(object target, string name, params object[] args)
        {
            return target.GetType().InvokeMember(name, BindingFlags.InvokeMethod, null, target, args);
        }

        private static string GetStr(object target, string name)
        {
            object v = GetProp(target, name);
            return v != null ? v.ToString() : "";
        }

        private static bool GetBool(object target, string name)
        {
            object v = GetProp(target, name);
            return v != null && Convert.ToBoolean(v);
        }
    }
}
