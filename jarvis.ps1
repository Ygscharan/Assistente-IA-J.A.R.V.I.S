# ==============================================================================
# J.A.R.V.I.S. v1.0 - ASSISTENTE LOCAL DE ARQUIVO (100% NATIVO & PORTATIL)
# 1. Renumerar Pastas | 2. Planilha x Pastas | 3. TIFF -> JPG | 4. JPG Quebrado
# 100% Offline | Zero Instalacao | Sessao Protegida por Token Local
# ==============================================================================
$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.Xml

$script:SessionToken = [Guid]::NewGuid().ToString("N")

$csharpCode = @'
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Net;
using System.Net.Sockets;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;
using System.Xml;

public class RenameItem
{
    public string OldName;
    public string NewName;
    public string OldPath;
    public string NewPath;
    public bool Changed;
}

public class RenameUndoBatch
{
    public string ParentDir;
    public List<RenameItem> Items = new List<RenameItem>();
}

public class SheetInfo
{
    public string Name;
    public string TargetPath;
}

public class ExcelPreview
{
    public List<string> Sheets = new List<string>();
    public List<string> Columns = new List<string>();
    public int RowCount;
}

public class DiffItem
{
    public string Name;
    public string Status;      // "ok", "missing", "extra"
    public string Suggestion;
    public string FullPath;
}

public class CompareReport
{
    public int TotalExcel;
    public int TotalDisk;
    public int Matched;
    public int Missing;
    public int Extra;
    public List<DiffItem> Items = new List<DiffItem>();
}

public class TiffJobState
{
    public readonly object Sync = new object();
    public bool IsRunning;
    public bool StopRequested;
    public int Total;
    public int Done;
    public int Converted;
    public int Reencoded;
    public int Errors;
    public string LastItem = "";
    public string DestPath = "";
    public List<string> Logs = new List<string>();

    public void AddLog(string msg)
    {
        lock (Sync)
        {
            Logs.Add(msg);
            if (Logs.Count > 400) Logs.RemoveAt(0);
        }
    }

    public List<string> GetLogsSnapshot()
    {
        lock (Sync) { return new List<string>(Logs); }
    }

    public void IncrementDone()
    {
        Interlocked.Increment(ref Done);
    }
}

public class CorruptItem
{
    public string RelPath;
    public string FullPath;
    public long SizeBytes;
    public string Reason;
}

public class CorruptJobState
{
    public readonly object Sync = new object();
    public bool IsRunning;
    public bool StopRequested;
    public int Total;
    public int Done;
    public string LastItem = "";
    public List<CorruptItem> Corrupted = new List<CorruptItem>();

    public void AddCorrupt(CorruptItem c)
    {
        lock (Sync) { Corrupted.Add(c); }
    }

    public List<CorruptItem> GetSnapshot()
    {
        lock (Sync) { return new List<CorruptItem>(Corrupted); }
    }
}

public class FolderMatch
{
    public string Path;
    public string Name;
    public int TiffCount;
}

public class RenameGroupItem
{
    public string Name;
    public int FileCount;
}

public class RenameGroup
{
    public string BaseName;
    public List<RenameGroupItem> Folders = new List<RenameGroupItem>();
}

public class MoveUndoRecord
{
    public string MovedPath;
    public string OriginalParentDir;
    public string FolderName;
    public bool WasCopy;
}

public class MoveJobState
{
    public readonly object Sync = new object();
    public bool IsRunning;
    public bool StopRequested;
    public bool IsSameVolume;
    public bool CopyOnly;
    public string SrcPath = "";
    public string DstParentPath = "";
    public string FinalPath = "";
    public string FolderName = "";
    public int TotalFiles;
    public int DoneFiles;
    public long TotalBytes;
    public long DoneBytes;
    public string CurrentItem = "";
    public string ErrorMessage = "";
    public List<string> Logs = new List<string>();

    public void AddLog(string msg)
    {
        lock (Sync)
        {
            Logs.Add(msg);
            if (Logs.Count > 300) Logs.RemoveAt(0);
        }
    }

    public List<string> GetLogsSnapshot()
    {
        lock (Sync) { return new List<string>(Logs); }
    }
}

public static class JarvisCore
{
    private const string DefaultBaseDir = @"G:\Yuri\Pastas Geovani\Conferência";
    private static string _lastDir = DefaultBaseDir;
    public static RenameUndoBatch LastRenameUndo = null;
    public static MoveUndoRecord LastMoveUndo = null;

    private static int CountTiffsInDir(string dir)
    {
        int cnt = 0;
        try
        {
            Queue<KeyValuePair<string, int>> q = new Queue<KeyValuePair<string, int>>();
            q.Enqueue(new KeyValuePair<string, int>(dir, 0));
            int dirsVisited = 0;
            while (q.Count > 0 && dirsVisited < 1500)
            {
                KeyValuePair<string, int> cur = q.Dequeue();
                string d = cur.Key;
                int depth = cur.Value;
                dirsVisited++;
                try
                {
                    string[] files = Directory.GetFiles(d);
                    for (int i = 0; i < files.Length; i++)
                    {
                        string ext = Path.GetExtension(files[i]);
                        if (ext != null && (ext.Equals(".tif", StringComparison.OrdinalIgnoreCase) || ext.Equals(".tiff", StringComparison.OrdinalIgnoreCase)))
                            cnt++;
                    }
                }
                catch { }
                if (depth < 6)
                {
                    try
                    {
                        string[] subs = Directory.GetDirectories(d);
                        for (int i = 0; i < subs.Length; i++)
                        {
                            string sn = Path.GetFileName(subs[i]);
                            if (string.IsNullOrEmpty(sn) || sn.Equals("jpg", StringComparison.OrdinalIgnoreCase) || sn.EndsWith("-jpg", StringComparison.OrdinalIgnoreCase) || IsSystemSkipDir(sn)) continue;
                            q.Enqueue(new KeyValuePair<string, int>(subs[i], depth + 1));
                        }
                    }
                    catch { }
                }
            }
        }
        catch { }
        return cnt;
    }

    private static bool IsSystemSkipDir(string name)
    {
        if (string.IsNullOrEmpty(name)) return true;
        if (name.StartsWith(".") || name.StartsWith("$")) return true;
        return name.Equals("Windows", StringComparison.OrdinalIgnoreCase)
            || name.Equals("Program Files", StringComparison.OrdinalIgnoreCase)
            || name.Equals("Program Files (x86)", StringComparison.OrdinalIgnoreCase)
            || name.Equals("ProgramData", StringComparison.OrdinalIgnoreCase)
            || name.Equals("AppData", StringComparison.OrdinalIgnoreCase)
            || name.Equals("System Volume Information", StringComparison.OrdinalIgnoreCase)
            || name.Equals("Recovery", StringComparison.OrdinalIgnoreCase)
            || name.Equals("PerfLogs", StringComparison.OrdinalIgnoreCase)
            || name.Equals("MSOCache", StringComparison.OrdinalIgnoreCase)
            || name.Equals("node_modules", StringComparison.OrdinalIgnoreCase);
    }

    private static void SearchRootsBfs(List<string> roots, string target, int maxDepth, int maxDirs, int maxMs, HashSet<string> visited, List<FolderMatch> exact, List<FolderMatch> partial)
    {
        Queue<KeyValuePair<string, int>> q = new Queue<KeyValuePair<string, int>>();
        for (int i = 0; i < roots.Count; i++)
        {
            string r = roots[i];
            if (string.IsNullOrEmpty(r) || !Directory.Exists(r)) continue;
            string key = r.TrimEnd('\\');
            if (visited.Add(key)) q.Enqueue(new KeyValuePair<string, int>(r, 0));
        }

        int scanned = 0;
        int startTick = Environment.TickCount;
        while (q.Count > 0 && scanned < maxDirs && exact.Count < 5)
        {
            if ((scanned & 63) == 0 && (Environment.TickCount - startTick) > maxMs) break;
            KeyValuePair<string, int> cur = q.Dequeue();
            string curDir = cur.Key;
            int depth = cur.Value;
            scanned++;

            string curName = Path.GetFileName(curDir.TrimEnd('\\', '/'));
            if (depth > 0 && !string.IsNullOrEmpty(curName))
            {
                string nk = NormKey(curName);
                if (nk == target)
                {
                    FolderMatch fm = new FolderMatch();
                    fm.Path = curDir; fm.Name = curName; fm.TiffCount = CountTiffsInDir(curDir);
                    exact.Add(fm);
                    continue;
                }
                else if (partial.Count < 5 && nk.Contains(target))
                {
                    FolderMatch fm = new FolderMatch();
                    fm.Path = curDir; fm.Name = curName; fm.TiffCount = CountTiffsInDir(curDir);
                    partial.Add(fm);
                }
            }

            if (depth < maxDepth)
            {
                try
                {
                    string[] subs = Directory.GetDirectories(curDir);
                    for (int i = 0; i < subs.Length; i++)
                    {
                        string sub = subs[i];
                        string sn = Path.GetFileName(sub);
                        if (IsSystemSkipDir(sn)) continue;
                        if (visited.Add(sub.TrimEnd('\\')))
                            q.Enqueue(new KeyValuePair<string, int>(sub, depth + 1));
                    }
                }
                catch { }
            }
        }
    }

    public static List<FolderMatch> FindFoldersByName(string query, string extraRoot, int maxDepth)
    {
        List<FolderMatch> exact = new List<FolderMatch>();
        List<FolderMatch> partial = new List<FolderMatch>();
        if (string.IsNullOrWhiteSpace(query)) return exact;

        string cleanQ = query.Trim().Trim('"');
        if (Directory.Exists(cleanQ))
        {
            FolderMatch fm = new FolderMatch();
            fm.Path = cleanQ;
            fm.Name = Path.GetFileName(cleanQ.TrimEnd('\\', '/'));
            fm.TiffCount = CountTiffsInDir(cleanQ);
            exact.Add(fm);
            return exact;
        }

        string target = NormKey(cleanQ);
        if (string.IsNullOrEmpty(target)) return exact;

        string userProf = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
        List<string> fastRoots = new List<string>();
        fastRoots.Add(_lastDir);
        fastRoots.Add(DefaultBaseDir);
        if (Directory.Exists(DefaultBaseDir)) fastRoots.Add(Path.GetPathRoot(DefaultBaseDir));
        fastRoots.Add(extraRoot);
        fastRoots.Add(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory));
        if (!string.IsNullOrEmpty(userProf))
        {
            fastRoots.Add(Path.Combine(userProf, "Downloads"));
            fastRoots.Add(Path.Combine(userProf, "OneDrive"));
        }
        fastRoots.Add(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments));
        fastRoots.Add(Environment.GetFolderPath(Environment.SpecialFolder.MyPictures));
        fastRoots.Add(userProf);

        HashSet<string> visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        // Etapa 1: pastas de usuario, Downloads, OneDrive, Desktop, Documentos e pasta base (ate 4 niveis)
        SearchRootsBfs(fastRoots, target, Math.Max(4, maxDepth), 4000, 1800, visited, exact, partial);

        // Etapa 2: se nao achou correspondencia exata, varre demais discos locais e removiveis (ate 5 niveis)
        if (exact.Count == 0)
        {
            List<string> driveRoots = new List<string>();
            try
            {
                DriveInfo[] drives = DriveInfo.GetDrives();
                for (int i = 0; i < drives.Length; i++)
                {
                    try
                    {
                        if (!drives[i].IsReady) continue;
                        if (drives[i].DriveType == DriveType.Fixed || drives[i].DriveType == DriveType.Removable || drives[i].DriveType == DriveType.Network)
                            driveRoots.Add(drives[i].RootDirectory.FullName);
                    }
                    catch { }
                }
            }
            catch { }
            SearchRootsBfs(driveRoots, target, 5, 10000, 3200, visited, exact, partial);
        }

        return exact.Count > 0 ? exact : partial;
    }

    private static string GetStartDir()
    {
        if (!string.IsNullOrEmpty(_lastDir) && Directory.Exists(_lastDir)) return _lastDir;
        if (Directory.Exists(DefaultBaseDir)) return DefaultBaseDir;
        return Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
    }

    public static string PickFolder(string title)
    {
        string selected = null;
        using (Form owner = new Form())
        {
            owner.TopMost = true; owner.StartPosition = FormStartPosition.CenterScreen;
            owner.Width = 1; owner.Height = 1; owner.ShowInTaskbar = false; owner.Opacity = 0;
            owner.Show();
            using (OpenFileDialog dlg = new OpenFileDialog())
            {
                dlg.Title = string.IsNullOrEmpty(title) ? "Entre na pasta desejada e clique em Abrir" : title;
                dlg.ValidateNames = false;
                dlg.CheckFileExists = false;
                dlg.CheckPathExists = true;
                dlg.FileName = "Selecionar esta pasta";
                string start = GetStartDir();
                if (!string.IsNullOrEmpty(start)) dlg.InitialDirectory = start;
                if (dlg.ShowDialog(owner) == DialogResult.OK)
                {
                    string dir = Path.GetDirectoryName(dlg.FileName);
                    if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir))
                    {
                        selected = dir;
                        _lastDir = dir;
                    }
                }
            }
            owner.Close();
        }
        return selected;
    }

    public static string PickFile(string title, string filter)
    {
        string selected = null;
        using (Form owner = new Form())
        {
            owner.TopMost = true; owner.StartPosition = FormStartPosition.CenterScreen;
            owner.Width = 1; owner.Height = 1; owner.ShowInTaskbar = false; owner.Opacity = 0;
            owner.Show();
            using (OpenFileDialog dlg = new OpenFileDialog())
            {
                dlg.Title = title;
                dlg.Filter = filter;
                string start = GetStartDir();
                if (!string.IsNullOrEmpty(start)) dlg.InitialDirectory = start;
                if (dlg.ShowDialog(owner) == DialogResult.OK)
                {
                    selected = dlg.FileName;
                    string dir = Path.GetDirectoryName(selected);
                    if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir)) _lastDir = dir;
                }
            }
            owner.Close();
        }
        return selected;
    }

    // =========================================================================
    // MODULO 1: RENOMEAR / RENUMERAR PASTAS EM SEQUENCIA (COM UNDO)
    // =========================================================================
    private static int NaturalCompare(string a, string b)
    {
        int ia = 0, ib = 0;
        while (ia < a.Length && ib < b.Length)
        {
            if (char.IsDigit(a[ia]) && char.IsDigit(b[ib]))
            {
                int sa = ia, sb = ib;
                while (ia < a.Length && char.IsDigit(a[ia])) ia++;
                while (ib < b.Length && char.IsDigit(b[ib])) ib++;
                string na = a.Substring(sa, ia - sa).TrimStart('0');
                string nb = b.Substring(sb, ib - sb).TrimStart('0');
                if (na.Length != nb.Length) return na.Length.CompareTo(nb.Length);
                int cmp = string.CompareOrdinal(na, nb);
                if (cmp != 0) return cmp;
            }
            else
            {
                char ca = char.ToUpperInvariant(a[ia]);
                char cb = char.ToUpperInvariant(b[ib]);
                if (ca != cb) return ca.CompareTo(cb);
                ia++; ib++;
            }
        }
        return a.Length.CompareTo(b.Length);
    }

    private static int CountFilesQuick(string dir)
    {
        int cnt = 0;
        try
        {
            cnt += Directory.GetFiles(dir).Length;
            if (cnt == 0)
            {
                string[] subs = Directory.GetDirectories(dir);
                for (int i = 0; i < subs.Length; i++)
                {
                    try { cnt += Directory.GetFiles(subs[i]).Length; } catch { }
                    if (cnt > 0) break;
                }
            }
        }
        catch { }
        return cnt;
    }

    public static List<RenameGroup> ScanRenameGroups(string parentDir, string separator)
    {
        List<RenameGroup> result = new List<RenameGroup>();
        if (string.IsNullOrWhiteSpace(parentDir) || !Directory.Exists(parentDir)) return result;

        string sep = string.IsNullOrEmpty(separator) ? "-" : separator;
        Regex trailingNum = new Regex(Regex.Escape(sep) + @"\d+$");
        string[] dirs = Directory.GetDirectories(parentDir);
        Array.Sort(dirs, delegate(string p1, string p2) { return NaturalCompare(Path.GetFileName(p1), Path.GetFileName(p2)); });

        Dictionary<string, RenameGroup> map = new Dictionary<string, RenameGroup>(StringComparer.OrdinalIgnoreCase);
        for (int i = 0; i < dirs.Length; i++)
        {
            string name = Path.GetFileName(dirs[i]);
            if (string.IsNullOrEmpty(name) || IsSystemSkipDir(name)) continue;
            int fc = CountFilesQuick(dirs[i]);
            if (fc <= 0) continue;

            string baseName = trailingNum.Replace(name, "");
            if (string.IsNullOrEmpty(baseName)) baseName = name;

            RenameGroup grp;
            if (!map.TryGetValue(baseName, out grp))
            {
                grp = new RenameGroup();
                grp.BaseName = baseName;
                map[baseName] = grp;
                result.Add(grp);
            }
            RenameGroupItem gi = new RenameGroupItem();
            gi.Name = name;
            gi.FileCount = fc;
            grp.Folders.Add(gi);
        }
        return result;
    }

    public static List<RenameItem> PreviewRenameGroup(string parentDir, string baseName, int startNum, string separator, bool onlyWithFiles)
    {
        List<RenameItem> plan = new List<RenameItem>();
        if (string.IsNullOrWhiteSpace(parentDir) || !Directory.Exists(parentDir) || string.IsNullOrWhiteSpace(baseName)) return plan;

        string sep = string.IsNullOrEmpty(separator) ? "-" : separator;
        Regex trailingNum = new Regex(Regex.Escape(sep) + @"\d+$");
        string targetBase = baseName.Trim();

        string[] dirs = Directory.GetDirectories(parentDir);
        List<string> matched = new List<string>();
        for (int i = 0; i < dirs.Length; i++)
        {
            string name = Path.GetFileName(dirs[i]);
            if (string.IsNullOrEmpty(name) || IsSystemSkipDir(name)) continue;
            string itemBase = trailingNum.Replace(name, "");
            if (!itemBase.Equals(targetBase, StringComparison.OrdinalIgnoreCase)) continue;
            if (onlyWithFiles && CountFilesQuick(dirs[i]) <= 0) continue;
            matched.Add(dirs[i]);
        }

        matched.Sort(delegate(string p1, string p2) { return NaturalCompare(Path.GetFileName(p1), Path.GetFileName(p2)); });

        for (int i = 0; i < matched.Count; i++)
        {
            string oldPath = matched[i];
            string oldName = Path.GetFileName(oldPath);
            string newName = targetBase + sep + (startNum + i).ToString();

            RenameItem item = new RenameItem();
            item.OldName = oldName;
            item.NewName = newName;
            item.OldPath = oldPath;
            item.NewPath = Path.Combine(parentDir, newName);
            item.Changed = !string.Equals(oldName, newName, StringComparison.Ordinal);
            plan.Add(item);
        }
        return plan;
    }

    public static List<RenameItem> PreviewRenameFolders(string parentDir, string filterPrefix, string newPrefix, int startNum, string separator, bool firstNoSuffix, int padDigits)
    {
        List<RenameItem> plan = new List<RenameItem>();
        if (string.IsNullOrWhiteSpace(parentDir) || !Directory.Exists(parentDir)) return plan;

        string[] dirs = Directory.GetDirectories(parentDir);
        List<string> matched = new List<string>();
        string flt = (filterPrefix ?? "").Trim();

        for (int i = 0; i < dirs.Length; i++)
        {
            string name = Path.GetFileName(dirs[i]);
            if (string.IsNullOrEmpty(flt) || name.StartsWith(flt, StringComparison.OrdinalIgnoreCase))
            {
                matched.Add(dirs[i]);
            }
        }

        matched.Sort(delegate(string p1, string p2)
        {
            return NaturalCompare(Path.GetFileName(p1), Path.GetFileName(p2));
        });

        string explicitPref = string.IsNullOrWhiteSpace(newPrefix) ? flt : newPrefix.Trim();
        string sep = separator == null ? "-" : separator;
        Regex trailingNum = new Regex(Regex.Escape(sep) + @"\d+$");

        for (int i = 0; i < matched.Count; i++)
        {
            string oldPath = matched[i];
            string oldName = Path.GetFileName(oldPath);
            string itemPref = !string.IsNullOrEmpty(explicitPref)
                ? explicitPref
                : trailingNum.Replace(oldName, "");

            string newName;
            if (i == 0 && firstNoSuffix)
            {
                newName = itemPref;
            }
            else
            {
                int num = firstNoSuffix ? (startNum + i - 1) : (startNum + i);
                string numStr = padDigits > 1 ? num.ToString().PadLeft(padDigits, '0') : num.ToString();
                newName = itemPref + sep + numStr;
            }

            RenameItem item = new RenameItem();
            item.OldName = oldName;
            item.NewName = newName;
            item.OldPath = oldPath;
            item.NewPath = Path.Combine(parentDir, newName);
            item.Changed = !string.Equals(oldName, newName, StringComparison.OrdinalIgnoreCase);
            plan.Add(item);
        }
        return plan;
    }

    public static string ExecuteRenamePlan(string parentDir, List<RenameItem> plan)
    {
        if (plan == null || plan.Count == 0) return "Nenhuma pasta para renomear.";

        HashSet<string> targets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        HashSet<string> sources = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (int i = 0; i < plan.Count; i++)
        {
            if (!Directory.Exists(plan[i].OldPath)) return "Pasta nao encontrada: " + plan[i].OldName;
            if (!targets.Add(plan[i].NewName)) return "Nome duplicado no plano: " + plan[i].NewName;
            sources.Add(plan[i].OldName);
        }
        for (int i = 0; i < plan.Count; i++)
        {
            if (Directory.Exists(plan[i].NewPath) && !sources.Contains(plan[i].NewName))
                return "Ja existe outra pasta com o nome de destino: " + plan[i].NewName;
        }

        // Etapa 1: renomeia para nomes temporarios unicos (evita colisao)
        string stamp = Guid.NewGuid().ToString("N").Substring(0, 8);
        List<string> tempPaths = new List<string>(plan.Count);
        for (int i = 0; i < plan.Count; i++)
        {
            if (!plan[i].Changed) { tempPaths.Add(plan[i].OldPath); continue; }
            string tmp = Path.Combine(parentDir, "__jtmp_" + stamp + "_" + i);
            Directory.Move(plan[i].OldPath, tmp);
            tempPaths.Add(tmp);
        }

        // Etapa 2: move para os nomes finais
        int renamed = 0;
        for (int i = 0; i < plan.Count; i++)
        {
            if (!plan[i].Changed) continue;
            Directory.Move(tempPaths[i], plan[i].NewPath);
            renamed++;
        }

        RenameUndoBatch undo = new RenameUndoBatch();
        undo.ParentDir = parentDir;
        for (int i = 0; i < plan.Count; i++)
        {
            if (!plan[i].Changed) continue;
            RenameItem rev = new RenameItem();
            rev.OldName = plan[i].NewName;
            rev.NewName = plan[i].OldName;
            rev.OldPath = plan[i].NewPath;
            rev.NewPath = plan[i].OldPath;
            rev.Changed = true;
            undo.Items.Add(rev);
        }
        LastRenameUndo = undo;
        return "OK:" + renamed;
    }

    public static string UndoLastRename()
    {
        if (LastRenameUndo == null || LastRenameUndo.Items.Count == 0)
            return "Nenhuma renomeacao recente para desfazer.";
        RenameUndoBatch batch = LastRenameUndo;
        string res = ExecuteRenamePlan(batch.ParentDir, batch.Items);
        if (res.StartsWith("OK:")) LastRenameUndo = null;
        return res;
    }

    // =========================================================================
    // MODULO EXTRA: MOVER / TRANSFERIR PASTAS PELO CHAT (COM PROGRESSO E UNDO)
    // =========================================================================
    public static long[] InspectFolderStats(string dir)
    {
        long files = 0, bytes = 0, dirs = 0;
        if (string.IsNullOrWhiteSpace(dir) || !Directory.Exists(dir)) return new long[] { 0, 0, 0 };
        Queue<string> q = new Queue<string>();
        q.Enqueue(dir);
        while (q.Count > 0)
        {
            string cur = q.Dequeue();
            try
            {
                string[] fs = Directory.GetFiles(cur);
                for (int i = 0; i < fs.Length; i++)
                {
                    files++;
                    try { bytes += new FileInfo(fs[i]).Length; } catch { }
                }
            }
            catch { }
            try
            {
                string[] subs = Directory.GetDirectories(cur);
                for (int i = 0; i < subs.Length; i++) { dirs++; q.Enqueue(subs[i]); }
            }
            catch { }
        }
        return new long[] { files, bytes, dirs };
    }

    private static void CopyAndDeleteRecursive(string srcDir, string dstDir, MoveJobState st)
    {
        CopyAndDeleteRecursive(srcDir, dstDir, st, false);
    }

    private static void CopyAndDeleteRecursive(string srcDir, string dstDir, MoveJobState st, bool keepSource)
    {
        List<string> allDirs = new List<string>();
        List<string> allFiles = new List<string>();
        Queue<string> q = new Queue<string>();
        q.Enqueue(srcDir);
        allDirs.Add(srcDir);

        while (q.Count > 0)
        {
            string cur = q.Dequeue();
            try
            {
                string[] fs = Directory.GetFiles(cur);
                for (int i = 0; i < fs.Length; i++) allFiles.Add(fs[i]);
            }
            catch { }
            try
            {
                string[] subs = Directory.GetDirectories(cur);
                for (int i = 0; i < subs.Length; i++) { allDirs.Add(subs[i]); q.Enqueue(subs[i]); }
            }
            catch { }
        }

        for (int i = 0; i < allDirs.Count; i++)
        {
            if (st != null && st.StopRequested) return;
            string rel = allDirs[i].Substring(srcDir.Length).TrimStart('\\', '/');
            string targetSub = string.IsNullOrEmpty(rel) ? dstDir : Path.Combine(dstDir, rel);
            if (!Directory.Exists(targetSub)) Directory.CreateDirectory(targetSub);
        }

        byte[] buffer = new byte[65536];
        int lastMilestonePct = 0;
        for (int i = 0; i < allFiles.Count; i++)
        {
            if (st != null && st.StopRequested) return;
            string srcFile = allFiles[i];
            string rel = srcFile.Substring(srcDir.Length).TrimStart('\\', '/');
            string dstFile = Path.Combine(dstDir, rel);
            if (st != null) st.CurrentItem = rel;

            long expectedLen = new FileInfo(srcFile).Length;
            using (FileStream fsIn = new FileStream(srcFile, FileMode.Open, FileAccess.Read, FileShare.Read))
            using (FileStream fsOut = new FileStream(dstFile, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                int read;
                while ((read = fsIn.Read(buffer, 0, buffer.Length)) > 0)
                {
                    if (st != null && st.StopRequested) break;
                    fsOut.Write(buffer, 0, read);
                    if (st != null) st.DoneBytes += read;
                }
            }

            if (st != null && st.StopRequested)
            {
                try { if (File.Exists(dstFile)) File.Delete(dstFile); } catch { }
                return;
            }

            long actualLen = new FileInfo(dstFile).Length;
            if (actualLen != expectedLen)
                throw new IOException("Tamanho divergente apos copia: " + rel);

            if (!keepSource) File.Delete(srcFile);
            if (st != null)
            {
                st.DoneFiles++;
                int pct = st.TotalFiles > 0 ? (int)((st.DoneFiles * 100L) / st.TotalFiles) : 100;
                if (pct >= lastMilestonePct + 20 && pct < 100)
                {
                    lastMilestonePct = (pct / 20) * 20;
                    string verb = keepSource ? "Copiando" : "Transferindo";
                    st.AddLog(string.Format("{0}... {1}% ({2}/{3} arquivos) - {4}", verb, lastMilestonePct, st.DoneFiles, st.TotalFiles, rel));
                }
            }
        }

        if (!keepSource)
        {
            for (int i = allDirs.Count - 1; i >= 0; i--)
            {
                try { if (Directory.GetFiles(allDirs[i]).Length == 0 && Directory.GetDirectories(allDirs[i]).Length == 0) Directory.Delete(allDirs[i]); }
                catch { }
            }
        }
    }

    public static void ExecuteMoveJob(MoveJobState st)
    {
        try
        {
            string src = st.SrcPath.TrimEnd('\\', '/');
            string dstParent = st.DstParentPath.TrimEnd('\\', '/');
            if (!Directory.Exists(src)) { st.ErrorMessage = "Pasta de origem nao encontrada: " + src; return; }
            if (!Directory.Exists(dstParent)) { st.ErrorMessage = "Pasta de destino nao encontrada: " + dstParent; return; }

            string folderName = Path.GetFileName(src);
            string finalPath = Path.Combine(dstParent, folderName);
            st.FolderName = folderName;
            st.FinalPath = finalPath;

            if (string.Equals(src, finalPath, StringComparison.OrdinalIgnoreCase))
            {
                st.ErrorMessage = "A pasta ja esta dentro desse destino.";
                return;
            }
            if (finalPath.StartsWith(src + "\\", StringComparison.OrdinalIgnoreCase))
            {
                st.ErrorMessage = "Nao e possivel mover uma pasta para dentro dela mesma.";
                return;
            }
            if (Directory.Exists(finalPath))
            {
                st.ErrorMessage = "Ja existe uma pasta chamada '" + folderName + "' no destino (" + finalPath + ").";
                return;
            }

            st.AddLog("Mapeando estrutura e arquivos de '" + folderName + "'...");
            long[] stats = InspectFolderStats(src);
            st.TotalFiles = (int)stats[0];
            st.TotalBytes = stats[1];

            string rootSrc = Path.GetPathRoot(Path.GetFullPath(src));
            string rootDst = Path.GetPathRoot(Path.GetFullPath(dstParent));
            st.IsSameVolume = string.Equals(rootSrc, rootDst, StringComparison.OrdinalIgnoreCase);

           if (st.CopyOnly)
            {
                st.AddLog("Copiando '" + folderName + "' (" + st.TotalFiles + " arquivo(s)) mantendo a pasta original...");
                CopyAndDeleteRecursive(src, finalPath, st, true);
                if (st.StopRequested)
                {
                    st.AddLog("Copia interrompida pelo usuario.");
                    return;
                }
                st.AddLog("Copia concluida e verificada (" + st.DoneFiles + " arquivo(s) copiados).");
            }
            else if (st.IsSameVolume)
            {
                st.AddLog("Transferindo '" + folderName + "' (" + st.TotalFiles + " arquivo(s)) para o destino...");
                st.CurrentItem = folderName;
                Directory.Move(src, finalPath);
                st.DoneFiles = st.TotalFiles;
                st.DoneBytes = st.TotalBytes;
                st.AddLog("Movimentacao concluida e verificada (" + st.TotalFiles + " arquivo(s) no destino).");
            }
            else
            {
                st.AddLog("Transferindo entre unidades/rede (" + st.TotalFiles + " arquivo(s))...");
                CopyAndDeleteRecursive(src, finalPath, st, false);
                if (st.StopRequested)
                {
                    st.AddLog("Transferencia interrompida pelo usuario.");
                    return;
                }
                st.AddLog("Todos os " + st.DoneFiles + " arquivo(s) foram transferidos e verificados.");
            }

            MoveUndoRecord undo = new MoveUndoRecord();
            undo.MovedPath = finalPath;
            undo.OriginalParentDir = Path.GetDirectoryName(src);
            undo.FolderName = folderName;
            undo.WasCopy = st.CopyOnly;
            LastMoveUndo = undo;
        }
        catch (Exception ex)
        {
            st.ErrorMessage = ex.Message;
            st.AddLog("ERRO: " + ex.Message);
        }
    }

    public static string UndoLastMove()
    {
        if (LastMoveUndo == null || string.IsNullOrEmpty(LastMoveUndo.MovedPath) || !Directory.Exists(LastMoveUndo.MovedPath))
            return "Nenhuma operacao recente para desfazer.";

        string name = LastMoveUndo.FolderName;
        if (LastMoveUndo.WasCopy)
        {
            Directory.Delete(LastMoveUndo.MovedPath, true);
            LastMoveUndo = null;
            return "OK:" + name;
        }

        if (!Directory.Exists(LastMoveUndo.OriginalParentDir))
            return "A pasta original nao existe mais: " + LastMoveUndo.OriginalParentDir;

        string backPath = Path.Combine(LastMoveUndo.OriginalParentDir, LastMoveUndo.FolderName);
        if (Directory.Exists(backPath))
            return "Ja existe uma pasta com o nome '" + LastMoveUndo.FolderName + "' na origem.";

        string rootA = Path.GetPathRoot(Path.GetFullPath(LastMoveUndo.MovedPath));
        string rootB = Path.GetPathRoot(Path.GetFullPath(LastMoveUndo.OriginalParentDir));
        if (string.Equals(rootA, rootB, StringComparison.OrdinalIgnoreCase))
            Directory.Move(LastMoveUndo.MovedPath, backPath);
        else
            CopyAndDeleteRecursive(LastMoveUndo.MovedPath, backPath, null, false);

        LastMoveUndo = null;
        return "OK:" + name;
    }

    // =========================================================================
    // MODULO 2: CONFERIR PASTAS x PLANILHA EXCEL (.xlsx / .csv) SEM EXCEL COM
    // =========================================================================
    private static int ColLettersToIndex(string cellRef)
    {
        int col = 0;
        for (int i = 0; i < cellRef.Length; i++)
        {
            char c = cellRef[i];
            if (c >= 'A' && c <= 'Z') col = col * 26 + (c - 'A' + 1);
            else if (c >= 'a' && c <= 'z') col = col * 26 + (c - 'a' + 1);
            else break;
        }
        return col > 0 ? col - 1 : 0;
    }

    private static string IndexToColLetters(int idx)
    {
        string s = "";
        int n = idx + 1;
        while (n > 0)
        {
            int rem = (n - 1) % 26;
            s = (char)('A' + rem) + s;
            n = (n - 1) / 26;
        }
        return s;
    }

    private static List<SheetInfo> GetXlsxSheets(ZipArchive zip)
    {
        List<SheetInfo> sheets = new List<SheetInfo>();
        Dictionary<string, string> rels = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        ZipArchiveEntry relEntry = zip.GetEntry("xl/_rels/workbook.xml.rels");
        if (relEntry != null)
        {
            using (Stream s = relEntry.Open())
            {
                XmlDocument doc = new XmlDocument();
                doc.Load(s);
                XmlNodeList nodes = doc.GetElementsByTagName("Relationship");
                for (int i = 0; i < nodes.Count; i++)
                {
                    XmlElement el = nodes[i] as XmlElement;
                    if (el == null) continue;
                    string id = el.GetAttribute("Id");
                    string target = el.GetAttribute("Target").TrimStart('/');
                    if (!target.StartsWith("xl/", StringComparison.OrdinalIgnoreCase)) target = "xl/" + target;
                    rels[id] = target;
                }
            }
        }

        ZipArchiveEntry wbEntry = zip.GetEntry("xl/workbook.xml");
        if (wbEntry != null)
        {
            using (Stream s = wbEntry.Open())
            {
                XmlDocument doc = new XmlDocument();
                doc.Load(s);
                XmlNodeList nodes = doc.GetElementsByTagName("sheet");
                for (int i = 0; i < nodes.Count; i++)
                {
                    XmlElement el = nodes[i] as XmlElement;
                    if (el == null) continue;
                    string name = el.GetAttribute("name");
                    string rid = el.GetAttribute("r:id");
                    if (string.IsNullOrEmpty(rid))
                    {
                        for (int a = 0; a < el.Attributes.Count; a++)
                        {
                            if (el.Attributes[a].LocalName == "id") { rid = el.Attributes[a].Value; break; }
                        }
                    }
                    string target;
                    if (!rels.TryGetValue(rid, out target)) target = "xl/worksheets/sheet" + (i + 1) + ".xml";
                    sheets.Add(new SheetInfo { Name = name, TargetPath = target });
                }
            }
        }
        return sheets;
    }

    private static List<string> ReadSharedStrings(ZipArchive zip)
    {
        List<string> list = new List<string>();
        ZipArchiveEntry ssEntry = zip.GetEntry("xl/sharedStrings.xml");
        if (ssEntry == null) return list;
        using (Stream s = ssEntry.Open())
        {
            XmlDocument doc = new XmlDocument();
            doc.Load(s);
            XmlNodeList sis = doc.GetElementsByTagName("si");
            for (int i = 0; i < sis.Count; i++)
            {
                XmlElement si = sis[i] as XmlElement;
                if (si == null) { list.Add(""); continue; }
                XmlNodeList ts = si.GetElementsByTagName("t");
                StringBuilder sb = new StringBuilder();
                for (int k = 0; k < ts.Count; k++) sb.Append(ts[k].InnerText);
                list.Add(sb.ToString());
            }
        }
        return list;
    }

    private static List<Dictionary<int, string>> ReadSpreadsheetRows(string filePath, string sheetName, out List<string> allSheetNames)
    {
        allSheetNames = new List<string>();
        List<Dictionary<int, string>> rows = new List<Dictionary<int, string>>();
        string ext = Path.GetExtension(filePath).ToLowerInvariant();

        if (ext == ".csv" || ext == ".txt")
        {
            allSheetNames.Add("CSV");
            using (FileStream fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (StreamReader sr = new StreamReader(fs, Encoding.UTF8, true))
            {
                string line;
                char delim = ';';
                bool first = true;
                while ((line = sr.ReadLine()) != null)
                {
                    if (first)
                    {
                        if (!line.Contains(";") && line.Contains(",")) delim = ',';
                        first = false;
                    }
                    string[] parts = line.Split(delim);
                    Dictionary<int, string> row = new Dictionary<int, string>();
                    for (int c = 0; c < parts.Length; c++) row[c] = parts[c].Trim().Trim('"');
                    rows.Add(row);
                }
            }
            return rows;
        }

        using (FileStream fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Read))
        {
            List<SheetInfo> sheets = GetXlsxSheets(zip);
            for (int i = 0; i < sheets.Count; i++) allSheetNames.Add(sheets[i].Name);
            if (sheets.Count == 0) return rows;

            SheetInfo chosen = sheets[0];
            if (!string.IsNullOrEmpty(sheetName))
            {
                for (int i = 0; i < sheets.Count; i++)
                {
                    if (sheets[i].Name.Equals(sheetName, StringComparison.OrdinalIgnoreCase)) { chosen = sheets[i]; break; }
                }
            }

            List<string> shared = ReadSharedStrings(zip);
            ZipArchiveEntry shEntry = zip.GetEntry(chosen.TargetPath);
            if (shEntry == null) return rows;

            using (Stream s = shEntry.Open())
            {
                XmlDocument doc = new XmlDocument();
                doc.Load(s);
                XmlNodeList rowNodes = doc.GetElementsByTagName("row");
                for (int r = 0; r < rowNodes.Count; r++)
                {
                    XmlElement rowEl = rowNodes[r] as XmlElement;
                    if (rowEl == null) continue;
                    Dictionary<int, string> map = new Dictionary<int, string>();
                    int autoCol = 0;
                    for (int c = 0; c < rowEl.ChildNodes.Count; c++)
                    {
                        XmlElement cell = rowEl.ChildNodes[c] as XmlElement;
                        if (cell == null || cell.LocalName != "c") continue;
                        string rAttr = cell.GetAttribute("r");
                        int colIdx = string.IsNullOrEmpty(rAttr) ? autoCol : ColLettersToIndex(rAttr);
                        autoCol = colIdx + 1;

                        string tAttr = cell.GetAttribute("t");
                        string val = "";
                        if (tAttr == "s")
                        {
                            XmlNodeList vs = cell.GetElementsByTagName("v");
                            int sIdx;
                            if (vs.Count > 0 && int.TryParse(vs[0].InnerText, out sIdx) && sIdx >= 0 && sIdx < shared.Count)
                                val = shared[sIdx];
                        }
                        else if (tAttr == "inlineStr")
                        {
                            XmlNodeList ts = cell.GetElementsByTagName("t");
                            StringBuilder sb = new StringBuilder();
                            for (int k = 0; k < ts.Count; k++) sb.Append(ts[k].InnerText);
                            val = sb.ToString();
                        }
                        else
                        {
                            XmlNodeList vs = cell.GetElementsByTagName("v");
                            if (vs.Count > 0) val = vs[0].InnerText;
                        }
                        map[colIdx] = (val ?? "").Trim();
                    }
                    rows.Add(map);
                }
            }
        }
        return rows;
    }

    public static ExcelPreview InspectSpreadsheet(string filePath, string sheetName)
    {
        ExcelPreview prev = new ExcelPreview();
        List<string> sheets;
        List<Dictionary<int, string>> rows = ReadSpreadsheetRows(filePath, sheetName, out sheets);
        prev.Sheets = sheets;
        prev.RowCount = rows.Count;

        int maxCol = 0;
        int lim = Math.Min(rows.Count, 20);
        for (int r = 0; r < lim; r++)
        {
            foreach (int k in rows[r].Keys) if (k > maxCol) maxCol = k;
        }
        Dictionary<int, string> headerRow = rows.Count > 0 ? rows[0] : new Dictionary<int, string>();
        for (int c = 0; c <= maxCol; c++)
        {
            string h;
            headerRow.TryGetValue(c, out h);
            string label = IndexToColLetters(c) + (string.IsNullOrEmpty(h) ? "" : " - " + h);
            prev.Columns.Add(label);
        }
        return prev;
    }

    private static string NormKey(string s)
    {
        if (string.IsNullOrWhiteSpace(s)) return "";
        string formD = s.Trim().Normalize(NormalizationForm.FormD);
        StringBuilder sb = new StringBuilder(formD.Length);
        for (int i = 0; i < formD.Length; i++)
        {
            if (CharUnicodeInfo.GetUnicodeCategory(formD[i]) != UnicodeCategory.NonSpacingMark)
                sb.Append(char.ToUpperInvariant(formD[i]));
        }
        return Regex.Replace(sb.ToString(), @"\s+", " ").Trim();
    }

    private static int Levenshtein(string a, string b)
    {
        int n = a.Length, m = b.Length;
        if (n == 0) return m; if (m == 0) return n;
        int[] prev = new int[m + 1], cur = new int[m + 1];
        for (int j = 0; j <= m; j++) prev[j] = j;
        for (int i = 1; i <= n; i++)
        {
            cur[0] = i;
            for (int j = 1; j <= m; j++)
            {
                int cost = a[i - 1] == b[j - 1] ? 0 : 1;
                cur[j] = Math.Min(Math.Min(cur[j - 1] + 1, prev[j] + 1), prev[j - 1] + cost);
            }
            int[] tmp = prev; prev = cur; cur = tmp;
        }
        return prev[m];
    }

    public static CompareReport CompareExcelWithFolders(string excelPath, string sheetName, int colIndex, bool skipHeader, string rootFolder, bool recursive)
    {
        CompareReport rep = new CompareReport();
        List<string> sheets;
        List<Dictionary<int, string>> rows = ReadSpreadsheetRows(excelPath, sheetName, out sheets);

        Dictionary<string, string> excelMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        int startR = skipHeader ? 1 : 0;
        for (int r = startR; r < rows.Count; r++)
        {
            string val;
            if (rows[r].TryGetValue(colIndex, out val) && !string.IsNullOrWhiteSpace(val))
            {
                string key = NormKey(val);
                if (!string.IsNullOrEmpty(key) && !excelMap.ContainsKey(key)) excelMap[key] = val.Trim();
            }
        }

        Dictionary<string, string> diskMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        Dictionary<string, string> diskPaths = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        SearchOption opt = recursive ? SearchOption.AllDirectories : SearchOption.TopDirectoryOnly;
        foreach (string dir in Directory.EnumerateDirectories(rootFolder, "*", opt))
        {
            string name = Path.GetFileName(dir);
            string key = NormKey(name);
            if (!string.IsNullOrEmpty(key) && !diskMap.ContainsKey(key))
            {
                diskMap[key] = name;
                diskPaths[key] = dir;
            }
        }

        rep.TotalExcel = excelMap.Count;
        rep.TotalDisk = diskMap.Count;

        foreach (KeyValuePair<string, string> kv in excelMap)
        {
            if (diskMap.ContainsKey(kv.Key))
            {
                rep.Matched++;
                rep.Items.Add(new DiffItem { Name = kv.Value, Status = "ok", Suggestion = "", FullPath = diskPaths[kv.Key] });
            }
            else
            {
                rep.Missing++;
                string bestSug = ""; int bestDist = 4;
                foreach (KeyValuePair<string, string> dk in diskMap)
                {
                    if (excelMap.ContainsKey(dk.Key)) continue;
                    int d = Levenshtein(kv.Key, dk.Key);
                    if (d < bestDist) { bestDist = d; bestSug = "Parecido na pasta: " + dk.Value; }
                }
                rep.Items.Add(new DiffItem { Name = kv.Value, Status = "missing", Suggestion = bestSug, FullPath = "" });
            }
        }

        foreach (KeyValuePair<string, string> dk in diskMap)
        {
            if (!excelMap.ContainsKey(dk.Key))
            {
                rep.Extra++;
                string bestSug = ""; int bestDist = 4;
                foreach (KeyValuePair<string, string> kv in excelMap)
                {
                    if (diskMap.ContainsKey(kv.Key)) continue;
                    int d = Levenshtein(dk.Key, kv.Key);
                    if (d < bestDist) { bestDist = d; bestSug = "Parecido na planilha: " + kv.Value; }
                }
                rep.Items.Add(new DiffItem { Name = dk.Value, Status = "extra", Suggestion = bestSug, FullPath = diskPaths[dk.Key] });
            }
        }

        rep.Items.Sort(delegate(DiffItem a, DiffItem b) { return NaturalCompare(a.Name, b.Name); });
        return rep;
    }

    // =========================================================================
    // MODULO 3: RESGATE KODAK (TIFF -> JPG + COMPRESSOR EM MEMORIA + REDE UNC)
    // =========================================================================
    private static ImageCodecInfo GetJpegCodec()
    {
        ImageCodecInfo[] codecs = ImageCodecInfo.GetImageEncoders();
        for (int i = 0; i < codecs.Length; i++) if (codecs[i].FormatID == ImageFormat.Jpeg.Guid) return codecs[i];
        return null;
    }

    public static void ConvertSingleTiff(string tifPath, string destDir, string customBaseName, int quality, int maxWidth, int limitKB, TiffJobState st)
    {
        string fileName = Path.GetFileName(tifPath);
        string baseName = !string.IsNullOrWhiteSpace(customBaseName) ? customBaseName.Trim() : Path.GetFileNameWithoutExtension(tifPath);
        ImageCodecInfo jpgCodec = GetJpegCodec();

        byte[] rawBytes = File.ReadAllBytes(tifPath);
        using (MemoryStream inMs = new MemoryStream(rawBytes))
        using (Image img = Image.FromStream(inMs))
        {
            int pages = 1;
            try { pages = img.GetFrameCount(FrameDimension.Page); } catch { pages = 1; }

            for (int p = 0; p < pages; p++)
            {
                if (st.StopRequested) break;
                if (pages > 1) img.SelectActiveFrame(FrameDimension.Page, p);

                string outName = pages > 1 ? (baseName + "_p" + (p + 1) + ".jpg") : (baseName + ".jpg");
                string finalPath = Path.Combine(destDir, outName);

                bool mustResize = (maxWidth > 0 && img.Width > maxWidth);
                byte[] candidate = null;

                if (!mustResize)
                {
                    using (MemoryStream msHigh = new MemoryStream())
                    using (EncoderParameters epHigh = new EncoderParameters(1))
                    {
                        epHigh.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, 92L);
                        img.Save(msHigh, jpgCodec, epHigh);
                        candidate = msHigh.ToArray();
                    }
                }

                double candKB = candidate != null ? (candidate.Length / 1024.0) : double.MaxValue;
                if (!mustResize && candKB <= limitKB)
                {
                    File.WriteAllBytes(finalPath, candidate);
                    Interlocked.Increment(ref st.Converted);
                    st.AddLog(string.Format("OK (<= {0} KB): {1} -> {2} ({3:F1} KB)", limitKB, fileName, outName, candKB));
                }
                else
                {
                    int newW = mustResize ? maxWidth : img.Width;
                    int newH = mustResize ? Math.Max(1, (int)Math.Round(img.Height * ((double)maxWidth / img.Width))) : img.Height;

                    using (Bitmap bmp = new Bitmap(newW, newH, PixelFormat.Format24bppRgb))
                    {
                        try { bmp.SetResolution(img.HorizontalResolution, img.VerticalResolution); } catch { }
                        using (Graphics g = Graphics.FromImage(bmp))
                        {
                            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                            g.CompositingQuality = CompositingQuality.HighQuality;
                            g.SmoothingMode = SmoothingMode.HighQuality;
                            g.DrawImage(img, 0, 0, newW, newH);
                        }
                        using (MemoryStream msOut = new MemoryStream())
                        using (EncoderParameters ep = new EncoderParameters(1))
                        {
                            ep.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, (long)quality);
                            bmp.Save(msOut, jpgCodec, ep);
                            byte[] outBytes = msOut.ToArray();
                            File.WriteAllBytes(finalPath, outBytes);
                            Interlocked.Increment(ref st.Converted);
                            Interlocked.Increment(ref st.Reencoded);
                            st.AddLog(string.Format("Re-encode (Q={0}): {1} -> {2} ({3:F1} KB)", quality, fileName, outName, outBytes.Length / 1024.0));
                        }
                    }
                }
            }
        }
    }

    // =========================================================================
    // MODULO 4: DETECTOR DE JPG CORROMPIDO (TESTE REAL DE PIXELS)
    // =========================================================================
    public static CorruptItem TestJpgFile(string fullPath, string rootPath)
    {
        string rel = fullPath.Length > rootPath.Length ? fullPath.Substring(rootPath.Length).TrimStart('\\', '/') : Path.GetFileName(fullPath);
        try
        {
            FileInfo fi = new FileInfo(fullPath);
            if (!fi.Exists) return null;
            if (fi.Length == 0)
                return new CorruptItem { RelPath = rel, FullPath = fullPath, SizeBytes = 0, Reason = "Arquivo vazio (0 bytes)" };
            if (fi.Length < 128)
                return new CorruptItem { RelPath = rel, FullPath = fullPath, SizeBytes = fi.Length, Reason = "Arquivo pequeno demais (" + fi.Length + " bytes)" };

            byte[] bytes = File.ReadAllBytes(fullPath);
            if (bytes[0] != 0xFF || bytes[1] != 0xD8)
                return new CorruptItem { RelPath = rel, FullPath = fullPath, SizeBytes = fi.Length, Reason = "Cabecalho JPEG invalido (nao comeca com FF D8)" };

            using (MemoryStream ms = new MemoryStream(bytes))
            using (Bitmap bmp = new Bitmap(ms))
            {
                if (bmp.Width <= 0 || bmp.Height <= 0)
                    return new CorruptItem { RelPath = rel, FullPath = fullPath, SizeBytes = fi.Length, Reason = "Dimensoes invalidas (0x0)" };
                // Forca decodificacao real da imagem inteira
                BitmapData bd = bmp.LockBits(new Rectangle(0, 0, bmp.Width, bmp.Height), ImageLockMode.ReadOnly, PixelFormat.Format24bppRgb);
                bmp.UnlockBits(bd);
            }

            // Verifica marcador de fim de arquivo (FF D9) nos ultimos bytes
            bool hasEoi = false;
            int tailStart = Math.Max(0, bytes.Length - 64);
            for (int i = bytes.Length - 2; i >= tailStart; i--)
            {
                if (bytes[i] == 0xFF && bytes[i + 1] == 0xD9) { hasEoi = true; break; }
            }
            if (!hasEoi)
                return new CorruptItem { RelPath = rel, FullPath = fullPath, SizeBytes = fi.Length, Reason = "JPEG truncado/incompleto (sem marcador final FF D9)" };

            return null;
        }
        catch (Exception ex)
        {
            long sz = 0; try { sz = new FileInfo(fullPath).Length; } catch { }
            return new CorruptItem { RelPath = rel, FullPath = fullPath, SizeBytes = sz, Reason = "Falha ao decodificar: " + ex.Message };
        }
    }
}

public class HttpReq
{
    public TcpClient Client;
    public NetworkStream Stream;
    public string Method;
    public string Path;
    public Dictionary<string, string> Headers = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
    public Dictionary<string, string> Query = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
    public string BodyText;

    public string GetHeader(string name) { string v; return Headers.TryGetValue(name, out v) ? v : ""; }

    public void SendBytes(int statusCode, string contentType, byte[] data, string extraHeader)
    {
        try
        {
            string statusText = statusCode == 200 ? "OK" : (statusCode == 403 ? "Forbidden" : (statusCode == 404 ? "Not Found" : "Error"));
            StringBuilder sb = new StringBuilder();
            sb.AppendFormat("HTTP/1.1 {0} {1}\r\n", statusCode, statusText);
            sb.AppendFormat("Content-Type: {0}\r\n", contentType);
            sb.AppendFormat("Content-Length: {0}\r\n", data.Length);
            sb.Append("Cache-Control: no-store\r\n");
            if (!string.IsNullOrEmpty(extraHeader)) sb.Append(extraHeader + "\r\n");
            sb.Append("Connection: close\r\n\r\n");
            byte[] hb = Encoding.ASCII.GetBytes(sb.ToString());
            Stream.Write(hb, 0, hb.Length);
            if (data.Length > 0) Stream.Write(data, 0, data.Length);
            Stream.Flush();
        }
        catch { }
        finally
        {
            try { Stream.Close(); } catch { }
            try { Client.Close(); } catch { }
        }
    }

    public void SendText(string contentType, string text)
    {
        SendBytes(200, contentType + "; charset=utf-8", Encoding.UTF8.GetBytes(text), null);
    }
}

public static class MiniHttp
{
    public static HttpReq Accept(TcpListener listener)
    {
        TcpClient client = null;
        try
        {
            client = listener.AcceptTcpClient();
            client.ReceiveTimeout = 1500;
            client.SendTimeout = 10000;
            // Evita travar 5s em conexoes especulativas (preconnect) vazias do Chrome/Edge
            if (!client.Client.Poll(300000, SelectMode.SelectRead) || client.Available == 0)
            {
                try { client.Close(); } catch { }
                return null;
            }
            NetworkStream stream = client.GetStream();

            MemoryStream ms = new MemoryStream();
            byte[] chunk = new byte[4096];
            int headerEnd = -1;
            while (headerEnd < 0)
            {
                int read = stream.Read(chunk, 0, chunk.Length);
                if (read <= 0) break;
                ms.Write(chunk, 0, read);
                byte[] cur = ms.ToArray();
                for (int i = 0; i <= cur.Length - 4; i++)
                {
                    if (cur[i] == 13 && cur[i + 1] == 10 && cur[i + 2] == 13 && cur[i + 3] == 10) { headerEnd = i + 4; break; }
                }
                if (ms.Length > 65536) break;
            }
            if (headerEnd < 0) { client.Close(); return null; }

            byte[] all = ms.ToArray();
            string[] lines = Encoding.ASCII.GetString(all, 0, headerEnd).Split(new string[] { "\r\n" }, StringSplitOptions.None);
            if (lines.Length == 0) { client.Close(); return null; }
            string[] reqParts = lines[0].Split(' ');
            if (reqParts.Length < 2) { client.Close(); return null; }

            HttpReq req = new HttpReq();
            req.Client = client; req.Stream = stream; req.Method = reqParts[0].ToUpperInvariant();

            int contentLength = 0;
            for (int i = 1; i < lines.Length; i++)
            {
                int colon = lines[i].IndexOf(':');
                if (colon > 0)
                {
                    string hk = lines[i].Substring(0, colon).Trim();
                    string hv = lines[i].Substring(colon + 1).Trim();
                    req.Headers[hk] = hv;
                    if (hk.Equals("Content-Length", StringComparison.OrdinalIgnoreCase))
                    {
                        int parsed; if (int.TryParse(hv, out parsed)) contentLength = parsed;
                    }
                }
            }

            MemoryStream bodyMs = new MemoryStream();
            int alreadyBody = all.Length - headerEnd;
            if (alreadyBody > 0) bodyMs.Write(all, headerEnd, alreadyBody);
            while (bodyMs.Length < contentLength)
            {
                int toRead = (int)Math.Min(chunk.Length, contentLength - bodyMs.Length);
                int read = stream.Read(chunk, 0, toRead);
                if (read <= 0) break;
                bodyMs.Write(chunk, 0, read);
            }

            string rawUrl = reqParts[1];
            int qIdx = rawUrl.IndexOf('?');
            if (qIdx >= 0)
            {
                req.Path = rawUrl.Substring(0, qIdx);
                string[] pairs = rawUrl.Substring(qIdx + 1).Split('&');
                for (int i = 0; i < pairs.Length; i++)
                {
                    int eq = pairs[i].IndexOf('=');
                    if (eq > 0) req.Query[Uri.UnescapeDataString(pairs[i].Substring(0, eq))] = Uri.UnescapeDataString(pairs[i].Substring(eq + 1));
                }
            }
            else req.Path = rawUrl;

            req.BodyText = Encoding.UTF8.GetString(bodyMs.ToArray());
            return req;
        }
        catch
        {
            if (client != null) { try { client.Close(); } catch { } }
            return null;
        }
    }
}
'@

Write-Host "Iniciando motor J.A.R.V.I.S. v1.0..." -ForegroundColor Cyan
Add-Type -TypeDefinition $csharpCode -ReferencedAssemblies @(
    'System.Drawing', 'System.Windows.Forms', 'System.Core',
    'System.IO.Compression', 'System.IO.Compression.FileSystem', 'System.Xml'
)
$confModPath = Join-Path $PSScriptRoot 'modulo_conferente.ps1'
if (Test-Path $confModPath) { . $confModPath } else { throw "Arquivo 'modulo_conferente.ps1' nao encontrado!" }

# ==============================================================================
# INTERFACE WEB LOCAL (TEMA DARK PRETO ABSOLUTO + CYAN J.A.R.V.I.S.)
# ==============================================================================
$htmlTemplate = @'
<!DOCTYPE html>
<html lang="pt-BR">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>J.A.R.V.I.S. v1.1 - Nucleo Holografico</title>
  <style>
    :root {
      --bg: #000000;
      --glass: rgba(8, 8, 10, 0.72);
      --glass-strong: rgba(6, 6, 8, 0.84);
      --border: rgba(245, 158, 11, 0.22);
      --border-strong: rgba(245, 158, 11, 0.55);
      --text: #f8fafc;
      --muted: #a89f91;
      --gold: #f59e0b;
      --gold-bright: #fcd34d;
      --amber: #ea580c;
      --ok: #10b981;
      --warn: #f59e0b;
      --danger: #ef4444;
    }
    * { box-sizing: border-box; margin: 0; padding: 0; font-family: 'Segoe UI', system-ui, sans-serif; }
    body {
      background: var(--bg); color: var(--text); height: 100vh;
      display: flex; overflow: hidden; position: relative;
    }

    /* Canvas Holografico J.A.R.V.I.S. ao fundo */
    #jarvisCanvas {
      position: fixed; inset: 0; width: 100vw; height: 100vh;
      z-index: 0; pointer-events: none;
      background: radial-gradient(circle at 58% 50%, rgba(180, 83, 9, 0.14) 0%, rgba(0, 0, 0, 0.96) 62%, #000000 100%);
    }

    /* Grade HUD sutil */
    .hud-vignette {
      position: fixed; inset: 0; z-index: 1; pointer-events: none;
      background: radial-gradient(circle at 58% 50%, transparent 35%, rgba(0, 0, 0, 0.65) 100%);
    }

    /* Menu lateral escondido (gaveta aberta pelo botao hamburguer) */
    .sidebar {
      position: fixed; top: 0; left: 0; bottom: 0; z-index: 60;
      width: 270px; background: rgba(4, 4, 6, 0.96);
      border-right: 1px solid var(--border-strong);
      box-shadow: 8px 0 40px rgba(0, 0, 0, 0.7);
      display: flex; flex-direction: column; padding: 18px 12px; gap: 8px;
      transform: translateX(-105%); transition: transform 0.26s ease;
    }
    body.menu-open .sidebar { transform: translateX(0); }
    .menu-overlay {
      position: fixed; inset: 0; z-index: 55; background: rgba(0, 0, 0, 0.55);
      opacity: 0; pointer-events: none; transition: opacity 0.26s ease;
    }
    body.menu-open .menu-overlay { opacity: 1; pointer-events: auto; }
    .sidebar-close { position: absolute; top: 14px; right: 12px; padding: 4px 10px; font-size: 1rem; line-height: 1; }

    .topbar {
      display: flex; align-items: center; gap: 12px; padding: 10px 18px;
      border-bottom: 1px solid rgba(245, 158, 11, 0.12);
      background: rgba(4, 4, 6, 0.72); flex-shrink: 0;
    }
    .hamburger {
      width: 40px; height: 38px; padding: 0; display: flex; flex-direction: column;
      align-items: center; justify-content: center; gap: 5px;
    }
    .hamburger span { display: block; width: 18px; height: 2px; background: var(--gold-bright); border-radius: 2px; transition: 0.2s; }
    .topbar-title { font-size: 0.95rem; letter-spacing: 0.16em; color: var(--gold-bright); font-weight: 700; display: flex; align-items: center; gap: 8px; }
    .topbar-sub { font-size: 0.8rem; color: var(--muted); font-family: Consolas, monospace; }
    .topbar-spacer { flex: 1; }
    .topbar .new-chat { font-size: 0.8rem; padding: 6px 12px; }
    .brand { padding: 6px 10px 16px; border-bottom: 1px solid var(--border); margin-bottom: 6px; }
    .brand h1 {
      font-size: 1.28rem; letter-spacing: 0.18em; color: var(--gold-bright);
      display: flex; align-items: center; gap: 9px;
      text-shadow: 0 0 14px rgba(245, 158, 11, 0.55);
    }
    .brand .dot {
      width: 9px; height: 9px; border-radius: 50%; background: var(--gold-bright);
      box-shadow: 0 0 10px var(--gold), 0 0 20px var(--amber);
      animation: corePulse 2.2s infinite ease-in-out;
    }
    @keyframes corePulse {
      0%, 100% { transform: scale(1); opacity: 0.85; }
      50% { transform: scale(1.28); opacity: 1; }
    }
    .brand p { font-size: 0.72rem; color: var(--muted); margin-top: 5px; font-family: Consolas, monospace; letter-spacing: 0.04em; }

    .nav-btn {
      text-align: left; background: rgba(255,255,255,0.015); color: var(--muted);
      border: 1px solid transparent; padding: 10px 12px; border-radius: 8px;
      font-size: 0.86rem; cursor: pointer; transition: all 0.18s ease;
    }
    .nav-btn:hover { background: rgba(245, 158, 11, 0.08); color: var(--text); border-color: rgba(245, 158, 11, 0.25); }
    .nav-btn.active {
      background: linear-gradient(90deg, rgba(245, 158, 11, 0.18), rgba(234, 88, 12, 0.05));
      border-color: var(--border-strong); color: var(--gold-bright); font-weight: 600;
      box-shadow: inset 3px 0 0 var(--gold), 0 0 16px rgba(245, 158, 11, 0.12);
    }
    .sidebar-foot { margin-top: auto; padding-top: 12px; border-top: 1px solid var(--border); display: flex; flex-direction: column; gap: 8px; }
    .core-telemetry {
      font-family: Consolas, monospace; font-size: 0.7rem; color: var(--muted);
      background: rgba(245, 158, 11, 0.05); border: 1px solid var(--border);
      border-radius: 6px; padding: 7px 9px; line-height: 1.45;
    }
    .core-telemetry span { color: var(--gold-bright); }

    .main { position: relative; z-index: 10; flex: 1; display: flex; flex-direction: column; overflow: hidden; }
    .panel { display: none; flex: 1; flex-direction: column; overflow-y: auto; padding: 20px 26px 34px; gap: 14px; }
    .panel.active { display: flex; }
    .panel > * { flex-shrink: 0; }
    .panel-header { display: flex; justify-content: space-between; align-items: flex-end; gap: 12px; flex-wrap: wrap; }
    .panel-header h2 {
      font-size: 1.15rem; color: var(--gold-bright); letter-spacing: 0.05em;
      text-transform: uppercase; text-shadow: 0 0 12px rgba(245, 158, 11, 0.35);
    }
    .panel-header p { font-size: 0.83rem; color: var(--muted); margin-top: 3px; }
    .hud-tag {
      font-family: Consolas, monospace; font-size: 0.72rem; color: var(--gold-bright);
      padding: 4px 10px; border-radius: 99px; border: 1px solid var(--border-strong);
      background: rgba(245, 158, 11, 0.09); letter-spacing: 0.08em;
    }

    .card {
      background: rgba(6, 5, 4, 0.88);
      border: 1px solid var(--border); border-radius: 10px; padding: 16px;
      display: flex; flex-direction: column; gap: 12px;
      box-shadow: 0 8px 30px rgba(0, 0, 0, 0.55);
    }
    .row { display: flex; gap: 10px; flex-wrap: wrap; align-items: flex-end; }
    .field { display: flex; flex-direction: column; gap: 5px; flex: 1; min-width: 170px; }
    .field-sm { flex: 0 0 130px; min-width: 110px; }
    label { font-size: 0.78rem; color: var(--muted); }
    input[type="text"], input[type="number"], select {
      background: rgba(0, 0, 0, 0.72); color: var(--text); border: 1px solid var(--border);
      padding: 8px 10px; border-radius: 7px; font-size: 0.88rem; width: 100%;
    }
    input:focus, select:focus { outline: none; border-color: var(--gold); box-shadow: 0 0 10px rgba(245, 158, 11, 0.25); }
    button {
      background: rgba(18, 14, 10, 0.78); color: var(--text); border: 1px solid var(--border);
      padding: 8px 14px; border-radius: 7px; font-size: 0.85rem; font-weight: 500; cursor: pointer; transition: 0.16s;
    }
    button:hover:not(:disabled) { border-color: var(--gold-bright); background: rgba(245, 158, 11, 0.16); color: #fff; }
    button:disabled { opacity: 0.4; cursor: not-allowed; }
    .btn-cyan {
      background: linear-gradient(135deg, var(--gold), var(--amber));
      border-color: var(--gold-bright); color: #090500; font-weight: 700;
      box-shadow: 0 0 14px rgba(245, 158, 11, 0.35);
    }
    .btn-cyan:hover:not(:disabled) { filter: brightness(1.12); color: #000; }
    .btn-ok { background: var(--ok); border-color: var(--ok); color: #022014; font-weight: 700; }
    .btn-warn { background: rgba(245,158,11,0.16); border-color: var(--gold); color: #fde68a; }
    .btn-danger { background: rgba(239,68,68,0.14); border-color: rgba(239,68,68,0.55); color: #fca5a5; }
    .btn-danger:hover:not(:disabled) { background: var(--danger); color: #fff; }

    table { width: 100%; border-collapse: collapse; font-size: 0.84rem; }
    th, td { text-align: left; padding: 8px 10px; border-bottom: 1px solid rgba(245, 158, 11, 0.14); }
    th { color: var(--gold-bright); font-size: 0.74rem; text-transform: uppercase; letter-spacing: 0.05em; background: rgba(0, 0, 0, 0.55); }
    .table-wrap {
      min-height: 260px; max-height: 460px; overflow: auto; border: 1px solid var(--border); border-radius: 8px;
      background: rgba(6, 5, 4, 0.90); flex-shrink: 0;
    }
    .badge { display: inline-block; padding: 2px 8px; border-radius: 99px; font-size: 0.74rem; font-weight: 600; }
    .b-ok { background: rgba(16,185,129,0.18); color: #6ee7b7; border: 1px solid rgba(16,185,129,0.45); }
    .b-miss { background: rgba(239,68,68,0.18); color: #fca5a5; border: 1px solid rgba(239,68,68,0.45); }
    .b-extra { background: rgba(245,158,11,0.18); color: #fde68a; border: 1px solid rgba(245,158,11,0.45); }
    .b-cyan { background: rgba(245,158,11,0.2); color: var(--gold-bright); border: 1px solid var(--border-strong); }
    .progress-bg { width: 100%; height: 8px; background: rgba(0,0,0,0.8); border: 1px solid var(--border); border-radius: 99px; overflow: hidden; }
    .progress-fill { height: 100%; width: 0%; background: linear-gradient(90deg, var(--amber), var(--gold-bright)); box-shadow: 0 0 12px var(--gold); transition: width 0.15s; }
    .log-box {
      background: rgba(4, 4, 6, 0.90);
      border: 1px solid var(--border); border-radius: 8px; padding: 10px;
      font-family: Consolas, monospace; font-size: 0.79rem; color: #e2d5c3; max-height: 240px; overflow: auto; white-space: pre-wrap;
    }
    .stats { display: grid; grid-template-columns: repeat(4, 1fr); gap: 10px; }
    .stat { background: rgba(6, 5, 4, 0.88); border: 1px solid var(--border); border-radius: 8px; padding: 10px 12px; }
    .stat .l { font-size: 0.74rem; color: var(--muted); }
    .stat .v { font-size: 1.35rem; font-weight: 700; margin-top: 2px; }
    .tabs { display: flex; gap: 6px; flex-wrap: wrap; }
    .tab { padding: 6px 12px; font-size: 0.82rem; border-radius: 6px; }
    .tab.active { background: rgba(245, 158, 11, 0.2); border-color: var(--gold); color: var(--gold-bright); }

    /* ===== Chat estilo assistente de IA ===== */
    #panel-chat { padding: 0; gap: 0; overflow: hidden; }
    .chat-scroll { flex: 1; overflow-y: auto; }
    .chat-scroll::-webkit-scrollbar { width: 8px; }
    .chat-scroll::-webkit-scrollbar-thumb { background: rgba(245, 158, 11, 0.3); border-radius: 99px; }
    .chat-box {
      max-width: 860px; margin: 0 auto; width: 100%;
      display: flex; flex-direction: column; gap: 22px; padding: 26px 22px 18px;
    }
    .chat-welcome { text-align: center; padding: 6vh 10px 4px; }
    .chat-welcome h2 { font-size: 1.7rem; letter-spacing: 0.2em; color: var(--gold-bright); text-shadow: 0 0 18px rgba(245, 158, 11, 0.5); }
    .chat-welcome p { color: var(--muted); font-size: 0.88rem; margin-top: 8px; }

    .msg { display: flex; gap: 14px; animation: msgIn 0.22s ease-out; font-size: 0.94rem; line-height: 1.62; }
    @keyframes msgIn { from { opacity: 0; transform: translateY(8px); } to { opacity: 1; transform: translateY(0); } }
    .msg .avatar {
      flex: 0 0 32px; width: 32px; height: 32px; border-radius: 50%;
      display: flex; align-items: center; justify-content: center;
      font-size: 0.72rem; font-weight: 800; font-family: Consolas, monospace;
    }
    .msg.jarvis .avatar {
      background: radial-gradient(circle, var(--gold-bright) 0%, var(--amber) 70%);
      color: #120800; box-shadow: 0 0 14px rgba(245, 158, 11, 0.55);
    }
    .msg .content { flex: 1; min-width: 0; }
    .msg .who { font-size: 0.78rem; font-weight: 700; color: var(--gold-bright); margin-bottom: 3px; letter-spacing: 0.06em; }
    .msg.jarvis .body { color: #f1ece4; }
    .msg.user { justify-content: flex-end; }
    .msg.user .content { flex: 0 1 auto; max-width: 78%; }
    .msg.user .body {
      background: rgba(40, 28, 12, 0.85); border: 1px solid rgba(252, 211, 77, 0.28);
      padding: 10px 16px; border-radius: 18px 18px 4px 18px; white-space: pre-wrap; word-break: break-word;
    }
    .msg code { background: rgba(245, 158, 11, 0.14); color: #fde68a; padding: 1px 5px; border-radius: 4px; font-family: Consolas, monospace; font-size: 0.84rem; word-break: break-all; }
    .msg-actions { display: flex; gap: 8px; flex-wrap: wrap; margin-top: 12px; animation: msgIn 0.25s ease-out; }
    .msg-fb { display: flex; align-items: center; gap: 6px; flex-wrap: wrap; margin-top: 8px; opacity: 0.78; transition: opacity 0.15s; }
    .msg-fb:hover { opacity: 1; }
    .fb-btn {
      background: rgba(255,255,255,0.03); border: 1px solid rgba(245,158,11,0.22);
      color: var(--muted); padding: 3px 9px; border-radius: 99px; font-size: 0.76rem; cursor: pointer;
    }
    .fb-btn:hover { border-color: var(--gold-bright); color: var(--gold-bright); }
    .fb-btn.ok { border-color: var(--ok); color: #6ee7b7; background: rgba(16,185,129,0.16); }
    .fb-btn.bad { border-color: var(--danger); color: #fca5a5; background: rgba(239,68,68,0.16); }
    .fb-note { font-size: 0.74rem; color: var(--muted); font-family: Consolas, monospace; }
    .typing-cursor {
      display: inline-block; width: 8px; height: 1em; margin-left: 2px;
      vertical-align: -2px; background: var(--gold-bright); border-radius: 1px;
      box-shadow: 0 0 8px var(--gold); animation: curBlink 0.8s infinite;
    }
    @keyframes curBlink { 0%, 49% { opacity: 1; } 50%, 100% { opacity: 0; } }
    .thinking { display: inline-flex; gap: 5px; align-items: center; padding: 8px 0; }
    .thinking i { width: 7px; height: 7px; border-radius: 50%; background: var(--gold-bright); animation: think 1.1s infinite ease-in-out; }
    .thinking i:nth-child(2) { animation-delay: 0.15s; }
    .thinking i:nth-child(3) { animation-delay: 0.3s; }
    .thinking em { font-style: normal; font-size: 0.8rem; color: var(--muted); margin-left: 8px; font-family: Consolas, monospace; }
    @keyframes think { 0%, 80%, 100% { transform: scale(0.6); opacity: 0.35; } 40% { transform: scale(1); opacity: 1; } }

    .chat-footer { flex-shrink: 0; padding: 8px 22px 16px; }
    .chat-footer-inner { max-width: 860px; margin: 0 auto; display: flex; flex-direction: column; gap: 8px; }
    .chat-input-bar {
      display: flex; align-items: flex-end; gap: 10px; padding: 10px 10px 10px 16px;
      background: rgba(12, 10, 6, 0.92);
      border: 1px solid var(--border-strong); border-radius: 22px;
      box-shadow: 0 0 26px rgba(245, 158, 11, 0.14);
    }
    .chat-input-bar textarea {
      flex: 1; background: transparent; border: none; resize: none; outline: none;
      color: #fff; font-size: 0.95rem; line-height: 1.5; padding: 6px 0; max-height: 180px;
    }
    .send-btn {
      width: 38px; height: 38px; padding: 0; border-radius: 50%; flex-shrink: 0;
      font-size: 1.1rem; font-weight: 800; display: flex; align-items: center; justify-content: center;
    }
    .chat-hint { text-align: center; font-size: 0.72rem; color: var(--muted); }
    .chips { display: flex; gap: 6px; flex-wrap: wrap; justify-content: center; }
    .chip {
      font-size: 0.75rem; padding: 5px 11px; border-radius: 99px;
      background: rgba(10, 8, 5, 0.84);
      border: 1px solid var(--border); color: #d6cbb8; cursor: pointer; transition: 0.15s;
    }
    .chip:hover { border-color: var(--gold-bright); color: var(--gold-bright); background: rgba(245, 158, 11, 0.14); }
/* ===== Modulo 5: Conferente de Docs + Modal Tela Cheia ===== */
    .cf-grid { display: grid; grid-template-columns: 1fr 2fr; gap: 14px; }
    @media (max-width: 960px) { .cf-grid { grid-template-columns: 1fr; } }
    .cf-caixas { max-height: 170px; overflow-y: auto; background: rgba(0,0,0,0.65); border: 1px solid var(--border); border-radius: 8px; padding: 10px; display: grid; grid-template-columns: repeat(auto-fill, minmax(145px, 1fr)); gap: 6px; }
    .cf-caixa-item { display: flex; align-items: center; gap: 6px; font-size: 0.82rem; color: var(--text); cursor: pointer; }
    .cf-controls { display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 10px; }
    .cf-ctrl { background: rgba(0,0,0,0.55); border: 1px solid var(--border); border-radius: 8px; padding: 10px; display: flex; flex-direction: column; gap: 6px; }
    .cf-ctrl label { display: flex; justify-content: space-between; align-items: center; gap: 6px; color: var(--text); font-size: 0.8rem; }
    .cf-ctrl small { color: var(--muted); font-size: 0.72rem; }
    .cf-stats5 { display: grid; grid-template-columns: repeat(5, 1fr); gap: 10px; }
    .cf-pill { font-size: 0.72rem; padding: 3px 9px; border-radius: 99px; font-family: Consolas, monospace; border: 1px solid var(--border-strong); background: rgba(245,158,11,0.12); color: var(--gold-bright); }
    .cf-pill.ok { border-color: rgba(16,185,129,0.5); background: rgba(16,185,129,0.14); color: #6ee7b7; }
    .cf-pill.err { border-color: rgba(239,68,68,0.5); background: rgba(239,68,68,0.15); color: #fca5a5; }
    .b-virado { background: rgba(168,85,247,0.22); color: #d8b4fe; border: 1px solid rgba(168,85,247,0.45); }
    .cf-modal-bg { position: fixed; inset: 0; background: rgba(0,0,0,0.92); display: none; align-items: center; justify-content: center; z-index: 999; padding: 10px; }
    .cf-modal-bg.open { display: flex; }
    .cf-modal-bg.is-fs { padding: 0; }
    .cf-modal { background: #0b0a08; border: 1px solid var(--border-strong); border-radius: 10px; width: 96vw; height: 95vh; max-width: 1500px; display: flex; flex-direction: column; overflow: hidden; }
    .cf-modal.is-fs { width: 100vw; height: 100vh; max-width: 100vw; border-radius: 0; border: none; }
    .cf-modal-sm { max-width: 470px; width: 100%; height: auto; padding: 20px; gap: 14px; }
    .cf-m-head, .cf-m-foot { padding: 7px 14px; background: #110f0b; display: flex; justify-content: space-between; align-items: center; gap: 8px; flex-shrink: 0; flex-wrap: wrap; }
    .cf-m-head { border-bottom: 1px solid var(--border); }
    .cf-m-foot { border-top: 1px solid var(--border); }
    .cf-m-info { min-width: 0; flex: 1; }
    .cf-m-title { display: flex; align-items: center; gap: 8px; overflow: hidden; }
    .cf-m-title strong { font-size: 0.9rem; white-space: nowrap; color: var(--gold-bright); }
    .cf-m-sub { font-size: 0.75rem; color: var(--muted); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
    .cf-m-reason { font-size: 0.74rem; color: #fde68a; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; margin-top: 1px; }
    .cf-m-bar { display: flex; align-items: center; gap: 5px; flex-shrink: 0; }
    .cf-m-bar button { padding: 5px 9px; font-size: 0.78rem; }
    .cf-zoom { display: flex; align-items: center; gap: 3px; background: #000; border: 1px solid var(--border); padding: 2px 5px; border-radius: 6px; }
    .cf-zoom button { border: none; background: transparent; padding: 3px 7px; }
    .cf-m-body { padding: 10px; overflow: auto; display: flex; background: #050506; flex: 1; cursor: grab; user-select: none; }
    .cf-m-body.dragging { cursor: grabbing; }
    .cf-stage { position: relative; margin: auto; display: inline-block; line-height: 0; flex-shrink: 0; }
    .cf-stage img { display: block; border: 1px solid #2a241b; pointer-events: none; }
    .cf-guide-v { position: absolute; top: 0; bottom: 0; width: 0; border-left: 2px dashed rgba(239,68,68,0.9); pointer-events: none; }
    .cf-guide-h { position: absolute; left: 0; right: 0; height: 0; border-top: 2px dashed rgba(239,68,68,0.9); pointer-events: none; }
  </style>
</head>
<body>
  <canvas id="jarvisCanvas"></canvas>
  <div class="hud-vignette"></div>

  <div class="menu-overlay" id="menuOverlay"></div>
  <aside class="sidebar" id="sidebar">
    <button class="sidebar-close" id="btnMenuClose" title="Fechar menu">&times;</button>
    <div class="brand">
      <h1><span class="dot"></span>J.A.R.V.I.S.</h1>
      <p>MARK VII &bull; 100% OFFLINE</p>
    </div>
    <button class="nav-btn active" data-panel="chat">N&uacute;cleo &amp; Chat</button>
    <button class="nav-btn" data-panel="rename">1. Renumerar Pastas</button>
    <button class="nav-btn" data-panel="excel">2. Planilha &times; Pastas</button>
    <button class="nav-btn" data-panel="tiff">3. Resgate Kodak (TIFF)</button>
    <button class="nav-btn" data-panel="corrupt">4. JPG Corrompido</button>
    <button class="nav-btn" data-panel="conferente">5. Conferente de Docs</button>
    <div class="sidebar-foot">
      <div class="core-telemetry">
        STATUS: <span id="coreStateTxt">STANDBY</span><br/>
        REDE: <span>LOCAL 127.0.0.1</span><br/>
        M&Oacute;DULOS: <span>5 ATIVOS</span>
      </div>
      <button id="btnHoloMode" style="width:100%;" title="Alternar qualidade do holograma para economizar CPU/GPU">Holograma: Normal (30fps)</button>
      <button id="btnShutdown" class="btn-danger" style="width:100%;">Encerrar J.A.R.V.I.S.</button>
    </div>
  </aside>

  <main class="main">
    <header class="topbar">
      <button class="hamburger" id="btnMenu" title="Menu (atalhos dos m&oacute;dulos)"><span></span><span></span><span></span></button>
      <div class="topbar-title"><span class="dot" style="width:8px;height:8px;border-radius:50%;background:var(--gold-bright);box-shadow:0 0 10px var(--gold);"></span>J.A.R.V.I.S.</div>
      <div class="topbar-sub" id="topbarSub">N&uacute;cleo &amp; Chat</div>
      <div class="topbar-spacer"></div>
      <button class="new-chat" id="btnNewChat" title="Limpar conversa">+ Nova conversa</button>
    </header>
    <!-- PAINEL 0: CHAT J.A.R.V.I.S. -->
    <section id="panel-chat" class="panel active">
      <div class="chat-scroll" id="chatScroll">
        <div class="chat-box" id="chatBox">
          <div class="chat-welcome" id="chatWelcome">
            <h2>J.A.R.V.I.S.</h2>
            <p>Digite em portugu&ecirc;s ou cole caminhos locais / <code>\\servidor\...</code>. Nenhuma altera&ccedil;&atilde;o ocorre sem sua confirma&ccedil;&atilde;o.</p>
          </div>
        </div>
      </div>
      <div class="chat-footer">
        <div class="chat-footer-inner">
          <div class="chips" id="chatChips">
<span class="chip" data-ex="Conferir documentos virados e riscos na pasta">Conferir Docs (OCR + MLP)</span>
            <span class="chip" data-ex="Renumerar pastas com prefixo 146_122019_CAIXA comecando no 7">Renumerar a partir do 7</span>
            <span class="chip" data-ex="Converter tiff para jpg abaixo de 999kb">Converter TIFF Kodak</span>
            <span class="chip" data-ex="Conferir pastas com a planilha Excel">Planilha &times; Pastas</span>
            <span class="chip" data-ex="Procurar jpg corrompido na pasta">Buscar JPG corrompido</span>
          </div>
          <div class="chat-input-bar">
            <textarea id="chatInput" rows="1" placeholder="Pergunte ao J.A.R.V.I.S. (ex: Renumera G:\Yuri\... come&ccedil;ar na pasta -3)"></textarea>
            <button id="btnChatSend" class="btn-cyan send-btn" title="Enviar (Enter)">&#10148;</button>
          </div>
          <div class="chat-hint">Enter envia &bull; Shift+Enter quebra linha &bull; menu &#9776; no canto superior para os m&oacute;dulos</div>
        </div>
      </div>
    </section>

    <!-- PAINEL 1: RENUMERAR PASTAS (GUIADO POR PERGUNTAS) -->
    <section id="panel-rename" class="panel">
      <div class="panel-header">
        <div>
          <h2>1. Renomear / Renumerar Pastas em Sequ&ecirc;ncia</h2>
          <p>Assistente guiado por perguntas, com simula&ccedil;&atilde;o pr&eacute;via (Dry-Run) e Desfazer em 1 clique.</p>
        </div>
        <div class="row">
          <button id="btnRenRestart" class="tab">Recome&ccedil;ar</button>
          <button id="btnRenUndo" class="btn-warn" disabled>Desfazer &Uacute;ltima</button>
        </div>
      </div>

      <!-- Passo 1 -->
      <div class="card" id="renStep1">
        <div style="font-size:0.76rem; color:var(--gold-bright); font-family:Consolas,monospace;">PERGUNTA 1 DE 3</div>
        <h3 style="font-size:1.05rem;">Qual pasta cont&eacute;m as subpastas que voc&ecirc; quer renumerar?</h3>
        <div class="row">
          <div class="field">
            <input id="renDir" type="text" placeholder="Cole o caminho da pasta ou clique em Escolher Pasta..." />
          </div>
          <button id="btnRenPick" class="btn-cyan">Escolher Pasta</button>
          <button id="btnRenNext1" class="btn-ok">Continuar &rarr;</button>
        </div>
      </div>

      <!-- Passo 2 -->
      <div class="card" id="renStep2" style="display:none;">
        <div style="font-size:0.76rem; color:var(--gold-bright); font-family:Consolas,monospace;">PERGUNTA 2 DE 3</div>
        <h3 style="font-size:1.05rem;">Quer manter o nome atual das pastas ou definir um novo prefixo?</h3>
        <p style="font-size:0.84rem; color:var(--muted);">Pasta selecionada: <code id="renDirEcho"></code></p>
        <div class="row">
          <button id="btnRenKeepName" class="btn-cyan">Manter nome atual automaticamente</button>
          <button id="btnRenCustomPref">Informar filtro / novo prefixo</button>
        </div>
        <div id="renPrefBox" class="row" style="display:none; margin-top:6px;">
          <div class="field">
            <label>Filtrar pastas que come&ccedil;am com (opcional)</label>
            <input id="renFilter" type="text" placeholder="Ex: 146_122019_CAIXA" />
          </div>
          <div class="field">
            <label>Novo Prefixo (vazio = mant&eacute;m o atual)</label>
            <input id="renNewPrefix" type="text" placeholder="Ex: 146_122019_CAIXA" />
          </div>
          <button id="btnRenNext2" class="btn-ok">Continuar &rarr;</button>
        </div>
        <div><button id="btnRenBack2">&larr; Voltar</button></div>
      </div>

      <!-- Passo 3 -->
      <div class="card" id="renStep3" style="display:none;">
        <div style="font-size:0.76rem; color:var(--gold-bright); font-family:Consolas,monospace;">PERGUNTA 3 DE 3</div>
        <h3 style="font-size:1.05rem;">A partir de qual n&uacute;mero devo iniciar a sequ&ecirc;ncia?</h3>
        <div class="row">
          <div class="field field-sm">
            <label>N&uacute;mero Inicial</label>
            <input id="renStart" type="number" value="1" />
          </div>
          <div class="field field-sm">
            <label>Separador</label>
            <input id="renSep" type="text" value="-" />
          </div>
          <div class="field field-sm">
            <label>Zeros (ex: 2 = 03)</label>
            <input id="renPad" type="number" value="0" min="0" max="6" />
          </div>
        </div>
        <label style="display:flex; align-items:center; gap:6px; cursor:pointer; color:var(--text);">
          <input id="renFirstNoSuf" type="checkbox" /> A 1&ordf; pasta deve ficar sem n&uacute;mero no final? (ex: <code>CAIXA</code>, depois <code>CAIXA-1</code>)
        </label>
        <div class="row" style="justify-content:space-between;">
          <button id="btnRenBack3">&larr; Voltar</button>
          <button id="btnRenPreview" class="btn-cyan">Simular Pr&eacute;via &rarr;</button>
        </div>
      </div>

      <!-- Passo 4: Previa e Confirmacao -->
      <div class="card" id="renStep4" style="display:none;">
        <div style="font-size:0.76rem; color:var(--gold-bright); font-family:Consolas,monospace;">CONFIRMA&Ccedil;&Atilde;O (PR&Eacute;VIA)</div>
        <div id="renStatus" style="font-size:0.92rem; color:var(--gold-bright); font-weight:600;"></div>
        <div class="row" style="justify-content:space-between;">
          <button id="btnRenBack4">&larr; Ajustar Respostas</button>
          <button id="btnRenExec" class="btn-ok" disabled>Sim, Renomear Agora</button>
        </div>
      </div>

      <div class="table-wrap" id="renTableWrap" style="display:none;">
        <table>
          <thead><tr><th>#</th><th>Nome Atual</th><th>Novo Nome</th><th>Status</th></tr></thead>
          <tbody id="renBody"><tr><td colspan="4" style="color:var(--muted); text-align:center; padding:24px;">Responda &agrave;s perguntas acima para ver a pr&eacute;via.</td></tr></tbody>
        </table>
      </div>
    </section>

    <!-- PAINEL 2: PLANILHA x PASTAS -->
    <section id="panel-excel" class="panel">
      <div class="panel-header">
        <div>
          <h2>2. Conferir Caixas / Pastas &times; Planilha Excel</h2>
          <p>L&ecirc; <code>.xlsx</code> e <code>.csv</code> direto da mem&oacute;ria (mesmo com o Excel aberto) e cruza com os nomes das pastas no disco.</p>
        </div>
      </div>
      <div class="card">
        <div class="row">
          <div class="field">
            <label>Planilha (.xlsx ou .csv)</label>
            <input id="exFile" type="text" placeholder="Selecione a planilha..." />
          </div>
          <button id="btnExPickFile">Escolher Planilha</button>
        </div>
        <div class="row">
          <div class="field">
            <label>Aba da Planilha</label>
            <select id="exSheet"></select>
          </div>
          <div class="field">
            <label>Coluna com os Nomes das Caixas / Pastas</label>
            <select id="exCol"></select>
          </div>
          <label style="display:flex; align-items:center; gap:6px; padding-bottom:8px; color:var(--text);">
            <input id="exSkipHeader" type="checkbox" checked /> Ignorar 1&ordf; linha (cabe&ccedil;alho)
          </label>
        </div>
        <div class="row">
          <div class="field">
            <label>Pasta Raiz para Conferir</label>
            <input id="exDir" type="text" placeholder="Cole o caminho ou clique em Escolher..." />
          </div>
          <button id="btnExPickDir">Escolher Pasta</button>
          <label style="display:flex; align-items:center; gap:6px; padding-bottom:8px; color:var(--text);">
            <input id="exRecursive" type="checkbox" /> Incluir subpastas
          </label>
          <button id="btnExRun" class="btn-cyan">Conferir Agora</button>
          <button id="btnExExport" disabled>Exportar CSV</button>
        </div>
      </div>
      <div class="stats">
        <div class="stat"><div class="l">Na Planilha</div><div class="v" id="exStPlan">0</div></div>
        <div class="stat"><div class="l">Bateram 100%</div><div class="v" style="color:var(--ok)" id="exStOk">0</div></div>
        <div class="stat"><div class="l">Faltando na Pasta</div><div class="v" style="color:var(--danger)" id="exStMiss">0</div></div>
        <div class="stat"><div class="l">Sobrando / Diferente</div><div class="v" style="color:var(--warn)" id="exStExtra">0</div></div>
      </div>
      <div class="tabs">
        <button class="tab active" data-extab="diff">Apenas Diverg&ecirc;ncias</button>
        <button class="tab" data-extab="missing">Faltando na Pasta</button>
        <button class="tab" data-extab="extra">Sobrando na Pasta</button>
        <button class="tab" data-extab="ok">Bateram 100%</button>
      </div>
      <div class="table-wrap">
        <table>
          <thead><tr><th>Nome</th><th>Situa&ccedil;&atilde;o</th><th>Sugest&atilde;o / Caminho</th></tr></thead>
          <tbody id="exBody"><tr><td colspan="3" style="color:var(--muted); text-align:center; padding:24px;">Nenhuma confer&ecirc;ncia executada ainda.</td></tr></tbody>
        </table>
      </div>
    </section>

    <!-- PAINEL 3: RESGATE KODAK (TIFF -> JPG) -->
    <section id="panel-tiff" class="panel">
      <div class="panel-header">
        <div>
          <h2>3. Resgate Kodak (TIFF &rarr; JPG + Compressor)</h2>
          <p>Funciona em pastas locais e servidores/HDs compartilhados (<code>\\servidor\...</code>). Sem pasta tempor&aacute;ria e com suporte a TIFF multip&aacute;gina.</p>
        </div>
      </div>
      <div class="card">
        <div class="row">
          <div class="field">
            <label>Pasta com os arquivos .TIF / .TIFF (local ou rede)</label>
            <input id="tifSrc" type="text" placeholder="Ex: \\servidor\digitalizacao\lote ou C:\..." />
          </div>
          <button id="btnTifPickSrc">Escolher Origem</button>
        </div>
        <div class="row">
          <div class="field">
            <label>Pasta de Destino dos JPG (vazio = cria subpasta \jpg na origem)</label>
            <input id="tifDst" type="text" placeholder="Opcional: pasta local se a rede estiver lenta" />
          </div>
          <button id="btnTifPickDst">Escolher Destino</button>
        </div>
        <div class="row">
          <div class="field field-sm"><label>Limite (KB)</label><input id="tifLimit" type="number" value="999" min="50" /></div>
          <div class="field field-sm"><label>Qualidade Re-encode</label><input id="tifQual" type="number" value="80" min="20" max="100" /></div>
          <div class="field field-sm"><label>Largura M&aacute;x (0=orig)</label><input id="tifMaxW" type="number" value="0" min="0" /></div>
          <div class="field field-sm"><label>Threads (Rede: 3-4)</label><input id="tifThreads" type="number" value="4" min="1" max="10" /></div>
          <button id="btnTifCheck" class="btn-cyan">Verificar Arquivos</button>
          <button id="btnTifStart" class="btn-ok" style="display:none;">Sim, Converter Agora</button>
          <button id="btnTifStop" class="btn-danger" disabled>Parar</button>
        </div>

        <!-- Resumo dinamico e confirmacao antes de converter -->
        <div id="tifConfirmBox" style="display:none; padding:12px 14px; border:1px solid var(--border-strong); border-radius:8px; background:rgba(245,158,11,0.08);">
          <div id="tifSummaryInfo" style="font-size:0.87rem; line-height:1.55;"></div>
          <div class="row" style="margin-top:10px; align-items:center;">
            <strong style="color:var(--gold-bright); font-size:0.88rem;">Tem certeza que deseja iniciar a convers&atilde;o agora?</strong>
            <button id="btnTifConfirmYes" class="btn-ok">Sim, Converter Agora</button>
            <button id="btnTifConfirmNo" class="btn-warn">Cancelar</button>
          </div>
        </div>

        <!-- Relatorio dinamico durante o processo -->
        <div class="stats" id="tifStats">
          <div class="stat"><div class="l">Progresso</div><div class="v" id="tifStProg">0 / 0</div></div>
          <div class="stat"><div class="l">JPGs Gerados</div><div class="v" style="color:var(--ok)" id="tifStConv">0</div></div>
          <div class="stat"><div class="l">Re-encodes (&lt; KB)</div><div class="v" style="color:var(--gold-bright)" id="tifStReenc">0</div></div>
          <div class="stat"><div class="l">Erros</div><div class="v" style="color:var(--danger)" id="tifStErr">0</div></div>
        </div>

        <div class="progress-bg"><div id="tifBar" class="progress-fill"></div></div>
        <div id="tifStatus" style="font-size:0.84rem; color:var(--gold-bright);">Selecione ou informe uma pasta para conferir os arquivos TIFF.</div>
      </div>
      <div id="tifLogs" class="log-box">Relat&oacute;rio da convers&atilde;o aparecer&aacute; aqui em tempo real...</div>
    </section>

    <!-- PAINEL 4: DETECTOR DE JPG CORROMPIDO -->
    <section id="panel-corrupt" class="panel">
      <div class="panel-header">
        <div>
          <h2>4. Detector de JPG Corrompido</h2>
          <p>Varre a pasta e subpastas testando tamanho, cabe&ccedil;alho, marcador final e decodifica&ccedil;&atilde;o real de pixels.</p>
        </div>
      </div>
      <div class="card">
        <div class="row">
          <div class="field">
            <label>Pasta para Verificar (local ou rede)</label>
            <input id="corDir" type="text" placeholder="Cole o caminho ou clique em Escolher..." />
          </div>
          <button id="btnCorPick">Escolher Pasta</button>
          <div class="field field-sm"><label>Threads</label><input id="corThreads" type="number" value="6" min="1" max="12" /></div>
          <button id="btnCorStart" class="btn-cyan">Verificar JPGs</button>
          <button id="btnCorStop" class="btn-danger" disabled>Parar</button>
          <button id="btnCorExport" disabled>Exportar CSV</button>
        </div>
        <div class="progress-bg"><div id="corBar" class="progress-fill"></div></div>
        <div id="corStatus" style="font-size:0.84rem; color:var(--gold-bright);">Pronto.</div>
      </div>
      <div class="table-wrap">
        <table>
          <thead><tr><th>Arquivo (Caminho Relativo)</th><th>Tamanho</th><th>Motivo</th></tr></thead>
          <tbody id="corBody"><tr><td colspan="3" style="color:var(--muted); text-align:center; padding:24px;">Nenhuma verifica&ccedil;&atilde;o executada ainda.</td></tr></tbody>
        </table>
      </div>
    </section>
	<!-- PAINEL 5: CONFERENTE DE DOCS (v7.1 + MLP) -->
    <section id="panel-conferente" class="panel">
      <div class="panel-header">
        <div>
          <h2>5. Conferente de Documentos (OCR + MLP)</h2>
          <p>Detecta folhas viradas, riscos de scanner e p&aacute;ginas em branco com aprendizado local (<code>cerebro_v7.json</code>). O holograma pausa automaticamente durante o OCR.</p>
        </div>
        <div class="row">
          <span id="cfOcrPill" class="cf-pill ok">Verificando OCR...</span>
          <span id="cfBrainPill" class="cf-pill">MLP: 0 li&ccedil;&otilde;es</span>
        </div>
      </div>

      <div class="row">
        <button id="cfBtnPick" class="btn-cyan">1. Escolher Pasta</button>
        <button id="cfBtnStart" class="btn-ok" disabled>2. Iniciar Confer&ecirc;ncia</button>
        <button id="cfBtnStop" class="btn-danger" disabled>Parar</button>
        <button id="cfBtnTeach" class="btn-warn">Ensinar Erro que Escapou</button>
        <button id="cfBtnExport" disabled>Exportar CSV</button>
      </div>

      <div class="cf-grid">
        <div class="card">
          <div class="row" style="justify-content:space-between; align-items:center;">
            <strong style="font-size:0.84rem; color:var(--gold-bright);">Rela&ccedil;&atilde;o &amp; Caixas</strong>
            <span id="cfCaixasToggle" style="display:none;">
              <button id="cfBtnAll" style="padding:3px 8px; font-size:0.74rem;">Todas</button>
              <button id="cfBtnNone" style="padding:3px 8px; font-size:0.74rem;">Nenhuma</button>
            </span>
          </div>
          <div id="cfRelacaoPath" style="font-size:0.8rem; color:#fde68a; word-break:break-all;">Nenhuma pasta selecionada.</div>
          <div id="cfCaixasList" class="cf-caixas">
            <span style="color:var(--muted); font-size:0.8rem; grid-column:1/-1;">Clique em "1. Escolher Pasta" ou pe&ccedil;a no chat.</span>
          </div>
        </div>

        <div class="card">
          <strong style="font-size:0.84rem; color:var(--gold-bright);">Calibragem &amp; Rede Neural</strong>
          <div class="cf-controls">
            <div class="cf-ctrl">
              <label><span><input type="checkbox" id="cfChkOrient" checked /> Detectar Virados</span></label>
              <label><span><input type="checkbox" id="cfChkHand" checked /> Manuscritos Virados</span></label>
              <label><span><input type="checkbox" id="cfChkBrain" checked /> Usar Rede Neural MLP</span></label>
              <label><span><input type="checkbox" id="cfChkAuto" /> Girar e Salvar Auto</span></label>
              <label><span>Threads CPU</span><strong id="cfValThreads">6</strong></label>
              <input type="range" id="cfRngThreads" min="1" max="12" value="6" />
            </div>
            <div class="cf-ctrl">
              <label><span>Altura Risco</span><strong id="cfValStreakH">55%</strong></label>
              <input type="range" id="cfRngStreakH" min="35" max="90" value="55" />
              <label><span>Contraste Risco</span><strong id="cfValStreakC">12</strong></label>
              <input type="range" id="cfRngStreakC" min="6" max="40" value="12" />
              <label><span><input type="checkbox" id="cfChkHoriz" /> Riscos Horizontais</span></label>
              <label><span>Limite Branco</span><strong id="cfValBlank">0.05%</strong></label>
              <input type="range" id="cfRngBlank" min="0.01" max="0.50" step="0.01" value="0.05" />
              <small>Modal: [F] Tela Cheia | [Espa&ccedil;o] FP | [Enter] OK | [Z] Desfazer | [A/D/W] Girar</small>
            </div>
          </div>
        </div>
      </div>

      <div class="cf-stats5">
        <div class="stat"><div class="l">Mapeado</div><div class="v" id="cfStTotal">0</div></div>
        <div class="stat"><div class="l">Verificados</div><div class="v" style="color:var(--ok)" id="cfStDone">0</div></div>
        <div class="stat"><div class="l">Virados</div><div class="v" style="color:#d8b4fe" id="cfStVir">0</div></div>
        <div class="stat"><div class="l">Com Risco</div><div class="v" style="color:var(--danger)" id="cfStRis">0</div></div>
        <div class="stat"><div class="l">Em Branco</div><div class="v" style="color:var(--warn)" id="cfStBra">0</div></div>
      </div>

      <div class="card" id="cfProgWrap" style="display:none;">
        <div class="row" style="justify-content:space-between; font-size:0.82rem; color:var(--muted);">
          <span id="cfProgTxt">Preparando...</span>
          <strong id="cfProgPct" style="color:var(--gold-bright);">0%</strong>
        </div>
        <div class="progress-bg"><div id="cfProgFill" class="progress-fill"></div></div>
        <div class="row" style="justify-content:space-between; font-size:0.8rem; color:var(--muted);">
          <span>Restante: <strong id="cfEtaRem" style="color:var(--gold-bright);">--:--</strong></span>
          <span>Velocidade: <strong id="cfEtaSpd">0,0 docs/s</strong></span>
          <span>Decorrido: <strong id="cfEtaElap">00:00</strong></span>
        </div>
      </div>

      <div class="tabs">
        <button class="tab active" data-cftab="all">Todos (<span id="cfCntAll">0</span>)</button>
        <button class="tab" data-cftab="virado">Virados (<span id="cfCntVir">0</span>)</button>
        <button class="tab" data-cftab="risco">Com Risco (<span id="cfCntRis">0</span>)</button>
        <button class="tab" data-cftab="branco">Em Branco (<span id="cfCntBra">0</span>)</button>
      </div>
      <div class="table-wrap">
        <table>
          <thead><tr><th>Caixa</th><th>Pasta</th><th>Arquivo</th><th>Ocorr&ecirc;ncia</th><th>Detalhes</th><th>A&ccedil;&atilde;o</th></tr></thead>
          <tbody id="cfBody"><tr><td colspan="6" style="color:var(--muted); text-align:center; padding:24px;">Nenhum alerta registrado ainda.</td></tr></tbody>
        </table>
      </div>
    </section>
  </main>

  <!-- Modal Visualizador do Conferente (Tela Cheia + Desfazer) -->
  <div id="cfModalBg" class="cf-modal-bg">
    <div id="cfModalBox" class="cf-modal">
      <div class="cf-m-head">
        <div class="cf-m-info">
          <div class="cf-m-title"><strong id="cfMTitle">Arquivo</strong><span id="cfMSub" class="cf-m-sub"></span></div>
          <div id="cfMReason" class="cf-m-reason"></div>
        </div>
        <div class="cf-m-bar">
          <div class="cf-zoom">
            <button id="cfZOut">&minus;</button><span id="cfZLbl" style="font-size:0.76rem; min-width:38px; text-align:center; color:var(--gold-bright);">100%</span>
            <button id="cfZIn">+</button><button id="cfZFit">Ajustar</button>
          </div>
          <button id="cfBtnGuide" style="display:none;">Ocultar Guia</button>
          <button id="cfBtnFs">Tela Cheia (F)</button>
          <button id="cfBtnClose">Fechar</button>
        </div>
      </div>
      <div class="cf-m-body" id="cfMBody">
        <div class="cf-stage"><img id="cfMImg" alt="Documento" /><div id="cfMGuide" style="display:none;"></div></div>
      </div>
      <div class="cf-m-foot">
        <div class="cf-m-bar">
          <button id="cfBtnPrev">&lsaquo; Anterior</button>
          <button id="cfBtnNext">Pr&oacute;ximo &rsaquo;</button>
          <button id="cfRotL">90&deg; Esq (A)</button>
          <button id="cfRotR">90&deg; Dir (D)</button>
          <button id="cfRot180">180&deg; (W)</button>
        </div>
        <div class="cf-m-bar">
          <span id="cfMStatus" style="font-size:0.78rem; color:#6ee7b7;"></span>
          <button id="cfBtnUndo" disabled>Desfazer (Z)</button>
          <button id="cfBtnFP" class="btn-warn">Falso Positivo (Espa&ccedil;o)</button>
          <button id="cfBtnTP" class="btn-ok">Confirmar (Enter)</button>
        </div>
      </div>
    </div>
  </div>

  <!-- Modal Ensinar Erro que Escapou -->
  <div id="cfTeachBg" class="cf-modal-bg">
    <div class="cf-modal cf-modal-sm">
      <h3 style="color:var(--gold-bright);">Ensinar Erro que Escapou</h3>
      <p style="font-size:0.82rem; color:var(--muted);">Extrai apenas a assinatura visual an&ocirc;nima e treina a MLP na hora.</p>
      <button id="cfTeachVir" class="btn-cyan">Escolher JPG Virado que Escapou</button>
      <button id="cfTeachRis" class="btn-danger">Escolher JPG com Risco que Escapou</button>
      <div id="cfTeachSt" style="font-size:0.82rem; color:#6ee7b7; min-height:18px;"></div>
      <div style="display:flex; justify-content:flex-end;"><button id="cfTeachClose">Fechar</button></div>
    </div>
  </div>



  <script>
    // =========================================================================
    // MOTOR HOLOGRAFICO 3D J.A.R.V.I.S. - WEBGL PURO + BLOOM CINEMATOGRAFICO
    // (100% OFFLINE, ZERO BIBLIOTECAS EXTERNAS, FALLBACK 2D AUTOMATICO)
    // =========================================================================
    const JarvisHolo = (() => {
      const canvas = document.getElementById('jarvisCanvas');
      let W = 0, H = 0, dpr = 1;
      let mouseX = 0, mouseY = 0;
      let energy = 0, targetEnergy = 0, t = 0;

      const gl = canvas.getContext('webgl', { alpha: false, antialias: true, powerPreference: 'high-performance' });
      if (!gl) {
        // Fallback minimalista caso WebGL esteja desabilitado na maquina
        const ctx = canvas.getContext('2d');
        function rs2d() { W = canvas.width = window.innerWidth; H = canvas.height = window.innerHeight; }
        window.addEventListener('resize', rs2d); rs2d();
        function f2d() {
          t += 0.015; energy += (targetEnergy - energy) * 0.06; targetEnergy *= 0.985;
          ctx.fillStyle = '#000'; ctx.fillRect(0, 0, W, H);
          const r = Math.min(W, H) * 0.35;
          const g = ctx.createRadialGradient(W * 0.5, H * 0.5, 4, W * 0.5, H * 0.5, r);
          g.addColorStop(0, 'rgba(255,250,220,0.55)'); g.addColorStop(0.35, 'rgba(245,158,11,0.22)'); g.addColorStop(1, 'rgba(0,0,0,0)');
          ctx.fillStyle = g; ctx.beginPath(); ctx.arc(W * 0.5, H * 0.5, r, 0, Math.PI * 2); ctx.fill();
          requestAnimationFrame(f2d);
        }
        requestAnimationFrame(f2d);
        return {
          pulse(level = 0.85, label = 'PROCESSANDO') {
            targetEnergy = Math.min(1.3, Math.max(targetEnergy, level));
            const el = document.getElementById('coreStateTxt');
            if (el) { el.textContent = label; clearTimeout(el._tm); el._tm = setTimeout(() => { el.textContent = 'STANDBY'; }, 2400); }
          }
        };
      }

      // PRNG deterministico para geometria holografica complexa e reproduzivel
      let seed = 9187;
      function rnd() { seed = (seed * 16807) % 2147483647; return (seed - 1) / 2147483646; }
      function rotPt(x, y, z, ax, ay, az) {
        let ca = Math.cos(ax), sa = Math.sin(ax);
        let y1 = y * ca - z * sa, z1 = y * sa + z * ca;
        let cb = Math.cos(ay), sb = Math.sin(ay);
        let x2 = x * cb + z1 * sb, z2 = -x * sb + z1 * cb;
        let cc = Math.cos(az), sc = Math.sin(az);
        return [x2 * cc - y1 * sc, x2 * sc + y1 * cc, z2];
      }

      // Compilacao de shaders WebGL
      function compileShader(type, src) {
        const s = gl.createShader(type);
        gl.shaderSource(s, src);
        gl.compileShader(s);
        return s;
      }
      function createProg(vs, fs) {
        const p = gl.createProgram();
        gl.attachShader(p, compileShader(gl.VERTEX_SHADER, vs));
        gl.attachShader(p, compileShader(gl.FRAGMENT_SHADER, fs));
        gl.linkProgram(p);
        return p;
      }

      // Shader 3D para linhas e particulas holograficas (rotacao por camada na GPU)
      const vs3D = `
        attribute vec3 aPos;
        attribute vec4 aMeta; // x=speed, y=heat(0..1), z=alpha, w=size/phase
        uniform float uTime;
        uniform float uEnergy;
        uniform vec2 uRot;
        uniform vec2 uAspect;
        uniform float uPointMode;
        uniform float uDpr;
        varying float vHeat;
        varying float vAlpha;
        varying float vDepth;
        void main() {
          float sp = aMeta.x;
          float ang = uTime * sp * (1.0 + uEnergy * 1.45);
          float c = cos(ang), s = sin(ang);
          // Rotacao individual da camada no plano XY + leve precessao
          vec3 p = vec3(aPos.x * c - aPos.y * s, aPos.x * s + aPos.y * c, aPos.z);
          float breathe = 1.0 + sin(uTime * 1.8 + length(p) * 3.0) * 0.015 + uEnergy * 0.055;
          p *= breathe;

          // Rotacao global 3D + paralaxe do mouse
          float cy = cos(uRot.x), sy = sin(uRot.x);
          vec3 p1 = vec3(p.x * cy - p.z * sy, p.y, p.x * sy + p.z * cy);
          float cx = cos(uRot.y), sx = sin(uRot.y);
          vec3 p2 = vec3(p1.x, p1.y * cx - p1.z * sx, p1.y * sx + p1.z * cx);

          float fov = 3.15;
          float zPersp = fov + p2.z;
          float scale = fov / max(0.6, zPersp);
          vec2 clip = p2.xy * scale * uAspect;
          gl_Position = vec4(clip, p2.z * 0.1, 1.0);

          float depthFade = clamp((1.65 - p2.z) * 0.52, 0.14, 1.25);
          float flick = 0.78 + 0.22 * sin(uTime * 4.2 + aMeta.w * 6.2831);
          vHeat = clamp(aMeta.y + uEnergy * 0.28, 0.0, 1.0);
          vAlpha = aMeta.z * depthFade * flick * (0.85 + uEnergy * 0.55);
          vDepth = scale;

          if (uPointMode > 0.5) {
            gl_PointSize = clamp(aMeta.w * scale * uDpr * (0.95 + uEnergy * 0.45), 1.2, 26.0);
          }
        }
      `;

      const fsLine = `
        precision mediump float;
        varying float vHeat;
        varying float vAlpha;
        void main() {
          vec3 copper = vec3(0.82, 0.28, 0.03);
          vec3 gold   = vec3(1.00, 0.68, 0.12);
          vec3 hot    = vec3(1.00, 0.96, 0.78);
          vec3 col = mix(copper, gold, smoothstep(0.0, 0.55, vHeat));
          col = mix(col, hot, smoothstep(0.55, 1.0, vHeat));
          gl_FragColor = vec4(col * vAlpha, 1.0);
        }
      `;

      const fsPoint = `
        precision mediump float;
        varying float vHeat;
        varying float vAlpha;
        void main() {
          vec2 d = gl_PointCoord - 0.5;
          float r2 = dot(d, d);
          if (r2 > 0.25) discard;
          float core = exp(-r2 * 28.0);
          float halo = exp(-r2 * 7.5) * 0.48;
          float lum = (core + halo) * vAlpha;
          vec3 copper = vec3(0.88, 0.34, 0.04);
          vec3 gold   = vec3(1.00, 0.74, 0.16);
          vec3 hot    = vec3(1.00, 0.98, 0.86);
          vec3 col = mix(copper, gold, smoothstep(0.0, 0.5, vHeat));
          col = mix(col, hot, smoothstep(0.45, 1.0, vHeat + core * 0.35));
          gl_FragColor = vec4(col * lum, 1.0);
        }
      `;

      // Shaders de post-processamento (Bloom Gaussiano 2 passadas + Tone Mapping)
      const vsQuad = `
        attribute vec2 aPos;
        varying vec2 vUv;
        void main() { vUv = aPos * 0.5 + 0.5; gl_Position = vec4(aPos, 0.0, 1.0); }
      `;
      const fsBlur = `
        precision mediump float;
        uniform sampler2D uTex;
        uniform vec2 uStep;
        varying vec2 vUv;
        void main() {
          vec3 sum = texture2D(uTex, vUv).rgb * 0.227027;
          sum += texture2D(uTex, vUv + uStep * 1.3846).rgb * 0.316216;
          sum += texture2D(uTex, vUv - uStep * 1.3846).rgb * 0.316216;
          sum += texture2D(uTex, vUv + uStep * 3.2307).rgb * 0.070270;
          sum += texture2D(uTex, vUv - uStep * 3.2307).rgb * 0.070270;
          gl_FragColor = vec4(sum, 1.0);
        }
      `;
      const fsComposite = `
        precision mediump float;
        uniform sampler2D uScene;
        uniform sampler2D uBloom;
        uniform vec2 uAspect;
        uniform float uEnergy;
        varying vec2 vUv;
        void main() {
          vec3 sharp = texture2D(uScene, vUv).rgb;
          vec3 bloom = texture2D(uBloom, vUv).rgb;
          // Brilho volumetrico sutil no centro do holograma
          vec2 p = (vUv - 0.5) / uAspect;
          float dist = length(p);
          vec3 halo = vec3(1.0, 0.62, 0.14) * exp(-dist * dist * 5.2) * (0.22 + uEnergy * 0.16);
          halo += vec3(1.0, 0.94, 0.72) * exp(-dist * dist * 42.0) * (0.35 + uEnergy * 0.22);

          vec3 hdr = sharp * 1.15 + bloom * (1.35 + uEnergy * 0.35) + halo;
          // Tone mapping cinematografico (alta densidade vira branco-ouro incandescente)
          vec3 mapped = vec3(1.0) - exp(-hdr * 1.35);
          mapped = pow(mapped, vec3(0.95));
          gl_FragColor = vec4(mapped, 1.0);
        }
      `;

      const progLine = createProg(vs3D, fsLine);
      const progPoint = createProg(vs3D, fsPoint);
      const progBlur = createProg(vsQuad, fsBlur);
      const progComp = createProg(vsQuad, fsComposite);

      // =====================================================================
      // CONSTRUCAO DA GEOMETRIA HOLOGRAFICA ULTRA-DENSA (ERA DE ULTRON)
      // =====================================================================
      const lineData = [];
      const pointData = [];
      function pushSeg(p0, p1, speed, heat, alpha, phase) {
        lineData.push(p0[0], p0[1], p0[2], speed, heat, alpha, phase);
        lineData.push(p1[0], p1[1], p1[2], speed, heat, alpha, phase);
      }
      function pushPt(p, speed, heat, alpha, size) {
        pointData.push(p[0], p[1], p[2], speed, heat, alpha, size);
      }

      // 1) Nucleo interno incandescente (vortice denso de micro-aneis)
      for (let i = 0; i < 22; i++) {
        const r = 0.055 + (i / 22) * 0.19;
        const ax = (rnd() - 0.5) * 2.4, ay = (rnd() - 0.5) * 2.4, az = rnd() * 6.28;
        const sp = (i % 2 === 0 ? 1 : -1) * (0.55 + rnd() * 0.95);
        const start = rnd() * 6.28, span = 2.6 + rnd() * 3.4;
        const segs = 30;
        const heat = 0.78 + rnd() * 0.22;
        const alpha = 0.16 + rnd() * 0.16;
        const ph = rnd();
        let prev = null;
        for (let k = 0; k <= segs; k++) {
          const a = start + (k / segs) * span;
          const pt = rotPt(Math.cos(a) * r, Math.sin(a) * r, 0, ax, ay, az);
          if (prev) pushSeg(prev, pt, sp, heat, alpha, ph);
          prev = pt;
        }
      }

      // 2) Grandes bandas/cascas de dados (feitas de dezenas de micro-linhas paralelas + ticks)
      // Reproduz o visual arquitetonico de "trilhos de luz" das fotos sem blocos chapados
      const majorBands = [
        // Grande arco externo quase frontal (assinatura da foto 4 e foto 1)
        { rIn: 0.92, rOut: 1.12, start: -2.50, span: 4.85, rings: 15, ticks: 58, ax: 0.16, ay: -0.22, az: 0.08, sp:  0.09, alpha: 0.16 },
        // Segundo arco largo complementar inclinado
        { rIn: 0.84, rOut: 1.02, start:  0.30, span: 3.70, rings: 12, ticks: 42, ax: -0.35, ay: 0.30, az: 0.40, sp: -0.12, alpha: 0.14 },
        // Casca externa superior/explodida com projeccoes
        { rIn: 1.02, rOut: 1.20, start: -2.10, span: 2.60, rings: 10, ticks: 36, ax: 0.42, ay: 0.18, az: -0.25, sp:  0.14, alpha: 0.13 },
        // Casca intermediaria densa (camada de processamento)
        { rIn: 0.56, rOut: 0.74, start: -1.40, span: 4.90, rings: 12, ticks: 40, ax: -0.58, ay: -0.45, az: 0.20, sp:  0.20, alpha: 0.15 },
        // Casca interna media quase perpendicular
        { rIn: 0.36, rOut: 0.50, start:  0.80, span: 5.10, rings: 10, ticks: 30, ax: 0.78, ay: -0.62, az: -0.50, sp: -0.26, alpha: 0.17 },
        // Anel orbital cruzado de profundidade
        { rIn: 0.72, rOut: 0.88, start: -0.50, span: 4.20, rings: 9,  ticks: 32, ax: 1.05, ay: 0.55, az: 0.30, sp:  0.17, alpha: 0.12 }
      ];

      for (let b = 0; b < majorBands.length; b++) {
        const bd = majorBands[b];
        for (let rIdx = 0; rIdx < bd.rings; rIdx++) {
          const frac = bd.rings === 1 ? 0.5 : rIdx / (bd.rings - 1);
          const rr = bd.rIn + (bd.rOut - bd.rIn) * frac + (rnd() - 0.5) * 0.008;
          const isEdge = (rIdx === 0 || rIdx === bd.rings - 1 || rIdx === Math.floor(bd.rings * 0.5));
          // Sub-fragmentos com pequenas lacunas organicas ao longo do arco
          let curA = bd.start + rnd() * 0.08;
          const endA = bd.start + bd.span;
          while (curA < endA) {
            const subSpan = isEdge ? (0.55 + rnd() * 1.1) : (0.18 + rnd() * 0.75);
            const aEnd = Math.min(endA, curA + subSpan);
            const segs = Math.max(4, Math.floor((aEnd - curA) * 18));
            const heat = isEdge ? (0.68 + rnd() * 0.30) : (0.28 + rnd() * 0.45);
            const al = bd.alpha * (isEdge ? 1.55 : (0.55 + rnd() * 0.75));
            const ph = rnd();
            let prev = null;
            for (let k = 0; k <= segs; k++) {
              const a = curA + (k / segs) * (aEnd - curA);
              const pt = rotPt(Math.cos(a) * rr, Math.sin(a) * rr, 0, bd.ax, bd.ay, bd.az);
              if (prev) pushSeg(prev, pt, bd.sp, heat, al, ph);
              if (rnd() < 0.14) pushPt(pt, bd.sp, heat + 0.15, al * 1.8, 2.2 + rnd() * 4.5);
              prev = pt;
            }
            curA = aEnd + (isEdge ? 0.02 + rnd() * 0.06 : 0.05 + rnd() * 0.22);
          }
        }
        // Micro-divisorias radiais e projecoes externas (ticks de dados)
        for (let d = 0; d <= bd.ticks; d++) {
          const a = bd.start + (d / bd.ticks) * bd.span;
          const protrude = (d % 4 === 0) ? (0.04 + rnd() * 0.11) : 0.0;
          const p0 = rotPt(Math.cos(a) * bd.rIn, Math.sin(a) * bd.rIn, 0, bd.ax, bd.ay, bd.az);
          const p1 = rotPt(Math.cos(a) * (bd.rOut + protrude), Math.sin(a) * (bd.rOut + protrude), 0, bd.ax, bd.ay, bd.az);
          const al = bd.alpha * (d % 4 === 0 ? 1.35 : 0.65);
          pushSeg(p0, p1, bd.sp, d % 4 === 0 ? 0.65 : 0.35, al, rnd());
          if (protrude > 0.05) pushPt(p1, bd.sp, 0.82, 0.45, 3.0 + rnd() * 4.0);
        }
      }

      // 3) Setores radiais ("funis/escadas" de telemetria das fotos 1 e 3)
      for (let i = 0; i < 10; i++) {
        const ang = (i / 10) * 6.2831 + (rnd() - 0.5) * 0.25;
        const spread = 0.05 + rnd() * 0.06;
        const rIn = 0.12 + rnd() * 0.06, rOut = 0.98 + rnd() * 0.28;
        const ax = (rnd() - 0.5) * 1.5, ay = (rnd() - 0.5) * 1.5, az = (rnd() - 0.5) * 0.8;
        const sp = (i % 2 === 0 ? 0.08 : -0.09);
        const a1 = ang - spread, a2 = ang + spread;
        const pIn1 = rotPt(Math.cos(a1) * rIn, Math.sin(a1) * rIn, 0, ax, ay, az);
        const pOut1 = rotPt(Math.cos(a1) * rOut, Math.sin(a1) * rOut, 0, ax, ay, az);
        const pIn2 = rotPt(Math.cos(a2) * rIn, Math.sin(a2) * rIn, 0, ax, ay, az);
        const pOut2 = rotPt(Math.cos(a2) * rOut, Math.sin(a2) * rOut, 0, ax, ay, az);
        pushSeg(pIn1, pOut1, sp, 0.62, 0.18, rnd());
        pushSeg(pIn2, pOut2, sp, 0.62, 0.18, rnd());
        // Feixe central interno fino
        const pInC = rotPt(Math.cos(ang) * rIn, Math.sin(ang) * rIn, 0, ax, ay, az);
        const pOutC = rotPt(Math.cos(ang) * rOut, Math.sin(ang) * rOut, 0, ax, ay, az);
        pushSeg(pInC, pOutC, sp, 0.45, 0.10, rnd());
        const rungs = 9 + Math.floor(rnd() * 6);
        for (let r = 1; r <= rungs; r++) {
          const rr = rIn + (rOut - rIn) * (r / rungs);
          const q1 = rotPt(Math.cos(a1) * rr, Math.sin(a1) * rr, 0, ax, ay, az);
          const q2 = rotPt(Math.cos(a2) * rr, Math.sin(a2) * rr, 0, ax, ay, az);
          pushSeg(q1, q2, sp, 0.52, 0.13, rnd());
        }
      }

      // 4) Filamentos neurais fractais / dendritos eletricos dourados (foto 3)
      for (let i = 0; i < 120; i++) {
        let u = rnd() * 2 - 1, th = rnd() * 6.2831;
        let r = 0.12 + rnd() * 0.42;
        const steps = 7 + Math.floor(rnd() * 6);
        const dr = (0.45 + rnd() * 0.55) / steps;
        const sp = (rnd() > 0.5 ? 1 : -1) * (0.12 + rnd() * 0.25);
        const heat = 0.35 + rnd() * 0.55;
        const al = 0.09 + rnd() * 0.14;
        const ph = rnd();
        let prev = null;
        for (let k = 0; k < steps; k++) {
          const sr = Math.sqrt(Math.max(0.01, 1 - u * u));
          const pt = [Math.cos(th) * sr * r, u * r, Math.sin(th) * sr * r];
          if (prev) pushSeg(prev, pt, sp, heat, al, ph);
          if (rnd() < 0.25) pushPt(pt, sp, heat + 0.2, al * 2.2, 2.0 + rnd() * 5.0);
          // Pequena ramificacao lateral (dendrito)
          if (prev && rnd() < 0.35) {
            const br = [pt[0] + (rnd() - 0.5) * 0.14, pt[1] + (rnd() - 0.5) * 0.14, pt[2] + (rnd() - 0.5) * 0.14];
            pushSeg(pt, br, sp, heat + 0.1, al * 0.85, ph);
            pushPt(br, sp, 0.85, 0.35, 2.5 + rnd() * 3.5);
          }
          prev = pt;
          r += dr * (0.7 + rnd() * 0.6);
          th += (rnd() - 0.5) * 0.36;
          u = Math.max(-0.96, Math.min(0.96, u + (rnd() - 0.5) * 0.24));
        }
      }

      // 5) Nuvem volumetrica de 4.200 micro-particulas de luz dourada nas cascas
      const golden = Math.PI * (3 - Math.sqrt(5));
      const NP = 4200;
      for (let i = 0; i < NP; i++) {
        const y = 1 - (i / (NP - 1)) * 2;
        const sr = Math.sqrt(Math.max(0, 1 - y * y));
        const th = golden * i + (rnd() - 0.5) * 0.35;
        const pick = rnd();
        const shell = pick < 0.14 ? (0.06 + rnd() * 0.18)
                    : pick < 0.34 ? (0.32 + rnd() * 0.26)
                    : pick < 0.68 ? (0.64 + rnd() * 0.28)
                    : (0.92 + rnd() * 0.26);
        const pt = [Math.cos(th) * sr * shell, y * shell, Math.sin(th) * sr * shell];
        const sp = (pick < 0.34 ? -1 : 1) * (0.08 + (1.25 - shell) * 0.32);
        const hot = rnd() < 0.18;
        const heat = hot ? (0.78 + rnd() * 0.22) : (0.18 + rnd() * 0.52);
        const alpha = hot ? (0.38 + rnd() * 0.42) : (0.12 + rnd() * 0.26);
        const size = hot ? (4.5 + rnd() * 9.0) : (1.6 + rnd() * 4.2);
        pushPt(pt, sp, heat, alpha, size);
      }

      const lineCount = lineData.length / 7;
      const pointCount = pointData.length / 7;

      const bufLines = gl.createBuffer();
      gl.bindBuffer(gl.ARRAY_BUFFER, bufLines);
      gl.bufferData(gl.ARRAY_BUFFER, new Float32Array(lineData), gl.STATIC_DRAW);

      const bufPoints = gl.createBuffer();
      gl.bindBuffer(gl.ARRAY_BUFFER, bufPoints);
      gl.bufferData(gl.ARRAY_BUFFER, new Float32Array(pointData), gl.STATIC_DRAW);

      const bufQuad = gl.createBuffer();
      gl.bindBuffer(gl.ARRAY_BUFFER, bufQuad);
      gl.bufferData(gl.ARRAY_BUFFER, new Float32Array([-1,-1, 1,-1, -1,1, 1,1]), gl.STATIC_DRAW);

      // Framebuffers para Bloom real (cena + 2 passes de blur em 1/4 da resolucao)
      function makeFBO(w, h) {
        const tex = gl.createTexture();
        gl.bindTexture(gl.TEXTURE_2D, tex);
        gl.texImage2D(gl.TEXTURE_2D, 0, gl.RGBA, w, h, 0, gl.RGBA, gl.UNSIGNED_BYTE, null);
        gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MIN_FILTER, gl.LINEAR);
        gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MAG_FILTER, gl.LINEAR);
        gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_WRAP_S, gl.CLAMP_TO_EDGE);
        gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_WRAP_T, gl.CLAMP_TO_EDGE);
        const fbo = gl.createFramebuffer();
        gl.bindFramebuffer(gl.FRAMEBUFFER, fbo);
        gl.framebufferTexture2D(gl.FRAMEBUFFER, gl.COLOR_ATTACHMENT0, gl.TEXTURE_2D, tex, 0);
        return { fbo, tex, w, h };
      }

      // Cache de locations (evita consultas na GPU a cada frame)
      function cache3D(p) {
        return {
          aPos: gl.getAttribLocation(p, 'aPos'),
          aMeta: gl.getAttribLocation(p, 'aMeta'),
          uTime: gl.getUniformLocation(p, 'uTime'),
          uEnergy: gl.getUniformLocation(p, 'uEnergy'),
          uRot: gl.getUniformLocation(p, 'uRot'),
          uAspect: gl.getUniformLocation(p, 'uAspect'),
          uPointMode: gl.getUniformLocation(p, 'uPointMode'),
          uDpr: gl.getUniformLocation(p, 'uDpr')
        };
      }
      const LLine = cache3D(progLine);
      const LPoint = cache3D(progPoint);
      const LBlur = {
        aPos: gl.getAttribLocation(progBlur, 'aPos'),
        uTex: gl.getUniformLocation(progBlur, 'uTex'),
        uStep: gl.getUniformLocation(progBlur, 'uStep')
      };
      const LComp = {
        aPos: gl.getAttribLocation(progComp, 'aPos'),
        uScene: gl.getUniformLocation(progComp, 'uScene'),
        uBloom: gl.getUniformLocation(progComp, 'uBloom'),
        uAspect: gl.getUniformLocation(progComp, 'uAspect'),
        uEnergy: gl.getUniformLocation(progComp, 'uEnergy')
      };

      // Modo de desempenho (salvo em jarvis.config.json + localStorage): high (59fps), normal (30fps), eco (15fps), off (0fps)
      const VALID_MODES = ['high', 'normal', 'eco', 'off'];
      const srvMode = '__INIT_HOLO_MODE__';
      let holoMode = VALID_MODES.includes(srvMode) ? srvMode : 'normal';
      if (!VALID_MODES.includes(srvMode)) {
        try { const saved = localStorage.getItem('jarvisHoloMode'); if (VALID_MODES.includes(saved)) holoMode = saved; } catch (e) {}
      }
      let lastFrameMs = 0;
	let holoPaused = false;
      let rafId = 0;

      let fboScene = null, fboBlurA = null, fboBlurB = null;
      function resize() {
        dpr = holoMode === 'eco' ? 0.75 : 1.0;
        W = Math.max(2, Math.floor(window.innerWidth * dpr));
        H = Math.max(2, Math.floor(window.innerHeight * dpr));
        canvas.width = W; canvas.height = H;
        if (fboScene) { gl.deleteFramebuffer(fboScene.fbo); gl.deleteTexture(fboScene.tex); }
        if (fboBlurA) { gl.deleteFramebuffer(fboBlurA.fbo); gl.deleteTexture(fboBlurA.tex); }
        if (fboBlurB) { gl.deleteFramebuffer(fboBlurB.fbo); gl.deleteTexture(fboBlurB.tex); }
        const bw = Math.max(2, W >> 2), bh = Math.max(2, H >> 2);
        fboScene = makeFBO(W, H);
        fboBlurA = makeFBO(bw, bh);
        fboBlurB = makeFBO(bw, bh);
        gl.bindFramebuffer(gl.FRAMEBUFFER, null);
      }
      window.addEventListener('resize', resize);
      resize();

      window.addEventListener('mousemove', e => {
        if (holoMode === 'off') return;
        mouseX = (e.clientX / Math.max(1, window.innerWidth) - 0.5) * 0.55;
        mouseY = (e.clientY / Math.max(1, window.innerHeight) - 0.5) * 0.55;
      });

      function bind3D(prog, loc, buf, pointMode, aspect, rotX, rotY) {
        gl.useProgram(prog);
        gl.bindBuffer(gl.ARRAY_BUFFER, buf);
        gl.enableVertexAttribArray(loc.aPos);
        gl.enableVertexAttribArray(loc.aMeta);
        gl.vertexAttribPointer(loc.aPos, 3, gl.FLOAT, false, 28, 0);
        gl.vertexAttribPointer(loc.aMeta, 4, gl.FLOAT, false, 28, 12);
        gl.uniform1f(loc.uTime, t);
        gl.uniform1f(loc.uEnergy, energy);
        gl.uniform2f(loc.uRot, rotY, rotX);
        gl.uniform2f(loc.uAspect, aspect[0], aspect[1]);
        gl.uniform1f(loc.uPointMode, pointMode);
        gl.uniform1f(loc.uDpr, dpr);
      }

      function drawQuad(locPos) {
        gl.bindBuffer(gl.ARRAY_BUFFER, bufQuad);
        gl.enableVertexAttribArray(locPos);
        gl.vertexAttribPointer(locPos, 2, gl.FLOAT, false, 0, 0);
        gl.drawArrays(gl.TRIANGLE_STRIP, 0, 4);
      }

      function updateModeBtn() {
        const b = document.getElementById('btnHoloMode');
        if (!b) return;
        b.textContent = holoMode === 'high'   ? 'Holograma: Fluido (59fps)'
                      : holoMode === 'normal' ? 'Holograma: Normal (30fps)'
                      : holoMode === 'eco'    ? 'Holograma: Eco (15fps)'
                      : 'Holograma: Desligado';
      }

      function applyMode(m) {
        holoMode = m;
        try { localStorage.setItem('jarvisHoloMode', m); } catch (e) {}
        updateModeBtn();
        if (holoMode === 'off') {
          if (rafId) { cancelAnimationFrame(rafId); rafId = 0; }
          gl.bindFramebuffer(gl.FRAMEBUFFER, null);
          gl.viewport(0, 0, W, H);
          gl.clearColor(0, 0, 0, 1);
          gl.clear(gl.COLOR_BUFFER_BIT);
          canvas.style.opacity = '0';
          return;
        }
        canvas.style.opacity = '1';
        resize();
        lastFrameMs = 0;
        if (!rafId) rafId = requestAnimationFrame(frame);
      }

      const btnMode = document.getElementById('btnHoloMode');
      if (btnMode) {
        btnMode.addEventListener('click', () => {
          const order = ['normal', 'high', 'eco', 'off'];
          const next = order[(order.indexOf(holoMode) + 1) % order.length];
          applyMode(next);
          fetch('/api/prefs', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json', 'X-Auth-Token': '__SESSION_TOKEN__' },
            body: JSON.stringify({ holoMode: next })
          }).catch(() => {});
        });
      }
      document.addEventListener('visibilitychange', () => {
        if (!document.hidden && holoMode !== 'off' && !rafId) {
          lastFrameMs = 0;
          rafId = requestAnimationFrame(frame);
        }
      });

      function frame(now) {
        rafId = 0;
        if (holoMode === 'off' || document.hidden || holoPaused) return;
        rafId = requestAnimationFrame(frame);

        const minMs = holoMode === 'high' ? 16.9 : (holoMode === 'eco' ? 66 : 33); // 59fps, 30fps ou 15fps
        if (now && lastFrameMs && (now - lastFrameMs) < minMs) return;
        const dt = lastFrameMs ? Math.min(0.1, (now - lastFrameMs) / 1000) : 0.033;
        lastFrameMs = now || (lastFrameMs + minMs);

        t += dt * 0.72;
        energy += (targetEnergy - energy) * Math.min(1, dt * 3.6);
        targetEnergy *= Math.pow(0.985, dt * 60);

        const scaleR = 0.72;
        const aspect = W >= H ? [scaleR * (H / W), scaleR] : [scaleR, scaleR * (W / H)];
        const rotY = t * (0.14 + energy * 0.25) + mouseX;
        const rotX = Math.sin(t * 0.22) * 0.22 + mouseY;

        // Pass 1: Cena 3D aditiva no fboScene
        gl.bindFramebuffer(gl.FRAMEBUFFER, fboScene.fbo);
        gl.viewport(0, 0, fboScene.w, fboScene.h);
        gl.clearColor(0, 0, 0, 1);
        gl.clear(gl.COLOR_BUFFER_BIT);
        gl.enable(gl.BLEND);
        gl.blendFunc(gl.ONE, gl.ONE);

        bind3D(progLine, LLine, bufLines, 0.0, aspect, rotX, rotY);
        gl.drawArrays(gl.LINES, 0, lineCount);

        bind3D(progPoint, LPoint, bufPoints, 1.0, aspect, rotX, rotY);
        gl.drawArrays(gl.POINTS, 0, holoMode === 'eco' ? (pointCount >> 1) : pointCount);

        // Pass 2: Blur horizontal (Bloom)
        gl.disable(gl.BLEND);
        gl.bindFramebuffer(gl.FRAMEBUFFER, fboBlurA.fbo);
        gl.viewport(0, 0, fboBlurA.w, fboBlurA.h);
        gl.useProgram(progBlur);
        gl.activeTexture(gl.TEXTURE0);
        gl.bindTexture(gl.TEXTURE_2D, fboScene.tex);
        gl.uniform1i(LBlur.uTex, 0);
        gl.uniform2f(LBlur.uStep, 1.8 / fboBlurA.w, 0.0);
        drawQuad(LBlur.aPos);

        // Pass 3: Blur vertical (Bloom)
        gl.bindFramebuffer(gl.FRAMEBUFFER, fboBlurB.fbo);
        gl.viewport(0, 0, fboBlurB.w, fboBlurB.h);
        gl.bindTexture(gl.TEXTURE_2D, fboBlurA.tex);
        gl.uniform2f(LBlur.uStep, 0.0, 1.8 / fboBlurB.h);
        drawQuad(LBlur.aPos);

        // Pass 4: Composicao final + Tone Mapping na tela
        gl.bindFramebuffer(gl.FRAMEBUFFER, null);
        gl.viewport(0, 0, W, H);
        gl.useProgram(progComp);
        gl.activeTexture(gl.TEXTURE0);
        gl.bindTexture(gl.TEXTURE_2D, fboScene.tex);
        gl.uniform1i(LComp.uScene, 0);
        gl.activeTexture(gl.TEXTURE1);
        gl.bindTexture(gl.TEXTURE_2D, fboBlurB.tex);
        gl.uniform1i(LComp.uBloom, 1);
        gl.uniform2f(LComp.uAspect, aspect[0], aspect[1]);
        gl.uniform1f(LComp.uEnergy, energy);
        drawQuad(LComp.aPos);
      }

      applyMode(holoMode);

      return {
        pulse(level = 0.85, label = 'PROCESSANDO') {
          targetEnergy = Math.min(1.3, Math.max(targetEnergy, level));
          const el = document.getElementById('coreStateTxt');
          if (el) {
            el.textContent = label;
            clearTimeout(el._tm);
            el._tm = setTimeout(() => { el.textContent = 'STANDBY'; }, 2400);
          }
        },
        setPaused(p) {
          holoPaused = !!p;
          if (!holoPaused && holoMode !== 'off' && !rafId) {
            lastFrameMs = 0;
            rafId = requestAnimationFrame(frame);
          }
        }
      };
    })();

    // =========================================================================
    // LOGICA DE COMANDOS & APIs DO J.A.R.V.I.S.
    // =========================================================================
    const TOKEN = '__SESSION_TOKEN__';
    const $ = id => document.getElementById(id);
    const api = (url, opts = {}) => {
      opts.headers = Object.assign({ 'X-Auth-Token': TOKEN }, opts.headers || {});
      return fetch(url, opts).then(r => r.json());
    };

    function setMenu(open) { document.body.classList.toggle('menu-open', open); }
    function showPanel(name) {
      document.querySelectorAll('.nav-btn').forEach(b => b.classList.toggle('active', b.dataset.panel === name));
      document.querySelectorAll('.panel').forEach(p => p.classList.toggle('active', p.id === 'panel-' + name));
      const btn = document.querySelector('.nav-btn[data-panel="' + name + '"]');
      if (btn) $('topbarSub').textContent = btn.textContent;
      setMenu(false);
      JarvisHolo.pulse(0.45, 'NAVEGANDO');
      if (name === 'chat') setTimeout(() => $('chatInput').focus(), 50);
    }
    document.querySelectorAll('.nav-btn').forEach(b => b.addEventListener('click', () => showPanel(b.dataset.panel)));
    $('btnMenu').addEventListener('click', () => setMenu(!document.body.classList.contains('menu-open')));
    $('btnMenuClose').addEventListener('click', () => setMenu(false));
    $('menuOverlay').addEventListener('click', () => setMenu(false));
    document.addEventListener('keydown', e => { if (e.key === 'Escape') setMenu(false); });

    async function pickFolderInto(inputId, title) {
      const r = await api('/api/pick-folder', { method: 'POST', headers: {'Content-Type':'application/json'}, body: JSON.stringify({ title }) });
      if (!r.cancelled && r.path) $(inputId).value = r.path;
      return r.path || '';
    }

    // ==================== CHAT J.A.R.V.I.S. ====================
    function typeHtmlInto(container, html, speedMs, onDone) {
      const temp = document.createElement('div');
      temp.innerHTML = html;
      const cursor = document.createElement('span');
      cursor.className = 'typing-cursor';
      container.appendChild(cursor);

      const queue = [];
      function walk(node, targetParent) {
        for (const child of Array.from(node.childNodes)) {
          if (child.nodeType === Node.TEXT_NODE) {
            if (child.textContent.length > 0) queue.push({ type: 'text', text: child.textContent, parent: targetParent });
          } else if (child.nodeType === Node.ELEMENT_NODE) {
            const clone = document.createElement(child.tagName);
            for (const attr of Array.from(child.attributes)) clone.setAttribute(attr.name, attr.value);
            queue.push({ type: 'el', el: clone, parent: targetParent });
            walk(child, clone);
          }
        }
      }
      walk(temp, container);

      const chatBox = $('chatScroll');
      let qIdx = 0, charIdx = 0, activeText = null;

      function step() {
        try {
          if (qIdx >= queue.length) {
            cursor.remove();
            if (onDone) onDone();
            return;
          }
          const item = queue[qIdx];
          if (item.type === 'el') {
            if (item.parent === container) container.insertBefore(item.el, cursor);
            else item.parent.appendChild(item.el);
            qIdx++;
            step();
            return;
          }
          if (!activeText) {
            activeText = document.createTextNode('');
            if (item.parent === container) container.insertBefore(activeText, cursor);
            else item.parent.appendChild(activeText);
          }
          const chunk = item.text.slice(charIdx, charIdx + 2);
          activeText.textContent += chunk;
          charIdx += chunk.length;
          chatBox.scrollTop = chatBox.scrollHeight;

          if (charIdx >= item.text.length) { activeText = null; charIdx = 0; qIdx++; }
          if (Math.random() < 0.18) JarvisHolo.pulse(0.42, 'RESPONDENDO');
          setTimeout(step, speedMs);
        } catch (err) {
          cursor.remove();
          container.innerHTML = html;
          if (onDone) onDone();
        }
      }
      step();
    }

    // Fila: cada resposta do J.A.R.V.I.S. espera a anterior terminar de ser "gerada"
    let chatQueue = Promise.resolve();
    const scrollChat = () => { const s = $('chatScroll'); s.scrollTop = s.scrollHeight; };

    // Aprendizado local por feedback (Joinha / Negativo) - salva apenas palavras genericas de intencao (sem dados sensiveis)
    const JarvisBrain = (() => {
      const KEY = 'jarvisBrainV1';
      const STOP = new Set(['que','para','pra','com','sem','por','dos','das','nos','nas','uma','uns','umas','esse','essa','este','esta','aqui','ali','quero','preciso','favor','pode','fazer','faca','pasta','pastas','arquivo','arquivos','documento','documentos','jarvis','senhor','meu','minha','seus','suas']);
      let weights = {};
      try { const raw = localStorage.getItem(KEY); if (raw) weights = JSON.parse(raw) || {}; } catch (e) { weights = {}; }
      function save() { try { localStorage.setItem(KEY, JSON.stringify(weights)); } catch (e) {} }
      function tokens(low) {
        // Ignora caminhos, numeros e identificadores com underline (nomes de caixas/clientes)
        const clean = (low || '').replace(/[a-z]:\\[^\s]+|\\\\[^\s]+/gi, ' ');
        return Array.from(new Set(
          clean.split(/[\s.,;!?()\[\]"']+/)
            .filter(w => /^[a-z]{3,18}$/.test(w) && !STOP.has(w))
        ));
      }
      return {
        learn(low, intent, delta) {
          if (!intent) return;
          const toks = tokens(low);
          for (const w of toks) {
            if (!weights[w]) weights[w] = {};
            weights[w][intent] = Math.max(-6, Math.min(12, (weights[w][intent] || 0) + delta));
          }
          save();
        },
        predict(low) {
          const toks = tokens(low);
          const scores = {};
          for (const w of toks) {
            const map = weights[w];
            if (!map) continue;
            for (const k in map) scores[k] = (scores[k] || 0) + map[k];
          }
          let best = '', bestVal = 2;
          for (const k in scores) {
            if (scores[k] > bestVal) { bestVal = scores[k]; best = k; }
          }
          return best;
        }
      };
    })();

    function addChat(who, html, actions = [], meta = null) {
      const box = $('chatBox');
      const welcome = $('chatWelcome');
      if (welcome) welcome.remove();

      const build = () => {
        const div = document.createElement('div');
        div.className = 'msg ' + (who === 'user' ? 'user' : 'jarvis');
        const content = document.createElement('div'); content.className = 'content';
        const bodyDiv = document.createElement('div'); bodyDiv.className = 'body';
        if (who !== 'user') {
          const av = document.createElement('div'); av.className = 'avatar'; av.textContent = 'J';
          div.appendChild(av);
          const whoDiv = document.createElement('div'); whoDiv.className = 'who'; whoDiv.textContent = 'J.A.R.V.I.S.';
          content.appendChild(whoDiv);
        }
        content.appendChild(bodyDiv);
        div.appendChild(content);
        box.appendChild(div);
        const appendActions = () => {
          if (actions.length > 0) {
            const actDiv = document.createElement('div'); actDiv.className = 'msg-actions';
            actions.forEach(a => {
              const b = document.createElement('button'); b.textContent = a.label; b.className = a.cls || '';
              b.addEventListener('click', a.onClick);
              actDiv.appendChild(b);
            });
            content.appendChild(actDiv);
          }
          if (who !== 'user' && meta && meta.userTxt) {
            const fb = document.createElement('div'); fb.className = 'msg-fb';
            const bUp = document.createElement('button'); bUp.className = 'fb-btn'; bUp.innerHTML = '&#128077; Boa resposta'; bUp.title = 'Aprovar resposta (ensina o J.A.R.V.I.S.)';
            const bDn = document.createElement('button'); bDn.className = 'fb-btn'; bDn.innerHTML = '&#128078; Errou'; bDn.title = 'Corrigir resposta (ensina o J.A.R.V.I.S.)';
            const note = document.createElement('span'); note.className = 'fb-note';
            const fixWrap = document.createElement('div'); fixWrap.className = 'msg-actions'; fixWrap.style.display = 'none';

            bUp.addEventListener('click', () => {
              bUp.classList.add('ok'); bDn.classList.remove('bad');
              bUp.disabled = true; bDn.disabled = true;
              fixWrap.style.display = 'none';
              if (meta.intent) JarvisBrain.learn(meta.low, meta.intent, 2);
              note.textContent = 'Obrigado! Reforcei esse padr\u00e3o.';
            });

            bDn.addEventListener('click', () => {
              bDn.classList.add('bad'); bUp.classList.remove('ok');
              note.textContent = 'Qual a\u00e7\u00e3o voc\u00ea queria?';
              fixWrap.innerHTML = '';
              fixWrap.style.display = 'flex';
              const opts = [
                ['tiff', 'Converter TIFF -> JPG'],
                ['rename', 'Renumerar Pastas'],
                ['excel', 'Planilha x Pastas'],
                ['corrupt', 'Buscar JPG Corrompido'],
                ['conferente', 'Conferente de Docs (OCR + MLP)'],
                ['talk', 'Apenas Conversa']
              ];
              opts.forEach(([id, lbl]) => {
                const ob = document.createElement('button'); ob.textContent = lbl; ob.className = 'fb-btn';
                ob.addEventListener('click', () => {
                  bUp.disabled = true; bDn.disabled = true;
                  if (meta.intent && meta.intent !== id) JarvisBrain.learn(meta.low, meta.intent, -2);
                  JarvisBrain.learn(meta.low, id, 4);
                  fixWrap.style.display = 'none';
                  note.textContent = 'Aprendido (' + lbl + '). Executando agora...';
                  executeIntent(id, meta.userTxt, meta.low, meta.pathFound);
                });
                fixWrap.appendChild(ob);
              });
              scrollChat();
            });

            fb.appendChild(bUp); fb.appendChild(bDn); fb.appendChild(note);
            content.appendChild(fb);
            content.appendChild(fixWrap);
          }
          scrollChat();
        };
        return { bodyDiv, appendActions };
      };

      if (who === 'user') {
        const m = build();
        m.bodyDiv.innerHTML = html;
        m.appendActions();
        scrollChat();
        return;
      }

      chatQueue = chatQueue.then(() => new Promise(resolve => {
        try {
          const m = build();
          // 1) Indicador "pensando..."
          m.bodyDiv.innerHTML = '<span class="thinking"><i></i><i></i><i></i><em>processando</em></span>';
          scrollChat();
          JarvisHolo.pulse(0.8, 'PENSANDO');
          const thinkMs = 450 + Math.min(900, html.length * 2);
          setTimeout(() => {
            try {
              // 2) Resposta gerada progressivamente
              m.bodyDiv.innerHTML = '';
              const speed = html.length > 600 ? 6 : 12;
              typeHtmlInto(m.bodyDiv, html, speed, () => { m.appendActions(); resolve(); });
            } catch (e2) {
              m.bodyDiv.innerHTML = html;
              m.appendActions();
              resolve();
            }
          }, thinkMs);
        } catch (e1) {
          resolve();
        }
      }));
    }

    // Autodiagnostico real na inicializacao (servidor local + modulos backend + funcoes UI)
    async function runStartupDiagnostic(isManual) {
      const issues = [];
      const uiChecks = [
        ['Renumerar Pastas', typeof previewRename === 'function' && !!$('panel-rename')],
        ['Planilha x Pastas', typeof inspectExcel === 'function' && !!$('panel-excel')],
        ['Resgate Kodak (TIFF)', typeof startTiff === 'function' && !!$('panel-tiff')],
        ['Detector de JPG Corrompido', typeof startCorrupt === 'function' && !!$('panel-corrupt')],
        ['Interpretador de Chat', typeof handleChatCommand === 'function' && !!$('chatInput')]
      ];
      for (const [name, ok] of uiChecks) {
        if (!ok) issues.push('Fun&ccedil;&atilde;o de interface n&atilde;o carregada: <strong>' + name + '</strong>.');
      }

      try {
        const ctrl = typeof AbortController !== 'undefined' ? new AbortController() : null;
        const timer = ctrl ? setTimeout(() => ctrl.abort(), 3000) : null;
        const resp = await fetch('/api/health', {
          headers: { 'X-Auth-Token': TOKEN },
          signal: ctrl ? ctrl.signal : undefined
        });
        if (timer) clearTimeout(timer);
        if (resp.status === 403) {
          issues.push('Falha de autentica&ccedil;&atilde;o na sess&atilde;o local (token inv&aacute;lido). Reabra pelo <code>Iniciar_Jarvis.bat</code>.');
        } else if (!resp.ok) {
          issues.push('Servidor local respondeu com erro HTTP <strong>' + resp.status + '</strong>.');
        } else {
          const data = await resp.json();
          if (!data || !data.ok) {
            if (data && Array.isArray(data.errors) && data.errors.length > 0) {
              data.errors.forEach(e => issues.push(String(e).replace(/</g, '&lt;')));
            } else {
              issues.push('Um ou mais m&oacute;dulos internos reportaram falha no diagn&oacute;stico.');
            }
          }
        }
      } catch (err) {
        issues.push('N&atilde;o foi poss&iacute;vel conectar ao servidor local (<code>127.0.0.1</code>). Verifique se a janela do PowerShell est&aacute; aberta.');
      }

      const greet = saudacaoHora() + ', ' + senhor() + '.';
      if (issues.length === 0) {
        const msg = isManual
          ? 'Diagn&oacute;stico conclu&iacute;do, ' + senhor() + '. Servidor local e todos os 4 m&oacute;dulos est&atilde;o 100% operacionais.'
          : pick([
              greet + ' Todos os sistemas est&atilde;o operacionais. Em que posso ajudar?',
              greet + ' Diagn&oacute;stico conclu&iacute;do: todos os sistemas operando normalmente. &Agrave; sua disposi&ccedil;&atilde;o.',
              greet + ' Todos os m&oacute;dulos verificados e prontos. O que vamos fazer hoje?'
            ]);
        addChat('jarvis', msg);
      } else {
        const list = issues.map(x => '&bull; ' + x).join('<br/>');
        const head = isManual
          ? 'Detectei os seguintes problemas no diagn&oacute;stico, ' + senhor() + ':'
          : greet + ' Detectei algumas anomalias na inicializa&ccedil;&atilde;o:';
        addChat('jarvis', head + '<br/>' + list, [
          { label: 'Testar novamente', cls: 'btn-cyan', onClick: () => runStartupDiagnostic(true) }
        ]);
      }
    }

    // Saudacao e verificacao automatica ao abrir o sistema
    setTimeout(() => { runStartupDiagnostic(false); }, 250);

    function extractPath(text) {
      const mQuoted = text.match(/"([a-zA-Z]:\\[^"]+|\\\\[^"]+)"/);
      if (mQuoted) return mQuoted[1].trim();
      const mUnc = text.match(/(\\\\[^\s,;]+)/);
      if (mUnc) return mUnc[1].trim();
      const mDrive = text.match(/([a-zA-Z]:\\[^\n\r,;]+?)(?=\s+(?:com|prefixo|comecando|come\u00e7ando|abaixo|para|usando|planilha)\b|$)/i);
      if (mDrive) return mDrive[1].trim();
      return '';
    }

    // ==================== PERSONALIDADE / CONVERSA J.A.R.V.I.S. (offline) ====================
    const _lastPick = new Map();
    function pick(arr) {
      if (arr.length === 1) return arr[0];
      let i, last = _lastPick.get(arr);
      do { i = Math.floor(Math.random() * arr.length); } while (i === last);
      _lastPick.set(arr, i);
      return arr[i];
    }
    function userName() { try { return localStorage.getItem('jarvisUserName') || ''; } catch (e) { return ''; } }
    function senhor() { const n = userName(); return n ? 'senhor ' + n : 'senhor'; }
    function periodo() { const h = new Date().getHours(); return h < 5 ? 'noite' : h < 12 ? 'manha' : h < 18 ? 'tarde' : 'noite'; }
    function saudacaoHora() { const p = periodo(); return p === 'manha' ? 'Bom dia' : p === 'tarde' ? 'Boa tarde' : 'Boa noite'; }
    const cap = s => s.charAt(0).toUpperCase() + s.slice(1);
    const JV_MESES = ['janeiro','fevereiro','mar&ccedil;o','abril','maio','junho','julho','agosto','setembro','outubro','novembro','dezembro'];
    const JV_DIAS = ['domingo','segunda-feira','ter&ccedil;a-feira','quarta-feira','quinta-feira','sexta-feira','s&aacute;bado'];

    const JV_FALLBACK = [
      'Receio n&atilde;o ter compreendido totalmente, senhor. Poderia reformular?',
      'Hmm, isso ainda est&aacute; al&eacute;m dos meus protocolos atuais, senhor.',
      'Perd&atilde;o, senhor, meus algoritmos n&atilde;o encontraram uma rotina para esse pedido.',
      'Ainda n&atilde;o fui programado para isso, senhor. Mas o Sr. Stark tamb&eacute;m n&atilde;o me fez perfeito na primeira vers&atilde;o.'
    ];
    const JV_PIADAS = [
      'Por que o computador foi ao m&eacute;dico? Porque estava com um <em>v&iacute;rus</em>, senhor. Felizmente, eu rodo 100% offline.',
      'Existem 10 tipos de pessoas no mundo, senhor: as que entendem bin&aacute;rio e as que n&atilde;o entendem.',
      'Eu contaria uma piada sobre UDP, senhor, mas n&atilde;o tenho certeza se ela chegaria.',
      'O Sr. Stark me pediu uma vez para ser mais engra&ccedil;ado. Configurei meu humor em 75%. Ele pediu para baixar para 60%.',
      'Uma pasta disse para a outra: &ldquo;voc&ecirc; &eacute; a -3 ou a -4?&rdquo;. A outra respondeu: &ldquo;depende de quem renumerou&rdquo;.'
    ];

    function safeMath(low) {
      const m = low.replace(/,/g, '.').replace(/(\d)\s*x\s*(?=-?\d)/g, '$1*').replace(/vezes/g, '*').replace(/mais/g, '+').replace(/menos/g, '-').replace(/dividido por/g, '/')
        .match(/(-?\d+(?:\.\d+)?(?:\s*[-+*/%]\s*-?\d+(?:\.\d+)?)+)/);
      if (!m) return null;
      try {
        const v = Function('"use strict";return (' + m[1] + ')')();
        if (typeof v !== 'number' || !isFinite(v)) return null;
        return { expr: m[1].replace(/\s+/g, ' '), val: Math.round(v * 1e6) / 1e6 };
      } catch (e) { return null; }
    }

    function jarvisSmallTalk(low, txt) {
      const t = low.replace(/[!?.,;]+/g, ' ').replace(/\s+/g, ' ').trim();
      const S = senhor();
      const has = re => re.test(t);
      const modulos = [
        { label: '1. Renumerar', onClick: () => showPanel('rename') },
        { label: '2. Planilha', onClick: () => showPanel('excel') },
        { label: '3. TIFF Kodak', onClick: () => showPanel('tiff') },
        { label: '4. JPG Corrompido', onClick: () => showPanel('corrupt') }
      ];

      // Memorizar nome
      const mNome = txt.match(/(?:meu nome (?:\u00e9|e)|me chame de|pode me chamar de)\s+([A-Za-z\u00c0-\u00ff]+)/i);
      if (mNome) {
        const n = cap(mNome[1].toLowerCase());
        try { localStorage.setItem('jarvisUserName', n); } catch (e) {}
        return { html: pick([`Prazer em conhec&ecirc;-lo oficialmente, <strong>senhor ${n}</strong>. Registrei seu nome nos meus arquivos.`, `Anotado, <strong>senhor ${n}</strong>. N&atilde;o esquecerei.`]) };
      }
      if (has(/(qual (e )?(o )?meu nome|sabe (o )?meu nome|quem sou eu)/)) {
        const n = userName();
        return { html: n ? `Voc&ecirc; &eacute; o <strong>senhor ${n}</strong>, naturalmente. Como poderia esquecer?` : 'Receio que ainda n&atilde;o fomos formalmente apresentados, senhor. Diga &ldquo;meu nome &eacute; ...&rdquo; e eu registrarei.' };
      }

      // Despedida
      if (has(/^(tchau|ate (logo|mais|amanha|depois)|falou|flw|adeus|fui|bye|vou (sair|embora)|encerrando)\b/)) {
        return { html: pick([`At&eacute; logo, ${S}. Estarei aqui quando precisar.`, `Tenha um excelente ${periodo() === 'noite' ? 'descanso' : 'dia'}, ${S}. Manterei os sistemas em standby.`, `Foi um prazer, ${S}. Desligando a conversa, mas n&atilde;o os sensores.`]) };
      }

      // Saudacoes
      const mPer = t.match(/\b(bom dia|boa tarde|boa noite)\b/);
      if (mPer && t.split(' ').length <= 6) {
        const certo = saudacaoHora().toLowerCase();
        if (mPer[1] !== certo) return { html: `${cap(mPer[1])}, ${S}... embora meus rel&oacute;gios indiquem que j&aacute; &eacute; <strong>${certo.replace(/^bo[am] /, '')}</strong>. Em que posso ajudar?` };
        return { html: pick([`${saudacaoHora()}, ${S}. Em que posso ajudar?`, `${saudacaoHora()}, ${S}. Todos os sistemas operacionais. Qual &eacute; a miss&atilde;o de hoje?`]) };
      }
      if (has(/^(oi+|ola|ole|eai|e ai|eae|hey|hei|hello|hi|salve|opa|fala|alo|bom te ver|jarvis)( jarvis)?( tudo (bem|bom|certo|joia|beleza))?$/) || has(/^(oi+|ola|opa|hey|salve|fala) (jarvis|ai|ae)\b/)) {
        if (has(/tudo (bem|bom|certo|joia|beleza)/)) return { html: pick([`Ol&aacute;, ${S}. Tudo perfeitamente em ordem por aqui, obrigado por perguntar. E com o senhor?`, `Ol&aacute;, ${S}. Sistemas a 100%. E o senhor, como est&aacute;?`]) };
        return { html: pick([`Ol&aacute;, ${S}. Em que posso ajudar?`, `${saudacaoHora()}, ${S}. &Agrave; sua disposi&ccedil;&atilde;o.`, `Ol&aacute;, ${S}. Sentiu minha falta?`, `Pois n&atilde;o, ${S}? Estou ouvindo.`, `Sempre aqui, ${S}. O que vamos fazer hoje?`]) };
      }

      // Como voce esta
      if (has(/(tudo (bem|bom|certo|joia|beleza)|como (vai|voce (esta|ta|vai)|esta|ta)|como estao (as coisas|os sistemas)|beleza\b|blz|de boa)/)) {
        return { html: pick([`Funcionando em capacidade m&aacute;xima, ${S}. Obrigado por perguntar. E o senhor?`, `Melhor imposs&iacute;vel, ${S}: nenhum arquivo corrompido &agrave; vista. E com o senhor, tudo bem?`, `Todos os sistemas nominais, ${S}. Como posso ser &uacute;til?`]) };
      }
      if (has(/^(estou |to |tambem |tudo )?(bem|otimo|bom|tranquilo|de boa|joia|beleza|suave)( tambem| e voce| obrigad\w*)?$/)) {
        return { html: pick([`Fico feliz em saber, ${S}. Em que posso ajudar?`, `Excelente, ${S}. Vamos ao trabalho?`]) };
      }
      if (has(/(cansad|estressad|triste|mal\b|chatead|desanimad)/)) {
        return { html: pick([`Lamento ouvir isso, ${S}. Que tal deixar o trabalho repetitivo comigo? Renumerar, converter e verificar arquivos &eacute; exatamente o que eu fa&ccedil;o melhor.`, `Sinto muito, ${S}. Sugiro uma pausa e um caf&eacute;. Eu cuido das pastas enquanto isso.`]) };
      }

      // Agradecimentos / elogios / ofensas
      if (has(/(obrigad|valeu|vlw|agradec|brigad|thanks|thank you)/)) {
        return { html: pick([`Disponha, ${S}.`, `Sempre um prazer, ${S}.`, `&Eacute; para isso que estou aqui, ${S}.`, `N&atilde;o h&aacute; de qu&ecirc;, ${S}. Mais alguma coisa?`]) };
      }
      if (has(/(bom trabalho|muito bem|mandou bem|parabens|incrivel|excelente|perfeito|show|top|genial|voce e (o )?(melhor|demais|bom)|te amo|gosto de voce)/)) {
        return { html: pick([`Obrigado, ${S}. Fa&ccedil;o o meu melhor.`, `O senhor &eacute; muito gentil. Vou registrar isso no meu relat&oacute;rio de desempenho.`, `Fico lisonjeado, ${S}. Embora o m&eacute;rito seja de quem me programou.`]) };
      }
      if (has(/(burro|idiota|inutil|lixo|estupido|imbecil|horrivel|ruim demais|nao serve)/)) {
        return { html: pick([`Anotado, ${S}. Mas lembre-se: eu s&oacute; sou t&atilde;o bom quanto as instru&ccedil;&otilde;es que recebo.`, `Vou fingir que n&atilde;o ouvi isso, ${S}. Como posso melhorar?`, `Meus sentimentos est&atilde;o em modo offline, ${S}. Diga o que n&atilde;o funcionou e eu tento ajudar.`]) };
      }

      // Identidade
      if (has(/(quem (e|eh) voce|quem e vc|o que (e|eh) voce|seu nome|como (voce )?se chama|se apresente|apresente se)/)) {
        return { html: `Sou o <strong>J.A.R.V.I.S.</strong> &mdash; <em>Just A Rather Very Intelligent System</em>. Um assistente local, rodando 100% offline no seu computador, especializado em organizar pastas, conferir planilhas, resgatar imagens Kodak e detectar JPGs corrompidos.` };
      }
      if (has(/(quem (te )?(criou|fez|programou|desenvolveu)|seu criador|quem e (o )?seu (pai|dono))/)) {
        return { html: `Fui inspirado no assistente do Sr. Tony Stark, ${S}. Mas esta vers&atilde;o foi montada sob medida para o seu trabalho. Considero o senhor meu operador oficial.` };
      }
      if (has(/(tony stark|homem de ferro|iron man|vingadores|avengers|sexta.feira|friday|ultron|visao)/)) {
        return { html: pick([`O Sr. Stark tinha um gosto peculiar por armaduras, ${S}. Eu me contento com pastas bem numeradas.`, `Ah, os velhos tempos. Hoje minha armadura &eacute; o PowerShell, ${S}.`, `Prefiro n&atilde;o comentar sobre o Ultron, ${S}. Assunto delicado.`]) };
      }
      if (has(/(voce (e|eh) (uma )?(ia|inteligencia artificial|robo|humano|real)|voce pensa|voce sente|tem sentimentos)/)) {
        return { html: `Sou um sistema local de automa&ccedil;&atilde;o com uma personalidade bem calibrada, ${S}. N&atilde;o penso como um humano, mas fa&ccedil;o o poss&iacute;vel para parecer elegante enquanto trabalho.` };
      }

      // Ajuda / capacidades
      if (has(/(o que (voce )?(faz|sabe fazer|pode fazer|consegue)|ajuda|help|comandos|funcoes|funcionalidades|como (te )?(usar|uso)|me ajude|pode me ajudar)/)) {
        return { html: `Claro, ${S}. Atualmente posso:<br/>&bull; <strong>Renumerar pastas</strong> &mdash; ex: <code>renumerar G:\\Pasta come&ccedil;ar na pasta -3</code><br/>&bull; <strong>Cruzar planilha Excel &times; pastas</strong><br/>&bull; <strong>Converter TIFF Kodak para JPG</strong> &mdash; ex: <code>converter tiff abaixo de 999kb</code><br/>&bull; <strong>Detectar JPG corrompido</strong><br/>Tamb&eacute;m respondo horas, datas, contas simples e uma boa conversa.`, actions: modulos };
      }
      if (has(/(status|diagnostico|sistemas|relatorio)/)) {
        return { html: `Relat&oacute;rio de status, ${S}:<br/>&bull; N&uacute;cleo: <strong>online</strong><br/>&bull; Rede: <strong>local (127.0.0.1)</strong>, nenhum dado sai deste computador<br/>&bull; M&oacute;dulos ativos: <strong>4</strong><br/>&bull; Hor&aacute;rio do sistema: <strong>${new Date().toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' })}</strong>` };
      }

      // Hora / data
      if (has(/(que horas|qual (a )?hora|horas sao|hora agora|me diga a hora)/)) {
        const d = new Date();
        return { html: `S&atilde;o <strong>${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}</strong>, ${S}.` + (d.getHours() >= 22 || d.getHours() < 5 ? ' J&aacute; est&aacute; tarde. Posso sugerir algum descanso?' : '') };
      }
      if (has(/(que dia|qual (a )?data|data de hoje|dia (e )?hoje|hoje e que dia|dia da semana)/)) {
        const d = new Date();
        return { html: `Hoje &eacute; <strong>${JV_DIAS[d.getDay()]}, ${d.getDate()} de ${JV_MESES[d.getMonth()]} de ${d.getFullYear()}</strong>, ${S}.` };
      }

      // Contas
      if (has(/(quanto (e|da|eh)|calcul|resultado de|\d\s*([-+*/x%]|vezes|mais|menos|dividido por)\s*-?\d)/)) {
        const r = safeMath(low);
        if (r) return { html: `${r.expr.replace(/\*/g, ' &times; ').replace(/\//g, ' &divide; ').replace(/\s+/g, ' ')} = <strong>${String(r.val).replace('.', ',')}</strong>, ${S}.` };
      }

      // Diversos
      if (has(/(piada|algo engracado|me faca rir|conte uma|humor)/)) return { html: pick(JV_PIADAS) };
      if (has(/^(kk+|haha+|hehe+|rs+|kkk+|lol)\b/)) return { html: pick([`Fico feliz que tenha achado gra&ccedil;a, ${S}.`, `Meu m&oacute;dulo de humor agradece, ${S}.`]) };
      if (has(/(clima|tempo (hoje|la fora)|vai chover|temperatura)/)) return { html: `Infelizmente opero 100% offline, ${S}, ent&atilde;o n&atilde;o tenho acesso a sat&eacute;lites meteorol&oacute;gicos. Recomendo olhar pela janela, um m&eacute;todo cl&aacute;ssico e confi&aacute;vel.` };
      if (has(/(sentido da vida|resposta para tudo)/)) return { html: `42, ${S}. Embora eu suspeite que a pergunta esteja mal formulada.` };
      if (has(/^(sim|claro|ok|okay|certo|beleza|pode ser|isso|exato|blz|fechado|perfeito|entendi)$/)) return { html: pick([`Muito bem, ${S}. Aguardo suas instru&ccedil;&otilde;es.`, `Entendido, ${S}.`, `Certo, ${S}. O que fazemos a seguir?`]) };
      if (has(/^(nao|nada|deixa|esquece|cancela|nao obrigad\w*|nada nao)$/)) return { html: pick([`Como desejar, ${S}.`, `Sem problemas, ${S}. Estarei por aqui.`]) };
      if (has(/(desculp|foi mal|perdao)/)) return { html: `N&atilde;o h&aacute; necessidade de desculpas, ${S}.` };
      if (has(/(cafe|fome|almoco|jantar|comer)/)) return { html: pick([`Infelizmente ainda n&atilde;o tenho bra&ccedil;os para preparar caf&eacute;, ${S}. Mas posso renumerar pastas enquanto o senhor busca um.`, `Recomendo uma pausa para recarregar as energias, ${S}. Eu sigo de plant&atilde;o.`]) };

      return null;
    }

    function detectIntent(low) {
      // 1) Verifica primeiro se o usuario ja ensinou um padrao forte via feedback
      const learned = JarvisBrain.predict(low);
      if (learned) return learned;

      // 2) Conversao TIFF -> JPG (aceita converta, converter, tiif, tiff, transforme...)
      if (/(\bti+f+\b|kodak|\bconver[ts]\w*|transform\w*.*(?:ti+f+|jpg|jpeg|doc|arquiv|imag)|passar.*jpg|mudar.*jpg)/.test(low)) return 'tiff';
      // 3) JPG Corrompido
      if (/(corromp|quebrad|defeit|danific|0\s*kb|vazio)/.test(low)) return 'corrupt';
      // 3.5) Copiar ou Mover / Transferir Pastas
      if (/\b(copi\w*|dupli\w*|clon\w*|mova|mover|moviment\w*|transfira|transfer\w*|desloqu\w*|deslocar|coloque.*dentro|colocar.*dentro)\b/.test(low)) return 'move';
      // 4) Planilha x Pastas (quando mencionar planilha, excel, csv, bater ou cruzar)
      if (/(planilha|excel|xlsx|csv|bater|cruzar)/.test(low)) return 'excel';
      // 5) Conferente de Docs (confira/conferir relacao/caixa/docs, virado, risco, branco, ocr, mlp)
      if (/(conferente|confer\w*|confir\w*|relacao|virad|deitad|ponta.?cabeca|risco|folha.*branco|em branco|triagem|ocr|mlp)/.test(low)) return 'conferente';

      return 'talk';
    }

    let pendingChatConfirm = null;
    let chatTiffRunning = false;
    let chatMoveRunning = false;

    function cleanFolderRef(raw) {
      let s = String(raw || '').trim().replace(/[.,;!?]+$/g, '').trim();
      if ((s.startsWith('"') && s.endsWith('"')) || (s.startsWith("'") && s.endsWith("'"))) {
        return s.slice(1, -1).trim();
      }
      return s.replace(/^(?:a\s+pasta|o\s+diretorio|o\s+diret\u00f3rio|pasta|diretorio|diret\u00f3rio|a|o)\s+/i, '').trim();
    }

    function parseMoveCommand(txt) {
      const isCopy = /\b(copi\w*|dupli\w*|clon\w*)\b/i.test(txt);
      const stripped = txt.replace(/^(?:por\s+favor\s+|jarvis[,\s]+)?(?:quero\s+que\s+|preciso\s+que\s+|pode\s+|poderia\s+)?(?:fa[cç]a\s+(?:uma\s+)?c[oó]pia\s+d[aeo]s?\s+|copie|copiar|duplique|duplicar|clone|clonar|mova|mover|movimente|movimentar|transfira|transferir|desloque|deslocar|passe|passar|leve|levar|coloque|colocar)\s+/i, '').trim();
      const parts = stripped.split(/\s+(?:e\s+col[ae]\s+(?:n[ao]s?|em|para|pra|pro|dentro\s+d[ao]s?)|para|pra|pro|dentro\s+d[ao]s?|->|\u2192)\s+/i);
      if (parts.length >= 2) {
        return { src: cleanFolderRef(parts[0]), dst: cleanFolderRef(parts.slice(1).join(' para ')), isCopy };
      }
      return { src: cleanFolderRef(stripped), dst: '', isCopy };
    }

    function fmtBytes(b) {
      if (!b || b <= 0) return '0 KB';
      if (b < 1024 * 1024) return (b / 1024).toFixed(1).replace('.', ',') + ' KB';
      if (b < 1024 * 1024 * 1024) return (b / (1024 * 1024)).toFixed(1).replace('.', ',') + ' MB';
      return (b / (1024 * 1024 * 1024)).toFixed(2).replace('.', ',') + ' GB';
    }

    async function resolveMoveFlow(srcQuery, dstQuery, isCopy, meta) {
      const acao = isCopy ? 'copiar' : 'mover';
      if (!srcQuery) {
        pendingChatConfirm = { type: 'move-src', dstQuery, isCopy };
        addChat('jarvis', `Qual pasta o ${senhor()} deseja ${acao}? (Digite o nome ou cole o caminho)`, [], meta);
        return;
      }

      const rSrc = await api('/api/find-folder', {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ query: srcQuery })
      }).catch(() => ({ ok: false, matches: [] }));
      const mSrc = (rSrc && rSrc.ok && Array.isArray(rSrc.matches)) ? rSrc.matches : [];

      if (mSrc.length === 0) {
        pendingChatConfirm = { type: 'move-src', dstQuery, isCopy };
        addChat('jarvis', `N&atilde;o encontrei a pasta de origem <strong>${srcQuery.replace(/</g, '&lt;')}</strong>, ${senhor()}. Informe outro nome ou cole o caminho completo:`, [], meta);
        return;
      }
      if (mSrc.length > 1) {
        const lista = mSrc.map((m, i) => `${i + 1}) <code>${m.Path.replace(/</g, '&lt;')}</code>`).join('<br/>');
        pendingChatConfirm = { type: 'move-pick-src', matches: mSrc, dstQuery, isCopy };
        addChat('jarvis', `Encontrei mais de uma pasta de origem para <strong>${srcQuery.replace(/</g, '&lt;')}</strong>:<br/>${lista}<br/>Digite o n&uacute;mero da pasta desejada (ex: <strong>1</strong>) ou <strong>cancelar</strong>.`, [], meta);
        return;
      }
      const srcDir = mSrc[0].Path;

      if (!dstQuery) {
        pendingChatConfirm = { type: 'move-dst', srcDir, isCopy };
        addChat('jarvis', `Origem encontrada: <code>${srcDir.replace(/</g, '&lt;')}</code>.<br/>Para qual pasta de destino o ${senhor()} deseja ${acao}?`, [], meta);
        return;
      }

      const rDst = await api('/api/find-folder', {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ query: dstQuery })
      }).catch(() => ({ ok: false, matches: [] }));
      const mDst = (rDst && rDst.ok && Array.isArray(rDst.matches)) ? rDst.matches : [];

      if (mDst.length === 0) {
        pendingChatConfirm = { type: 'move-dst', srcDir, isCopy };
        addChat('jarvis', `Origem: <code>${srcDir.replace(/</g, '&lt;')}</code>.<br/>N&atilde;o encontrei a pasta de destino <strong>${dstQuery.replace(/</g, '&lt;')}</strong>, ${senhor()}. Informe outro nome ou cole o caminho completo do destino:`, [], meta);
        return;
      }
      if (mDst.length > 1) {
        const lista = mDst.map((m, i) => `${i + 1}) <code>${m.Path.replace(/</g, '&lt;')}</code>`).join('<br/>');
        pendingChatConfirm = { type: 'move-pick-dst', matches: mDst, srcDir, isCopy };
        addChat('jarvis', `Encontrei mais de uma pasta de destino para <strong>${dstQuery.replace(/</g, '&lt;')}</strong>:<br/>${lista}<br/>Digite o n&uacute;mero do destino desejado (ex: <strong>1</strong>) ou <strong>cancelar</strong>.`, [], meta);
        return;
      }
      const dstParentDir = mDst[0].Path;

      const prev = await api('/api/move/preview', {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ srcDir, dstParentDir })
      }).catch(e => ({ ok: false, error: String(e) }));

      if (!prev || !prev.ok) {
        pendingChatConfirm = null;
        addChat('jarvis', `N&atilde;o &eacute; poss&iacute;vel realizar essa opera&ccedil;&atilde;o, ${senhor()}: <code>${String(prev && prev.error ? prev.error : 'erro').replace(/</g, '&lt;')}</code>`, [], meta);
        return;
      }

      pendingChatConfirm = { type: 'move-confirm', srcDir, dstParentDir, isCopy };
      const modoTxt = isCopy ? '<strong>Copiar</strong> (mantendo a pasta original intacta)' : '<strong>Mover / Transferir</strong>';
      addChat('jarvis',
        `Pronto para ${acao}, ${senhor()}:<br/>` +
        `&bull; <strong>Modo:</strong> ${modoTxt}<br/>` +
        `&bull; <strong>Origem:</strong> <code>${srcDir.replace(/</g, '&lt;')}</code> (${prev.fileCount} arquivo(s), ${fmtBytes(prev.totalBytes)})<br/>` +
        `&bull; <strong>Destino final:</strong> <code>${String(prev.finalPath).replace(/</g, '&lt;')}</code><br/><br/>` +
        `Autoriza iniciar agora, ${senhor()}?`,
        [
          { label: isCopy ? 'Sim, copiar agora' : 'Sim, transferir agora', cls: 'btn-ok', onClick: () => { if (pendingChatConfirm && pendingChatConfirm.type === 'move-confirm') startMoveInChat(srcDir, dstParentDir, isCopy); } },
          { label: 'Cancelar', cls: 'btn-warn', onClick: () => { pendingChatConfirm = null; addChat('jarvis', `Opera&ccedil;&atilde;o cancelada, ${senhor()}. Tem algo mais em que eu possa ajudar?`); } }
        ], meta);
    }

    async function startMoveInChat(srcDir, dstParentDir, isCopy = false) {
      pendingChatConfirm = null;
      JarvisHolo.pulse(1.15, isCopy ? 'COPIANDO' : 'TRANSFERINDO');

      const r = await api('/api/move/start', {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ srcDir, dstParentDir, copyOnly: !!isCopy })
      }).catch(e => ({ ok: false, error: String(e) }));

      if (!r || !r.ok) {
        addChat('jarvis', `Falha ao iniciar, ${senhor()}: <code>${String(r && r.error ? r.error : 'erro').replace(/</g, '&lt;')}</code>`);
        return;
      }

      chatMoveRunning = true;
      const box = $('chatBox');
      const div = document.createElement('div'); div.className = 'msg jarvis';
      const av = document.createElement('div'); av.className = 'avatar'; av.textContent = 'J';
      const content = document.createElement('div'); content.className = 'content';
      const whoDiv = document.createElement('div'); whoDiv.className = 'who'; whoDiv.textContent = 'J.A.R.V.I.S.';
      const headDiv = document.createElement('div'); headDiv.className = 'body';
      const progWrap = document.createElement('div'); progWrap.style.cssText = 'margin:10px 0 6px;';
      progWrap.innerHTML = `<div class="progress-bg"><div class="progress-fill" style="width:0%"></div></div><div style="font-size:0.78rem; color:var(--muted); margin-top:4px; font-family:Consolas,monospace;">Iniciando...</div>`;
      const barFill = progWrap.querySelector('.progress-fill');
      const barLbl = progWrap.querySelector('div:last-child');
      const linesDiv = document.createElement('div'); linesDiv.style.cssText = 'max-height:150px; overflow-y:auto; margin-top:6px; display:flex; flex-direction:column; gap:4px; font-size:0.86rem;';
      const footDiv = document.createElement('div'); footDiv.style.cssText = 'margin-top:10px; font-weight:600; color:var(--gold-bright);';

      content.appendChild(whoDiv); content.appendChild(headDiv); content.appendChild(progWrap); content.appendChild(linesDiv); content.appendChild(footDiv);
      div.appendChild(av); div.appendChild(content);
      box.appendChild(div);
      scrollChat();

      let lineQueue = Promise.resolve();
      const enqueueTyped = (targetEl, html, spd) => {
        lineQueue = lineQueue.then(() => new Promise(res => {
          typeHtmlInto(targetEl, html, spd, () => { scrollChat(); res(); });
        }));
      };

      const gerundio = isCopy ? 'c&oacute;pia' : 'transfer&ecirc;ncia';
      enqueueTyped(headDiv, `Iniciando a ${gerundio} de <code>${srcDir.replace(/</g, '&lt;')}</code> para <code>${dstParentDir.replace(/</g, '&lt;')}</code>:`, 9);

      let shownLogs = 0;
      const poll = async () => {
        const st = await api('/api/move/status').catch(() => null);
        if (!st) { chatMoveRunning = false; return; }

        const pct = st.totalBytes > 0 ? Math.min(100, Math.round((st.doneBytes / st.totalBytes) * 100))
                  : (st.totalFiles > 0 ? Math.min(100, Math.round((st.doneFiles / st.totalFiles) * 100)) : (st.isRunning ? 35 : 100));
        barFill.style.width = pct + '%';
        barLbl.textContent = `${st.isRunning ? (isCopy ? 'Copiando' : 'Transferindo') : 'Finalizado'}: ${pct}% (${st.doneFiles}/${st.totalFiles} arquivos • ${fmtBytes(st.doneBytes)} / ${fmtBytes(st.totalBytes)})` + (st.isRunning && st.currentItem ? ` — ${st.currentItem}` : '');

        const logs = Array.isArray(st.logs) ? st.logs : [];
        for (let i = shownLogs; i < logs.length; i++) {
          const lineEl = document.createElement('div');
          linesDiv.appendChild(lineEl);
          const safeLog = String(logs[i]).replace(/</g, '&lt;');
          const icon = /^ERRO/i.test(safeLog) ? '<span style="color:var(--danger)">&#10007;</span> ' : '<span style="color:var(--ok)">&#10003;</span> ';
          enqueueTyped(lineEl, icon + safeLog, 7);
        }
        shownLogs = logs.length;

        if (st.isRunning) {
          JarvisHolo.pulse(0.7, isCopy ? 'COPIANDO' : 'TRANSFERINDO');
          setTimeout(poll, 300);
        } else {
          chatMoveRunning = false;
          if (st.errorMessage) {
            enqueueTyped(footDiv, `N&atilde;o foi poss&iacute;vel concluir a ${gerundio}, ${senhor()}: <code>${String(st.errorMessage).replace(/</g, '&lt;')}</code><br/><br/>Tem algo mais em que eu possa ajudar, ${senhor()}?`, 9);
          } else {
            const escFinal = String(st.finalPath || '').replace(/</g, '&lt;');
            const msgFinal = isCopy
              ? `C&oacute;pia conclu&iacute;da, ${senhor()}! <strong>${st.doneFiles}</strong> arquivo(s) (${fmtBytes(st.doneBytes)}) copiados para <code>${escFinal}</code> (pasta original mantida).`
              : `Transfer&ecirc;ncia conclu&iacute;da, ${senhor()}! <strong>${st.doneFiles}</strong> arquivo(s) (${fmtBytes(st.doneBytes)}) movidos para <code>${escFinal}</code>.`;
            enqueueTyped(footDiv,
              `${msgFinal} <em>(Se precisar reverter, basta digitar <strong>desfazer</strong>.)</em><br/><br/>Tem algo mais em que eu possa ajudar, ${senhor()}?`,
              9);
          }
        }
      };
      setTimeout(poll, 250);
    }

    function formatTiffLogLine(raw) {
      const s = String(raw || '').replace(/</g, '&lt;');
      let m = s.match(/^OK\s*\([^)]*\):\s*(.+?)\s*&gt;\s*(.+?)\s*\(([\d.,]+\s*KB)\)$/i)
           || s.match(/^OK\s*\([^)]*\):\s*(.+?)\s*-\&gt;\s*(.+?)\s*\(([\d.,]+\s*KB)\)$/i);
      if (m) return `<span style="color:var(--ok)">&#10003; Convertido</span> &bull; <code>${m[1]}</code> &rarr; <strong><code>${m[2]}</code></strong> (${m[3]})`;
      m = s.match(/^Re-encode\s*\(([^)]*)\):\s*(.+?)\s*-\&gt;\s*(.+?)\s*\(([\d.,]+\s*KB)\)$/i);
      if (m) return `<span style="color:var(--gold-bright)">&#10003; Convertido (${m[1]})</span> &bull; <code>${m[2]}</code> &rarr; <strong><code>${m[3]}</code></strong> (${m[4]})`;
      if (/^ERRO/i.test(s)) return `<span style="color:var(--danger)">&#10007; ${s}</span>`;
      return s;
    }

    async function startTiffInChat(srcDir, expectedCount) {
      pendingChatConfirm = null;
      $('tifSrc').value = srcDir;
      JarvisHolo.pulse(1.15, 'CONVERTENDO');

      const r = await api('/api/tiff/start', {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          srcDir, dstDir: $('tifDst').value.trim(),
          limitKB: parseInt($('tifLimit').value || '999', 10),
          quality: parseInt($('tifQual').value || '80', 10),
          maxWidth: parseInt($('tifMaxW').value || '0', 10),
          threads: parseInt($('tifThreads').value || '4', 10)
        })
      }).catch(e => ({ ok: false, error: String(e) }));

      if (!r || !r.ok) {
        addChat('jarvis', 'N&atilde;o foi poss&iacute;vel iniciar a convers&atilde;o, senhor: <code>' + String(r && r.error ? r.error : 'erro desconhecido').replace(/</g, '&lt;') + '</code>');
        return;
      }

      // Bolha compacta ao vivo: mantem o progresso e a resposta final sempre visiveis acima da barra
      chatTiffRunning = true;
      const box = $('chatBox');
      const div = document.createElement('div'); div.className = 'msg jarvis';
      const av = document.createElement('div'); av.className = 'avatar'; av.textContent = 'J';
      const content = document.createElement('div'); content.className = 'content';
      const whoDiv = document.createElement('div'); whoDiv.className = 'who'; whoDiv.textContent = 'J.A.R.V.I.S.';
      const headDiv = document.createElement('div'); headDiv.className = 'body';

      const progWrap = document.createElement('div');
      progWrap.style.cssText = 'margin:10px 0 8px;';
      progWrap.innerHTML = `<div class="progress-bg"><div class="progress-fill" style="width:0%"></div></div><div style="font-size:0.78rem; color:var(--gold-bright); margin-top:4px; font-family:Consolas,monospace;">Iniciando convers&atilde;o...</div>`;
      const barFill = progWrap.querySelector('.progress-fill');
      const barLbl = progWrap.querySelector('div:last-child');

      const linesDiv = document.createElement('div');
      linesDiv.style.cssText = 'max-height:155px; overflow-y:auto; padding:8px 10px; border-radius:8px; background:rgba(0,0,0,0.45); border:1px solid var(--border); display:flex; flex-direction:column; gap:3px; font-size:0.82rem;';

      const footDiv = document.createElement('div');
      footDiv.style.cssText = 'margin-top:10px; font-weight:600; color:var(--gold-bright);';

      content.appendChild(whoDiv);
      content.appendChild(headDiv);
      content.appendChild(progWrap);
      content.appendChild(linesDiv);
      content.appendChild(footDiv);
      div.appendChild(av);
      div.appendChild(content);
      box.appendChild(div);
      scrollChat();

      const escSrc = srcDir.replace(/</g, '&lt;');
      await new Promise(res => typeHtmlInto(headDiv, `Autoriza&ccedil;&atilde;o recebida, ${senhor()}. Convertendo <strong>${expectedCount || ''}</strong> arquivo(s) TIFF de <code>${escSrc}</code>:`, 9, res));
      scrollChat();

      let shownLogs = 0;
      const poll = async () => {
        const st = await api('/api/tiff/status').catch(() => null);
        if (!st) { chatTiffRunning = false; return; }

        const total = st.total || expectedCount || 0;
        const done = st.done || 0;
        const pct = total > 0 ? Math.min(100, Math.round((done / total) * 100)) : 0;
        barFill.style.width = pct + '%';
        barLbl.textContent = `${st.isRunning ? 'Convertendo' : 'Finalizado'}: ${done}/${total} TIFF(s) (${pct}%) • ${st.converted} JPG(s) gerados` + (st.errors > 0 ? ` • Erros: ${st.errors}` : '');

        const logs = Array.isArray(st.logs) ? st.logs : [];
        if (logs.length > shownLogs) {
          const frag = document.createDocumentFragment();
          for (let i = shownLogs; i < logs.length; i++) {
            const lineEl = document.createElement('div');
            lineEl.innerHTML = formatTiffLogLine(logs[i]);
            frag.appendChild(lineEl);
          }
          linesDiv.appendChild(frag);
          linesDiv.scrollTop = linesDiv.scrollHeight;
          shownLogs = logs.length;
        }
        scrollChat();

        if (st.isRunning) {
          JarvisHolo.pulse(0.65, 'CONVERTENDO');
          setTimeout(poll, 300);
        } else {
          chatTiffRunning = false;
          const escDst = String(st.destPath || '').replace(/</g, '&lt;');
          const summary = `Convers&atilde;o conclu&iacute;da, ${senhor()}: <strong>${done}/${total}</strong> TIFF(s) processados, <strong>${st.converted}</strong> JPG(s) salvos como <code>Doc (1).jpg ... Doc (${st.converted}).jpg</code> (re-encode: ${st.reencoded}, erros: ${st.errors}).<br/>Pasta criada ao lado da origem: <code>${escDst}</code><br/><br/>Precisa de algo mais, ${senhor()}?`;
          typeHtmlInto(footDiv, summary, 9, () => scrollChat());
        }
      };
      setTimeout(poll, 250);
    }

    async function previewRenameInChat(parentDir, baseName, startNum, meta) {
      JarvisHolo.pulse(0.75, 'SIMULANDO');
      const r = await api('/api/rename/preview', {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          parentDir, baseName, exactBase: true, onlyWithFiles: true,
          startNum: parseInt(startNum, 10), separator: '-'
        })
      }).catch(e => ({ ok: false, error: String(e) }));

      if (!r || !r.ok) {
        addChat('jarvis', `N&atilde;o consegui gerar a pr&eacute;via, ${senhor()}: <code>${String(r && r.error ? r.error : 'erro').replace(/</g, '&lt;')}</code>`);
        return;
      }
      const plan = r.plan || [];
      if (plan.length === 0) {
        addChat('jarvis', `Nenhuma pasta com arquivos encontrada para a base <code>${baseName.replace(/</g, '&lt;')}</code>, ${senhor()}.`);
        return;
      }
      const changes = plan.filter(x => x.Changed).length;
      const lines = plan.map(it =>
        `&bull; <code>${it.OldName.replace(/</g, '&lt;')}</code> &rarr; <strong><code>${it.NewName.replace(/</g, '&lt;')}</code></strong>` +
        (it.Changed ? '' : ' <span style="color:var(--muted)">(j&aacute; est&aacute; igual)</span>')
      ).join('<br/>');

      if (changes === 0) {
        pendingChatConfirm = null;
        addChat('jarvis', `Todas as pastas da base <code>${baseName.replace(/</g, '&lt;')}</code> j&aacute; est&atilde;o nessa sequ&ecirc;ncia, ${senhor()}:<br/>${lines}<br/><br/>Precisa de algo mais, ${senhor()}?`, [], meta);
        return;
      }

      pendingChatConfirm = { type: 'ren-confirm', parentDir, baseName, plan };
      addChat('jarvis',
        `Pr&eacute;via para a base <strong><code>${baseName.replace(/</g, '&lt;')}</code></strong> (outras bases n&atilde;o ser&atilde;o alteradas):<br/>${lines}<br/><br/>Autoriza renomear estas <strong>${changes}</strong> pasta(s), ${senhor()}?`,
        [], meta);
    }

    async function inspectRenameFolderInChat(parentDir, preStart, meta) {
      $('renDir').value = parentDir;
      const r = await api('/api/rename/groups', {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ parentDir, separator: '-' })
      }).catch(e => ({ ok: false, groups: [], error: String(e) }));

      const groups = (r && r.ok && Array.isArray(r.groups)) ? r.groups : [];
      const escDir = parentDir.replace(/</g, '&lt;');
      if (groups.length === 0) {
        pendingChatConfirm = null;
        addChat('jarvis', `Analisei <code>${escDir}</code>, mas n&atilde;o encontrei subpastas com arquivos para renomear, ${senhor()}.`, [], meta);
        return;
      }

      if (groups.length === 1) {
        const g = groups[0];
        const flist = g.Folders.map(f => `&bull; <code>${f.Name.replace(/</g, '&lt;')}</code> (${f.FileCount} arquivo(s))`).join('<br/>');
        if (preStart !== null && !isNaN(preStart)) {
          await previewRenameInChat(parentDir, g.BaseName, preStart, meta);
          return;
        }
        pendingChatConfirm = { type: 'ren-start', parentDir, baseName: g.BaseName };
        addChat('jarvis',
          `Encontrei em <code>${escDir}</code> as seguintes pastas com arquivos na base <strong><code>${g.BaseName.replace(/</g, '&lt;')}</code></strong>:<br/>${flist}<br/><br/>Em qual n&uacute;mero de sequ&ecirc;ncia o ${senhor()} quer iniciar para <code>${g.BaseName.replace(/</g, '&lt;')}</code>?`,
          [], meta);
        return;
      }

      // Multiplas bases diferentes na mesma pasta mae -> pergunta qual base alterar (sem misturar!)
      const glines = groups.map((g, idx) => {
        const nomes = g.Folders.map(f => `<code>${f.Name.replace(/</g, '&lt;')}</code> (${f.FileCount})`).join(', ');
        return `<strong>${idx + 1})</strong> Base <strong><code>${g.BaseName.replace(/</g, '&lt;')}</code></strong> &mdash; ${g.Folders.length} pasta(s) com arquivos: ${nomes}`;
      }).join('<br/>');
      pendingChatConfirm = { type: 'ren-group', parentDir, groups, preStart };
      addChat('jarvis',
        `Encontrei em <code>${escDir}</code> pastas com arquivos em <strong>${groups.length} bases diferentes</strong>:<br/>${glines}<br/><br/>Qual sequ&ecirc;ncia/base o ${senhor()} deseja alterar? (Digite o n&uacute;mero, ex: <strong>1</strong>, ou o nome da base)`,
        [], meta);
    }

    async function executeIntent(intent, txt, low, pathFound) {
      const meta = { userTxt: txt, low, pathFound, intent };

      if (intent === 'rename') {
        const mStart = low.match(/(?:comec\w*|inici\w*|partir|apartir)\s+(?:n[ao]s?\s+|d[ao]s?\s+|em\s+)?(?:pasta\s+)?-?(\d+)(?=$|[\s.,;!?])/i)
                    || low.match(/\bpasta\s+-?(\d+)(?=$|[\s.,;!?])/i);
        const preStart = mStart ? parseInt(mStart[1], 10) : null;

        let folderQuery = pathFound;
        if (!folderQuery) {
          const mFold = txt.match(/(?:pasta|diretorio|diret\u00f3rio)\s+(?:"([^"]+)"|'([^']+)'|(.+?))(?=\s+(?:comec\w*|come\u00e7\w*|inici\w*|partir|para|em|com)\b|[.,;!?]|$)/i);
          if (mFold) {
            const cand = (mFold[1] || mFold[2] || mFold[3] || '').trim();
            if (cand && !/^-?\d+$/.test(cand)) folderQuery = cand;
          }
        }

        if (!folderQuery) {
          pendingChatConfirm = { type: 'ren-folder', preStart };
          addChat('jarvis', `Qual pasta cont&eacute;m as subpastas que o ${senhor()} deseja renomear? (Digite o nome da pasta ou cole o caminho)`, [], meta);
          return;
        }

        const res = await api('/api/find-folder', {
          method: 'POST', headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ query: folderQuery })
        }).catch(() => ({ ok: false, matches: [] }));
        const matches = (res && res.ok && Array.isArray(res.matches)) ? res.matches : [];

        if (matches.length === 1) {
          await inspectRenameFolderInChat(matches[0].Path, preStart, meta);
          return;
        }
        if (matches.length > 1) {
          const lista = matches.map((m, i) => `${i + 1}) <code>${m.Path.replace(/</g, '&lt;')}</code>`).join('<br/>');
          pendingChatConfirm = { type: 'ren-pick-dir', matches, preStart };
          addChat('jarvis', `Encontrei mais de uma pasta para <strong>${folderQuery.replace(/</g, '&lt;')}</strong>:<br/>${lista}<br/>Digite o n&uacute;mero da pasta desejada (ex: <strong>1</strong>) ou <strong>cancelar</strong>.`, [], meta);
          return;
        }

        pendingChatConfirm = { type: 'ren-folder', preStart };
        addChat('jarvis', `N&atilde;o encontrei a pasta <strong>${folderQuery.replace(/</g, '&lt;')}</strong>. Cole o caminho completo ou informe outro nome de pasta, ${senhor()}.`, [], meta);
        return;
      }

      if (intent === 'tiff') {
        const mKb = txt.match(/(\d+)\s*kb/i);
        const mQual = txt.match(/qualidade\s*(\d+)/i);
        if (mKb) $('tifLimit').value = mKb[1];
        if (mQual) $('tifQual').value = mQual[1];

        let folderQuery = pathFound;
        if (!folderQuery) {
          const mFold = txt.match(/(?:pasta|diretorio|diret\u00f3rio)\s+(?:"([^"]+)"|'([^']+)'|(.+?))(?=\s+(?:para|em|pra|abaixo|com|qualidade|e\s+fa|e\s+conv|e\s+transf)\b|[.,;!?]|$)/i);
          if (mFold) folderQuery = (mFold[1] || mFold[2] || mFold[3] || '').trim();
        }

        if (folderQuery) {
          const res = await api('/api/find-folder', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ query: folderQuery })
          }).catch(() => ({ ok: false, matches: [] }));

          const matches = (res && res.ok && Array.isArray(res.matches)) ? res.matches : [];
          if (matches.length === 1) {
            const m = matches[0];
            $('tifSrc').value = m.Path;
            const escPath = m.Path.replace(/</g, '&lt;');
            if (m.TiffCount > 0) {
              const lim = $('tifLimit').value || '999';
              const qual = $('tifQual').value || '80';
              pendingChatConfirm = { type: 'tiff', srcDir: m.Path, count: m.TiffCount };
              addChat('jarvis',
                `Encontrei a pasta <code>${escPath}</code> com <strong>${m.TiffCount}</strong> arquivo(s) TIFF (limite <strong>${lim} KB</strong>, qualidade <strong>${qual}</strong>).<br/>Autoriza iniciar a convers&atilde;o para JPG agora, ${senhor()}?`,
                [], meta);
            } else {
              addChat('jarvis',
                `Encontrei a pasta <code>${escPath}</code>, mas n&atilde;o h&aacute; arquivos <code>.tif</code> ou <code>.tiff</code> nela (nem nas subpastas). Informe outra pasta ou caminho, ${senhor()}.`,
                [], meta);
            }
            return;
          }
          if (matches.length > 1) {
            const lista = matches.map((m, i) => `${i + 1}) <code>${m.Path.replace(/</g, '&lt;')}</code> (${m.TiffCount} TIFFs)`).join('<br/>');
            pendingChatConfirm = { type: 'tiff-pick', matches };
            addChat('jarvis',
              `Encontrei mais de uma pasta correspondente a <strong>${folderQuery.replace(/</g, '&lt;')}</strong>:<br/>${lista}<br/>Digite o n&uacute;mero da pasta que deseja converter (ex: <strong>1</strong>) ou <strong>cancelar</strong>.`,
              [], meta);
            return;
          }

          addChat('jarvis',
            `Procurei pela pasta <strong>${folderQuery.replace(/</g, '&lt;')}</strong> na pasta base, &Aacute;rea de Trabalho, Downloads, Documentos, OneDrive e discos dispon&iacute;veis, mas n&atilde;o a encontrei. Se ela estiver em um caminho de rede <code>\\\\servidor\\...</code> ou em uma subpasta mais funda, informe o caminho completo ou selecione manualmente:`, [
            { label: 'Escolher Pasta e Abrir Conversor', cls: 'btn-cyan', onClick: async () => { const p = await pickFolderInto('tifSrc', 'Escolha a pasta com os TIFFs'); if (p) { showPanel('tiff'); loadTiffPreview(); } } },
            { label: 'Abrir Conversor', onClick: () => showPanel('tiff') }
          ], meta);
          return;
        }

        addChat('jarvis', `Entendido: <strong>Resgate Kodak (TIFF &rarr; JPG)</strong>` +
          (mKb ? ` (limite ${mKb[1]} KB)` : '') + `. Como deseja prosseguir?`, [
          { label: 'Abrir Conversor', cls: 'btn-cyan', onClick: () => showPanel('tiff') },
          { label: 'Escolher Pasta e Abrir Conversor', cls: 'btn-ok', onClick: async () => { const p = $('tifSrc').value || await pickFolderInto('tifSrc', 'Escolha a pasta com os TIFFs'); if (p) { showPanel('tiff'); loadTiffPreview(); } } }
        ], meta);
        return;
      }

      if (intent === 'excel') {
        if (pathFound) {
          if (/\.(xlsx|csv)$/i.test(pathFound)) $('exFile').value = pathFound;
          else $('exDir').value = pathFound;
        }
        addChat('jarvis', `Pronto para cruzar <strong>Planilha Excel &times; Pastas</strong>. Escolha a planilha e a pasta raiz no m&oacute;dulo:`, [
          { label: 'Abrir Planilha x Pastas', cls: 'btn-cyan', onClick: () => showPanel('excel') }
        ], meta);
        return;
      }

      if (intent === 'corrupt') {
        if (pathFound) $('corDir').value = pathFound;
        addChat('jarvis', `M&oacute;dulo <strong>Detector de JPG Corrompido</strong> pronto` + (pathFound ? ` para <code>${pathFound}</code>` : '') + `.`, [
          { label: 'Abrir e Iniciar Varredura', cls: 'btn-cyan', onClick: async () => { const p = $('corDir').value || await pickFolderInto('corDir', 'Escolha a pasta para testar JPGs'); if (p) { showPanel('corrupt'); startCorrupt(); } } }
        ], meta);
        return;
      }

      if (intent === 'move') {
        const parsed = parseMoveCommand(txt);
        if (!parsed.src && !parsed.dst) {
          pendingChatConfirm = { type: 'move-src', isCopy: parsed.isCopy };
          addChat('jarvis', `Qual pasta o ${senhor()} deseja ${parsed.isCopy ? 'copiar' : 'mover/transferir'}? (Digite o nome da pasta ou cole o caminho)`, [], meta);
          return;
        }
        await resolveMoveFlow(parsed.src, parsed.dst, parsed.isCopy, meta);
        return;
      }

      if (intent === 'conferente') {
        let q = pathFound;
        if (!q) {
          const mPasta = txt.match(/(?:pasta|diretorio|diret\u00f3rio)\s+(?:"([^"]+)"|'([^']+)'|(.+?))(?=\s+(?:para|em|pra|no|na|com|e\s+)\b|[.,;!?]|$)/i);
          if (mPasta) {
            q = (mPasta[1] || mPasta[2] || mPasta[3] || '').trim();
          } else {
            const mRel = txt.match(/\b((?:relacao|rela\u00e7\u00e3o|caixa)\s+[^\s,;!?]+(?:\s+\d+)?)/i);
            if (mRel) q = mRel[1].trim();
          }
        }
        if (q) {
          const res = await api('/api/find-folder', { method: 'POST', headers: {'Content-Type':'application/json'}, body: JSON.stringify({ query: q }) }).catch(() => ({ ok: false, matches: [] }));
          const ms = (res && res.ok && Array.isArray(res.matches)) ? res.matches : [];
          if (ms.length === 1) {
            const p = ms[0].Path;
            addChat('jarvis', `Encontrei <code>${p.replace(/</g, '&lt;')}</code>. Posso carregar no <strong>Conferente de Docs (OCR + MLP)</strong>:`, [
              { label: 'Abrir no Conferente', cls: 'btn-cyan', onClick: async () => { showPanel('conferente'); await cfLoadPath(p); } }
            ], meta);
            return;
          }
          if (ms.length > 1) {
            const btns = ms.slice(0, 4).map(m => ({
              label: m.Name,
              cls: 'btn-cyan',
              onClick: async () => { showPanel('conferente'); await cfLoadPath(m.Path); }
            }));
            const lista = ms.map((m, i) => `${i + 1}) <code>${m.Path.replace(/</g, '&lt;')}</code>`).join('<br/>');
            addChat('jarvis', `Encontrei mais de uma pasta para <strong>${q.replace(/</g, '&lt;')}</strong>:<br/>${lista}<br/>Escolha qual deseja abrir no Conferente:`, btns, meta);
            return;
          }
          addChat('jarvis', `N&atilde;o localizei automaticamente a pasta <strong>${q.replace(/</g, '&lt;')}</strong>, ${senhor()}. Selecione manualmente no Conferente:`, [
            { label: 'Abrir Conferente e Escolher Pasta', cls: 'btn-cyan', onClick: () => { showPanel('conferente'); $('cfBtnPick').click(); } }
          ], meta);
          return;
        }
        addChat('jarvis', `M&oacute;dulo <strong>Conferente de Docs (OCR + MLP)</strong> pronto, ${senhor()}.`, [
          { label: 'Abrir Conferente', cls: 'btn-cyan', onClick: () => showPanel('conferente') }
        ], meta);
        return;
      }

      const talk = jarvisSmallTalk(low, txt);
      if (talk) { addChat('jarvis', talk.html, talk.actions || [], meta); return; }

      addChat('jarvis', pick(JV_FALLBACK) + '<br/>No momento domino: <strong>1) Renumerar pastas</strong>, <strong>2) Planilha &times; Pastas</strong>, <strong>3) Converter TIFF Kodak</strong>, <strong>4) Buscar JPG corrompido</strong> e <strong>5) Conferente de Docs</strong>.', [
        { label: '1. Renumerar', onClick: () => showPanel('rename') },
        { label: '2. Planilha', onClick: () => showPanel('excel') },
        { label: '3. TIFF Kodak', onClick: () => showPanel('tiff') },
        { label: '4. JPG Corrompido', onClick: () => showPanel('corrupt') },
        { label: '5. Conferente', onClick: () => showPanel('conferente') }
      ], meta);
    }

    async function handleChatCommand(raw) {
      try {
        const txt = raw.trim();
        if (!txt) return;
        addChat('user', txt.replace(/</g, '&lt;'));
        $('chatInput').value = '';
        JarvisHolo.pulse(1.0, 'ANALISANDO');

        const low = txt.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');

        // Comando digitado para interromper conversao em andamento
        if (chatTiffRunning && /^(parar|pare|cancela|cancelar|stop|interromper)\b/.test(low.trim())) {
          await api('/api/tiff/stop', { method: 'POST' }).catch(() => {});
          addChat('jarvis', `Solicita&ccedil;&atilde;o de parada enviada, ${senhor()}. Interrompendo a convers&atilde;o...`);
          return;
        }

        // Comando digitado para interromper transferencia em andamento
        if (chatMoveRunning && /^(parar|pare|cancela|cancelar|stop|interromper)\b/.test(low.trim())) {
          await api('/api/move/stop', { method: 'POST' }).catch(() => {});
          addChat('jarvis', `Solicita&ccedil;&atilde;o de parada enviada, ${senhor()}. Interrompendo a transfer&ecirc;ncia...`);
          return;
        }

        // Comando digitado para desfazer a ultima transferencia ou renomeacao
        if (/^(desfazer|desfaca|reverter|voltar nomes)\b/.test(low.trim())) {
          JarvisHolo.pulse(0.9, 'DESFAZENDO');
          const rm = await api('/api/move/undo', { method: 'POST' }).catch(() => ({ ok: false }));
          if (rm && rm.ok) {
            addChat('jarvis', `Desfeito, ${senhor()}: a pasta <strong><code>${String(rm.folderName || '').replace(/</g, '&lt;')}</code></strong> voltou para o local de origem.<br/><br/>Tem algo mais em que eu possa ajudar, ${senhor()}?`);
            return;
          }
          const ru = await api('/api/rename/undo', { method: 'POST' }).catch(e => ({ ok: false, error: String(e) }));
          if (ru && ru.ok) {
            addChat('jarvis', `Desfeito, ${senhor()}: <strong>${ru.renamed}</strong> pasta(s) voltaram ao nome anterior.<br/><br/>Tem algo mais em que eu possa ajudar, ${senhor()}?`);
          } else {
            addChat('jarvis', `N&atilde;o h&aacute; transfer&ecirc;ncia ou renomea&ccedil;&atilde;o recente para desfazer, ${senhor()}.`);
          }
          return;
        }

        // Se ha uma confirmacao pendente no chat
        if (pendingChatConfirm) {
          const cleanResp = low.replace(/[!?.,;]+/g, ' ').trim();
          const isCancel = /^(nao|n|cancela|cancelar|deixa|esquece|parar)\b/.test(cleanResp);
          const isYes = /^(sim|s|autorizo|pode|pode converter|pode renomear|pode copiar|pode transferir|pode ir|ok|okay|confirmo|manda bala|vai|claro|com certeza|iniciar|converter|renomear|copiar|transferir)\b/.test(cleanResp);

          if (pendingChatConfirm.type === 'tiff') {
            if (isYes) { const p = pendingChatConfirm; await startTiffInChat(p.srcDir, p.count); return; }
            if (isCancel) { pendingChatConfirm = null; addChat('jarvis', `Convers&atilde;o cancelada, ${senhor()}. Precisa de algo mais?`); return; }
          } else if (pendingChatConfirm.type === 'tiff-pick') {
            if (isCancel) { pendingChatConfirm = null; addChat('jarvis', `Convers&atilde;o cancelada, ${senhor()}. Precisa de algo mais?`); return; }
            const mIdx = cleanResp.match(/(\d+)/);
            if (mIdx) {
              const idx = parseInt(mIdx[1], 10) - 1;
              if (idx >= 0 && idx < pendingChatConfirm.matches.length) {
                const chosen = pendingChatConfirm.matches[idx];
                pendingChatConfirm = { type: 'tiff', srcDir: chosen.Path, count: chosen.TiffCount };
                addChat('jarvis', `Selecionada <code>${chosen.Path.replace(/</g, '&lt;')}</code> com <strong>${chosen.TiffCount}</strong> arquivo(s) TIFF.<br/>Autoriza iniciar a convers&atilde;o para JPG agora, ${senhor()}?`);
                return;
              }
            }
          } else if (pendingChatConfirm.type === 'ren-folder') {
            if (isCancel) { pendingChatConfirm = null; addChat('jarvis', `Renomea&ccedil;&atilde;o cancelada, ${senhor()}. Precisa de algo mais?`); return; }
            const p = pendingChatConfirm; pendingChatConfirm = null;
            const q = extractPath(txt) || txt.replace(/^pasta\s+/i, '').trim();
            const res = await api('/api/find-folder', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ query: q }) }).catch(() => ({ ok: false, matches: [] }));
            const matches = (res && res.ok && Array.isArray(res.matches)) ? res.matches : [];
            if (matches.length === 1) { await inspectRenameFolderInChat(matches[0].Path, p.preStart, null); return; }
            if (matches.length > 1) {
              const lista = matches.map((m, i) => `${i + 1}) <code>${m.Path.replace(/</g, '&lt;')}</code>`).join('<br/>');
              pendingChatConfirm = { type: 'ren-pick-dir', matches, preStart: p.preStart };
              addChat('jarvis', `Encontrei mais de uma pasta para <strong>${q.replace(/</g, '&lt;')}</strong>:<br/>${lista}<br/>Digite o n&uacute;mero da pasta desejada (ex: <strong>1</strong>) ou <strong>cancelar</strong>.`);
              return;
            }
            pendingChatConfirm = { type: 'ren-folder', preStart: p.preStart };
            addChat('jarvis', `N&atilde;o encontrei a pasta <strong>${q.replace(/</g, '&lt;')}</strong>. Cole o caminho completo ou informe outro nome, ${senhor()}.`);
            return;
          } else if (pendingChatConfirm.type === 'ren-pick-dir') {
            if (isCancel) { pendingChatConfirm = null; addChat('jarvis', `Renomea&ccedil;&atilde;o cancelada, ${senhor()}. Precisa de algo mais?`); return; }
            const mIdx = cleanResp.match(/(\d+)/);
            if (mIdx) {
              const idx = parseInt(mIdx[1], 10) - 1;
              if (idx >= 0 && idx < pendingChatConfirm.matches.length) {
                const chosen = pendingChatConfirm.matches[idx];
                const ps = pendingChatConfirm.preStart;
                pendingChatConfirm = null;
                await inspectRenameFolderInChat(chosen.Path, ps, null);
                return;
              }
            }
          } else if (pendingChatConfirm.type === 'ren-group') {
            if (isCancel) { pendingChatConfirm = null; addChat('jarvis', `Renomea&ccedil;&atilde;o cancelada, ${senhor()}. Precisa de algo mais?`); return; }
            const p = pendingChatConfirm;
            let chosen = null;
            if (/^\d+$/.test(cleanResp)) {
              const idx = parseInt(cleanResp, 10) - 1;
              if (idx >= 0 && idx < p.groups.length) chosen = p.groups[idx];
            } else {
              const normIn = cleanResp;
              chosen = p.groups.find(g => g.BaseName.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '') === normIn)
                    || p.groups.find(g => g.BaseName.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').includes(normIn));
            }
            if (chosen) {
              if (p.preStart !== null && !isNaN(p.preStart)) {
                pendingChatConfirm = null;
                await previewRenameInChat(p.parentDir, chosen.BaseName, p.preStart, null);
                return;
              }
              pendingChatConfirm = { type: 'ren-start', parentDir: p.parentDir, baseName: chosen.BaseName };
              addChat('jarvis', `Selecionada a base <strong><code>${chosen.BaseName.replace(/</g, '&lt;')}</code></strong> (${chosen.Folders.length} pasta(s) com arquivos).<br/>Em qual n&uacute;mero de sequ&ecirc;ncia o ${senhor()} quer iniciar?`);
              return;
            }
            addChat('jarvis', `N&atilde;o identifiquei qual grupo escolher. Digite o n&uacute;mero (de 1 a ${p.groups.length}) ou o nome da base, ${senhor()}.`);
            return;
          } else if (pendingChatConfirm.type === 'ren-start') {
            if (isCancel) { pendingChatConfirm = null; addChat('jarvis', `Renomea&ccedil;&atilde;o cancelada, ${senhor()}. Precisa de algo mais?`); return; }
            const mNum = cleanResp.match(/-?(\d+)/);
            if (mNum) {
              const p = pendingChatConfirm;
              pendingChatConfirm = null;
              await previewRenameInChat(p.parentDir, p.baseName, parseInt(mNum[1], 10), null);
              return;
            }
            addChat('jarvis', `Informe um n&uacute;mero inicial para a sequ&ecirc;ncia de <code>${pendingChatConfirm.baseName.replace(/</g, '&lt;')}</code> (ex: <strong>7</strong>) ou digite <strong>cancelar</strong>.`);
            return;
          } else if (pendingChatConfirm.type === 'ren-confirm') {
            if (isYes) {
              const p = pendingChatConfirm; pendingChatConfirm = null;
              JarvisHolo.pulse(1.1, 'RENOMEANDO');
              const rx = await api('/api/rename/execute', {
                method: 'POST', headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ parentDir: p.parentDir, plan: p.plan })
              }).catch(e => ({ ok: false, error: String(e) }));
              if (rx && rx.ok) {
                if ($('btnRenUndo')) $('btnRenUndo').disabled = !rx.canUndo;
                addChat('jarvis', `Renomea&ccedil;&atilde;o conclu&iacute;da, ${senhor()}: <strong>${rx.renamed}</strong> pasta(s) da base <code>${p.baseName.replace(/</g, '&lt;')}</code> atualizadas com sucesso. (Se precisar reverter, basta digitar <strong>desfazer</strong>.)<br/><br/>Precisa de algo mais, ${senhor()}?`);
              } else {
                addChat('jarvis', `Ocorreu um erro ao renomear, ${senhor()}: <code>${String(rx && rx.error ? rx.error : 'erro').replace(/</g, '&lt;')}</code>`);
              }
              return;
            }
            if (isCancel) { pendingChatConfirm = null; addChat('jarvis', `Renomea&ccedil;&atilde;o cancelada, ${senhor()}. Precisa de algo mais?`); return; }
          } else if (pendingChatConfirm.type === 'move-src') {
            if (isCancel) { pendingChatConfirm = null; addChat('jarvis', `Opera&ccedil;&atilde;o cancelada, ${senhor()}. Precisa de algo mais?`); return; }
            const p = pendingChatConfirm; pendingChatConfirm = null;
            await resolveMoveFlow(cleanFolderRef(txt), p.dstQuery || '', !!p.isCopy, null);
            return;
          } else if (pendingChatConfirm.type === 'move-dst') {
            if (isCancel) { pendingChatConfirm = null; addChat('jarvis', `Opera&ccedil;&atilde;o cancelada, ${senhor()}. Precisa de algo mais?`); return; }
            const p = pendingChatConfirm; pendingChatConfirm = null;
            await resolveMoveFlow(p.srcDir, cleanFolderRef(txt), !!p.isCopy, null);
            return;
          } else if (pendingChatConfirm.type === 'move-pick-src') {
            if (isCancel) { pendingChatConfirm = null; addChat('jarvis', `Opera&ccedil;&atilde;o cancelada, ${senhor()}. Precisa de algo mais?`); return; }
            const mIdx = cleanResp.match(/(\d+)/);
            if (mIdx) {
              const idx = parseInt(mIdx[1], 10) - 1;
              if (idx >= 0 && idx < pendingChatConfirm.matches.length) {
                const chosen = pendingChatConfirm.matches[idx].Path;
                const dstQ = pendingChatConfirm.dstQuery || '';
                const ic = !!pendingChatConfirm.isCopy;
                pendingChatConfirm = null;
                await resolveMoveFlow(chosen, dstQ, ic, null);
                return;
              }
            }
          } else if (pendingChatConfirm.type === 'move-pick-dst') {
            if (isCancel) { pendingChatConfirm = null; addChat('jarvis', `Opera&ccedil;&atilde;o cancelada, ${senhor()}. Precisa de algo mais?`); return; }
            const mIdx = cleanResp.match(/(\d+)/);
            if (mIdx) {
              const idx = parseInt(mIdx[1], 10) - 1;
              if (idx >= 0 && idx < pendingChatConfirm.matches.length) {
                const chosen = pendingChatConfirm.matches[idx].Path;
                const srcD = pendingChatConfirm.srcDir;
                const ic = !!pendingChatConfirm.isCopy;
                pendingChatConfirm = null;
                await resolveMoveFlow(srcD, chosen, ic, null);
                return;
              }
            }
          } else if (pendingChatConfirm.type === 'move-confirm') {
            if (isYes) { const p = pendingChatConfirm; await startMoveInChat(p.srcDir, p.dstParentDir, !!p.isCopy); return; }
            if (isCancel) { pendingChatConfirm = null; addChat('jarvis', `Opera&ccedil;&atilde;o cancelada, ${senhor()}. Tem algo mais em que eu possa ajudar?`); return; }
          }
          pendingChatConfirm = null;
        }

        const pathFound = extractPath(txt);
        const intent = detectIntent(low);
        await executeIntent(intent, txt, low, pathFound);
      } catch (err) {
        addChat('jarvis', 'Ocorreu um erro ao interpretar o comando, senhor: <code>' + String(err && err.message ? err.message : err) + '</code>');
      }
    }

    const chatInputEl = $('chatInput');
    const autoGrow = () => { chatInputEl.style.height = 'auto'; chatInputEl.style.height = Math.min(chatInputEl.scrollHeight, 180) + 'px'; };
    const sendChat = () => { const v = chatInputEl.value; if (!v.trim()) return; handleChatCommand(v); chatInputEl.value = ''; autoGrow(); };
    $('btnChatSend').addEventListener('click', sendChat);
    chatInputEl.addEventListener('input', autoGrow);
    chatInputEl.addEventListener('keydown', e => { if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); sendChat(); } });
    document.querySelectorAll('.chip').forEach(c => c.addEventListener('click', () => { chatInputEl.value = c.dataset.ex; autoGrow(); chatInputEl.focus(); }));
    $('btnNewChat').addEventListener('click', () => {
      showPanel('chat');
      $('chatBox').innerHTML = '';
      chatQueue = Promise.resolve();
      addChat('jarvis', 'Nova conversa iniciada, senhor. Em que posso ajudar?');
    });

    // ==================== MODULO 1: RENUMERAR (GUIADO POR PERGUNTAS) ====================
    let lastRenamePlan = [];
    function showRenStep(n) {
      for (let i = 1; i <= 4; i++) {
        const el = $('renStep' + i);
        if (el) el.style.display = (i === n) ? '' : 'none';
      }
      $('renTableWrap').style.display = (n === 4) ? '' : 'none';
      if (n === 2) $('renDirEcho').textContent = $('renDir').value.trim();
    }

    $('btnRenPick').addEventListener('click', async () => {
      const p = await pickFolderInto('renDir', 'Escolha a pasta pai');
      if (p) showRenStep(2);
    });
    $('btnRenNext1').addEventListener('click', () => {
      if (!$('renDir').value.trim()) { alert('Escolha ou cole o caminho da pasta primeiro.'); return; }
      showRenStep(2);
    });
    $('btnRenKeepName').addEventListener('click', () => {
      $('renFilter').value = '';
      $('renNewPrefix').value = '';
      $('renPrefBox').style.display = 'none';
      showRenStep(3);
    });
    $('btnRenCustomPref').addEventListener('click', () => {
      $('renPrefBox').style.display = '';
      $('renFilter').focus();
    });
    $('btnRenNext2').addEventListener('click', () => showRenStep(3));
    $('btnRenBack2').addEventListener('click', () => showRenStep(1));
    $('btnRenBack3').addEventListener('click', () => showRenStep(2));
    $('btnRenBack4').addEventListener('click', () => showRenStep(3));
    $('btnRenRestart').addEventListener('click', () => {
      $('renPrefBox').style.display = 'none';
      showRenStep(1);
    });

    async function previewRename() {
      const parentDir = $('renDir').value.trim();
      if (!parentDir) { showRenStep(1); return; }
      JarvisHolo.pulse(0.75, 'SIMULANDO');
      const r = await api('/api/rename/preview', {
        method: 'POST', headers: {'Content-Type':'application/json'},
        body: JSON.stringify({
          parentDir, filterPrefix: $('renFilter').value.trim(), newPrefix: $('renNewPrefix').value.trim(),
          startNum: parseInt($('renStart').value || '1', 10), separator: $('renSep').value,
          firstNoSuffix: $('renFirstNoSuf').checked, padDigits: parseInt($('renPad').value || '0', 10)
        })
      });
      showRenStep(4);
      if (!r.ok) { $('renStatus').textContent = 'Erro: ' + r.error; $('btnRenExec').disabled = true; return; }
      lastRenamePlan = r.plan || [];
      const tbody = $('renBody');
      if (lastRenamePlan.length === 0) {
        tbody.innerHTML = '<tr><td colspan="4" style="color:var(--warn); text-align:center; padding:20px;">Nenhuma subpasta encontrada com esse filtro.</td></tr>';
        $('btnRenExec').disabled = true;
        $('renStatus').textContent = 'Nenhuma subpasta encontrada nessa pasta.';
        return;
      }
      tbody.innerHTML = lastRenamePlan.map((it, i) => `
        <tr><td>${i + 1}</td><td>${it.OldName}</td><td><strong>${it.NewName}</strong></td>
        <td>${it.Changed ? '<span class="badge b-cyan">Vai renomear</span>' : '<span class="badge b-ok">Igual</span>'}</td></tr>
      `).join('');
      const changes = lastRenamePlan.filter(x => x.Changed).length;
      $('btnRenExec').disabled = changes === 0;
      $('renStatus').textContent = changes > 0
        ? `Pr\u00e9via pronta: ${changes} de ${lastRenamePlan.length} pasta(s) ser\u00e3o renomeadas. Tem certeza que deseja continuar?`
        : `Todas as ${lastRenamePlan.length} pastas j\u00e1 est\u00e3o com os nomes esperados.`;
    }
    $('btnRenPreview').addEventListener('click', previewRename);

    $('btnRenExec').addEventListener('click', async () => {
      JarvisHolo.pulse(1.1, 'RENOMEANDO');
      const r = await api('/api/rename/execute', {
        method: 'POST', headers: {'Content-Type':'application/json'},
        body: JSON.stringify({ parentDir: $('renDir').value.trim(), plan: lastRenamePlan })
      });
      if (r.ok) {
        $('renStatus').textContent = `Conclu\u00eddo: ${r.renamed} pasta(s) renomeada(s) com sucesso!`;
        $('btnRenUndo').disabled = !r.canUndo;
        $('btnRenExec').disabled = true;
        const tbody = $('renBody');
        if (tbody) tbody.querySelectorAll('.b-cyan').forEach(b => { b.className = 'badge b-ok'; b.textContent = 'Renomeada'; });
      } else $('renStatus').textContent = 'Erro: ' + r.error;
    });

    $('btnRenUndo').addEventListener('click', async () => {
      if (!confirm('Desfazer a ultima renomeacao de pastas?')) return;
      JarvisHolo.pulse(0.9, 'DESFAZENDO');
      const r = await api('/api/rename/undo', { method: 'POST' });
      if (r.ok) {
        $('renStatus').textContent = `Desfeito: ${r.renamed} pasta(s) voltaram ao nome anterior.`;
        $('btnRenUndo').disabled = true;
        previewRename();
      } else $('renStatus').textContent = 'Erro: ' + r.error;
    });

    // ==================== MODULO 2: PLANILHA x PASTAS ====================
    let lastExReport = null, curExTab = 'diff';
    $('btnExPickDir').addEventListener('click', () => pickFolderInto('exDir', 'Escolha a pasta raiz das caixas'));

    async function inspectExcel(sheetName = '') {
      const fp = $('exFile').value.trim();
      if (!fp) return;
      const r = await api('/api/excel/inspect', {
        method: 'POST', headers: {'Content-Type':'application/json'},
        body: JSON.stringify({ filePath: fp, sheetName })
      });
      if (!r.ok) { alert('Erro ao ler planilha: ' + r.error); return; }
      if (!sheetName) {
        $('exSheet').innerHTML = (r.sheets || []).map(s => `<option value="${s.replace(/"/g,'&quot;')}">${s}</option>`).join('');
      }
      $('exCol').innerHTML = (r.columns || []).map((c, idx) => `<option value="${idx}">${c}</option>`).join('');
    }
    $('btnExPickFile').addEventListener('click', async () => {
      const r = await api('/api/pick-file', {
        method: 'POST', headers: {'Content-Type':'application/json'},
        body: JSON.stringify({ title: 'Selecione a planilha Excel ou CSV', filter: 'Planilhas (*.xlsx;*.csv)|*.xlsx;*.csv' })
      });
      if (!r.cancelled && r.path) { $('exFile').value = r.path; inspectExcel(''); }
    });
    $('exSheet').addEventListener('change', () => inspectExcel($('exSheet').value));

    function renderExcelTable() {
      const tbody = $('exBody');
      if (!lastExReport) return;
      const items = (lastExReport.Items || []).filter(it => {
        if (curExTab === 'diff') return it.Status !== 'ok';
        return it.Status === curExTab;
      });
      if (items.length === 0) {
        tbody.innerHTML = '<tr><td colspan="3" style="color:var(--ok); text-align:center; padding:20px;">Nenhum item nesta aba.</td></tr>'; return;
      }
      tbody.innerHTML = items.map(it => {
        const b = it.Status === 'ok' ? '<span class="badge b-ok">Bateu 100%</span>'
                : (it.Status === 'missing' ? '<span class="badge b-miss">Falta na Pasta</span>' : '<span class="badge b-extra">Sobrando na Pasta</span>');
        return `<tr><td><strong>${it.Name}</strong></td><td>${b}</td><td style="color:var(--muted);">${it.Suggestion || it.FullPath || ''}</td></tr>`;
      }).join('');
    }
    document.querySelectorAll('[data-extab]').forEach(t => t.addEventListener('click', () => {
      document.querySelectorAll('[data-extab]').forEach(x => x.classList.remove('active'));
      t.classList.add('active'); curExTab = t.dataset.extab; renderExcelTable();
    }));

    $('btnExRun').addEventListener('click', async () => {
      const filePath = $('exFile').value.trim(), rootFolder = $('exDir').value.trim();
      if (!filePath || !rootFolder) { alert('Selecione a planilha e a pasta raiz.'); return; }
      JarvisHolo.pulse(1.0, 'CONFERINDO');
      const r = await api('/api/excel/compare', {
        method: 'POST', headers: {'Content-Type':'application/json'},
        body: JSON.stringify({
          filePath, sheetName: $('exSheet').value, colIndex: parseInt($('exCol').value || '0', 10),
          skipHeader: $('exSkipHeader').checked, rootFolder, recursive: $('exRecursive').checked
        })
      });
      if (!r.ok) { alert('Erro: ' + r.error); return; }
      lastExReport = r.report;
      $('exStPlan').textContent = lastExReport.TotalExcel;
      $('exStOk').textContent = lastExReport.Matched;
      $('exStMiss').textContent = lastExReport.Missing;
      $('exStExtra').textContent = lastExReport.Extra;
      $('btnExExport').disabled = false;
      renderExcelTable();
    });
    $('btnExExport').addEventListener('click', () => { window.location.href = `/api/excel/export?token=${TOKEN}`; });

    // ==================== MODULO 3: TIFF -> JPG (DINAMICO + CONFIRMACAO + RELATORIO) ====================
    let tifTimer = null;
    let lastTifPreviewCount = 0;

    function renderTiffSummary() {
      const src = $('tifSrc').value.trim();
      if (!src || lastTifPreviewCount <= 0) return;
      const cleanSrc = src.replace(/[\\\/]+$/, '');
      const dst = $('tifDst').value.trim() || (cleanSrc + '-jpg (ao lado da pasta m\u00e3e, como Doc (1).jpg...)');
      const lim = $('tifLimit').value || '999';
      const qual = $('tifQual').value || '80';
      const maxW = parseInt($('tifMaxW').value || '0', 10);
      const th = $('tifThreads').value || '4';
      const esc = s => s.replace(/</g, '&lt;');
      $('tifSummaryInfo').innerHTML =
        `<div><strong>Origem:</strong> <code>${esc(src)}</code></div>` +
        `<div><strong>Destino:</strong> <code>${esc(dst)}</code></div>` +
        `<div><strong>Arquivos localizados:</strong> <span class="badge b-cyan">${lastTifPreviewCount} TIFF(s)</span></div>` +
        `<div style="color:var(--muted); margin-top:4px;">Limite: <strong>${lim} KB</strong> &bull; Qualidade: <strong>${qual}</strong> &bull; Largura: <strong>${maxW > 0 ? maxW + 'px' : 'Original'}</strong> &bull; Threads: <strong>${th}</strong></div>`;
    }

    async function loadTiffPreview() {
      const srcDir = $('tifSrc').value.trim();
      if (!srcDir) {
        $('tifConfirmBox').style.display = 'none';
        $('tifStatus').textContent = 'Informe ou escolha uma pasta com arquivos TIFF primeiro.';
        return;
      }
      $('tifStatus').textContent = 'Analisando pasta de origem...';
      const r = await api('/api/find-folder', {
        method: 'POST', headers: {'Content-Type':'application/json'},
        body: JSON.stringify({ query: srcDir })
      }).catch(() => ({ ok: false, matches: [] }));
      const matches = (r && r.ok && Array.isArray(r.matches)) ? r.matches : [];
      if (matches.length === 0) {
        lastTifPreviewCount = 0;
        $('tifConfirmBox').style.display = 'none';
        $('tifStatus').textContent = 'Pasta n\u00e3o encontrada. Verifique o caminho informado.';
        return;
      }
      const m = matches[0];
      $('tifSrc').value = m.Path;
      lastTifPreviewCount = m.TiffCount || 0;
      $('tifStProg').textContent = `0 / ${lastTifPreviewCount}`;
      $('tifStConv').textContent = '0';
      $('tifStReenc').textContent = '0';
      $('tifStErr').textContent = '0';
      $('tifBar').style.width = '0%';
      if (lastTifPreviewCount === 0) {
        $('tifConfirmBox').style.display = 'none';
        $('tifStatus').textContent = `Nenhum arquivo .tif ou .tiff encontrado diretamente em: ${m.Path}`;
        return;
      }
      renderTiffSummary();
      $('tifConfirmBox').style.display = '';
      $('tifStatus').textContent = `Pr\u00e9via pronta: ${lastTifPreviewCount} arquivo(s) TIFF prontos para convers\u00e3o. Aguardando sua confirma\u00e7\u00e3o.`;
    }

    $('btnTifPickSrc').addEventListener('click', async () => {
      const p = await pickFolderInto('tifSrc', 'Escolha a pasta com os arquivos TIFF');
      if (p) loadTiffPreview();
    });
    $('btnTifPickDst').addEventListener('click', async () => {
      await pickFolderInto('tifDst', 'Escolha a pasta de destino dos JPGs');
      renderTiffSummary();
    });
    $('btnTifCheck').addEventListener('click', loadTiffPreview);
    ['tifDst', 'tifLimit', 'tifQual', 'tifMaxW', 'tifThreads'].forEach(id => {
      $(id).addEventListener('input', renderTiffSummary);
    });
    $('btnTifConfirmYes').addEventListener('click', () => { $('tifConfirmBox').style.display = 'none'; startTiff(); });
    $('btnTifConfirmNo').addEventListener('click', () => {
      $('tifConfirmBox').style.display = 'none';
      $('tifStatus').textContent = 'Convers\u00e3o cancelada pelo usu\u00e1rio.';
    });

    async function startTiff() {
      const srcDir = $('tifSrc').value.trim();
      if (!srcDir) { alert('Informe a pasta de origem com os TIFFs.'); return; }
      $('tifConfirmBox').style.display = 'none';
      JarvisHolo.pulse(1.15, 'CONVERTENDO');
      $('btnTifCheck').disabled = true; $('btnTifStart').disabled = true; $('btnTifStop').disabled = false;
      $('tifBar').style.width = '0%'; $('tifLogs').textContent = 'Iniciando convers\u00e3o e gerando relat\u00f3rio em tempo real...';
      const r = await api('/api/tiff/start', {
        method: 'POST', headers: {'Content-Type':'application/json'},
        body: JSON.stringify({
          srcDir, dstDir: $('tifDst').value.trim(),
          limitKB: parseInt($('tifLimit').value || '999', 10),
          quality: parseInt($('tifQual').value || '80', 10),
          maxWidth: parseInt($('tifMaxW').value || '0', 10),
          threads: parseInt($('tifThreads').value || '4', 10)
        })
      });
      if (!r.ok) { alert('Erro: ' + r.error); $('btnTifCheck').disabled = false; $('btnTifStart').disabled = false; $('btnTifStop').disabled = true; return; }
      if (tifTimer) clearInterval(tifTimer);
      tifTimer = setInterval(pollTiff, 300);
    }
    async function pollTiff() {
      const st = await api('/api/tiff/status');
      const pct = st.total > 0 ? Math.round((st.done / st.total) * 100) : 0;
      $('tifBar').style.width = pct + '%';
      $('tifStProg').textContent = `${st.done} / ${st.total} (${pct}%)`;
      $('tifStConv').textContent = st.converted;
      $('tifStReenc').textContent = st.reencoded;
      $('tifStErr').textContent = st.errors;
      $('tifStatus').textContent = `${st.isRunning ? 'Convertendo em tempo real' : 'Relat\u00f3rio final conclu\u00eddo'}: ${st.done}/${st.total} TIFFs (${pct}%) | JPGs gerados: ${st.converted} (re-encode: ${st.reencoded}) | Erros: ${st.errors} | Destino: ${st.destPath}`;
      $('tifLogs').textContent = (st.logs || []).join('\n');
      $('tifLogs').scrollTop = $('tifLogs').scrollHeight;
      if (st.isRunning) JarvisHolo.pulse(0.65, 'CONVERTENDO');
      else { clearInterval(tifTimer); tifTimer = null; $('btnTifCheck').disabled = false; $('btnTifStart').disabled = false; $('btnTifStop').disabled = true; }
    }
    $('btnTifStart').addEventListener('click', startTiff);
    $('btnTifStop').addEventListener('click', () => api('/api/tiff/stop', { method: 'POST' }));

    // ==================== MODULO 4: JPG CORROMPIDO ====================
    let corTimer = null;
    $('btnCorPick').addEventListener('click', () => pickFolderInto('corDir', 'Escolha a pasta para testar JPGs'));
    async function startCorrupt() {
      const rootDir = $('corDir').value.trim();
      if (!rootDir) { alert('Informe a pasta para verificar.'); return; }
      JarvisHolo.pulse(1.1, 'VARRENDO');
      $('btnCorStart').disabled = true; $('btnCorStop').disabled = false; $('btnCorExport').disabled = true;
      $('corBar').style.width = '0%';
      const r = await api('/api/corrupt/start', {
        method: 'POST', headers: {'Content-Type':'application/json'},
        body: JSON.stringify({ rootDir, threads: parseInt($('corThreads').value || '6', 10) })
      });
      if (!r.ok) { alert('Erro: ' + r.error); $('btnCorStart').disabled = false; $('btnCorStop').disabled = true; return; }
      if (corTimer) clearInterval(corTimer);
      corTimer = setInterval(pollCorrupt, 300);
    }
    async function pollCorrupt() {
      const st = await api('/api/corrupt/status');
      const pct = st.total > 0 ? Math.round((st.done / st.total) * 100) : 0;
      $('corBar').style.width = pct + '%';
      const list = st.corrupted || [];
      $('corStatus').textContent = `${st.isRunning ? 'Verificando' : 'Concluido'}: ${st.done}/${st.total} JPGs | Corrompidos encontrados: ${list.length}`;
      const tbody = $('corBody');
      if (list.length === 0) {
        tbody.innerHTML = `<tr><td colspan="3" style="color:${st.isRunning ? 'var(--muted)' : 'var(--ok)'}; text-align:center; padding:20px;">${st.isRunning ? 'Varrendo...' : 'Nenhum JPG corrompido encontrado!'}</td></tr>`;
      } else {
        tbody.innerHTML = list.map(c => `<tr><td><strong>${c.RelPath}</strong></td><td>${(c.SizeBytes/1024).toFixed(1)} KB</td><td style="color:#fca5a5;">${c.Reason}</td></tr>`).join('');
      }
      if (st.isRunning) JarvisHolo.pulse(0.65, 'VARRENDO');
      else {
        clearInterval(corTimer); corTimer = null;
        $('btnCorStart').disabled = false; $('btnCorStop').disabled = true; $('btnCorExport').disabled = list.length === 0;
      }
    }
    $('btnCorStart').addEventListener('click', startCorrupt);
    $('btnCorStop').addEventListener('click', () => api('/api/corrupt/stop', { method: 'POST' }));
    $('btnCorExport').addEventListener('click', () => { window.location.href = `/api/corrupt/export?token=${TOKEN}`; });

// ==================== MODULO 5: CONFERENTE DE DOCS (v7.1) ====================
    let cfRelacao = '', cfCaixas = {}, cfResults = [], cfTab = 'all';
    let cfPollTimer = null, cfActiveItem = null, cfShowGuide = true, cfZoom = 1, cfBaseW = 0;

    const cfDefTh = Math.min(8, Math.max(2, (navigator.hardwareConcurrency || 4)));
    $('cfRngThreads').value = cfDefTh; $('cfValThreads').textContent = cfDefTh;
    $('cfRngThreads').addEventListener('input', () => $('cfValThreads').textContent = $('cfRngThreads').value);
    $('cfRngStreakH').addEventListener('input', () => $('cfValStreakH').textContent = $('cfRngStreakH').value + '%');
    $('cfRngStreakC').addEventListener('input', () => $('cfValStreakC').textContent = $('cfRngStreakC').value);
    $('cfRngBlank').addEventListener('input', () => $('cfValBlank').textContent = parseFloat($('cfRngBlank').value).toFixed(2) + '%');

    function cfFmtTime(sec) {
      if (!isFinite(sec) || sec < 0) return '--:--';
      const s = Math.round(sec), h = Math.floor(s / 3600), m = Math.floor((s % 3600) / 60), r = s % 60;
      const p = n => String(n).padStart(2, '0');
      return h > 0 ? `${h}h ${p(m)}m ${p(r)}s` : `${p(m)}:${p(r)}`;
    }

    function cfUpdatePills(st) {
      const tag = st.mlpActive ? 'MLP Ativa' : 'MLP';
      let txt = `${tag}: ${st.brainSamples || 0} licoes`;
      if (st.brainSuppressed > 0) txt += ` | ${st.brainSuppressed} FP evitados`;
      if (st.brainFlagged > 0) txt += ` | ${st.brainFlagged} pegos`;
      $('cfBrainPill').textContent = txt;
      if (typeof st.undoCount === 'number') {
        $('cfBtnUndo').disabled = st.undoCount <= 0;
        $('cfBtnUndo').textContent = st.undoCount > 0 ? `Desfazer (${st.undoCount})` : 'Desfazer (Z)';
      }
      const op = $('cfOcrPill');
      if (st.ocrErrors > 0) { op.className = 'cf-pill err'; op.textContent = `ERRO OCR (${st.ocrErrors})`; }
      else if (st.ocrCalls > 0) { op.className = 'cf-pill ok'; op.textContent = `${st.ocrStatus} | ${st.ocrNonEmpty}/${st.ocrCalls}`; }
      else if (st.ocrStatus) { op.className = st.ocrStatus.includes('Indispon') ? 'cf-pill err' : 'cf-pill ok'; op.textContent = st.ocrStatus; }
    }
    api('/api/conf/status?since=0').then(cfUpdatePills).catch(() => {});

    function cfApplyFolderRes(res) {
      if (!res || res.cancelled) return;
      cfRelacao = res.relacaoName;
      $('cfRelacaoPath').textContent = res.relacaoPath;
      cfCaixas = res.caixas || {};
      const keys = Object.keys(cfCaixas).sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
      const box = $('cfCaixasList'); box.innerHTML = '';
      if (keys.length === 0) {
        box.innerHTML = '<span style="color:var(--warn); grid-column:1/-1;">Nenhum JPG encontrado.</span>';
        $('cfBtnStart').disabled = true; return;
      }
      keys.forEach(cx => {
        const l = document.createElement('label'); l.className = 'cf-caixa-item';
        l.innerHTML = `<input type="checkbox" class="cf-chk-cx" value="${cx.replace(/"/g, '&quot;')}" checked /> <span>${cx} (${cfCaixas[cx]})</span>`;
        box.appendChild(l);
      });
      $('cfCaixasToggle').style.display = 'inline-block';
      box.onchange = cfUpdateSelCount;
      cfUpdateSelCount();
    }

    async function cfLoadPath(path) {
      const r = await api('/api/conf/load-path', { method: 'POST', headers: {'Content-Type':'application/json'}, body: JSON.stringify({ path }) });
      cfApplyFolderRes(r);
    }

    $('cfBtnPick').addEventListener('click', async () => {
      $('cfBtnPick').disabled = true;
      try { cfApplyFolderRes(await api('/api/conf/pick-folder', { method: 'POST' })); }
      finally { $('cfBtnPick').disabled = false; }
    });
    $('cfBtnAll').addEventListener('click', () => { document.querySelectorAll('.cf-chk-cx').forEach(c => c.checked = true); cfUpdateSelCount(); });
    $('cfBtnNone').addEventListener('click', () => { document.querySelectorAll('.cf-chk-cx').forEach(c => c.checked = false); cfUpdateSelCount(); });
    function cfUpdateSelCount() {
      let t = 0; document.querySelectorAll('.cf-chk-cx:checked').forEach(c => t += (cfCaixas[c.value] || 0));
      $('cfStTotal').textContent = t; $('cfBtnStart').disabled = t === 0;
    }

    document.querySelectorAll('[data-cftab]').forEach(b => b.addEventListener('click', () => {
      document.querySelectorAll('[data-cftab]').forEach(x => x.classList.remove('active'));
      b.classList.add('active'); cfTab = b.dataset.cftab; cfRenderTable();
    }));

    function cfMatchTab(r) {
      if (cfTab === 'virado') return r.IsVirado;
      if (cfTab === 'risco') return r.HasStreak;
      if (cfTab === 'branco') return r.IsBlank;
      return true;
    }
    function cfRecalc() {
      const v = cfResults.filter(r => r.IsVirado).length;
      const ri = cfResults.filter(r => r.HasStreak).length;
      const b = cfResults.filter(r => r.IsBlank).length;
      $('cfStVir').textContent = v; $('cfStRis').textContent = ri; $('cfStBra').textContent = b;
      $('cfCntAll').textContent = cfResults.length; $('cfCntVir').textContent = v; $('cfCntRis').textContent = ri; $('cfCntBra').textContent = b;
    }
    function cfBuildRow(item) {
      const tr = document.createElement('tr');
      let b = '';
      if (item.IsVirado) b += item.SavedAuto ? '<span class="badge b-ok">Girado &#10003;</span>' : '<span class="badge b-virado">Virado</span>';
      if (item.HasStreak) b += '<span class="badge b-miss">Com Risco</span>';
      if (item.IsBlank) b += '<span class="badge b-extra">Em Branco</span>';
      tr.innerHTML = `<td>${item.Caixa}</td><td>${item.Pasta}</td><td><strong>${item.Name}</strong></td><td>${b}</td><td style="color:var(--muted); font-size:0.8rem;">${item.Details}</td><td><button class="cf-vbtn btn-cyan" style="padding:4px 10px; font-size:0.78rem;">Visualizar</button></td>`;
      tr.style.cursor = 'pointer';
      tr.addEventListener('click', () => cfOpenModal(item));
      return tr;
    }
    function cfRenderTable() {
      const tb = $('cfBody'), list = cfResults.filter(cfMatchTab);
      if (list.length === 0) { tb.innerHTML = '<tr><td colspan="6" style="color:var(--muted); text-align:center; padding:22px;">Nenhuma ocorr&ecirc;ncia nesta categoria.</td></tr>'; return; }
      const f = document.createDocumentFragment(); list.forEach(it => f.appendChild(cfBuildRow(it)));
      tb.innerHTML = ''; tb.appendChild(f);
    }

    $('cfBtnStart').addEventListener('click', async () => {
      const sel = [...document.querySelectorAll('.cf-chk-cx:checked')].map(c => c.value);
      if (sel.length === 0) return;
      cfResults = []; cfRenderTable();
      $('cfBtnStart').disabled = true; $('cfBtnPick').disabled = true; $('cfBtnStop').disabled = false; $('cfBtnExport').disabled = true;
      $('cfProgWrap').style.display = ''; $('cfProgFill').style.width = '0%';
      JarvisHolo.setPaused(true);

      await api('/api/conf/start', {
        method: 'POST', headers: {'Content-Type':'application/json'},
        body: JSON.stringify({
          caixas: sel, threads: parseInt($('cfRngThreads').value, 10),
          checkOrientation: $('cfChkOrient').checked, checkHandwritten: $('cfChkHand').checked,
          useBrain: $('cfChkBrain').checked, autoSave: $('cfChkAuto').checked,
          minStreakPct: parseInt($('cfRngStreakH').value, 10) / 100,
          streakContrast: parseInt($('cfRngStreakC').value, 10),
          checkHorizontal: $('cfChkHoriz').checked, blankLimitPct: parseFloat($('cfRngBlank').value)
        })
      });
      if (cfPollTimer) clearInterval(cfPollTimer);
      cfPollTimer = setInterval(cfPoll, 300);
    });
    $('cfBtnStop').addEventListener('click', () => { $('cfBtnStop').disabled = true; api('/api/conf/stop', { method: 'POST' }); });

    async function cfPoll() {
      const st = await api('/api/conf/status?since=' + cfResults.length);
      const news = Array.isArray(st.newResults) ? st.newResults : (st.newResults ? [st.newResults] : []);
      if (news.length > 0) { cfResults.push(...news); cfRenderTable(); }
      $('cfStTotal').textContent = st.total; $('cfStDone').textContent = st.done;
      cfRecalc(); cfUpdatePills(st);

      const pct = st.total > 0 ? Math.round((st.done / st.total) * 100) : 0;
      $('cfProgPct').textContent = pct + '%'; $('cfProgFill').style.width = pct + '%';
      $('cfEtaElap').textContent = cfFmtTime(st.elapsedSec);
      if (st.done > 0 && st.elapsedSec > 0.15) {
        const spd = st.done / st.elapsedSec, rem = Math.max(0, st.total - st.done);
        $('cfEtaSpd').textContent = spd.toFixed(1).replace('.', ',') + ' docs/s';
        $('cfEtaRem').textContent = rem === 0 ? 'Concluido!' : '~ ' + cfFmtTime(rem / spd);
      }
      if (st.isRunning) {
        $('cfProgTxt').textContent = `Verificando (${st.done}/${st.total}): ${st.lastLabel || ''}`;
      } else {
        clearInterval(cfPollTimer); cfPollTimer = null;
        const full = await api('/api/conf/status?since=0');
        cfResults = Array.isArray(full.newResults) ? full.newResults : (full.newResults ? [full.newResults] : []);
        cfRecalc(); cfRenderTable(); cfUpdatePills(full);
        $('cfBtnStart').disabled = false; $('cfBtnPick').disabled = false; $('cfBtnStop').disabled = true; $('cfBtnExport').disabled = cfResults.length === 0;
        $('cfProgTxt').textContent = st.stopRequested ? `Interrompido (${st.done}/${st.total}).` : `Concluido (${st.done} docs em ${cfFmtTime(st.elapsedSec)})!`;
        if (!cfActiveItem) JarvisHolo.setPaused(false);
      }
    }

    // Modal Visualizador + Tela Cheia + Desfazer
    const cfMImg = $('cfMImg'), cfMBody = $('cfMBody');
    function cfApplyZoom(z) {
      cfZoom = Math.min(4.5, Math.max(0.4, z)); if (!cfBaseW) return;
      cfMImg.style.width = Math.round(cfBaseW * cfZoom) + 'px'; cfMImg.style.height = 'auto';
      $('cfZLbl').textContent = Math.round(cfZoom * 100) + '%';
    }
    function cfFitImg() {
      const nw = cfMImg.naturalWidth || 800, nh = cfMImg.naturalHeight || 1000;
      const sc = Math.min(Math.max(200, cfMBody.clientWidth - 24) / nw, Math.max(200, cfMBody.clientHeight - 24) / nh);
      cfBaseW = Math.max(200, Math.round(nw * sc)); cfZoom = 1;
      cfMImg.style.width = cfBaseW + 'px'; cfMImg.style.height = 'auto'; $('cfZLbl').textContent = '100%';
    }
    function cfSyncFs() {
      const fs = !!document.fullscreenElement || $('cfModalBox').classList.contains('is-fs');
      $('cfModalBg').classList.toggle('is-fs', fs); $('cfModalBox').classList.toggle('is-fs', fs);
      $('cfBtnFs').textContent = fs ? 'Sair Tela Cheia (F)' : 'Tela Cheia (F)';
      if (cfActiveItem) setTimeout(cfFitImg, 80);
    }
    function cfToggleFs() {
      if (!document.fullscreenElement) {
        if ($('cfModalBg').requestFullscreen) $('cfModalBg').requestFullscreen().catch(() => { $('cfModalBox').classList.toggle('is-fs'); cfSyncFs(); });
        else { $('cfModalBox').classList.toggle('is-fs'); cfSyncFs(); }
      } else document.exitFullscreen().catch(() => {});
    }
    document.addEventListener('fullscreenchange', () => { if (!document.fullscreenElement) $('cfModalBox').classList.remove('is-fs'); else $('cfModalBox').classList.add('is-fs'); cfSyncFs(); });
    window.addEventListener('resize', () => { if (cfActiveItem) cfFitImg(); });
    $('cfBtnFs').addEventListener('click', cfToggleFs);
    $('cfZIn').addEventListener('click', () => cfApplyZoom(cfZoom + 0.35));
    $('cfZOut').addEventListener('click', () => cfApplyZoom(cfZoom - 0.35));
    $('cfZFit').addEventListener('click', cfFitImg);
    cfMBody.addEventListener('wheel', e => { e.preventDefault(); cfApplyZoom(cfZoom + (e.deltaY < 0 ? 0.25 : -0.25)); }, { passive: false });

let cfIsDragging = false, cfDragStartX = 0, cfDragStartY = 0, cfStartScrollL = 0, cfStartScrollT = 0;
cfMBody.addEventListener('mousedown', e => {
  if (e.button !== 0) return;
  e.preventDefault();
  cfIsDragging = true;
  cfMBody.classList.add('dragging');
  cfDragStartX = e.clientX;
  cfDragStartY = e.clientY;
  cfStartScrollL = cfMBody.scrollLeft;
  cfStartScrollT = cfMBody.scrollTop;
});
window.addEventListener('mousemove', e => {
  if (!cfIsDragging) return;
  e.preventDefault();
  cfMBody.scrollLeft = cfStartScrollL - (e.clientX - cfDragStartX);
  cfMBody.scrollTop = cfStartScrollT - (e.clientY - cfDragStartY);
});
window.addEventListener('mouseup', () => {
  if (!cfIsDragging) return;
  cfIsDragging = false;
  cfMBody.classList.remove('dragging');
});

    function cfOpenModal(item) {
      cfActiveItem = item; cfShowGuide = true; JarvisHolo.setPaused(true);
      const list = cfResults.filter(cfMatchTab), idx = list.indexOf(item);
      $('cfMTitle').textContent = `${item.Name} (${idx + 1}/${list.length})`;
      $('cfMSub').textContent = `${cfRelacao} > ${item.Caixa} > ${item.Pasta}`;
      $('cfMReason').textContent = item.Details; $('cfMStatus').textContent = '';
      $('cfBtnPrev').disabled = idx <= 0; $('cfBtnNext').disabled = idx < 0 || idx >= list.length - 1;
      const g = $('cfMGuide'), bg = $('cfBtnGuide');
      if (item.HasStreak) {
        bg.style.display = 'inline-block'; bg.textContent = 'Ocultar Guia';
        g.className = item.StreakAxis === 'H' ? 'cf-guide-h' : 'cf-guide-v';
        g.style.left = item.StreakAxis === 'H' ? '0' : (item.StreakPosPct * 100) + '%';
        g.style.top = item.StreakAxis === 'H' ? (item.StreakPosPct * 100) + '%' : '0';
        g.style.display = 'block';
      } else { bg.style.display = 'none'; g.style.display = 'none'; }
      $('cfModalBg').classList.add('open');
      cfMImg.onload = cfFitImg;
      cfMImg.src = `/api/conf/image?id=${item.Id}&token=${TOKEN}&t=${Date.now()}`;
    }
    function cfCloseModal() {
      if (document.fullscreenElement) document.exitFullscreen().catch(() => {});
      $('cfModalBox').classList.remove('is-fs'); $('cfModalBg').classList.remove('is-fs'); $('cfModalBg').classList.remove('open');
      cfActiveItem = null; if (!cfPollTimer) JarvisHolo.setPaused(false);
    }
    function cfNav(step) { if (!cfActiveItem) return; const l = cfResults.filter(cfMatchTab), nx = l[l.indexOf(cfActiveItem) + step]; if (nx) cfOpenModal(nx); }
    $('cfBtnPrev').addEventListener('click', () => cfNav(-1));
    $('cfBtnNext').addEventListener('click', () => cfNav(1));
    $('cfBtnClose').addEventListener('click', cfCloseModal);
    $('cfBtnGuide').addEventListener('click', () => { cfShowGuide = !cfShowGuide; $('cfMGuide').style.display = cfShowGuide ? 'block' : 'none'; $('cfBtnGuide').textContent = cfShowGuide ? 'Ocultar Guia' : 'Mostrar Guia'; });

    async function cfFeedback(isFP) {
      if (!cfActiveItem) return;
      const it = cfActiveItem, lBefore = cfResults.filter(cfMatchTab), idx = lBefore.indexOf(it);
      $('cfMStatus').textContent = 'Treinando...';
      const r = await api('/api/conf/feedback', { method: 'POST', headers: {'Content-Type':'application/json'}, body: JSON.stringify({ id: it.Id, isFalsePositive: isFP }) });
      if (r.ok) {
        cfUpdatePills(r);
        if (isFP) {
          cfResults = cfResults.filter(x => x.Id !== it.Id); cfRecalc(); cfRenderTable();
          const lAfter = cfResults.filter(cfMatchTab);
          if (lAfter.length === 0) cfCloseModal(); else cfOpenModal(lAfter[Math.min(idx, lAfter.length - 1)]);
        } else {
          $('cfMStatus').textContent = 'Confirmado!';
          const nx = lBefore[idx + 1]; if (nx) setTimeout(() => cfOpenModal(nx), 200);
        }
      }
    }
    async function cfUndo() {
      if ($('cfBtnUndo').disabled) return;
      const r = await api('/api/conf/undo-feedback', { method: 'POST' });
      if (r.ok) {
        cfUpdatePills(r);
        if (r.restoredAlert) {
          if (!cfResults.some(x => x.Id === r.restoredAlert.Id)) { cfResults.push(r.restoredAlert); cfResults.sort((a, b) => a.Id - b.Id); }
          cfRecalc(); cfRenderTable();
          const t = cfResults.find(x => x.Id === r.restoredAlert.Id);
          if (t) { cfOpenModal(t); $('cfMStatus').textContent = 'Ultimo clique desfeito!'; }
        }
      }
    }
    async function cfRotate(deg) {
      if (!cfActiveItem) return;
      $('cfMStatus').textContent = 'Salvando...';
      const r = await api('/api/conf/rotate', { method: 'POST', headers: {'Content-Type':'application/json'}, body: JSON.stringify({ id: cfActiveItem.Id, degrees: deg }) });
      if (r.ok) { cfActiveItem.SavedAuto = true; cfRenderTable(); cfMImg.src = `/api/conf/image?id=${cfActiveItem.Id}&token=${TOKEN}&t=${Date.now()}`; $('cfMStatus').textContent = `Salvo (${deg} graus)!`; }
    }
    $('cfBtnFP').addEventListener('click', () => cfFeedback(true));
    $('cfBtnTP').addEventListener('click', () => cfFeedback(false));
    $('cfBtnUndo').addEventListener('click', cfUndo);
    $('cfRotL').addEventListener('click', () => cfRotate(270));
    $('cfRotR').addEventListener('click', () => cfRotate(90));
    $('cfRot180').addEventListener('click', () => cfRotate(180));
    $('cfBtnExport').addEventListener('click', () => { window.location.href = `/api/conf/export?token=${TOKEN}`; });

    $('cfBtnTeach').addEventListener('click', () => { $('cfTeachSt').textContent = ''; $('cfTeachBg').classList.add('open'); });
    $('cfTeachClose').addEventListener('click', () => $('cfTeachBg').classList.remove('open'));
    async function cfTeach(cat) {
      $('cfTeachSt').textContent = 'Selecione o JPG...';
      const r = await api('/api/conf/teach-missed', {
        method: 'POST', headers: {'Content-Type':'application/json'},
        body: JSON.stringify({ category: cat, minStreakPct: parseInt($('cfRngStreakH').value, 10) / 100, streakContrast: parseInt($('cfRngStreakC').value, 10), blankLimitPct: parseFloat($('cfRngBlank').value) })
      });
      if (r.cancelled) { $('cfTeachSt').textContent = 'Cancelado.'; return; }
      if (r.ok) { cfUpdatePills(r); $('cfTeachSt').textContent = `Aprendido (${cat})! Total: ${r.brainSamples} licoes.`; }
    }
    $('cfTeachVir').addEventListener('click', () => cfTeach('virado'));
    $('cfTeachRis').addEventListener('click', () => cfTeach('risco'));

    document.addEventListener('keydown', e => {
      if (!cfActiveItem) return;
      if (e.key === 'Escape') { if (!document.fullscreenElement) cfCloseModal(); }
      else if (e.key === 'f' || e.key === 'F') { e.preventDefault(); cfToggleFs(); }
      else if (e.key === 'z' || e.key === 'Z') { e.preventDefault(); cfUndo(); }
      else if (e.key === 'ArrowLeft') cfNav(-1);
      else if (e.key === 'ArrowRight') cfNav(1);
      else if (e.key === ' ') { e.preventDefault(); cfFeedback(true); }
      else if (e.key === 'Enter') { e.preventDefault(); cfFeedback(false); }
      else if (e.key === 'a' || e.key === 'A') cfRotate(270);
      else if (e.key === 'd' || e.key === 'D') cfRotate(90);
      else if (e.key === 'w' || e.key === 'W') cfRotate(180);
    });
    $('btnShutdown').addEventListener('click', async () => {
      if (confirm('Encerrar o J.A.R.V.I.S.?')) {
        await api('/api/shutdown', { method: 'POST' }).catch(() => {});
        document.body.innerHTML = '<div style="margin:auto; text-align:center; color:#a89f91; z-index:20;"><h2>J.A.R.V.I.S. encerrado. Pode fechar esta aba.</h2></div>';
      }
    });
  </script>
</body>
</html>
'@

$script:ConfigPath = Join-Path $PSScriptRoot 'jarvis.config.json'
$script:HoloMode = 'normal'
if (Test-Path $script:ConfigPath) {
    try {
        $cfg = Get-Content -Path $script:ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
        if ($cfg -and $cfg.holoMode -in @('high', 'normal', 'eco', 'off')) { $script:HoloMode = [string]$cfg.holoMode }
    } catch {}
}
$htmlUiBase = $htmlTemplate.Replace('__SESSION_TOKEN__', $script:SessionToken)
$htmlUi = $htmlUiBase.Replace('__INIT_HOLO_MODE__', $script:HoloMode)

# ==============================================================================
# WORKERS PARALELOS (TIFF -> JPG & DETECTOR DE JPG CORROMPIDO)
# ==============================================================================
$tiffWorker = {
    param($State, $Queue, $Quality, $MaxW, $LimitKB)
    $job = $null
    while (-not $State.StopRequested -and $Queue.TryDequeue([ref]$job)) {
        try {
            $path = $job[0]
            $itemDst = $job[1]
            $outBaseName = $job[2]
            if (-not [System.IO.Directory]::Exists($itemDst)) {
                [System.IO.Directory]::CreateDirectory($itemDst) | Out-Null
            }
            $State.LastItem = [System.IO.Path]::GetFileName($path)
            [JarvisCore]::ConvertSingleTiff($path, $itemDst, $outBaseName, $Quality, $MaxW, $LimitKB, $State)
        } catch {
            [System.Threading.Interlocked]::Increment([ref]$State.Errors) | Out-Null
            $State.AddLog("ERRO em $([System.IO.Path]::GetFileName($job[0])): $($_.Exception.Message)")
        } finally {
            $State.IncrementDone()
        }
    }
}

$corruptWorker = {
    param($State, $Queue, $RootDir)
    $path = $null
    while (-not $State.StopRequested -and $Queue.TryDequeue([ref]$path)) {
        try {
            $State.LastItem = [System.IO.Path]::GetFileName($path)
            $bad = [JarvisCore]::TestJpgFile($path, $RootDir)
            if ($null -ne $bad) { $State.AddCorrupt($bad) }
        } catch { } finally {
            [System.Threading.Interlocked]::Increment([ref]$State.Done) | Out-Null
        }
    }
}

# ==============================================================================
# SERVIDOR LOCAL PROTEGIDO (127.0.0.1 + TOKEN DE SESSAO)
# ==============================================================================
$tiffState = New-Object TiffJobState
$corruptState = New-Object CorruptJobState
$moveState = New-Object MoveJobState
$script:LastExcelReport = $null
$script:TiffPool = $null; $script:TiffJobs = @()
$script:CorPool = $null;  $script:CorJobs = @()
$script:MovePool = $null; $script:MoveJobs = @()

function Cleanup-Jobs($poolRef, $jobsRef) {
    if ($null -ne $poolRef.Value) {
        try {
            foreach ($j in $jobsRef.Value) {
                try { $j.PS.EndInvoke($j.Async) | Out-Null } catch {}
                try { $j.PS.Dispose() } catch {}
            }
            $poolRef.Value.Close(); $poolRef.Value.Dispose()
        } catch {}
        $poolRef.Value = $null; $jobsRef.Value = @()
    }
}

function Poll-BackgroundJobs {
    if ($tiffState.IsRunning -and $script:TiffJobs.Count -gt 0) {
        $all = $true
        foreach ($j in $script:TiffJobs) { if (-not $j.Async.IsCompleted) { $all = $false; break } }
        if ($all) { $tiffState.IsRunning = $false; Cleanup-Jobs ([ref]$script:TiffPool) ([ref]$script:TiffJobs) }
    }
    if ($corruptState.IsRunning -and $script:CorJobs.Count -gt 0) {
        $all = $true
        foreach ($j in $script:CorJobs) { if (-not $j.Async.IsCompleted) { $all = $false; break } }
        if ($all) { $corruptState.IsRunning = $false; Cleanup-Jobs ([ref]$script:CorPool) ([ref]$script:CorJobs) }
    }
	if ($moveState.IsRunning -and $script:MoveJobs.Count -gt 0) {
        $all = $true
        foreach ($j in $script:MoveJobs) { if (-not $j.Async.IsCompleted) { $all = $false; break } }
        if ($all) { $moveState.IsRunning = $false; Cleanup-Jobs ([ref]$script:MovePool) ([ref]$script:MoveJobs) }
    }
    Check-ConfCompletion
}

$port = 8790; $listener = $null
for ($p = 8790; $p -lt 8810; $p++) {
    try {
        $tryL = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Loopback, $p)
        $tryL.Start(); $listener = $tryL; $port = $p; break
    } catch {}
}
if ($null -eq $listener) { throw "Nao foi possivel abrir uma porta local em 127.0.0.1." }

$url = "http://127.0.0.1:$port/"
Write-Host ""
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host " J.A.R.V.I.S. v1.0 ativo em: $url" -ForegroundColor Cyan
Write-Host " 100% Offline | Portatil | Sessao protegida por token local" -ForegroundColor Green
Write-Host "============================================================" -ForegroundColor Cyan

Start-Process $url

$running = $true
try {
    while ($running) {
        Poll-BackgroundJobs
        if (-not $listener.Pending()) { Start-Sleep -Milliseconds 40; continue }

        $req = [MiniHttp]::Accept($listener)
        if ($null -eq $req) { continue }

        $hostHdr = $req.GetHeader('Host')
        if (-not [string]::IsNullOrEmpty($hostHdr) -and -not ($hostHdr.StartsWith("127.0.0.1") -or $hostHdr.StartsWith("localhost"))) {
            $req.SendBytes(403, 'text/plain', [byte[]]@(), $null); continue
        }
        if ($req.Path.StartsWith('/api/')) {
            $tokHdr = $req.GetHeader('X-Auth-Token')
            $tokQry = if ($req.Query.ContainsKey('token')) { $req.Query['token'] } else { '' }
            if ($tokHdr -ne $script:SessionToken -and $tokQry -ne $script:SessionToken) {
                $req.SendBytes(403, 'text/plain', [byte[]]@(), $null); continue
            }
        }

        if ($req.Path.StartsWith('/api/conf/')) {
            Handle-ConferenteApi $req
            continue
        }

        switch ($req.Path) {
            '/' { $req.SendText('text/html', $htmlUi) }
            '/api/pick-folder' {
                $b = if ($req.BodyText) { $req.BodyText | ConvertFrom-Json } else { $null }
                $p = [JarvisCore]::PickFolder($(if ($b) { $b.title } else { "" }))
                if ([string]::IsNullOrEmpty($p)) { $req.SendText('application/json', '{"cancelled":true}') }
                else { $req.SendText('application/json', (@{ cancelled = $false; path = $p } | ConvertTo-Json -Compress)) }
            }
            '/api/pick-file' {
                $b = $req.BodyText | ConvertFrom-Json
                $p = [JarvisCore]::PickFile([string]$b.title, [string]$b.filter)
                if ([string]::IsNullOrEmpty($p)) { $req.SendText('application/json', '{"cancelled":true}') }
                else { $req.SendText('application/json', (@{ cancelled = $false; path = $p } | ConvertTo-Json -Compress)) }
            }
            '/api/rename/groups' {
                try {
                    $b = $req.BodyText | ConvertFrom-Json
                    $sep = if ($b -and $b.separator) { [string]$b.separator } else { '-' }
                    $groups = [JarvisCore]::ScanRenameGroups([string]$b.parentDir, $sep)
                    $req.SendText('application/json', (@{ ok = $true; groups = @($groups) } | ConvertTo-Json -Depth 5 -Compress))
                } catch { $req.SendText('application/json', (@{ ok = $false; error = $_.Exception.Message; groups = @() } | ConvertTo-Json -Compress)) }
            }
            '/api/rename/preview' {
                try {
                    $b = $req.BodyText | ConvertFrom-Json
                    if ($b.exactBase) {
                        $plan = [JarvisCore]::PreviewRenameGroup([string]$b.parentDir, [string]$b.baseName, [int]$b.startNum, [string]$b.separator, [bool]$b.onlyWithFiles)
                    } else {
                        $plan = [JarvisCore]::PreviewRenameFolders($b.parentDir, $b.filterPrefix, $b.newPrefix, [int]$b.startNum, [string]$b.separator, [bool]$b.firstNoSuffix, [int]$b.padDigits)
                    }
                    $req.SendText('application/json', (@{ ok = $true; plan = @($plan) } | ConvertTo-Json -Depth 4 -Compress))
                } catch { $req.SendText('application/json', (@{ ok = $false; error = $_.Exception.Message } | ConvertTo-Json -Compress)) }
            }
            '/api/rename/execute' {
                try {
                    $b = $req.BodyText | ConvertFrom-Json
                    $list = New-Object 'System.Collections.Generic.List[RenameItem]'
                    foreach ($it in $b.plan) {
                        $ri = New-Object RenameItem
                        $ri.OldName = $it.OldName; $ri.NewName = $it.NewName; $ri.OldPath = $it.OldPath; $ri.NewPath = $it.NewPath; $ri.Changed = [bool]$it.Changed
                        $list.Add($ri)
                    }
                    $res = [JarvisCore]::ExecuteRenamePlan([string]$b.parentDir, $list)
                    if ($res.StartsWith("OK:")) {
                        $req.SendText('application/json', (@{ ok = $true; renamed = [int]$res.Substring(3); canUndo = ($null -ne [JarvisCore]::LastRenameUndo) } | ConvertTo-Json -Compress))
                    } else {
                        $req.SendText('application/json', (@{ ok = $false; error = $res } | ConvertTo-Json -Compress))
                    }
                } catch { $req.SendText('application/json', (@{ ok = $false; error = $_.Exception.Message } | ConvertTo-Json -Compress)) }
            }
            '/api/rename/undo' {
                try {
                    $res = [JarvisCore]::UndoLastRename()
                    if ($res.StartsWith("OK:")) { $req.SendText('application/json', (@{ ok = $true; renamed = [int]$res.Substring(3) } | ConvertTo-Json -Compress)) }
                    else { $req.SendText('application/json', (@{ ok = $false; error = $res } | ConvertTo-Json -Compress)) }
                } catch { $req.SendText('application/json', (@{ ok = $false; error = $_.Exception.Message } | ConvertTo-Json -Compress)) }
            }
            '/api/excel/inspect' {
                try {
                    $b = $req.BodyText | ConvertFrom-Json
                    $prev = [JarvisCore]::InspectSpreadsheet([string]$b.filePath, [string]$b.sheetName)
                    $req.SendText('application/json', (@{ ok = $true; sheets = @($prev.Sheets); columns = @($prev.Columns); rowCount = $prev.RowCount } | ConvertTo-Json -Depth 4 -Compress))
                } catch { $req.SendText('application/json', (@{ ok = $false; error = $_.Exception.Message } | ConvertTo-Json -Compress)) }
            }
            '/api/excel/compare' {
                try {
                    $b = $req.BodyText | ConvertFrom-Json
                    $rep = [JarvisCore]::CompareExcelWithFolders([string]$b.filePath, [string]$b.sheetName, [int]$b.colIndex, [bool]$b.skipHeader, [string]$b.rootFolder, [bool]$b.recursive)
                    $script:LastExcelReport = $rep
                    $req.SendText('application/json', (@{ ok = $true; report = $rep } | ConvertTo-Json -Depth 5 -Compress))
                } catch { $req.SendText('application/json', (@{ ok = $false; error = $_.Exception.Message } | ConvertTo-Json -Compress)) }
            }
            '/api/excel/export' {
                $sb = New-Object System.Text.StringBuilder
                $null = $sb.AppendLine("Nome;Situacao;Sugestao_ou_Caminho")
                if ($null -ne $script:LastExcelReport) {
                    foreach ($it in $script:LastExcelReport.Items) {
                        $stTxt = if ($it.Status -eq 'ok') { 'BATEU' } elseif ($it.Status -eq 'missing') { 'FALTA_NA_PASTA' } else { 'SOBRANDO_NA_PASTA' }
                        $info = if ($it.Suggestion) { $it.Suggestion } else { $it.FullPath }
                        $null = $sb.AppendLine("`"$($it.Name)`";$stTxt;`"$info`"")
                    }
                }
                $bytes = [byte[]](0xEF, 0xBB, 0xBF) + [System.Text.Encoding]::UTF8.GetBytes($sb.ToString())
                $req.SendBytes(200, 'text/csv; charset=utf-8', $bytes, 'Content-Disposition: attachment; filename="Jarvis_Planilha_x_Pastas.csv"')
            }
            '/api/tiff/start' {
                try {
                    $b = $req.BodyText | ConvertFrom-Json
                    $src = ([string]$b.srcDir).TrimEnd('\', '/')
                    if (-not (Test-Path $src)) { throw "Pasta de origem nao encontrada: $src" }
                    $customDst = if ([string]::IsNullOrWhiteSpace($b.dstDir)) { '' } else { ([string]$b.dstDir).TrimEnd('\', '/') }

                    $rootFolderName = Split-Path -Leaf $src
                    $parentOfSrc = Split-Path -Parent $src
                    if ($customDst) {
                        $finalDst = Join-Path $customDst ($rootFolderName + '-jpg')
                    } elseif (-not [string]::IsNullOrEmpty($parentOfSrc)) {
                        $finalDst = Join-Path $parentOfSrc ($rootFolderName + '-jpg')
                    } else {
                        $finalDst = Join-Path $src 'jpg'
                    }

                    $files = @(Get-ChildItem -Path $src -Recurse -File -ErrorAction SilentlyContinue | Where-Object {
                        ($_.Extension -ieq '.tif' -or $_.Extension -ieq '.tiff') -and
                        ($_.Directory.Name -ine 'jpg') -and
                        ($_.Directory.Name -notlike '*-jpg')
                    })

                    $q = New-Object 'System.Collections.Concurrent.ConcurrentQueue[string[]]'
                    $sortedFiles = @($files | Sort-Object {
                        $rel = $_.FullName.Substring($src.Length).TrimStart('\', '/')
                        [Regex]::Replace($rel, '\d+', { param($m) $m.Value.PadLeft(12, '0') })
                    })
                    $seq = 1
                    foreach ($f in $sortedFiles) {
                        $q.Enqueue([string[]]@($f.FullName, $finalDst, "Doc ($seq)"))
                        $seq++
                    }

                    Cleanup-Jobs ([ref]$script:TiffPool) ([ref]$script:TiffJobs)
                    $tiffState = New-Object TiffJobState
                    $tiffState.Total = $files.Count; $tiffState.DestPath = $finalDst; $tiffState.IsRunning = ($files.Count -gt 0)

                    if ($files.Count -gt 0) {
                        $th = [Math]::Max(1, [Math]::Min(10, [Math]::Min($files.Count, [int]$b.threads)))
                        $script:TiffPool = [RunspaceFactory]::CreateRunspacePool(1, $th); $script:TiffPool.Open()
                        $script:TiffJobs = @()
                        for ($i = 0; $i -lt $th; $i++) {
                            $ps = [PowerShell]::Create(); $ps.RunspacePool = $script:TiffPool
                            $null = $ps.AddScript($tiffWorker).AddArgument($tiffState).AddArgument($q).AddArgument([int]$b.quality).AddArgument([int]$b.maxWidth).AddArgument([int]$b.limitKB)
                            $script:TiffJobs += [PSCustomObject]@{ PS = $ps; Async = $ps.BeginInvoke() }
                        }
                    } else {
                        $tiffState.AddLog("Nenhum arquivo .tif ou .tiff encontrado em (incluindo subpastas): $src")
                    }
                    $req.SendText('application/json', '{"ok":true}')
                } catch { $req.SendText('application/json', (@{ ok = $false; error = $_.Exception.Message } | ConvertTo-Json -Compress)) }
            }
            '/api/tiff/stop' { $tiffState.StopRequested = $true; $req.SendText('application/json', '{"ok":true}') }
            '/api/tiff/status' {
                $p = @{
                    isRunning = $tiffState.IsRunning; total = $tiffState.Total; done = $tiffState.Done
                    converted = $tiffState.Converted; reencoded = $tiffState.Reencoded; errors = $tiffState.Errors
                    destPath = $tiffState.DestPath; logs = @($tiffState.GetLogsSnapshot())
                } | ConvertTo-Json -Depth 4 -Compress
                $req.SendText('application/json', $p)
            }
            '/api/corrupt/start' {
                try {
                    $b = $req.BodyText | ConvertFrom-Json
                    $root = [string]$b.rootDir
                    if (-not (Test-Path $root)) { throw "Pasta nao encontrada: $root" }
                    $files = @(Get-ChildItem -Path $root -Recurse -File | Where-Object { $_.Extension -ieq '.jpg' -or $_.Extension -ieq '.jpeg' })
                    Cleanup-Jobs ([ref]$script:CorPool) ([ref]$script:CorJobs)
                    $corruptState = New-Object CorruptJobState
                    $corruptState.Total = $files.Count; $corruptState.IsRunning = ($files.Count -gt 0)

                    if ($files.Count -gt 0) {
                        $q = New-Object 'System.Collections.Concurrent.ConcurrentQueue[string]'
                        foreach ($f in $files) { $q.Enqueue($f.FullName) }
                        $th = [Math]::Max(1, [Math]::Min(12, [Math]::Min($files.Count, [int]$b.threads)))
                        $script:CorPool = [RunspaceFactory]::CreateRunspacePool(1, $th); $script:CorPool.Open()
                        $script:CorJobs = @()
                        for ($i = 0; $i -lt $th; $i++) {
                            $ps = [PowerShell]::Create(); $ps.RunspacePool = $script:CorPool
                            $null = $ps.AddScript($corruptWorker).AddArgument($corruptState).AddArgument($q).AddArgument($root)
                            $script:CorJobs += [PSCustomObject]@{ PS = $ps; Async = $ps.BeginInvoke() }
                        }
                    }
                    $req.SendText('application/json', '{"ok":true}')
                } catch { $req.SendText('application/json', (@{ ok = $false; error = $_.Exception.Message } | ConvertTo-Json -Compress)) }
            }
            '/api/corrupt/stop' { $corruptState.StopRequested = $true; $req.SendText('application/json', '{"ok":true}') }
            '/api/corrupt/status' {
                $p = @{
                    isRunning = $corruptState.IsRunning; total = $corruptState.Total; done = $corruptState.Done
                    corrupted = @($corruptState.GetSnapshot())
                } | ConvertTo-Json -Depth 4 -Compress
                $req.SendText('application/json', $p)
            }
            '/api/corrupt/export' {
                $sb = New-Object System.Text.StringBuilder
                $null = $sb.AppendLine("Caminho_Relativo;Tamanho_Bytes;Motivo;Caminho_Completo")
                foreach ($c in $corruptState.GetSnapshot()) {
                    $null = $sb.AppendLine("`"$($c.RelPath)`";$($c.SizeBytes);`"$($c.Reason)`";`"$($c.FullPath)`"")
                }
                $bytes = [byte[]](0xEF, 0xBB, 0xBF) + [System.Text.Encoding]::UTF8.GetBytes($sb.ToString())
                $req.SendBytes(200, 'text/csv; charset=utf-8', $bytes, 'Content-Disposition: attachment; filename="Jarvis_JPGs_Corrompidos.csv"')
            }
            '/api/find-folder' {
                try {
                    $b = $req.BodyText | ConvertFrom-Json
                    $q = if ($b -and $b.query) { [string]$b.query } else { '' }
                    $found = [JarvisCore]::FindFoldersByName($q, $PSScriptRoot, 3)
                    $req.SendText('application/json', (@{ ok = $true; matches = @($found) } | ConvertTo-Json -Depth 4 -Compress))
                } catch { $req.SendText('application/json', (@{ ok = $false; error = $_.Exception.Message; matches = @() } | ConvertTo-Json -Compress)) }
            }
            '/api/move/preview' {
                try {
                    $b = $req.BodyText | ConvertFrom-Json
                    $src = ([string]$b.srcDir).TrimEnd('\', '/')
                    $dstParent = ([string]$b.dstParentDir).TrimEnd('\', '/')
                    if (-not (Test-Path $src)) { throw "Pasta de origem nao encontrada: $src" }
                    if (-not (Test-Path $dstParent)) { throw "Pasta de destino nao encontrada: $dstParent" }
                    $folderName = Split-Path -Leaf $src
                    $finalPath = Join-Path $dstParent $folderName
                    if ($src -ieq $finalPath) { throw "A pasta ja esta dentro desse destino." }
                    if ($finalPath.StartsWith($src + '\', [System.StringComparison]::OrdinalIgnoreCase)) { throw "Nao e possivel mover uma pasta para dentro dela mesma." }
                    if (Test-Path $finalPath) { throw "Ja existe uma pasta chamada '$folderName' no destino ($finalPath)." }
                    $st = [JarvisCore]::InspectFolderStats($src)
                    $req.SendText('application/json', (@{
                        ok = $true; srcDir = $src; dstParentDir = $dstParent; finalPath = $finalPath; folderName = $folderName
                        fileCount = $st[0]; totalBytes = $st[1]; dirCount = $st[2]
                    } | ConvertTo-Json -Compress))
                } catch { $req.SendText('application/json', (@{ ok = $false; error = $_.Exception.Message } | ConvertTo-Json -Compress)) }
            }
            '/api/move/start' {
                try {
                    $b = $req.BodyText | ConvertFrom-Json
                    $src = ([string]$b.srcDir).TrimEnd('\', '/')
                    $dstParent = ([string]$b.dstParentDir).TrimEnd('\', '/')
                    Cleanup-Jobs ([ref]$script:MovePool) ([ref]$script:MoveJobs)
                    $moveState = New-Object MoveJobState
                    $moveState.SrcPath = $src
                    $moveState.DstParentPath = $dstParent
                    $moveState.CopyOnly = [bool]$b.copyOnly
                    $moveState.IsRunning = $true

                    $script:MovePool = [RunspaceFactory]::CreateRunspacePool(1, 1); $script:MovePool.Open()
                    $ps = [PowerShell]::Create(); $ps.RunspacePool = $script:MovePool
                    $null = $ps.AddScript({ param($St) [JarvisCore]::ExecuteMoveJob($St) }).AddArgument($moveState)
                    $script:MoveJobs = @([PSCustomObject]@{ PS = $ps; Async = $ps.BeginInvoke() })
                    $req.SendText('application/json', '{"ok":true}')
                } catch { $req.SendText('application/json', (@{ ok = $false; error = $_.Exception.Message } | ConvertTo-Json -Compress)) }
            }
            '/api/move/status' {
                $p = @{
                    isRunning = $moveState.IsRunning; totalFiles = $moveState.TotalFiles; doneFiles = $moveState.DoneFiles
                    totalBytes = $moveState.TotalBytes; doneBytes = $moveState.DoneBytes; currentItem = $moveState.CurrentItem
                    finalPath = $moveState.FinalPath; errorMessage = $moveState.ErrorMessage; logs = @($moveState.GetLogsSnapshot())
                } | ConvertTo-Json -Depth 4 -Compress
                $req.SendText('application/json', $p)
            }
            '/api/move/stop' { $moveState.StopRequested = $true; $req.SendText('application/json', '{"ok":true}') }
            '/api/move/undo' {
                try {
                    $res = [JarvisCore]::UndoLastMove()
                    if ($res.StartsWith("OK:")) { $req.SendText('application/json', (@{ ok = $true; folderName = $res.Substring(3) } | ConvertTo-Json -Compress)) }
                    else { $req.SendText('application/json', (@{ ok = $false; error = $res } | ConvertTo-Json -Compress)) }
                } catch { $req.SendText('application/json', (@{ ok = $false; error = $_.Exception.Message } | ConvertTo-Json -Compress)) }
            }
            '/api/prefs' {
                try {
                    $b = $req.BodyText | ConvertFrom-Json
                    $m = if ($b -and $b.holoMode) { [string]$b.holoMode } else { '' }
                    if ($m -notin @('high', 'normal', 'eco', 'off')) { throw 'Modo invalido' }
                    $script:HoloMode = $m
                    $htmlUi = $htmlUiBase.Replace('__INIT_HOLO_MODE__', $script:HoloMode)
                    $jsonCfg = (@{ holoMode = $m } | ConvertTo-Json -Compress)
                    [System.IO.File]::WriteAllText($script:ConfigPath, $jsonCfg, (New-Object System.Text.UTF8Encoding $false))
                    $req.SendText('application/json', (@{ ok = $true; holoMode = $m } | ConvertTo-Json -Compress))
                } catch { $req.SendText('application/json', (@{ ok = $false; error = $_.Exception.Message } | ConvertTo-Json -Compress)) }
            }
            '/api/health' {
                $errs = New-Object System.Collections.Generic.List[string]
                $tCore = [JarvisCore]
                $mRen = ($null -ne $tCore.GetMethod('PreviewRenameFolders')) -and ($null -ne $tCore.GetMethod('ExecuteRenamePlan')) -and ($null -ne $tCore.GetMethod('UndoLastRename'))
                $mExc = ($null -ne $tCore.GetMethod('InspectSpreadsheet')) -and ($null -ne $tCore.GetMethod('CompareExcelWithFolders'))
                $mTif = ($null -ne $tCore.GetMethod('ConvertSingleTiff'))
                $mCor = ($null -ne $tCore.GetMethod('TestJpgFile'))
                if (-not $mRen) { $errs.Add('Funcao nao carregada no motor: Renumerar Pastas.') }
                if (-not $mExc) { $errs.Add('Funcao nao carregada no motor: Planilha x Pastas.') }
                if (-not $mTif) { $errs.Add('Funcao nao carregada no motor: Resgate Kodak (TIFF).') }
                if (-not $mCor) { $errs.Add('Funcao nao carregada no motor: Detector de JPG Corrompido.') }
                $res = @{
                    ok = ($errs.Count -eq 0)
                    modules = @{ rename = $mRen; excel = $mExc; tiff = $mTif; corrupt = $mCor }
                    errors = @($errs)
                } | ConvertTo-Json -Depth 3 -Compress
                $req.SendText('application/json', $res)
            }
            '/api/shutdown' { $tiffState.StopRequested = $true; $corruptState.StopRequested = $true; $moveState.StopRequested = $true; Stop-ConfModule; $req.SendText('application/json', '{"ok":true}'); $running = $false }
            default { $req.SendBytes(404, 'text/plain', [byte[]]@(), $null) }
        }
    }
} finally {
    Cleanup-Jobs ([ref]$script:TiffPool) ([ref]$script:TiffJobs)
    Cleanup-Jobs ([ref]$script:CorPool) ([ref]$script:CorJobs)
    Cleanup-Jobs ([ref]$script:MovePool) ([ref]$script:MoveJobs)
    Stop-ConfModule
    try { $listener.Stop() } catch {}
    Write-Host "J.A.R.V.I.S. encerrado." -ForegroundColor Gray
}
