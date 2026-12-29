// Local-Office.exe: Local Docs, Local Sheets and Local Slides for Windows in a single file.
//
//   Local-Office.exe                 when run from anywhere but its install folder (for example Downloads),
//                                    it first offers to install itself; then it asks which app to open.
//   Local-Office.exe --app=docs      open one app straight away (docs, sheets or slides); the Start menu uses this
//   Local-Office.exe report.docx     open a file in the app that fits it ("Open with" in File Explorer uses this)
//   Local-Office.exe --no-install    just ask which app to open, without offering to install
//   Local-Office.exe --dry-run=OUT [file]  for tests: write the pages (or the page for one file) and list them in OUT
//   Local-Office.exe --install       install for the current user without asking (no admin rights needed)
//   Local-Office.exe --uninstall     remove the program again (Settings > Apps uses this). Files are not touched.
//
// Each app is a web page embedded in this program. The program writes the pages to one fixed place,
// %LOCALAPPDATA%\LocalOffice, and opens them in an Edge app window. The pages always open from the same
// place, so the browser keeps unsaved work and settings between launches. Nothing is uploaded and nothing
// is sent anywhere: the pages themselves block all network connections.
//
// A page cannot read a file from disk by its path, so to open a file the program writes a copy of the page
// with the file inside it to %LOCALAPPDATA%\LocalOffice\open (removed after 12 hours). The browser keeps the
// same unsaved work and settings for these copies. Saving asks where to keep the file.
using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: AssemblyTitle("Local Office")]
[assembly: AssemblyProduct("Local Office")]
[assembly: AssemblyDescription("Documents, spreadsheets and slides that stay on your computer.")]
[assembly: AssemblyCompany("Naga15")]
[assembly: AssemblyCopyright("MIT licence")]
[assembly: AssemblyVersion("1.2.0.0")]
[assembly: AssemblyFileVersion("1.2.0.0")]

static class Launcher
{
    const string AppName = "Local Office", ExeName = "Local-Office.exe", Version = "1.2.0";
    const string RepoUrl = "https://github.com/Naga15/local-office";
    // key, name shown, page file, what it is for
    static readonly string[][] Apps = {
        new[] { "docs", "Local Docs", "Local-Docs.html", "Documents: opens and saves Word files" },
        new[] { "sheets", "Local Sheets", "Local-Sheets.html", "Spreadsheets: opens and saves Excel and CSV files" },
        new[] { "slides", "Local Slides", "Local-Slides.html", "Presentations: opens and saves PowerPoint files" },
    };
    static readonly string Local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
    static readonly string InstallDir = Path.Combine(Local, @"Programs\Local Office");
    static readonly string InstalledExe = Path.Combine(InstallDir, ExeName);
    static readonly string PageDir = Path.Combine(Local, "LocalOffice");
    static readonly string OpenDir = Path.Combine(PageDir, "open");
    // app key, extension, what it is: the files each app offers to open in "Open with"
    static readonly string[][] Types = {
        new[] { "docs", ".docx", "Word document" }, new[] { "docs", ".txt", "Text file" }, new[] { "docs", ".md", "Markdown file" }, new[] { "docs", ".odt", "OpenDocument text" },
        new[] { "sheets", ".xlsx", "Excel workbook" }, new[] { "sheets", ".xlsm", "Excel workbook" },
        new[] { "sheets", ".csv", "CSV file" }, new[] { "sheets", ".tsv", "Tab-separated file" }, new[] { "sheets", ".ods", "OpenDocument spreadsheet" },
        new[] { "slides", ".pptx", "PowerPoint presentation" }, new[] { "slides", ".ppsx", "PowerPoint slide show" },
    };
    static string ProgId(string app) { return "LocalOffice." + char.ToUpperInvariant(app[0]) + app.Substring(1); }

    [STAThread]
    static int Main(string[] args)
    {
        string dryRunOut = null, app = null, file = null;
        bool install = false, uninstall = false, quiet = false, noInstall = false;
        foreach (string a in args)
        {
            if (a.StartsWith("--dry-run=")) dryRunOut = a.Substring(10);
            else if (a.StartsWith("--app=")) app = a.Substring(6).ToLowerInvariant();
            else if (a == "--install") install = true;
            else if (a == "--uninstall") uninstall = true;
            else if (a == "--quiet") quiet = true;
            else if (a == "--no-install") noInstall = true;
            else if (file == null && !a.StartsWith("--")) file = a;
        }
        try
        {
            if (uninstall) return Uninstall(quiet);
            if (install) { Install(); return 0; }
            Application.EnableVisualStyles();
            if (dryRunOut != null && file != null)   // the page a file would open in, for tests
            {
                if (app == null) { string[] t = Array.Find(Types, x => x[1] == Path.GetExtension(file).ToLowerInvariant()); app = t == null ? null : t[0]; }
                string[] w = Array.Find(Apps, x => x[0] == app);
                if (w == null) throw new ArgumentException("No app opens " + Path.GetFileName(file));
                File.WriteAllText(dryRunOut, WriteOpenPage(w, file));
                return 0;
            }
            if (dryRunOut != null)
            {
                var sb = new StringBuilder();
                foreach (string[] x in Apps) sb.AppendLine(WritePage(x));
                File.WriteAllText(dryRunOut, sb.ToString());
                return 0;
            }
            if (file != null && app == null)
            {
                string ext = Path.GetExtension(file).ToLowerInvariant();
                string[] t = Array.Find(Types, x => x[1] == ext);
                if (t != null) app = t[0];
                else if (ext == ".doc" || ext == ".xls" || ext == ".ppt")
                    throw new ArgumentException("This is an old Office file (" + ext + "). Open it in Office or LibreOffice, save it as " + ext + "x, then open that here.");
            }
            if (app == null && !noInstall && !IsInstalledCopy()) OfferInstall();
            if (app == null) app = Choose();
            if (app == null) return 0;
            string[] which = Array.Find(Apps, x => x[0] == app);
            if (which == null) throw new ArgumentException("There is no app called \"" + app + "\". Use docs, sheets or slides.");
            Open(file != null ? WriteOpenPage(which, file) : WritePage(which));
            return 0;
        }
        catch (Exception e)
        {
            if (dryRunOut != null) { File.WriteAllText(dryRunOut, "ERROR " + e.Message); return 1; }
            MessageBox.Show("Something went wrong.\n\n" + e.Message, AppName, MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 1;
        }
    }

    static Stream Resource(string name)
    {
        Stream s = Assembly.GetExecutingAssembly().GetManifestResourceStream(name);
        if (s == null) throw new InvalidDataException(name + " is missing from this program. Download Local Office again.");
        return s;
    }

    static string WritePage(string[] app)
    {
        string html, file = Path.Combine(PageDir, app[2]);
        using (var r = new StreamReader(Resource(app[2]), Encoding.UTF8)) html = r.ReadToEnd();
        Directory.CreateDirectory(PageDir);
        if (!File.Exists(file) || File.ReadAllText(file, Encoding.UTF8) != html)   // only rewritten after an update
            File.WriteAllText(file, html, new UTF8Encoding(false));
        return file;
    }

    // A copy of the page with one file inside it, as window.__LO_OPEN = {name, path, b64}.
    static string WriteOpenPage(string[] app, string file)
    {
        file = Path.GetFullPath(file);
        var info = new FileInfo(file);
        if (!info.Exists) throw new FileNotFoundException("This file was not found:\n" + file);
        if (info.Length > 300L * 1024 * 1024) throw new InvalidDataException("This file is larger than 300 MB, which is too big to open here.");
        string html;
        using (var r = new StreamReader(Resource(app[2]), Encoding.UTF8)) html = r.ReadToEnd();
        int head = html.IndexOf("</head>", StringComparison.OrdinalIgnoreCase);
        if (head < 0) throw new InvalidDataException(app[1] + " is damaged. Download Local Office again.");
        byte[] bytes = File.ReadAllBytes(file);
        var inject = new StringBuilder(bytes.Length * 4 / 3 + 512);
        inject.Append("<script>window.__LO_OPEN={name:").Append(Js(Path.GetFileName(file))).Append(",path:").Append(Js(file))
              .Append(",b64:\"").Append(Convert.ToBase64String(bytes)).Append("\"};</script>\n");
        html = html.Insert(head, inject.ToString());
        Directory.CreateDirectory(OpenDir);
        foreach (string old in Directory.GetFiles(OpenDir, "*.html"))
        {
            try { if (File.GetLastWriteTime(old) < DateTime.Now.AddHours(-12)) File.Delete(old); } catch { }
        }
        string target = Path.Combine(OpenDir, Guid.NewGuid().ToString("N").Substring(0, 12) + ".html");
        File.WriteAllText(target, html, new UTF8Encoding(false));
        return target;
    }

    // A JavaScript string literal that is also safe inside a <script> element.
    static string Js(string v)
    {
        var sb = new StringBuilder("\"");
        foreach (char c in v)
        {
            if (c == '"' || c == '\\') sb.Append('\\').Append(c);
            else if (c < ' ' || c == '<' || c == '>' || c == '&' || c == '\u2028' || c == '\u2029') sb.Append("\\u").Append(((int)c).ToString("x4"));
            else sb.Append(c);
        }
        return sb.Append('"').ToString();
    }

    static void Open(string file)
    {
        string url = new Uri(file).AbsoluteUri, edge = FindEdge();
        if (edge != null)
            Process.Start(new ProcessStartInfo(edge, "--app=\"" + url + "\"") { UseShellExecute = false });
        else
            Process.Start(new ProcessStartInfo(file) { UseShellExecute = true });   // default browser
    }

    static string FindEdge()
    {
        foreach (RegistryKey hive in new[] { Registry.CurrentUser, Registry.LocalMachine })
        {
            using (RegistryKey k = hive.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\msedge.exe"))
            {
                string p = k == null ? null : k.GetValue("") as string;
                if (!string.IsNullOrEmpty(p) && File.Exists(p)) return p;
            }
        }
        foreach (string env in new[] { "ProgramFiles(x86)", "ProgramFiles", "LOCALAPPDATA" })
        {
            string root = Environment.GetEnvironmentVariable(env);
            if (string.IsNullOrEmpty(root)) continue;
            string p = Path.Combine(root, @"Microsoft\Edge\Application\msedge.exe");
            if (File.Exists(p)) return p;
        }
        return null;
    }

    // A small window with one big button per app. Returns the key, or null when closed.
    static string Choose()
    {
        string picked = null;
        var f = new Form { Text = AppName, FormBorderStyle = FormBorderStyle.FixedDialog, MaximizeBox = false, MinimizeBox = false,
                           StartPosition = FormStartPosition.CenterScreen, AutoScaleMode = AutoScaleMode.Dpi, BackColor = Color.White,
                           ClientSize = new Size(560, 236), Font = new Font("Segoe UI", 10f) };
        try { using (var s = Resource("office.ico")) f.Icon = new Icon(s); } catch { }
        f.Controls.Add(new Label { Text = "Which app do you want to open?", Location = new Point(20, 16), AutoSize = true, Font = new Font("Segoe UI", 12f) });
        for (int i = 0; i < Apps.Length; i++)
        {
            string[] a = Apps[i];
            var b = new Button { Text = a[1], Location = new Point(20 + i * 180, 56), Size = new Size(160, 150), FlatStyle = FlatStyle.Flat,
                                 TextImageRelation = TextImageRelation.ImageAboveText, Font = new Font("Segoe UI", 11f), Cursor = Cursors.Hand };
            b.FlatAppearance.BorderColor = Color.FromArgb(220, 224, 230);
            try { using (var s = Resource(a[0] + ".png")) b.Image = Scaled(Image.FromStream(s), 88); } catch { }
            new ToolTip().SetToolTip(b, a[3]);
            string key = a[0];
            b.Click += (o, e) => { picked = key; f.Close(); };
            f.Controls.Add(b);
        }
        f.ShowDialog();
        return picked;
    }

    static Bitmap Scaled(Image src, int px)
    {
        var bmp = new Bitmap(px, px);
        using (var g = Graphics.FromImage(bmp))
        {
            g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
            g.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.HighQuality;
            g.DrawImage(src, 0, 0, px, px);
        }
        return bmp;
    }

    // ---------- install / uninstall (current user only, no admin rights) ----------

    static bool IsInstalledCopy()
    {
        return string.Equals(Path.GetFullPath(Application.ExecutablePath), Path.GetFullPath(InstalledExe), StringComparison.OrdinalIgnoreCase);
    }

    static void OfferInstall()
    {
        bool update = File.Exists(InstalledExe);
        string text = update
            ? "Local Office is already installed. Replace it with this version?\n\nYour files are not touched.\n\nYes: update it.\nNo: just open it."
            : "Install Local Office on this computer?\n\n" +
              "Local Docs, Local Sheets and Local Slides are added to the Start menu and the desktop, for your account only. " +
              "No administrator rights are needed, and you can remove them in Settings > Apps.\n\n" +
              "Yes: install it.\nNo: just open it this time.";
        DialogResult r = MessageBox.Show(text, AppName, MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
        if (r == DialogResult.Cancel) Environment.Exit(0);
        if (r == DialogResult.Yes) Install();
    }

    static void Install()
    {
        Directory.CreateDirectory(InstallDir);
        if (!IsInstalledCopy()) File.Copy(Application.ExecutablePath, InstalledExe, true);
        foreach (string[] a in Apps)
            using (Stream s = Resource(a[0] + ".ico"))
            using (FileStream o = File.Create(Path.Combine(InstallDir, a[0] + ".ico"))) s.CopyTo(o);
        string exe = InstalledExe;
        Set(@"Microsoft\Windows\CurrentVersion\Uninstall\LocalOffice",
            "DisplayName", AppName, "DisplayIcon", exe + ",0", "DisplayVersion", Version, "Publisher", "Naga15",
            "InstallLocation", InstallDir, "URLInfoAbout", RepoUrl, "NoModify", "1", "NoRepair", "1",
            "UninstallString", "\"" + exe + "\" --uninstall", "QuietUninstallString", "\"" + exe + "\" --uninstall --quiet");
        foreach (string[] a in Apps)
        {
            string ico = Path.Combine(InstallDir, a[0] + ".ico");
            Shortcut(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Programs), a[1] + ".lnk"), exe, "--app=" + a[0], ico, a[3]);
            Shortcut(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory), a[1] + ".lnk"), exe, "--app=" + a[0], ico, a[3]);
        }
        RegisterFileTypes(exe);
    }

    // "Open with" in File Explorer, and Settings > Apps > Default apps: one entry per app, for the current user.
    // Nothing becomes the default on its own: the person chooses in Windows.
    static void RegisterFileTypes(string exe)
    {
        foreach (string[] a in Apps)
        {
            string id = ProgId(a[0]), ico = Path.Combine(InstallDir, a[0] + ".ico"), cmd = "\"" + exe + "\" --app=" + a[0] + " \"%1\"";
            Set(@"Classes\" + id, "", a[1] + " file", "FriendlyTypeName", a[1] + " file");
            Set(@"Classes\" + id + @"\DefaultIcon", "", ico);
            Set(@"Classes\" + id + @"\Application", "ApplicationName", a[1], "ApplicationIcon", ico, "ApplicationCompany", "Naga15");
            Set(@"Classes\" + id + @"\shell\open", "FriendlyAppName", a[1]);
            Set(@"Classes\" + id + @"\shell\open\command", "", cmd);
            string caps = @"LocalOffice\" + a[1] + @"\Capabilities";
            Set(caps, "ApplicationName", a[1], "ApplicationIcon", ico, "ApplicationDescription", a[3]);
            foreach (string[] t in Types)
            {
                if (t[0] != a[0]) continue;
                Set(@"Classes\" + t[1] + @"\OpenWithProgids", id, "");
                Set(caps + @"\FileAssociations", t[1], id);
            }
            Set("RegisteredApplications", a[1], @"Software\" + caps);
        }
        SHChangeNotify(0x08000000, 0, IntPtr.Zero, IntPtr.Zero);   // file associations changed
    }

    static void UnregisterFileTypes()
    {
        foreach (string[] a in Apps)
        {
            try { Registry.CurrentUser.DeleteSubKeyTree(@"Software\Classes\" + ProgId(a[0]), false); } catch { }
            using (RegistryKey k = Registry.CurrentUser.OpenSubKey(@"Software\RegisteredApplications", true))
                if (k != null) try { k.DeleteValue(a[1], false); } catch { }
        }
        foreach (string[] t in Types)
            using (RegistryKey k = Registry.CurrentUser.OpenSubKey(@"Software\Classes\" + t[1] + @"\OpenWithProgids", true))
                if (k != null) try { k.DeleteValue(ProgId(t[0]), false); } catch { }
        try { Registry.CurrentUser.DeleteSubKeyTree(@"Software\LocalOffice", false); } catch { }
        SHChangeNotify(0x08000000, 0, IntPtr.Zero, IntPtr.Zero);
    }

    static int Uninstall(bool quiet)
    {
        if (!quiet && MessageBox.Show("Remove Local Docs, Local Sheets and Local Slides from this computer?\n\n" +
                "Your documents, spreadsheets and presentations are files of their own and are not touched.",
                AppName, MessageBoxButtons.OKCancel, MessageBoxIcon.Question) != DialogResult.OK) return 1;
        try { Registry.CurrentUser.DeleteSubKeyTree(@"Software\Microsoft\Windows\CurrentVersion\Uninstall\LocalOffice", false); } catch { }
        UnregisterFileTypes();
        foreach (Environment.SpecialFolder f in new[] { Environment.SpecialFolder.Programs, Environment.SpecialFolder.DesktopDirectory })
            foreach (string[] a in Apps)
            {
                try { File.Delete(Path.Combine(Environment.GetFolderPath(f), a[1] + ".lnk")); } catch { }
            }
        // The pages stay, so unsaved work kept in the browser is found again after a reinstall.
        // This program cannot delete itself while it runs, so a hidden command removes the folder a moment later.
        if (Directory.Exists(InstallDir))
            Process.Start(new ProcessStartInfo("cmd.exe", "/c ping 127.0.0.1 -n 3 >nul & rmdir /s /q \"" + InstallDir + "\"")
                          { CreateNoWindow = true, UseShellExecute = false, WindowStyle = ProcessWindowStyle.Hidden });
        if (!quiet) MessageBox.Show("Local Office was removed. Your files were not touched.", AppName, MessageBoxButtons.OK, MessageBoxIcon.Information);
        return 0;
    }

    static void Set(string path, params string[] nv)
    {
        using (RegistryKey k = Registry.CurrentUser.CreateSubKey(@"Software\" + path))
            for (int i = 0; i + 1 < nv.Length; i += 2) k.SetValue(nv[i], nv[i + 1]);
    }

    static void Shortcut(string lnk, string target, string arguments, string iconFile, string description)
    {
        Type t = Type.GetTypeFromProgID("WScript.Shell");
        object shell = Activator.CreateInstance(t);
        object s = t.InvokeMember("CreateShortcut", BindingFlags.InvokeMethod, null, shell, new object[] { lnk });
        Type st = s.GetType();
        st.InvokeMember("TargetPath", BindingFlags.SetProperty, null, s, new object[] { target });
        st.InvokeMember("Arguments", BindingFlags.SetProperty, null, s, new object[] { arguments });
        st.InvokeMember("WorkingDirectory", BindingFlags.SetProperty, null, s, new object[] { Path.GetDirectoryName(target) });
        st.InvokeMember("IconLocation", BindingFlags.SetProperty, null, s, new object[] { iconFile + ",0" });
        st.InvokeMember("Description", BindingFlags.SetProperty, null, s, new object[] { description });
        st.InvokeMember("Save", BindingFlags.InvokeMethod, null, s, null);
        Marshal.FinalReleaseComObject(s); Marshal.FinalReleaseComObject(shell);
    }

    [DllImport("shell32.dll")]
    static extern void SHChangeNotify(int eventId, int flags, IntPtr item1, IntPtr item2);
}
