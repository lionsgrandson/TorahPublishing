// Native .NET Framework installer. No PowerShell, policy changes, or automatic unblocking.
using System;
using System.IO;
using System.Diagnostics;
using System.Drawing;
using System.Security.Cryptography;
using System.Runtime.InteropServices;
using System.Collections.Generic;
using Microsoft.Win32;
using System.Web.Script.Serialization;
using System.Windows.Forms;
[assembly:System.Reflection.AssemblyTitle("TorahPublishing Word Add-in Setup")]
[assembly:System.Reflection.AssemblyDescription("Word publishing tools for M.M. Publishing")]
[assembly:System.Reflection.AssemblyProduct("TorahPublishingTools")]
[assembly:System.Reflection.AssemblyCompany("CodeCrafter")]
[assembly:System.Reflection.AssemblyVersion("1.1.0.11")]
[assembly:System.Reflection.AssemblyFileVersion("1.1.0.11")]

namespace TorahPublishingSetup {
public class Manifest {
    public string product {get;set;} public string version {get;set;}
    public string target {get;set;} public string sha256 {get;set;}
    public string installedUtc {get;set;} public string backup {get;set;}
}
public class Journal {
    public string target {get;set;} public bool hadTarget {get;set;}
    public string oldHash {get;set;} public string newHash {get;set;}
    public string backup {get;set;} public Manifest priorManifest {get;set;}
}
public static class Engine {
    static JavaScriptSerializer json = new JavaScriptSerializer();
    public static void SafePath(string path) {
        string current=Path.GetFullPath(path);
        while(!String.IsNullOrEmpty(current)) {
            if((File.Exists(current) || Directory.Exists(current)) && (File.GetAttributes(current)&FileAttributes.ReparsePoint)!=0)
                throw new IOException("Setup refuses redirected files or directories: "+current+". No template was changed.");
            current=Path.GetDirectoryName(current);
        }
    }
    public static string Hash(string p) { using(var s=File.OpenRead(p)) using(var h=SHA256.Create()) return BitConverter.ToString(h.ComputeHash(s)).Replace("-", "").ToLowerInvariant(); }
    public static T Read<T>(string p) {return json.Deserialize<T>(File.ReadAllText(p));}
    public static void Write(string p,object value) {
        SafePath(p);string staged=p+"."+Guid.NewGuid().ToString("N")+".new";
        try {
            using(var file=new FileStream(staged,FileMode.CreateNew,FileAccess.Write,FileShare.None))
            using(var writer=new StreamWriter(file,new System.Text.UTF8Encoding(false)))writer.Write(json.Serialize(value));
            SafePath(p);
            if(File.Exists(p)) File.Replace(staged,p,null); else File.Move(staged,p);
        }finally {if(File.Exists(staged))File.Delete(staged);}
    }
    public static string StateRoot { get {return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"MM Publishing", "TorahPublishing");} }
    public static void WordClosed() {
        var words=WindowsProcesses.WordProcesses();var visible=WindowsProcesses.VisibleProcesses();var blocked=new List<uint>();
        foreach(uint id in words) if(visible.Contains(id)) blocked.Add(id);
        SetupLog.Add("Word processes="+String.Join(",",words)+"; visible Word processes="+String.Join(",",blocked));
        if(blocked.Count>0) throw new Exception("A Word window is still open (process "+String.Join(",",blocked)+"). Save your work and close Word, then retry. Setup will not close your documents.");
        // Idle/preloaded Word processes with no visible windows are not an installation veto.
        // Existing target files must still pass the exclusive-access check below.
    }
    public static string Startup() {
        string cur=RegistrySettings.Read("HKCR\\Word.Application\\CurVer",null) as string;
        string major=null;
        if(cur!=null && System.Text.RegularExpressions.Regex.IsMatch(cur,@"^Word\.Application\.\d+$")) major=cur.Substring(cur.LastIndexOf('.')+1)+".0";
        if(major==null) {
            string version=RegistrySettings.Read("HKLM\\SOFTWARE\\Microsoft\\Office\\ClickToRun\\Configuration","VersionToReport") as string;
            Version parsed;if(Version.TryParse(version,out parsed)) major=parsed.Major+".0";
        }
        if(major==null) throw new Exception("Desktop Word registration could not be found. Word must be installed for this add-in. Please send the setup log to support.");
        string path=StartupFolders.Resolve(RegistrySettings.Read,Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),major);
        SetupLog.Add("Word registry version="+major+"; Startup folder="+path+" (Word was not started)");return path;
    }
    public static void TargetAvailable(string target) {
        if(!File.Exists(target)) return;
        try {using(var file=new FileStream(target,FileMode.Open,FileAccess.Read,FileShare.None)) {}}
        catch(IOException ex) {throw new IOException("Cannot obtain exclusive access to the installed add-in at "+target+". Save your work, close Word, and retry. If no Word window is visible, restart Windows before opening Word. Your existing add-in was preserved. HRESULT: 0x"+ex.HResult.ToString("X8"),ex);}
    }
    public static void CheckDownloaded(string payload) {
        // Reading ADS via Win32 also works on .NET Framework, whose File APIs reject ':' streams.
        string zone=Streams.ReadZone(payload);
        if(System.Text.RegularExpressions.Regex.IsMatch(zone,@"ZoneId\s*=\s*[34]"))
            throw new Exception("The Word add-in is marked as downloaded from the Internet. No files were unblocked. Verify the sender and checksum. If your organization's policy permits it, review the downloaded ZIP's Properties > Unblock, then extract a fresh copy. Otherwise ask your administrator for an approved signed distribution. Office macro policy still applies.");
    }
    static void Valid(Manifest m,string target) {
        if(m==null || m.product!="TorahPublishing" || !String.Equals(Path.GetFullPath(m.target),Path.GetFullPath(target),StringComparison.OrdinalIgnoreCase) || Path.GetFileName(m.target)!="TorahPublishing.dotm")
            throw new Exception("Installation manifest does not match this Word Startup folder. No template was changed.");
    }
    public static void Recover(string startup,string state) {
        SafePath(startup);SafePath(state);SafePath(Path.Combine(state,"transaction.json"));SafePath(Path.Combine(state,"installed.json"));
        string jp=Path.Combine(state,"transaction.json"); if(!File.Exists(jp)) return;
        Journal j=Read<Journal>(jp); string target=Path.Combine(startup,"TorahPublishing.dotm");
        SafePath(target);SafePath(target+".pending");
        if(!String.Equals(j.target,target,StringComparison.OrdinalIgnoreCase)) throw new Exception("Interrupted installation belongs to another Startup folder. Backups were retained.");
        if(File.Exists(target) && Hash(target)!=j.oldHash && Hash(target)!=j.newHash) throw new Exception("Recovery stopped to preserve an edited add-in.");
        if(j.hadTarget) {
            string root=Path.GetFullPath(Path.Combine(state,"backups"))+Path.DirectorySeparatorChar;
            SafePath(j.backup);
            if(!Path.GetFullPath(j.backup).StartsWith(root,StringComparison.OrdinalIgnoreCase) || Hash(j.backup)!=j.oldHash) throw new Exception("Recovery backup validation failed.");
            if(File.Exists(target+".pending")) {
                string pendingHash=Hash(target+".pending");
                if(pendingHash!=j.oldHash && pendingHash!=j.newHash)throw new IOException("Unrecognized staged file was preserved for review.");
                File.Delete(target+".pending");
            }
            File.Copy(j.backup,target+".pending",false);
            if(File.Exists(target)) File.Replace(target+".pending",target,null); else File.Move(target+".pending",target);
        } else if(File.Exists(target)) File.Delete(target);
        string mp=Path.Combine(state,"installed.json");
        if(j.priorManifest!=null) Write(mp,j.priorManifest); else if(File.Exists(mp)) File.Delete(mp);
        if(File.Exists(target+".pending")) File.Delete(target+".pending"); File.Delete(jp);
    }
    public static Manifest Install(string payload,string startup,string state,string version,string expected) {
        SafePath(startup);SafePath(state);SafePath(Path.Combine(state,"install.lock"));
        SafePath(Path.Combine(startup,"TorahPublishing.dotm"));SafePath(Path.Combine(startup,"TorahPublishing.dotm.pending"));
        if(File.Exists(Path.Combine(startup,"TorahPublishin.dotm"))) throw new Exception("A legacy TorahPublishin.dotm is still installed. Remove that pilot with its original tools before installing this release; the file was preserved.");
        Version current=new Version(version); CheckDownloaded(payload);
        if(Hash(payload)!=expected) throw new Exception("Package checksum mismatch. Download a fresh package from the sender.");
        Directory.CreateDirectory(state);
        using(var gate=new FileStream(Path.Combine(state,"install.lock"),FileMode.OpenOrCreate,FileAccess.ReadWrite,FileShare.None)) {
            Directory.CreateDirectory(startup); Recover(startup,state);
            string target=Path.Combine(startup,"TorahPublishing.dotm"),mp=Path.Combine(state,"installed.json"),jp=Path.Combine(state,"transaction.json");
            if(File.Exists(target+".pending"))throw new IOException("An unrecognized staged template exists. It was preserved; contact support.");
            Manifest prior=File.Exists(mp)?Read<Manifest>(mp):null;
            if(prior!=null) {Valid(prior,target);if(current<new Version(prior.version)) throw new Exception("Downgrades are not supported.");}
            bool had=File.Exists(target); string old="",backup="";
            if(had) {
                TargetAvailable(target);
                if(prior==null) throw new Exception("An unmanaged TorahPublishing.dotm exists. It will not be overwritten. Contact support.");
                old=Hash(target);if(old!=prior.sha256) throw new Exception("The installed add-in was edited. Back it up/export changes before updating.");
                if(old==expected && prior.version==version) return prior;
                Directory.CreateDirectory(Path.Combine(state,"backups"));
                backup=Path.Combine(state,"backups","TorahPublishing-"+prior.version+"-"+Guid.NewGuid().ToString("N")+".dotm");
                File.Copy(target,backup); if(Hash(backup)!=old) throw new Exception("Backup checksum failed.");
            }
            Write(jp,new Journal{target=target,hadTarget=had,oldHash=old,newHash=expected,backup=backup,priorManifest=prior});
            try {
                File.Copy(payload,target+".pending",false);
                if(Hash(target+".pending")!=expected) throw new Exception("Staged payload checksum failed.");
                if(had) File.Replace(target+".pending",target,null);else File.Move(target+".pending",target);
                if(Hash(target)!=expected) throw new Exception("Installed checksum failed.");
                Manifest m=new Manifest{product="TorahPublishing",version=version,target=target,sha256=expected,installedUtc=DateTime.UtcNow.ToString("o"),backup=backup};
                Write(mp,m);File.Delete(jp);return m;
            } catch(Exception ex) {
                try {Recover(startup,state);}catch(Exception re) {throw new Exception(ex.Message+" Recovery needs attention: "+re.Message+" Backups: "+state);}
                throw;
            }
        }
    }
    public static string Remove(string state) {
        SafePath(state);SafePath(Path.Combine(state,"install.lock"));SafePath(Path.Combine(state,"installed.json"));SafePath(Path.Combine(state,"transaction.json"));
        string mp=Path.Combine(state,"installed.json"),jp=Path.Combine(state,"transaction.json");if(!File.Exists(mp) && !File.Exists(jp)) return "No managed installation found.";
        using(var gate=new FileStream(Path.Combine(state,"install.lock"),FileMode.OpenOrCreate,FileAccess.ReadWrite,FileShare.None)) {
            string target=File.Exists(mp)?Read<Manifest>(mp).target:Read<Journal>(jp).target;
            if(!StartupFolders.FullyQualified(target) || Path.GetFileName(target)!="TorahPublishing.dotm") throw new Exception("Invalid installation target.");
            if(File.Exists(mp)) Valid(Read<Manifest>(mp),target);Recover(Path.GetDirectoryName(target),state);
            if(!File.Exists(mp)) return "Interrupted clean install recovered. No installation remains.";
            Manifest m=Read<Manifest>(mp);Valid(m,m.target);
            if(File.Exists(m.target)) {TargetAvailable(m.target);if(Hash(m.target)!=m.sha256) throw new Exception("The installed add-in was edited. Removal stopped to preserve your changes.");File.Delete(m.target);}
            File.Delete(mp);return "Removed TorahPublishing. Backups, removal tools, and unrelated templates were retained.";
        }
    }
}
public static class RegistrySettings {
    public static object Read(string full,string name) {
        int split=full.IndexOf('\\');string hive=full.Substring(0,split),path=full.Substring(split+1);
        RegistryHive root=hive=="HKCU"?RegistryHive.CurrentUser:hive=="HKLM"?RegistryHive.LocalMachine:RegistryHive.ClassesRoot;
        object value=null;
        foreach(RegistryView view in new[]{RegistryView.Registry64,RegistryView.Registry32}) {
            using(var baseKey=RegistryKey.OpenBaseKey(root,view)) using(var key=baseKey.OpenSubKey(path,false)) {
                object candidate=key==null?null:key.GetValue(name,null,RegistryValueOptions.DoNotExpandEnvironmentNames);
                if(candidate==null)continue;
                if(value!=null && !String.Equals(Convert.ToString(value),Convert.ToString(candidate),StringComparison.OrdinalIgnoreCase)) throw new Exception("Conflicting 32-bit and 64-bit Word settings were found. Please send the setup log to support.");
                value=candidate;
            }
        }return value;
    }
}
public static class StartupFolders {
    // Path.IsPathRooted accepts drive-relative C:folder and current-drive \\folder paths.
    public static bool FullyQualified(string path) {
        if(String.IsNullOrWhiteSpace(path)) return false;
        return System.Text.RegularExpressions.Regex.IsMatch(path, @"^(?:[A-Za-z]:[\\/]|\\\\[^\\/]+[\\/][^\\/]+(?:[\\/]|$))") && !path.StartsWith(@"\\?\") && !path.StartsWith(@"\\.\");
    }
    public static string Resolve(Func<string,string,object> read,string appdata,string version) {
        string enforced=null;
        foreach(string key in new[]{"HKCU\\Software\\Policies\\Microsoft\\Office\\"+version+"\\Word\\Options","HKLM\\Software\\Policies\\Microsoft\\Office\\"+version+"\\Word\\Options","HKCU\\Software\\Microsoft\\Office\\"+version+"\\Word\\Options"}) {
            bool policy=key.IndexOf("\\Policies\\",StringComparison.OrdinalIgnoreCase)>=0;
            if(!policy && enforced!=null)return enforced;
            object setting=read(key,"STARTUP-PATH");if(setting==null)continue;
            if(!(setting is string)) throw new Exception("Word's Startup folder setting is not a path string. Please contact support.");
            string raw=((string)setting).Trim().Trim('"');if(raw.Length==0)continue;
            string p=Environment.ExpandEnvironmentVariables(raw);
            if(!FullyQualified(p) || p.IndexOf('%')>=0) throw new Exception("Word's configured Startup folder is not a complete path. Please contact support.");
            p=Path.GetFullPath(p);
            if(!policy)return p;
            if(enforced!=null && !String.Equals(enforced,p,StringComparison.OrdinalIgnoreCase))throw new Exception("Conflicting Word Startup folder policies were found. Please contact your administrator.");
            enforced=p;
        }
        if(enforced!=null)return enforced;
        if(!FullyQualified(appdata)) throw new Exception("Windows roaming AppData is unavailable or not an absolute path. Setup cannot safely locate Word Startup.");
        return Path.GetFullPath(Path.Combine(appdata,"Microsoft","Word","STARTUP"));
    }
}
public static class WindowsProcesses {
    [StructLayout(LayoutKind.Sequential,CharSet=CharSet.Unicode)] struct Entry {
        public uint size,usage,pid;public UIntPtr heap;public uint module,threads,parent;public int priority;public uint flags;
        [MarshalAs(UnmanagedType.ByValTStr,SizeConst=260)] public string exe;
    }
    [DllImport("kernel32.dll",SetLastError=true)] static extern IntPtr CreateToolhelp32Snapshot(uint flags,uint pid);
    [DllImport("kernel32.dll",CharSet=CharSet.Unicode,SetLastError=true)] static extern bool Process32FirstW(IntPtr snapshot,ref Entry entry);
    [DllImport("kernel32.dll",CharSet=CharSet.Unicode,SetLastError=true)] static extern bool Process32NextW(IntPtr snapshot,ref Entry entry);
    [DllImport("kernel32.dll")] static extern bool CloseHandle(IntPtr handle);
    [DllImport("kernel32.dll")] static extern void SetLastError(uint error);
    delegate bool WindowCallback(IntPtr window,IntPtr param);
    [DllImport("user32.dll",SetLastError=true)] static extern bool EnumWindows(WindowCallback callback,IntPtr param);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr window);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr window,out uint pid);
    public static List<uint> WordProcesses() {
        var ids=new List<uint>();IntPtr snap=CreateToolhelp32Snapshot(2,0);
        if(snap==new IntPtr(-1))throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error(),"Windows process enumeration failed. Please send the setup log to support.");
        try {
            var e=new Entry();e.size=(uint)Marshal.SizeOf(typeof(Entry));
            if(!Process32FirstW(snap,ref e))throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());
            do {if(String.Equals(e.exe,"WINWORD.EXE",StringComparison.OrdinalIgnoreCase))ids.Add(e.pid);}while(Process32NextW(snap,ref e));
            int error=Marshal.GetLastWin32Error();if(error!=18)throw new System.ComponentModel.Win32Exception(error);
            return ids;
        }finally {CloseHandle(snap);}
    }
    public static HashSet<uint> VisibleProcesses() {
        var ids=new HashSet<uint>();
        // .NET Framework does not clear native last-error before P/Invoke. An empty
        // desktop can return zero without an error; do not reuse snapshot's ERROR_NO_MORE_FILES.
        SetLastError(0);
        if(!EnumWindows((window,param)=>{uint id;if(IsWindowVisible(window) && GetWindowThreadProcessId(window,out id)!=0)ids.Add(id);return true;},IntPtr.Zero)) {
            int error=Marshal.GetLastWin32Error();if(error!=0)throw new System.ComponentModel.Win32Exception(error);
        }
        return ids;
    }
}
public static class SetupLog {
    static string file;
    public static string FilePath {get {return file??"(log unavailable)";}}
    public static void Add(string text) {
        try {
            if(file==null) {string folder=Path.Combine(Engine.StateRoot,"logs");Directory.CreateDirectory(folder);file=Path.Combine(folder,"setup-"+DateTime.UtcNow.ToString("yyyyMMdd-HHmmss")+"-"+Guid.NewGuid().ToString("N")+".txt");}
            File.AppendAllText(file,DateTime.UtcNow.ToString("o")+" "+text+Environment.NewLine);
        }catch{}
    }
    public static string Error(Exception ex) {Add(ex.ToString());return ex.Message+"\r\n\r\nSetup details were saved here:\r\n"+FilePath;}
}
public sealed class EmbeddedPayload:IDisposable {
    public string FilePath {get;private set;}string folder;
    public EmbeddedPayload() {
        // Extraction must not discard the download provenance of the containing EXE.
        // Keep the existing Internet-zone refusal; never remove a Zone.Identifier stream.
        Engine.CheckDownloaded(System.Reflection.Assembly.GetExecutingAssembly().Location);
        folder=Path.Combine(Path.GetTempPath(),"TorahPublishing-setup-"+Guid.NewGuid().ToString("N"));Directory.CreateDirectory(folder);FilePath=Path.Combine(folder,"TorahPublishing.dotm");
        try {
            using(var output=new FileStream(FilePath,FileMode.CreateNew,FileAccess.Write,FileShare.None))PackageInfo.CopyPayload(output);
            if(Engine.Hash(FilePath)!=PackageInfo.Hash)throw new Exception("Embedded Word add-in checksum failed. Download a fresh installer.");
        }catch {Dispose();throw;}
    }
    public void Dispose() {try {if(File.Exists(FilePath))File.Delete(FilePath);if(Directory.Exists(folder))Directory.Delete(folder,false);}catch(Exception ex){SetupLog.Add("Temporary payload cleanup: "+ex.Message);}}
}
static class Streams {
    [DllImport("kernel32.dll",CharSet=CharSet.Unicode,SetLastError=true)] static extern Microsoft.Win32.SafeHandles.SafeFileHandle CreateFile(string name,uint access,uint share,IntPtr security,uint creation,uint flags,IntPtr template);
    public static string ReadZone(string p) {
        using(var h=CreateFile(p+":Zone.Identifier",0x80000000,7,IntPtr.Zero,3,0,IntPtr.Zero)) {
            if(h.IsInvalid) {int e=Marshal.GetLastWin32Error();if(e==2 || e==3 || e==123) return "";throw new System.ComponentModel.Win32Exception(e);}
            using(var s=new FileStream(h,FileAccess.Read)) using(var reader=new StreamReader(s)) return reader.ReadToEnd();
        }
    }
}
public class InstallerForm:Form {
    public CheckBox Acknowledge=new CheckBox();public Button Proceed=new Button();public Button CancelAction=new Button();public LinkLabel Credit=new LinkLabel();public TextBox Notice=new TextBox();
    public Button ChangeAction=new Button();public bool RemoveMode {get;private set;}string installationNotice;
    public void SelectMode(bool remove) {
        RemoveMode=remove;Acknowledge.Checked=false;Proceed.Enabled=false;
        Text="TorahPublishingTools "+PackageInfo.Version+" - "+(remove?"Uninstall":"Setup")+" - M.M. Publishing";
        Notice.Text=remove?"Uninstall the managed TorahPublishing add-in? Backups and unrelated templates will be retained. Save your work and close Word windows first.\r\n\r\n"+installationNotice:installationNotice;
        Acknowledge.Text=remove?"I confirm that I want to uninstall the managed TorahPublishing add-in.":"I have read the notice, trust this unsigned package, and authorize installation.";
        Proceed.Text=remove?"Uninstall":"Install";ChangeAction.Text=remove?"Install instead":"Uninstall...";
    }
    public InstallerForm(bool remove) {
        StartPosition=FormStartPosition.CenterScreen;
        Size=new Size(720,780);MinimumSize=new Size(650,720);AutoScaleMode=AutoScaleMode.Dpi; Font=new Font("Segoe UI",9);
        var layout=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=1,RowCount=7,Padding=new Padding(16)};
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute,150));layout.RowStyles.Add(new RowStyle(SizeType.Absolute,30));layout.RowStyles.Add(new RowStyle(SizeType.Percent,100));layout.RowStyles.Add(new RowStyle(SizeType.Absolute,60));layout.RowStyles.Add(new RowStyle(SizeType.Absolute,42));layout.RowStyles.Add(new RowStyle(SizeType.Absolute,32));layout.RowStyles.Add(new RowStyle(SizeType.Absolute,28));
        Notice.Multiline=true;Notice.ReadOnly=true;Notice.ScrollBars=ScrollBars.Vertical;Notice.Dock=DockStyle.Fill;
        using(var s=System.Reflection.Assembly.GetExecutingAssembly().GetManifestResourceStream("Notice")) using(var reader=new StreamReader(s)) installationNotice=reader.ReadToEnd();
        Acknowledge.Dock=DockStyle.Fill;
        Proceed.Enabled=false;Proceed.Width=110;
        CancelAction.Text="Cancel";CancelAction.DialogResult=DialogResult.Cancel;CancelAction.Width=110;CancelButton=CancelAction;
        Acknowledge.CheckedChanged+=(s,e)=>{Proceed.Enabled=Acknowledge.Checked;};
        ChangeAction.Width=130;ChangeAction.Click+=(s,e)=>{SelectMode(!RemoveMode);};
        var buttons=new FlowLayoutPanel{Dock=DockStyle.Fill,FlowDirection=FlowDirection.RightToLeft};buttons.Controls.Add(CancelAction);buttons.Controls.Add(Proceed);buttons.Controls.Add(ChangeAction);
        Credit.Text="Developed by CodeCrafter - mosheschwartzberg.com";Credit.AutoSize=true;Credit.LinkArea=new LinkArea(27,21);
        Credit.LinkClicked+=(s,e)=>{try {Process.Start(new ProcessStartInfo("https://mosheschwartzberg.com/"){UseShellExecute=true});}catch {MessageBox.Show("Visit https://mosheschwartzberg.com/", "CodeCrafter");}};
        var label=new Label{Text="Windows desktop Word required. No PowerShell or security-setting changes.",Dock=DockStyle.Fill,AutoSize=true};
        var logo=new PictureBox{Dock=DockStyle.Fill,SizeMode=PictureBoxSizeMode.Zoom,BackColor=Color.White,AccessibleName="M.M. Publishing logo"};
        using(var stream=System.Reflection.Assembly.GetExecutingAssembly().GetManifestResourceStream("PublisherLogo")) using(var original=Image.FromStream(stream)) logo.Image=new Bitmap(original);
        logo.Disposed+=(s,e)=>{if(logo.Image!=null)logo.Image.Dispose();};
        var website=new LinkLabel{Text="www.torahpublishing.com",Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleCenter,AccessibleName="M.M. Publishing website"};
        website.LinkClicked+=(s,e)=>{try {Process.Start(new ProcessStartInfo("https://www.torahpublishing.com/"){UseShellExecute=true});}catch {MessageBox.Show("Visit https://www.torahpublishing.com/", "M.M. Publishing");}};
        layout.Controls.Add(logo,0,0);layout.Controls.Add(website,0,1);layout.Controls.Add(Notice,0,2);layout.Controls.Add(Acknowledge,0,3);layout.Controls.Add(buttons,0,4);layout.Controls.Add(Credit,0,5);layout.Controls.Add(label,0,6);Controls.Add(layout);
        SelectMode(remove);
    }
}
static class Program {
    [STAThread] static int Main(string[] args) {
        SetupLog.Add("Installer r11; Windows="+Environment.OSVersion+"; CLR="+Environment.Version+"; 64-bit="+Environment.Is64BitProcess);
        bool remove=Array.IndexOf(args,"/uninstall")>=0,cli=Array.IndexOf(args,"/quiet")>=0;
        if(args.Length>0 && !cli && !(args.Length==1 && remove)) {MessageBox.Show("Open Setup.exe normally, or use /uninstall for removal.","TorahPublishing");return 1;}
        try {
            if(cli) {
                if(remove) {if(Array.IndexOf(args,"/confirm-removal")<0) throw new Exception("Explicit removal confirmation required.");}
                else if(Array.IndexOf(args,"/acknowledge")<0 || Array.IndexOf(args,"/trust-unsigned")<0) throw new Exception("Explicit notice acknowledgement and unsigned-package trust required.");
                Run(remove);return 0;
            }
            Application.EnableVisualStyles();Application.SetCompatibleTextRenderingDefault(false);
            using(var form=new InstallerForm(remove)) {
                bool busy=false;form.FormClosing+=(s,e)=>{if(busy)e.Cancel=true;};
                form.Proceed.Click+=(s,e)=>{
                    busy=true;form.Enabled=false;Cursor.Current=Cursors.WaitCursor;
                    try {string message=Run(form.RemoveMode);MessageBox.Show(form,message,"TorahPublishing",MessageBoxButtons.OK,MessageBoxIcon.Information);busy=false;form.Close();}
                    catch(Exception ex) {MessageBox.Show(form,SetupLog.Error(ex),"Installation stopped",MessageBoxButtons.OK,MessageBoxIcon.Error);}
                    finally {busy=false;if(!form.IsDisposed)form.Enabled=true;Cursor.Current=Cursors.Default;}
                };Application.Run(form);
            }return 0;
        } catch(Exception ex) {
            string message=SetupLog.Error(ex);if(!cli)MessageBox.Show(message,"TorahPublishing setup stopped");return 1;
        }
    }
    static string Run(bool remove) {
        Engine.WordClosed();if(remove) {string result=Engine.Remove(Engine.StateRoot);SetupLog.Add(result);return result;}
        using(var payload=new EmbeddedPayload()) {
        string startup=Engine.Startup();Engine.WordClosed();
        Directory.CreateDirectory(Engine.StateRoot);
        string self=System.Reflection.Assembly.GetExecutingAssembly().Location, tool=Path.Combine(Engine.StateRoot,"TorahPublishing-Setup.exe");
        Manifest m=Engine.Install(payload.FilePath,startup,Engine.StateRoot,PackageInfo.Version,PackageInfo.Hash);SetupLog.Add("Installation successful: "+m.target+" SHA256="+m.sha256);
        // Failed installation must not replace the previous removal program.
        if(!String.Equals(self,tool,StringComparison.OrdinalIgnoreCase)) {
            Engine.SafePath(tool);string staged=tool+"."+Guid.NewGuid().ToString("N")+".pending";
            try {
                File.Copy(self,staged,false);
                if(Engine.Hash(staged)!=Engine.Hash(self))throw new IOException("Removal tool checksum failed.");
                if(File.Exists(tool))File.Replace(staged,tool,null);else File.Move(staged,tool);
            }finally {if(File.Exists(staged))File.Delete(staged);}
        }
        string removal=Path.Combine(Engine.StateRoot,"Remove.cmd");Engine.SafePath(removal);
        if(!File.Exists(removal))File.WriteAllText(removal,"@echo off\r\n\"%~dp0TorahPublishing-Setup.exe\" /uninstall\r\n",new System.Text.UTF8Encoding(false));
        return "Installed TorahPublishing "+m.version+". Restart Word and open an ordinary document. Office macro policy still applies.\r\n\r\nRemove later with: "+Path.Combine(Engine.StateRoot,"Remove.cmd")+"\r\n\r\nDeveloped by CodeCrafter - https://mosheschwartzberg.com/";
        }
    }
}
}
