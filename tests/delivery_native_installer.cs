using System;using System.IO;using System.Collections.Generic;using System.Drawing;using System.Windows.Forms;
using TorahPublishingSetup;
class NativeTests {
    static List<object> results=new List<object>();static string root,startup,state,p1,p2,h1,h2;
    static void Check(string name,Func<bool> test) {try {if(!test())throw new Exception("Assertion failed");results.Add(new{test=name,status="PASS"});}catch(Exception ex){results.Add(new{test=name,status="FAIL",error=ex.Message});}}
    static bool Fails(Action action) {try {action();return false;}catch{return true;}}
    static Manifest Install(string version,string p,string hash) {return Engine.Install(p,startup,state,version,hash);}
    [STAThread] static int Main(string[] args) {
        root=Path.GetFullPath(args[0]);Directory.CreateDirectory(root);startup=Path.Combine(root,"startup Ãƒâ€”Ã‚Â¢Ãƒâ€”Ã¢â‚¬ËœÃƒâ€”Ã‚Â¨Ãƒâ€”Ã¢â€žÂ¢Ãƒâ€”Ã‚Âª with spaces");state=Path.Combine(root,"state");Directory.CreateDirectory(startup);
        p1=Path.Combine(root,"v1.bin");p2=Path.Combine(root,"v2.bin");File.WriteAllText(p1,"fixture one");File.WriteAllText(p2,"fixture two");h1=Engine.Hash(p1);h2=Engine.Hash(p2);string target=Path.Combine(startup,"TorahPublishing.dotm"),mp=Path.Combine(state,"installed.json");
        File.WriteAllText(Path.Combine(startup,"unrelated.txt"),"keep me");
        if(args.Length>2) {
            string worker=Path.GetFullPath(args[2]);
            using(var mock=System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(worker,"hidden"){UseShellExecute=false,CreateNoWindow=true})) {
                try {System.Threading.Thread.Sleep(300);
                    Check("Win32 snapshot detects hidden Word process without WMI or tasklist",()=>WindowsProcesses.WordProcesses().Contains((uint)mock.Id));
                    Check("Hidden/preloaded Word with no visible window does not veto setup",()=>{Engine.WordClosed();return true;});
                }finally {if(!mock.HasExited)mock.Kill();mock.WaitForExit();}
            }
            using(var mock=System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(worker,"visible"){UseShellExecute=false})) {
                try {mock.WaitForInputIdle(5000);System.Threading.Thread.Sleep(200);
                    Check("Visible Word window blocks with actual process ID",()=>WindowsProcesses.WordProcesses().Contains((uint)mock.Id) && WindowsProcesses.VisibleProcesses().Contains((uint)mock.Id) && Fails(()=>Engine.WordClosed()));
                }finally {if(!mock.HasExited)mock.Kill();mock.WaitForExit();}
            }
            string custom=Path.Combine(root,"custom startup Ãƒâ€”Ã‚Â¢Ãƒâ€”Ã¢â‚¬ËœÃƒâ€”Ã‚Â¨Ãƒâ€”Ã¢â€žÂ¢Ãƒâ€”Ã‚Âª"),policy=Path.Combine(root,"policy startup");
            var settings=new Dictionary<string,object>();Func<string,string,object> read=(key,name)=>settings.ContainsKey(key)?settings[key]:null;
            string user="HKCU\\Software\\Microsoft\\Office\\16.0\\Word\\Options",up="HKCU\\Software\\Policies\\Microsoft\\Office\\16.0\\Word\\Options",mpolicy="HKLM\\Software\\Policies\\Microsoft\\Office\\16.0\\Word\\Options";
            Check("Default Word startup folder resolved without COM",()=>StartupFolders.Resolve(read,root,"16.0")==Path.Combine(root,"Microsoft","Word","STARTUP"));
            settings[user]=custom;Check("Custom startup folder including Hebrew and spaces honored",()=>StartupFolders.Resolve(read,root,"16.0")==custom);
            settings[up]=policy;Check("Configured policy folder takes precedence over user folder",()=>StartupFolders.Resolve(read,root,"16.0")==policy);
            settings[mpolicy]=custom;Check("Conflicting folder policies fail without guessing",()=>Fails(()=>StartupFolders.Resolve(read,root,"16.0")));settings.Clear();
            settings[user]="relative\\folder";Check("Relative startup folder refused",()=>Fails(()=>StartupFolders.Resolve(read,root,"16.0")));
            settings[user]="%TP_UNKNOWN_VARIABLE%\\Word";Check("Unresolved environment variable refused",()=>Fails(()=>StartupFolders.Resolve(read,root,"16.0")));
            settings[user]="C:relative";Check("Drive-relative startup folder refused",()=>Fails(()=>StartupFolders.Resolve(read,root,"16.0")));
            settings[user]="\\current-drive";Check("Current-drive rooted startup folder refused",()=>Fails(()=>StartupFolders.Resolve(read,root,"16.0")));settings.Clear();
            Check("Missing AppData refused",()=>Fails(()=>StartupFolders.Resolve(read,"","16.0")));
            Check("UNC share accepted as absolute",()=>StartupFolders.FullyQualified(@"\\server\share\startup"));
            Check("Device path refused",()=>!StartupFolders.FullyQualified(@"\\?\C:\startup"));
            settings[user]="%APPDATA%\\custom";Check("Startup folder environment variables expanded",()=>StartupFolders.Resolve(read,root,"16.0")==Path.Combine(Environment.GetEnvironmentVariable("APPDATA"),"custom"));
            string extracted;
            using(var embedded=new EmbeddedPayload()){extracted=embedded.FilePath;Check("Single EXE contains exact validated Word payload",()=>Engine.Hash(extracted)==BuildInfo.Hash);}
            Check("Private extracted payload removed after use",()=>!File.Exists(extracted));
        }
        Check("Clean native transaction with Hebrew/spaced paths",()=>Install("1.0.0",p1,h1).sha256==h1 && Engine.Hash(target)==h1);
        Check("Repeated installation creates no backup",()=>Install("1.0.0",p1,h1).sha256==h1 && !Directory.Exists(Path.Combine(state,"backups")));
        Check("Checksum failure preserves installation",()=>Fails(()=>Install("1.1.0",p2,h1)) && Engine.Hash(target)==h1);
        Check("Upgrade creates verified backup",()=>{var m=Install("1.1.0",p2,h2);return Engine.Hash(m.backup)==h1 && Engine.Hash(target)==h2;});
        Check("Downgrade refused",()=>Fails(()=>Install("1.0.0",p1,h1)) && Engine.Hash(target)==h2);
        File.WriteAllText(target,"edited");
        Check("Edited add-in preserved on update",()=>Fails(()=>Install("1.2.0",p1,h1)) && File.ReadAllText(target)=="edited");
        Check("Edited add-in preserved on removal",()=>Fails(()=>Engine.Remove(state)) && File.ReadAllText(target)=="edited");File.Copy(p2,target,true);
        Check("Exclusive install lock",()=>{using(var f=new FileStream(Path.Combine(state,"install.lock"),FileMode.Open,FileAccess.ReadWrite,FileShare.None))return Fails(()=>Install("1.2.0",p1,h1));});
        Check("Manifest target mismatch refused",()=>Fails(()=>Engine.Install(p1,Path.Combine(root,"other"),state,"1.2.0",h1)) && Engine.Hash(target)==h2);
        File.WriteAllText(Path.Combine(startup,"TorahPublishin.dotm"),"legacy");
        Check("Legacy duplicate preserved and refused",()=>Fails(()=>Install("1.2.0",p1,h1)) && File.ReadAllText(Path.Combine(startup,"TorahPublishin.dotm"))=="legacy");File.Delete(Path.Combine(startup,"TorahPublishin.dotm"));
        var prior=Engine.Read<Manifest>(mp);string backup=Path.Combine(state,"backups","recovery.dotm");File.Copy(p2,backup);
        Engine.Write(Path.Combine(state,"transaction.json"),new Journal{target=target,hadTarget=true,oldHash=h2,newHash=h1,backup=backup,priorManifest=prior});File.Copy(p1,target,true);
        Check("Abandoned upgrade restores payload and manifest",()=>{Engine.Recover(startup,state);return Engine.Hash(target)==h2 && Engine.Read<Manifest>(mp).sha256==h2;});
        Check("Removal keeps unrelated file and backups",()=>Engine.Remove(state).StartsWith("Removed") && !File.Exists(target) && File.ReadAllText(Path.Combine(startup,"unrelated.txt"))=="keep me" && File.Exists(backup));
        Check("Repeated removal harmless",()=>Engine.Remove(state).StartsWith("No managed"));
        File.Copy(p1,target,true);Check("Unmanaged add-in preserved",()=>Fails(()=>Install("1.0.0",p1,h1)) && Engine.Hash(target)==h1);File.Delete(target);
        Engine.Write(Path.Combine(state,"transaction.json"),new Journal{target=target,hadTarget=false,oldHash="",newHash=h1,backup="",priorManifest=null});File.Copy(p1,target,true);
        Check("Removal recovers interrupted clean installation",()=>Engine.Remove(state).StartsWith("Interrupted clean") && !File.Exists(target));
        File.Copy(p1,target,true);Engine.Write(Path.Combine(state,"transaction.json"),new Journal{target=target,hadTarget=true,oldHash=h2,newHash=h1,backup=p2,priorManifest=prior});
        Check("Recovery rejects backup outside backup folder",()=>Fails(()=>Engine.Recover(startup,state)) && Engine.Hash(target)==h1);File.Delete(Path.Combine(state,"transaction.json"));File.Delete(target);
        Check("Fresh reinstall after removal",()=>Install("1.0.0",p1,h1).sha256==h1);
        Check("Locked payload update fails safely",()=>{using(var f=new FileStream(target,FileMode.Open,FileAccess.Read,FileShare.Read))return Fails(()=>Install("1.1.0",p2,h2));});
        Check("Post-lock recovery preserves previous bytes",()=>{Engine.Recover(startup,state);return Engine.Hash(target)==h1 && Engine.Read<Manifest>(mp).sha256==h1;});
        Application.EnableVisualStyles();Application.SetCompatibleTextRenderingDefault(false);
        using(var form=new InstallerForm(false)) {
            Check("Native Install disabled until acknowledgement",()=>!form.Proceed.Enabled && !form.Acknowledge.Checked);
            Check("Native acknowledgement enables and disables Install",()=>{form.Acknowledge.Checked=true;bool on=form.Proceed.Enabled;form.Acknowledge.Checked=false;return on && !form.Proceed.Enabled;});
            Check("Complete read-only disclaimer present",()=>form.Notice.ReadOnly && form.Notice.Text.Contains("This add-in executes Microsoft Word VBA macros."));
            Check("CodeCrafter credit links entire domain",()=>form.Credit.Text.Substring(form.Credit.LinkArea.Start,form.Credit.LinkArea.Length)=="mosheschwartzberg.com");
            Check("Native Cancel and Escape configured",()=>form.CancelButton==form.CancelAction && form.CancelAction.DialogResult==DialogResult.Cancel);
            form.Show();Application.DoEvents();
            Check("Visible Uninstall option is available without accepting installation",()=>form.ChangeAction.Visible && form.ChangeAction.Enabled && form.ChangeAction.Text=="Uninstall..." && !form.Acknowledge.Checked);
            form.Acknowledge.Checked=true;form.ChangeAction.PerformClick();
            Check("Uninstall button enters removal mode and resets acknowledgement",()=>form.RemoveMode && form.Proceed.Text=="Uninstall" && !form.Proceed.Enabled && !form.Acknowledge.Checked && form.Notice.Text.Contains("Backups and unrelated templates will be retained"));
            form.Acknowledge.Checked=true;
            Check("Removal action enabled only by its own confirmation",()=>form.Proceed.Enabled && form.Acknowledge.Text.Contains("uninstall"));
            using(var bitmap=new Bitmap(form.Width,form.Height)){form.DrawToBitmap(bitmap,new Rectangle(0,0,form.Width,form.Height));bitmap.Save(Path.Combine(root,"native-uninstall-option-render.png"));}
            form.ChangeAction.PerformClick();
            Check("Switching back restores Install and resets confirmation",()=>!form.RemoveMode && form.Proceed.Text=="Install" && !form.Proceed.Enabled && !form.Acknowledge.Checked);
            using(var bitmap=new Bitmap(form.Width,form.Height)){form.DrawToBitmap(bitmap,new Rectangle(0,0,form.Width,form.Height));bitmap.Save(Path.Combine(root,"native-notice-constructor-render.png"));}
            form.Close();
        }
        using(var form=new InstallerForm(true)) Check("Removal requires explicit acknowledgement",()=>form.RemoveMode && !form.Proceed.Enabled && form.Proceed.Text=="Uninstall");
        string zone=p1+":Zone.Identifier";using(var f=StreamsForTest.Open(zone))using(var w=new StreamWriter(f))w.Write("[ZoneTransfer]\r\nZoneId=3\r\n");
        Check("Internet-marked payload refused without deleting stream",()=>Fails(()=>Install("1.1.0",p1,h1)) && StreamsForTest.Exists(zone));
        string stale=target+".pending";File.WriteAllText(stale,"unrelated staged file");
        Check("Unrecognized staged file cannot be overwritten",()=>Fails(()=>Install("1.1.0",p2,h2)) && File.ReadAllText(stale)=="unrelated staged file" && Engine.Hash(target)==h1);
        File.Delete(stale);
        string existingNew=mp+".new";File.WriteAllText(existingNew,"unrelated old staging file");
        Check("Manifest writes use fresh exclusive staging names",()=>{Engine.Write(mp,Engine.Read<Manifest>(mp));return File.ReadAllText(existingNew)=="unrelated old staging file";});
        File.Delete(existingNew);
        string self=System.Reflection.Assembly.GetExecutingAssembly().Location;
        using(var f=StreamsForTest.Open(self+":Zone.Identifier"))using(var w=new StreamWriter(f))w.Write("[ZoneTransfer]\r\nZoneId=3\r\n");
        Check("Downloaded EXE cannot lose Internet zone through payload extraction",()=>Fails(()=>{using(var e=new EmbeddedPayload()) {}}) && StreamsForTest.Exists(self+":Zone.Identifier"));
        string report=new System.Web.Script.Serialization.JavaScriptSerializer().Serialize(new{architectureBits=IntPtr.Size*8,results=results});File.WriteAllText(args[1],report);
        foreach(var row in results) Console.WriteLine(new System.Web.Script.Serialization.JavaScriptSerializer().Serialize(row));
        return report.Contains("\"status\":\"FAIL\"")?1:0;
    }
}
static class StreamsForTest {
 [System.Runtime.InteropServices.DllImport("kernel32.dll",CharSet=System.Runtime.InteropServices.CharSet.Unicode,SetLastError=true)] static extern Microsoft.Win32.SafeHandles.SafeFileHandle CreateFile(string n,uint a,uint s,IntPtr p,uint c,uint f,IntPtr t);
 public static FileStream Open(string p){var h=CreateFile(p,0x40000000,7,IntPtr.Zero,2,0,IntPtr.Zero);if(h.IsInvalid)throw new Exception("Cannot create ADS fixture");return new FileStream(h,FileAccess.Write);}
 public static bool Exists(string p){using(var h=CreateFile(p,0x80000000,7,IntPtr.Zero,3,0,IntPtr.Zero))return !h.IsInvalid;}
}
