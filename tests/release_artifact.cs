// Invoke the exact release assembly's public transaction engine in disposable paths.
// No Word installation, registry override, signature bypass or Office execution.
using System;using System.IO;using System.Reflection;using System.Collections.Generic;
using System.Security.Cryptography;using System.Web.Script.Serialization;
class ReleaseArtifactTests {
 static List<object> results=new List<object>();static Type engine;
 static object Call(string method,params object[] args){try{return engine.GetMethod(method).Invoke(null,args);}catch(TargetInvocationException ex){throw ex.InnerException;}}
 static string Hash(string path){using(var input=File.OpenRead(path))using(var h=SHA256.Create())return BitConverter.ToString(h.ComputeHash(input)).Replace("-","").ToLowerInvariant();}
 static bool Fails(Action action){try{action();return false;}catch{return true;}}
 static void Check(string name,Func<bool> test){try{if(!test())throw new Exception("Assertion failed");results.Add(new{test=name,status="PASS"});}catch(Exception ex){results.Add(new{test=name,status="FAIL",error=ex.Message});}}
 static int Main(string[] args){
  string assemblyPath=Path.GetFullPath(args[0]),template=Path.GetFullPath(args[1]),root=Path.GetFullPath(args[2]);Directory.CreateDirectory(root);
  var assembly=Assembly.LoadFile(assemblyPath);engine=assembly.GetType("TorahPublishingSetup.Engine",true);
  var package=assembly.GetType("TorahPublishingSetup.PackageInfo",true);string version=(string)package.GetProperty("Version").GetValue(null,null),expected=(string)package.GetProperty("Hash").GetValue(null,null);
  string payload=Path.Combine(root,"embedded.dotm");using(var input=assembly.GetManifestResourceStream("Payload"))using(var output=new FileStream(payload,FileMode.CreateNew))input.CopyTo(output);
  Check("Exact release PE resource matches standalone DOTM",()=>Hash(payload)==Hash(template)&&expected==Hash(template));
  Check("Exact release metadata and managed version agree",()=>version=="1.1.0.11"&&assembly.GetName().Version.ToString()==version);
  string startup=Path.Combine(root,"Startup עברית with spaces"),state=Path.Combine(root,"state"),target=Path.Combine(startup,"TorahPublishing.dotm");Directory.CreateDirectory(startup);
  string normal=Path.Combine(startup,"Normal.dotm");File.WriteAllText(normal,"personal template fixture");string normalHash=Hash(normal);
  Check("Final assembly fresh installation",()=>{Call("Install",payload,startup,state,version,expected);return Hash(target)==expected;});
  Check("Final assembly repeat installation is idempotent",()=>{Call("Install",payload,startup,state,version,expected);return !Directory.Exists(Path.Combine(state,"backups"));});
  File.WriteAllText(target,"edited fixture");
  Check("Final assembly preserves edited template on update",()=>Fails(()=>Call("Install",payload,startup,state,version,expected))&&File.ReadAllText(target)=="edited fixture");
  Check("Final assembly preserves edited template on removal",()=>Fails(()=>Call("Remove",state))&&File.ReadAllText(target)=="edited fixture");File.Copy(payload,target,true);
  Check("Final assembly rejects incorrect payload hash",()=>Fails(()=>Call("Install",payload,startup,state,version,new string('0',64)))&&Hash(target)==expected);
  Check("Final assembly uninstall retains Normal.dotm",()=>{Call("Remove",state);return !File.Exists(target)&&Hash(normal)==normalHash;});
  Check("Final assembly reinstallation",()=>{Call("Install",payload,startup,state,version,expected);return Hash(target)==expected;});
  using(var locked=new FileStream(target,FileMode.Open,FileAccess.Read,FileShare.None))Check("Final assembly locked template update is safe",()=>Fails(()=>Call("Install",payload,startup,state,version,expected)));
  if(args.Length>4){
   string previous=Path.GetFullPath(args[4]),oldHash=Hash(previous),upgradeState=Path.Combine(root,"upgrade-state"),upgradeStartup=Path.Combine(root,"r10 Startup עברית");
   Call("Install",previous,upgradeStartup,upgradeState,"1.1.0",oldHash);Call("Install",payload,upgradeStartup,upgradeState,version,expected);
   Check("Exact r10 DOTM upgraded by final release engine with intact backup",()=>Hash(Path.Combine(upgradeStartup,"TorahPublishing.dotm"))==expected&&Array.Exists(Directory.GetFiles(Path.Combine(upgradeState,"backups")),p=>Hash(p)==oldHash));
   Check("Final assembly rejects downgrade to r10",()=>Fails(()=>Call("Install",previous,upgradeStartup,upgradeState,"1.1.0",oldHash)));
  }
  string json=new JavaScriptSerializer().Serialize(new{releaseExeSha256=Hash(assemblyPath),templateSha256=expected,scope="Exact release assembly transaction engine and resource checks in disposable fixture paths; not a recipient install or Word macro execution.",results=results});File.WriteAllText(args[3],json);
  Console.WriteLine(json);return json.Contains("\"status\":\"FAIL\"")?1:0;
 }
}
