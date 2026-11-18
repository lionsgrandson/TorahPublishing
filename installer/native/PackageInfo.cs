// Optional data appended by the owner's builder. Ordinary source builds use resources.
using System;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;

namespace TorahPublishingSetup {
public sealed class PackageMetadata {
    public string product {get;set;}
    public string version {get;set;}
    public string sha256 {get;set;}
    public int format {get;set;}
}
public static class PackageInfo {
    // Layout: PE stub | saved DOTM | UTF8 JSON | Int64 DOTM length | Int32 JSON length | magic.
    public const string TrailerMagic="TPPACKAGE00000001";
    public const long MaximumPayload=100L*1024*1024;
    static readonly object gate=new object();
    static bool loaded;static PackageMetadata metadata;static long offset,length;
    public static string Version {get {Load();return metadata==null?"1.1.0":metadata.version;}}
    public static string Hash {get {Load();return metadata==null?BuildInfo.Hash:metadata.sha256;}}
    static void Load() {
        lock(gate) {
            if(loaded)return;
            string self=System.Reflection.Assembly.GetExecutingAssembly().Location;
            using(var input=File.OpenRead(self)) using(var reader=new BinaryReader(input,Encoding.UTF8)) {
                int footer=12+Encoding.ASCII.GetByteCount(TrailerMagic);
                bool found=false;
                if(input.Length>=footer) {
                    input.Position=input.Length-TrailerMagic.Length;
                    found=Encoding.ASCII.GetString(reader.ReadBytes(TrailerMagic.Length))==TrailerMagic;
                }
                if(found) {
                    input.Position=input.Length-footer;
                    long size=reader.ReadInt64();int jsonSize=reader.ReadInt32();
                    if(size<=0 || size>MaximumPayload || jsonSize<=0 || jsonSize>4096 || input.Length-footer-jsonSize-size<1024)
                        throw new InvalidDataException("Installer package lengths are invalid. Obtain a fresh installer.");
                    offset=input.Length-footer-jsonSize-size;length=size;
                    input.Position=offset+size;
                    string json=new UTF8Encoding(false,true).GetString(reader.ReadBytes(jsonSize));
                    PackageMetadata value=new JavaScriptSerializer().Deserialize<PackageMetadata>(json);
                    System.Version parsed;
                    if(value==null || value.product!="TorahPublishing" || value.format!=1 ||
                        value.version==null || !Regex.IsMatch(value.version,@"^\d+\.\d+\.\d+$") ||
                        !System.Version.TryParse(value.version,out parsed) || value.sha256==null ||
                        !Regex.IsMatch(value.sha256,@"^[0-9a-f]{64}$"))
                        throw new InvalidDataException("Installer package information is invalid. Obtain a fresh installer.");
                    metadata=value;
                }
            }
#if BUILDER_STUB
            if(metadata==null)throw new InvalidDataException("This installer template is incomplete. Use Create Installer to build a release first.");
#endif
            loaded=true;
        }
    }
    public static void CopyPayload(Stream output) {
        Load();
        if(metadata==null) {
            using(var input=System.Reflection.Assembly.GetExecutingAssembly().GetManifestResourceStream("Payload")) {
                if(input==null)throw new InvalidDataException("The installer is incomplete. Obtain a fresh installer.");
                input.CopyTo(output);
            }
            return;
        }
        using(var input=File.OpenRead(System.Reflection.Assembly.GetExecutingAssembly().Location)) {
            input.Position=offset;long left=length;byte[] buffer=new byte[65536];
            while(left>0) {
                int count=input.Read(buffer,0,(int)Math.Min(buffer.Length,left));
                if(count==0)throw new EndOfStreamException("The installer package is incomplete.");
                output.Write(buffer,0,count);left-=count;
            }
        }
    }
}
}
