// Source-built installer: payload is a named PE resource, never an appended executable overlay.
using System;
using System.IO;
namespace TorahPublishingSetup {
public static class PackageInfo {
    public static string Version {get {return BuildInfo.Version;}}
    public static string Hash {get {return BuildInfo.Hash;}}
    public static void CopyPayload(Stream output) {
        using(var input=System.Reflection.Assembly.GetExecutingAssembly().GetManifestResourceStream("Payload")) {
            if(input==null)throw new InvalidDataException("The installer is incomplete. Obtain a fresh installer.");
            input.CopyTo(output);
        }
    }
}
}
