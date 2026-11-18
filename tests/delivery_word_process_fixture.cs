using System;using System.Threading;using System.Windows.Forms;
class WordProcessFixture {
 [STAThread] static void Main(string[] args) {
  if(args.Length==1 && args[0]=="visible") Application.Run(new Form{Text="TorahPublishing QA mock Word window"});
  else Thread.Sleep(60000);
 }
}
