using System;using System.IO;using System.Collections.Generic;
namespace Lib195Chat2 {
 public static class BridgeDeliveryTests {
  static int checks;
  static void Check(bool value){checks++;if(!value)throw new Exception("Check "+checks);}
  public static int Main(string[] args){
   string root=Path.GetFullPath(args[0]);Directory.CreateDirectory(root);
   var events=new List<string>();string opened=null;
   Action<string,int> save=delegate(string p,int format){Check(format==9);events.Add("save");byte[] b=new byte[512];Array.Copy(new byte[]{208,207,17,224,161,177,26,225},b,8);File.WriteAllBytes(p,b);};
   var result=BridgeDelivery.ExportAndOpen(root,save,delegate(string uri){events.Add("open");opened=uri;});
   Check(File.Exists(result.Path));Check(result.Warning=="");Check(String.Join(",",events.ToArray())=="save,open");
   string id=new DirectoryInfo(Path.GetDirectoryName(result.Path)).Name;
   Check(opened=="codex://plugins/outlook-msg@lib195-local/app/open_msg_bridge?path="+Uri.EscapeDataString("/msg/"+id));
   Check(!opened.Contains("prompt=")&&!opened.Contains(root));
   bool invalid=false;try{BridgeDelivery.DraftUri("../file");}catch(ArgumentException){invalid=true;}Check(invalid);
   var failedOpen=BridgeDelivery.ExportAndOpen(root,save,delegate{throw new IOException();});Check(File.Exists(failedOpen.Path)&&failedOpen.Warning!="");
   int calls=0;bool rejected=false;try{BridgeDelivery.ExportAndOpen(root,delegate(string p,int f){File.WriteAllText(p,"bad");},delegate{calls++;});}catch(IOException){rejected=true;}Check(rejected&&calls==0);
   Console.WriteLine("PASS: "+checks+" bridge-delivery checks; no Outlook, clipboard, windows or chats accessed.");return 0;
  }
 }
}
