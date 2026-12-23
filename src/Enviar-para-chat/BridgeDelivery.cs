using System;
using System.IO;

namespace Lib195Chat2 {
 internal static class BridgeDelivery {
  internal const string Plugin = "outlook-msg@lib195-local";
  // The web client has no codex:// protocol. Leave choosing the chat and attaching the MSG to the user.
  internal static ChatDeliveryResult ExportToWeb(string root,Action<string,int> save,Action<string> copy,Action<string> open){
   if(copy==null||open==null)throw new ArgumentNullException("adapter");
   var result=ExportAndOpen(root,save,delegate(string ignored){});
   try { copy(result.Path); }
   catch {result.Warning="Não foi possível copiar o ficheiro. Anexe o MSG guardado manualmente.";return result;}
   try { open("https://chatgpt.com/"); }
   catch {result.Warning="O ficheiro foi copiado. Abra o ChatGPT e cole com Ctrl+V.";}
   return result;
  }
  internal static string DraftUri(string exportId) {
   Guid id;
   if(exportId==null||exportId.Length!=32||!Guid.TryParseExact(exportId,"N",out id))throw new ArgumentException("Identificador de exportação inválido.");
   // Documented MCP App global-entrypoint link. No prompt, clipboard or UI automation.
   return "codex://plugins/"+Plugin+"/app/open_msg_bridge?path="+Uri.EscapeDataString("/msg/"+id.ToString("N"));
  }
  internal static ChatDeliveryResult ExportAndOpen(string root,Action<string,int> save,Action<string> open) {
   if(save==null||open==null)throw new ArgumentNullException("adapter");
   if(String.IsNullOrWhiteSpace(root)||!Path.IsPathRooted(root))throw new ArgumentException("A pasta de staging deve ser absoluta.");
   string id=Guid.NewGuid().ToString("N"),directory=Path.Combine(Path.GetFullPath(root),id);
   Directory.CreateDirectory(directory);
   string partial=Path.Combine(directory,"email.partial.msg"),final=Path.Combine(directory,"email.msg");
   try {
    save(partial,9);
    using(var file=File.OpenRead(partial)) {
     if(file.Length<512||file.Length>20L*1024*1024)throw new IOException("O MSG está incompleto ou excede o limite de 20 MiB da ponte.");
     foreach(byte b in new byte[]{208,207,17,224,161,177,26,225})if(file.ReadByte()!=b)throw new IOException("O ficheiro exportado não tem o formato MSG esperado.");
    }
    File.Move(partial,final);
   }catch{try{if(File.Exists(partial))File.Delete(partial);if(Directory.GetFileSystemEntries(directory).Length==0)Directory.Delete(directory);}catch{}throw;}
   try{open(DraftUri(id));}
   catch{return new ChatDeliveryResult{Path=final,Warning="O MSG foi preservado, mas não foi possível abrir a ponte no Codex. Nenhum anexo ou rascunho foi confirmado."};}
   return new ChatDeliveryResult{Path=final,Warning=""};
  }
 }
}
