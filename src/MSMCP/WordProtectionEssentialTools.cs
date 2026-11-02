using System.ComponentModel;
using System.Text.Json;
using System.Windows.Forms;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Local Word document protection only. Passwords are entered in native
/// masked Windows forms and never passed to MCP, returned or logged.
/// </summary>
[McpServerToolType]
public static class WordProtectionEssentialTools
{
    private static string Json(object x)=>JsonSerializer.Serialize(x);
    private static bool Enabled()=>WordContext.WriteEnabled() &&
        Environment.GetEnvironmentVariable("MSMCP_ENABLE_PROTECTION")=="1";

    private static string? PasswordDialog(bool requireConfirmation)
    {
        using var form=new Form
        {
            Text=requireConfirmation?"MSMCP – Set Word protection password":
                "MSMCP – Unlock Word document",
            Width=450,Height=requireConfirmation?235:195,
            StartPosition=FormStartPosition.CenterScreen,
            FormBorderStyle=FormBorderStyle.FixedDialog,
            MaximizeBox=false,MinimizeBox=false,
            ShowInTaskbar=true
        };
        var prompt=new Label{Text=requireConfirmation?
            "Enter a NEW password (8–128 characters). It will not be sent to the AI.":
            "Enter this document's EXISTING password. It will not be sent to the AI.",
            Left=15,Top=15,Width=405,Height=39};
        var primary=new TextBox{Left=15,Top=57,Width=400,
            UseSystemPasswordChar=true,MaxLength=128};
        form.Controls.Add(prompt);form.Controls.Add(primary);
        TextBox? confirm=null;
        int top=94;
        if(requireConfirmation)
        {
            confirm=new TextBox{Left=15,Top=94,Width=400,
                UseSystemPasswordChar=true,MaxLength=128};
            form.Controls.Add(confirm);
            top=135;
        }
        var ok=new Button{Text="Confirm",Left=220,Top=top,Width=88,DialogResult=DialogResult.OK};
        var cancel=new Button{Text="Cancel",Left=322,Top=top,Width=88,DialogResult=DialogResult.Cancel};
        form.Controls.Add(ok);form.Controls.Add(cancel);
        form.AcceptButton=ok;form.CancelButton=cancel;
        if(form.ShowDialog()!=DialogResult.OK)return null;
        string password=primary.Text;
        if(requireConfirmation &&
            (password.Length<8||password.Length>128||confirm!.Text!=password))
            return null;
        if(password.Length is <1 or >128)return null;
        return password;
    }

    [McpServerTool, Description(
        "Protect editable Word document for tracked revisions (0), comments (1), " +
        "forms (2) or reading (3). Password is entered ONLY in a local masked " +
        "Windows dialog, never MCP parameters; separate opt-in and approval.")]
    public static string WordEnforceLocalPasswordProtection(int documentIndex,
        string expectedDocumentName,int protectionType) =>
        WordContext.Write(documentIndex,expectedDocumentName,(ct,d)=>
        {
            if(!Enabled()||protectionType is <0 or >3)
                return WordContext.Error("protection_disabled",
                    "Set MSMCP_ENABLE_PROTECTION=1 and choose Word protection 0–3.");
            if((int)d.ProtectionType!=-1)
                return WordContext.Error("already_protected","Document is protected.");
            string path=(string)d.FullName;
            if(!WordContext.Approve("ENFORCE password-protected Word document",
                path,"Word ProtectionType = -1 (editable)",
                "Restriction Type "+protectionType+
                "; local password prompt; will restrict editing until unlocked"))
                return WordContext.Error("cancelled","User declined protection.");
            ct.ThrowIfCancellationRequested();
            if(!WordContext.IsWritableTarget(d,expectedDocumentName,path)||!Enabled()||
                (int)d.ProtectionType!=-1)
                return WordContext.Error("scope_changed","Document or protection permission changed.");
            string? password=PasswordDialog(true);
            if(password is null)
                return WordContext.Error("cancelled","Local masked password confirmation cancelled/mismatched.");
            ct.ThrowIfCancellationRequested();
            if(!WordContext.IsWritableTarget(d,expectedDocumentName,path)||!Enabled()||
                (int)d.ProtectionType!=-1)
                return WordContext.Error("scope_changed","Document state changed during password entry.");
            try
            {
                d.Protect(Type:protectionType,NoReset:true,Password:password,UseIRM:false);
                return Json(new {status=(int)d.ProtectionType==protectionType?
                    "applied":"verification_failed",protectionType,saved=false,
                    note="Password stays on this Windows desktop; losing it may prevent editing. Save manually."});
            }
            catch
            {
                return WordContext.Error("partial_failure",
                    "Word may have protected the document. Inspect Word before retrying.");
            }
            finally {password=null;}
        });

    [McpServerTool, Description(
        "Remove protection from an exactly allowlisted Word DOCX using a local " +
        "masked password dialog; password is NEVER sent to MCP or returned. " +
        "Requires separate protection opt-in, old protection type and approval.")]
    public static string WordRemoveLocalPasswordProtection(int documentIndex,
        string expectedDocumentName,int expectedProtectionType) =>
        WordContext.Read(documentIndex,expectedDocumentName,d=>
        {
            if(!Enabled()||expectedProtectionType is <0 or >3)
                return WordContext.Error("protection_disabled",
                    "Set MSMCP_ENABLE_WRITES=1 and MSMCP_ENABLE_PROTECTION=1.");
            string path=(string)d.FullName;
            bool Matches()
            {
                try
                {
                    return Enabled() &&
                        (int)d.ProtectionType==expectedProtectionType &&
                        string.Equals((string)d.Name,expectedDocumentName,StringComparison.Ordinal) &&
                        string.Equals((string)d.FullName,path,StringComparison.OrdinalIgnoreCase) &&
                        DocumentAccessPolicy.IsAllowed(path) &&
                        string.Equals(Path.GetExtension(path),".docx",StringComparison.OrdinalIgnoreCase) &&
                        !(bool)d.ReadOnly;
                }
                catch{return false;}
            }
            if(!Matches())
                return WordContext.Error("edit_conflict",
                    "Protection state, document identity or file writeability differs.");
            if(!WordContext.Approve("REMOVE Word edit restriction",
                path,"Word ProtectionType "+expectedProtectionType,
                "Unlock document after entering existing password locally"))
                return WordContext.Error("cancelled","User declined unlocking.");
            string? password=PasswordDialog(false);
            if(password is null)return WordContext.Error("cancelled","Password prompt cancelled.");
            if(!Matches())return WordContext.Error("scope_changed","Protection or allowlist changed.");
            try
            {
                d.Unprotect(Password:password);
                return Json(new{status=(int)d.ProtectionType==-1?"applied":"verification_failed",
                    saved=false,note="Document is editable but not automatically saved."});
            }
            catch
            {
                return WordContext.Error("unprotect_failed",
                    "Word rejected the password or unprotect operation. No password is retained.");
            }
            finally{password=null;}
        });
}
