using System.ComponentModel;
using System.Security.Cryptography;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Trust-boundary for document templates: .dotx only, exact paths only,
/// no macro-enabled templates, no network paths or implicit saving.
/// </summary>
[McpServerToolType]
public static class WordAttachedTemplateTools
{
    private static string Json(object x)=>JsonSerializer.Serialize(x);
    private static string? ApprovedTemplate(string? path)
    {
        if(string.IsNullOrWhiteSpace(path)||
            !Path.IsPathFullyQualified(path)||
            path.StartsWith(@"\\",StringComparison.Ordinal)||
            !string.Equals(Path.GetExtension(path),".dotx",StringComparison.OrdinalIgnoreCase))
            return null;
        try
        {
            string full=Path.GetFullPath(path);
            if(!File.Exists(full))return null;
            var info=new FileInfo(full);
            if(info.Length is <=0 or >10_000_000 ||
                (info.Attributes & FileAttributes.ReparsePoint)!=0)
                return null;
            string? folder=Path.GetDirectoryName(full);
            if(string.IsNullOrWhiteSpace(folder)||
                (new DirectoryInfo(folder).Attributes & FileAttributes.ReparsePoint)!=0)
                return null;
            string? cfg=Environment.GetEnvironmentVariable("MSMCP_ALLOWED_TEMPLATES");
            if(string.IsNullOrWhiteSpace(cfg))return null;
            return cfg.Split('|',StringSplitOptions.RemoveEmptyEntries)
                .Select(x=>x.Trim()).Any(x=>
                    Path.IsPathFullyQualified(x)&&
                    string.Equals(Path.GetFullPath(x),full,
                        StringComparison.OrdinalIgnoreCase))?full:null;
        }
        catch{return null;}
    }

    [McpServerTool, Description(
        "Read the filename/path of the Word template currently attached " +
        "to the open allowlisted DOCX. This may contain a private local path.")]
    public static string WordInspectAttachedTemplate(int documentIndex,string expectedDocumentName)=>
        WordContext.Read(documentIndex,expectedDocumentName,d=>
        {
            object? t=null;
            try
            {
                t=d.AttachedTemplate;
                dynamic template=t;
                return Json(new{
                    name=WordContext.Short(Convert.ToString(template.Name),160),
                    fullPath=WordContext.Short(Convert.ToString(template.FullName),500),
                    updateStylesOnOpen=(bool)d.UpdateStylesOnOpen,
                    note="This is inspection only; no template was opened, edited or attached."});
            }
            finally{OfficeCom.Release(t);}
        });

    [McpServerTool, Description(
        "List names only of up to 30 Word AutoText entries in the document's " +
        "already-attached template. Does not insert or expose entry contents.")]
    public static string WordListAttachedTemplateAutoText(int documentIndex,string expectedDocumentName,
        int startIndex=1,int maxItems=20)=>
        WordContext.Read(documentIndex,expectedDocumentName,d=>
        {
            if(startIndex is <1 or >10000 || maxItems is <1 or >30)
                return WordContext.Error("invalid_page","Use startIndex >=1 and maxItems 1–30.");
            object? t=null,entries=null;
            try
            {
                t=d.AttachedTemplate;
                entries=((dynamic)t).AutoTextEntries;
                dynamic all=entries;
                int n=(int)all.Count;
                var names=new List<object>();
                for(int i=startIndex;i<=Math.Min(n,startIndex+maxItems-1);i++)
                {
                    object? entry=null;
                    try
                    {
                        entry=all.Item(i);
                        names.Add(new{index=i,name=WordContext.Short((string)((dynamic)entry).Name,160)});
                    }
                    finally{OfficeCom.Release(entry);}
                }
                return Json(new{count=n,entries=names,
                    note="AutoText names may be private. The entry bodies were not read."});
            }
            finally{OfficeCom.Release(entries);OfficeCom.Release(t);}
        });

    [McpServerTool, Description(
        "Attach a local macro-free .dotx Word template to an allowlisted open DOCX, " +
        "requiring explicit MSMCP_ALLOWED_TEMPLATES path, full file hash check, " +
        "expected prior template path, native confirmation and no network paths. " +
        "Does not automatically update all styles or save.")]
    public static string WordAttachLocalDotx(int documentIndex,string expectedDocumentName,
        string expectedAttachedTemplatePath,string newTemplatePath)=>
        WordContext.Write(documentIndex,expectedDocumentName,(ct,d)=>
        {
            if(string.IsNullOrWhiteSpace(expectedAttachedTemplatePath)||
                expectedAttachedTemplatePath.Length>500 ||
                ApprovedTemplate(newTemplatePath) is not string approved)
                return WordContext.Error("template_not_allowed",
                    "Use an exact local .dotx under MSMCP_ALLOWED_TEMPLATES; .dotm/macros/network paths are forbidden.");
            object? beforeTemplate=null,afterTemplate=null;
            try
            {
                beforeTemplate=d.AttachedTemplate;
                string previous=(string)((dynamic)beforeTemplate).FullName;
                if(!string.Equals(previous,expectedAttachedTemplatePath,StringComparison.OrdinalIgnoreCase))
                    return WordContext.Error("edit_conflict","Current attached template differs.");
                string hash=Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(approved)));
                bool Matches()
                {
                    object? current=null;
                    try
                    {
                        current=d.AttachedTemplate;
                        return string.Equals((string)((dynamic)current).FullName,previous,
                            StringComparison.OrdinalIgnoreCase)&&
                            ApprovedTemplate(approved)==approved &&
                            Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(approved)))==hash;
                    }
                    catch{return false;}
                    finally{OfficeCom.Release(current);}
                }
                string path=(string)d.FullName;
                if(!WordContext.Approve("Attach a macro-free Word template",
                    path,previous,"Attach exact .dotx: "+approved+
                        " (style appearance and AutoText availability may change)"))
                    return WordContext.Error("cancelled","User declined template attachment.");
                ct.ThrowIfCancellationRequested();
                if(!WordContext.IsWritableTarget(d,expectedDocumentName,path)||!Matches())
                    return WordContext.Error("scope_changed","Document or allowlisted template bytes changed.");
                try
                {
                    d.AttachedTemplate=approved;
                    afterTemplate=d.AttachedTemplate;
                    string observed=(string)((dynamic)afterTemplate).FullName;
                    return Json(new{status=string.Equals(observed,approved,
                        StringComparison.OrdinalIgnoreCase)?"applied":"verification_failed",
                        templatePath=WordContext.Short(observed,500),saved=false,
                        note="Inspect Word styles; template attach does not automatically save DOCX."});
                }
                catch{return WordContext.Error("partial_failure",
                    "Word may have changed the attached template. Inspect Word and the template before retrying.");}
            }
            finally{OfficeCom.Release(afterTemplate);OfficeCom.Release(beforeTemplate);}
        });
}
