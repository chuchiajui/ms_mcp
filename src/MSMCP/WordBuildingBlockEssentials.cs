using System.ComponentModel;
using System.Security.Cryptography;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>Attach-only safe .dotx Building Blocks. Existing global Normal.dotm
/// and templates not in the explicit exact allowlist cannot be inserted.</summary>
[McpServerToolType]
public static class WordBuildingBlockEssentials
{
    private static string Json(object x)=>JsonSerializer.Serialize(x);

    private static string? AllowedDotx(string? input)
    {
        if(string.IsNullOrWhiteSpace(input)||!Path.IsPathFullyQualified(input)||
            input.StartsWith(@"\\",StringComparison.Ordinal)||
            !string.Equals(Path.GetExtension(input),".dotx",StringComparison.OrdinalIgnoreCase))
            return null;
        try
        {
            string full=Path.GetFullPath(input);
            var f=new FileInfo(full);
            if(!f.Exists||f.Length is <=0 or >10_000_000 ||
                (f.Attributes & FileAttributes.ReparsePoint)!=0)
                return null;
            string allow=Environment.GetEnvironmentVariable("MSMCP_ALLOWED_TEMPLATES")??"";
            return allow.Split('|',StringSplitOptions.RemoveEmptyEntries).Any(s=>
                Path.IsPathFullyQualified(s.Trim()) &&
                string.Equals(Path.GetFullPath(s.Trim()),full,
                    StringComparison.OrdinalIgnoreCase)) ?full:null;
        }
        catch{return null;}
    }

    [McpServerTool, Description(
        "List names/types of up to 30 BuildingBlock entries in an attached " +
        "approved macro-free local DOTX. No text/body is inserted or exposed.")]
    public static string WordListAttachedBuildingBlocks(int documentIndex,
        string expectedDocumentName,int startIndex=1,int maxItems=20) =>
        WordContext.Read(documentIndex,expectedDocumentName,d=>
        {
            if(startIndex is <1 or >10000||maxItems is <1 or >30)
                return WordContext.Error("invalid_page","Use positive start index and 1–30 entries.");
            object? template=null,blocks=null;
            try
            {
                template=d.AttachedTemplate;
                string path=(string)((dynamic)template).FullName;
                if(AllowedDotx(path) is null)
                    return WordContext.Error("template_not_allowed","Attached template must be exactly allowed local .dotx.");
                blocks=((dynamic)template).BuildingBlockEntries;
                dynamic all=blocks;
                int count=(int)all.Count;var result=new List<object>();
                for(int i=startIndex;i<=Math.Min(count,startIndex+maxItems-1);i++)
                {
                    object? item=null;
                    try
                    {
                        item=all.Item(i);dynamic b=item;
                        result.Add(new{index=i,name=WordContext.Short(Convert.ToString(b.Name),140),
                            type=(int)b.Type});
                    }
                    finally{OfficeCom.Release(item);}
                }
                return Json(new{count,templatePath=path,items=result,
                    note="BuildingBlock content is private and may contain fields or embedded content."});
            }
            finally{OfficeCom.Release(blocks);OfficeCom.Release(template);}
        });

    [McpServerTool, Description(
        "Insert a named BuildingBlock from the CURRENT attached, allowlisted " +
        "macro-free DOTX into an exact collapsed Word body position. Requires " +
        "entry index/name, full template file hash and native confirmation.")]
    public static string WordInsertAttachedBuildingBlock(int documentIndex,
        string expectedDocumentName,int position,string expectedLeftText,
        string expectedRightText,int blockIndex,string expectedBlockName,
        string expectedTemplateSha256)=>
        WordContext.Write(documentIndex,expectedDocumentName,(ct,d)=>
        {
            if(Environment.GetEnvironmentVariable("MSMCP_ENABLE_BUILDING_BLOCKS")!="1"||
                position<0||expectedLeftText is null||expectedRightText is null||
                expectedLeftText.Length>80||expectedRightText.Length>80||
                expectedLeftText.IndexOfAny(new[]{'\r','\n','\a'})>=0||
                expectedRightText.IndexOfAny(new[]{'\r','\n','\a'})>=0||
                blockIndex is <1 or >10000||
                string.IsNullOrWhiteSpace(expectedBlockName)||
                expectedTemplateSha256 is not {Length:64} ||
                !expectedTemplateSha256.All(c=>c is >= '0' and <= '9' or >= 'A' and <= 'F'))
                return WordContext.Error("invalid_block","Building Blocks require exact approved template and local opt-in.");
            object? template=null,blocks=null,block=null,body=null,range=null,created=null;
            try
            {
                template=d.AttachedTemplate;
                string attached=(string)((dynamic)template).FullName;
                string? path=AllowedDotx(attached);
                if(path is null)return WordContext.Error("template_not_allowed","Attached .dotx not allowlisted.");
                blocks=((dynamic)template).BuildingBlockEntries;
                if(blockIndex>(int)((dynamic)blocks).Count)
                    return WordContext.Error("block_missing","BuildingBlock index missing.");
                block=((dynamic)blocks).Item(blockIndex);
                body=d.Content;
                if(position<expectedLeftText.Length||
                    position+expectedRightText.Length>=(int)((dynamic)body).End)
                    return WordContext.Error("invalid_range","Insertion offset must be in document body.");
                range=d.Range(position,position);
                dynamic r=range,b=block;
                bool Matches()
                {
                    object? a=null,c=null;
                    try
                    {
                        a=d.Range(position-expectedLeftText.Length,position);
                        c=d.Range(position,position+expectedRightText.Length);
                        return (int)r.Start==position&&(int)r.End==position &&
                            (string)b.Name==expectedBlockName &&
                            AllowedDotx(path)==path &&
                            Environment.GetEnvironmentVariable("MSMCP_ENABLE_BUILDING_BLOCKS")=="1" &&
                            Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path)))==expectedTemplateSha256 &&
                            (string)((dynamic)a).Text==expectedLeftText &&
                            (string)((dynamic)c).Text==expectedRightText;
                    }
                    catch{return false;}
                    finally{OfficeCom.Release(c);OfficeCom.Release(a);}
                }
                if(!Matches())return WordContext.Error("edit_conflict","BuildingBlock, template hash or text anchors changed.");
                string docPath=(string)d.FullName;
                if(!WordContext.Approve("Insert Word BuildingBlock",
                    expectedBlockName+" at "+position,
                    "Current approved template "+path,
                    "Insert pre-existing rich text/content; may affect layout and fields"))
                    return WordContext.Error("cancelled","User declined BuildingBlock.");
                ct.ThrowIfCancellationRequested();
                if(!WordContext.IsWritableTarget(d,expectedDocumentName,docPath)||!Matches())
                    return WordContext.Error("scope_changed","Document/template/entry changed.");
                try
                {
                    created=b.Insert(Where:range,RichText:true);
                    return Json(new{status="invoked_unverified",saved=false,
                        note="Check all inserted content, fields and formatting in Word before saving."});
                }
                catch{return WordContext.Error("partial_failure","BuildingBlock may have partially inserted. Inspect Word.");}
            }
            finally
            {
                OfficeCom.Release(created);OfficeCom.Release(range);OfficeCom.Release(body);
                OfficeCom.Release(block);OfficeCom.Release(blocks);OfficeCom.Release(template);
            }
        });
}
