using System.ComponentModel;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Xml;
using System.Xml.Linq;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>Allowlisted local SVG vector icons; refuse active/external SVG content.</summary>
[McpServerToolType]
public static class WordVectorIconTools
{
    private static string? SafeSvg(string? input)
    {
        if(string.IsNullOrWhiteSpace(input)||
            !Path.IsPathFullyQualified(input)||
            input.StartsWith(@"\\",StringComparison.Ordinal)||
            !string.Equals(Path.GetExtension(input),".svg",StringComparison.OrdinalIgnoreCase))
            return null;
        try
        {
            string path=Path.GetFullPath(input);
            var file=new FileInfo(path);
            if(!file.Exists||file.Length is <=0 or >100_000||
                (file.Attributes & FileAttributes.ReparsePoint)!=0)return null;
            if((new DirectoryInfo(Path.GetDirectoryName(path)!).Attributes &
                FileAttributes.ReparsePoint)!=0)return null;
            string? cfg=Environment.GetEnvironmentVariable("MSMCP_ALLOWED_ICONS");
            if(cfg is null||!cfg.Split('|',StringSplitOptions.RemoveEmptyEntries)
                .Any(s=>Path.IsPathFullyQualified(s.Trim()) &&
                    string.Equals(Path.GetFullPath(s.Trim()),path,
                        StringComparison.OrdinalIgnoreCase)))return null;
            using var fs=File.OpenRead(path);
            using var reader=XmlReader.Create(fs,new XmlReaderSettings{
                DtdProcessing=DtdProcessing.Prohibit,
                XmlResolver=null,
                MaxCharactersInDocument=100_000,
                IgnoreComments=true});
            var xml=XDocument.Load(reader);
            if(xml.Root?.Name.LocalName!="svg" ||
                xml.Root.Name.NamespaceName!="http://www.w3.org/2000/svg")
                return null;
            var denied=new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {"script","foreignObject","image","a","use","animate","set","style","iframe"};
            foreach(var e in xml.DescendantsAndSelfSafe())
            {
                if(denied.Contains(e.Name.LocalName))return null;
                foreach(var a in e.Attributes())
                {
                    string n=a.Name.LocalName;
                    string value=a.Value;
                    if(n is "href" or "src" or "onload" or "onclick" ||
                        n.StartsWith("on",StringComparison.OrdinalIgnoreCase) ||
                        value.Contains("url(",StringComparison.OrdinalIgnoreCase) ||
                        value.Contains("javascript:",StringComparison.OrdinalIgnoreCase) ||
                        value.Contains("data:",StringComparison.OrdinalIgnoreCase) ||
                        value.Contains("http:",StringComparison.OrdinalIgnoreCase) ||
                        value.Contains("https:",StringComparison.OrdinalIgnoreCase) ||
                        value.Contains("file:",StringComparison.OrdinalIgnoreCase))
                        return null;
                }
            }
            return path;
        }
        catch{return null;}
    }

    [McpServerTool, Description(
        "Insert one tightly sanitized and explicitly allowlisted LOCAL SVG icon " +
        "as an embedded inline vector image. No scripts, foreign objects, external " +
        "references, network paths or automatic saving. May be unsupported in old Word.")]
    public static string WordInsertSanitizedSvgIcon(int documentIndex,string expectedDocumentName,
        int position,string expectedLeftText,string expectedRightText,
        int expectedInlineShapeCount,string svgPath)=>
        WordContext.Write(documentIndex,expectedDocumentName,(ct,d)=>
        {
            string? path=SafeSvg(svgPath);
            if(path is null||position<0||expectedInlineShapeCount is <0 or >5000 ||
                expectedLeftText is null||expectedRightText is null||
                expectedLeftText.Length>80||expectedRightText.Length>80||
                expectedLeftText.IndexOfAny(new[]{'\r','\n','\a'})>=0||
                expectedRightText.IndexOfAny(new[]{'\r','\n','\a'})>=0)
                return WordContext.Error("invalid_svg","Use a sanitized, explicitly allowlisted local SVG and exact text anchors.");
            object? body=null,range=null,added=null;
            try
            {
                body=d.Content;
                if(position<expectedLeftText.Length||
                    position+expectedRightText.Length>=(int)((dynamic)body).End)
                    return WordContext.Error("invalid_range","Icon position outside document body.");
                range=d.Range(position,position);
                dynamic r=range;
                string hash=Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path)));
                bool Matches()
                {
                    object? left=null,right=null;
                    try
                    {
                        left=d.Range(position-expectedLeftText.Length,position);
                        right=d.Range(position,position+expectedRightText.Length);
                        return (int)d.InlineShapes.Count==expectedInlineShapeCount &&
                            (int)r.Start==position&&(int)r.End==position &&
                            (string)((dynamic)left).Text==expectedLeftText &&
                            (string)((dynamic)right).Text==expectedRightText &&
                            SafeSvg(path)==path &&
                            Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path)))==hash;
                    }
                    catch{return false;}
                    finally{OfficeCom.Release(right);OfficeCom.Release(left);}
                }
                if(!Matches())return WordContext.Error("edit_conflict","SVG/icon target or bytes changed.");
                string docPath=(string)d.FullName;
                if(!WordContext.Approve("Insert Word SVG vector icon",
                    expectedDocumentName+" at "+position,"No new inline picture",
                    "Embedded sanitized SVG: "+path))
                    return WordContext.Error("cancelled","User declined icon.");
                ct.ThrowIfCancellationRequested();
                if(!WordContext.IsWritableTarget(d,expectedDocumentName,docPath)||!Matches())
                    return WordContext.Error("scope_changed","Document/icon file changed during approval.");
                try
                {
                    added=d.InlineShapes.AddPicture(FileName:path,
                        LinkToFile:false,SaveWithDocument:true,Range:range);
                    return JsonSerializer.Serialize(new{
                        status=(int)d.InlineShapes.Count==expectedInlineShapeCount+1?
                            "created_unverified":"verification_failed",
                        saved=false,note="Inspect vector rendering; old Word versions may not support SVG."});
                }
                catch{return WordContext.Error("partial_failure","SVG insertion failed or partially changed the document.");}
            }
            finally{OfficeCom.Release(added);OfficeCom.Release(range);OfficeCom.Release(body);}
        });
}

internal static class XmlTreeHelpers
{
    internal static IEnumerable<XElement> DescendantsAndSelfSafe(this XDocument document) =>
        document.Root is null?Enumerable.Empty<XElement>():document.Root.DescendantsAndSelf();
}
