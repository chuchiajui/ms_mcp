using System.ComponentModel;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Xml;
using System.Xml.Linq;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Document-scoped Custom XML parts only. No external entity resolution,
/// global bibliography changes, or arbitrary XPath expression evaluation.
/// </summary>
[McpServerToolType]
public static class WordCustomXmlEssentials
{
    private static string Json(object x)=>JsonSerializer.Serialize(x);
    private static string Sha(string x)=>
        Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(x)));

    private static bool SafeXml(string? xml)
    {
        if(string.IsNullOrWhiteSpace(xml)||xml.Length>5000)return false;
        try
        {
            using var sr=new StringReader(xml);
            using var reader=XmlReader.Create(sr,new XmlReaderSettings
            {
                DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null,
                MaxCharactersInDocument=5000
            });
            var root=XDocument.Load(reader).Root;
            if(root is null || root.Descendants().Count()>100 ||
                root.Name.NamespaceName!="")
                return false;
            foreach(var e in root.DescendantsAndSelf())
            {
                if(e.Name.NamespaceName!="" ||
                    e.Name.LocalName.Length>50 ||
                    e.Attributes().Any(a=>a.IsNamespaceDeclaration || a.Name.LocalName.StartsWith("on")))
                    return false;
            }
            return true;
        }
        catch{return false;}
    }

    [McpServerTool, Description("List document-scoped Custom XML part IDs and counts (no XML contents). Read-only.")]
    public static string WordListDocumentCustomXmlParts(int documentIndex,string expectedDocumentName,
        int startIndex=1,int maxItems=20)=>
        WordContext.Read(documentIndex,expectedDocumentName,d=>
        {
            if(startIndex is <1 or >10000||maxItems is <1 or >30)
                return WordContext.Error("invalid_page","Use 1-based start index and 1–30 results.");
            object? parts=null;
            try
            {
                parts=d.CustomXMLParts;
                dynamic all=parts;
                int count=(int)all.Count;
                var items=new List<object>();
                for(int i=startIndex;i<=Math.Min(count,startIndex+maxItems-1);i++)
                {
                    object? part=null;
                    try
                    {
                        part=all.Item(i);
                        dynamic p=part;
                        string xml=(string)p.XML;
                        items.Add(new{index=i,id=WordContext.Short(Convert.ToString(p.Id),100),
                            xmlSha256=Sha(xml),length=xml.Length});
                    }
                    finally{OfficeCom.Release(part);}
                }
                return Json(new{count,items,
                    note="SHA-256 prevents accidental stale mapping; complete Custom XML data was not exposed."});
            }
            finally{OfficeCom.Release(parts);}
        });

    [McpServerTool, Description(
        "Add a bounded, DTD-free and namespace-free Custom XML part to the " +
        "current DOCX. Requires extra MSMCP_ENABLE_CUSTOM_XML=1, old parts count, " +
        "native approval. No external entities or document auto-save.")]
    public static string WordAddDocumentCustomXmlPart(int documentIndex,string expectedDocumentName,
        string xml,int expectedPartCount)=>
        WordContext.Write(documentIndex,expectedDocumentName,(ct,d)=>
        {
            if(Environment.GetEnvironmentVariable("MSMCP_ENABLE_CUSTOM_XML")!="1"||
                !SafeXml(xml)||expectedPartCount is <0 or >1000)
                return WordContext.Error("invalid_custom_xml",
                    "Allowlisted DOCX, opt-in, simple XML <=5000 chars, no DTD/namespaces required.");
            object? parts=null,created=null;
            try
            {
                parts=d.CustomXMLParts;
                dynamic collection=parts;
                bool Matches()=>(int)collection.Count==expectedPartCount &&
                    Environment.GetEnvironmentVariable("MSMCP_ENABLE_CUSTOM_XML")=="1";
                if(!Matches())return WordContext.Error("edit_conflict","Custom XML parts count changed.");
                string path=(string)d.FullName,hash=Sha(xml);
                if(!WordContext.Approve("ADD document Custom XML part",
                    expectedDocumentName,expectedPartCount+" existing XML parts",
                    "New XML SHA-256 "+hash+" ("+xml.Length+" characters)"))
                    return WordContext.Error("cancelled","User declined custom XML.");
                ct.ThrowIfCancellationRequested();
                if(!WordContext.IsWritableTarget(d,expectedDocumentName,path)||!Matches())
                    return WordContext.Error("scope_changed","Document or XML permission changed.");
                try
                {
                    created=collection.Add(xml);
                    return Json(new{status=(int)collection.Count==expectedPartCount+1?
                        "applied":"verification_failed",
                        partIndex=(int)collection.Count,
                        partId=WordContext.Short(Convert.ToString(((dynamic)created).Id),100),
                        saved=false,
                        note="Inspect document custom XML and relationships; part remains in unsaved DOCX."});
                }
                catch{return WordContext.Error("partial_failure",
                    "Custom XML part may have been inserted; inspect parts before retrying.");}
            }
            finally{OfficeCom.Release(created);OfficeCom.Release(parts);}
        });

    [McpServerTool, Description(
        "Bind an UNMAPPED, unlocked Word content control to an existing safe " +
        "Custom XML part using a simple absolute child-element XPath. Requires " +
        "exact control ID, part ID/hash and native permission. No arbitrary XPath.")]
    public static string WordBindControlToCustomXmlPart(int documentIndex,string expectedDocumentName,
        int controlIndex,string expectedControlId,int partIndex,string expectedPartId,
        string expectedPartSha256,string elementPath)=>
        WordContext.Write(documentIndex,expectedDocumentName,(ct,d)=>
        {
            if(Environment.GetEnvironmentVariable("MSMCP_ENABLE_CUSTOM_XML")!="1" ||
                controlIndex is <1 or >5000||
                controlIndex>(int)d.ContentControls.Count ||
                partIndex is <1 or >1000||partIndex>(int)d.CustomXMLParts.Count ||
                string.IsNullOrWhiteSpace(expectedControlId)||
                string.IsNullOrWhiteSpace(expectedPartId)||
                expectedPartSha256 is not {Length:64} ||
                !expectedPartSha256.All(c=>c is >= '0' and <= '9' or >= 'A' and <= 'F')||
                string.IsNullOrWhiteSpace(elementPath)||
                elementPath.Length>150||
                !System.Text.RegularExpressions.Regex.IsMatch(
                    elementPath,@"^/[A-Za-z_][A-Za-z0-9_]*(?:/[A-Za-z_][A-Za-z0-9_]*){0,8}$"))
                return WordContext.Error("invalid_xml_mapping","Only simple absolute element paths are supported.");
            object? control=null,part=null,mapping=null;
            try
            {
                control=d.ContentControls.Item(controlIndex);
                part=d.CustomXMLParts.Item(partIndex);
                dynamic c=control,p=part;
                mapping=c.XMLMapping;
                bool Matches()
                {
                    try
                    {
                        return Convert.ToString(c.ID)==expectedControlId &&
                            Convert.ToString(p.Id)==expectedPartId &&
                            Sha((string)p.XML)==expectedPartSha256 &&
                            !(bool)((dynamic)mapping).IsMapped &&
                            !(bool)c.LockContents&&!(bool)c.LockContentControl &&
                            Environment.GetEnvironmentVariable("MSMCP_ENABLE_CUSTOM_XML")=="1";
                    }
                    catch{return false;}
                }
                if(!Matches())return WordContext.Error("edit_conflict","Control or XML part identity changed.");
                string path=(string)d.FullName;
                if(!WordContext.Approve("Bind Word control to Custom XML",
                    expectedControlId+" → "+elementPath,
                    "Currently unmapped control",
                    "Part "+expectedPartId+" SHA-256 "+expectedPartSha256[..16]))
                    return WordContext.Error("cancelled","User declined XML binding.");
                ct.ThrowIfCancellationRequested();
                if(!WordContext.IsWritableTarget(d,expectedDocumentName,path)||!Matches())
                    return WordContext.Error("scope_changed","Document, control or XML changed.");
                try
                {
                    bool applied=(bool)((dynamic)mapping).SetMapping(elementPath,"",part);
                    return Json(new{status=applied&&(bool)((dynamic)mapping).IsMapped?
                        "applied":"verification_failed",
                        saved=false,
                        note="Inspect visible content control value and XML mapping in Word."});
                }
                catch{return WordContext.Error("partial_failure",
                    "Word may have changed mapping/visible text. Inspect XML and control.");}
            }
            finally{OfficeCom.Release(mapping);OfficeCom.Release(part);OfficeCom.Release(control);}
        });
}
