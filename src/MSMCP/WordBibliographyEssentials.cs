using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Cite existing Office bibliography sources by safe source tags. Do not
/// change Application-level bibliography stores or XML source definitions.
/// </summary>
[McpServerToolType]
public static class WordBibliographyEssentials
{
    private static string Json(object x)=>JsonSerializer.Serialize(x);

    [McpServerTool, Description(
        "List up to 30 tags and titles of the already-configured Word bibliography " +
        "sources. Read-only, application-wide sources may contain personal data.")]
    public static string WordListBibliographySources(int documentIndex,
        string expectedDocumentName,int startIndex=1,int maxItems=20) =>
        WordContext.Read(documentIndex,expectedDocumentName,d =>
        {
            if(startIndex is <1 or >10000||maxItems is <1 or >30)
                return WordContext.Error("invalid_page","Use positive index and 1–30 items.");
            object? app=null,bib=null,sources=null;
            try
            {
                app=d.Application;
                bib=((dynamic)app).Bibliography;
                sources=((dynamic)bib).Sources;
                dynamic all=sources;
                int count=(int)all.Count;
                var result=new List<object>();
                for(int i=startIndex;i<=Math.Min(count,startIndex+maxItems-1);i++)
                {
                    object? src=null;
                    try
                    {
                        src=all.Item(i);
                        dynamic item=src;
                        result.Add(new{index=i,
                            tag=WordContext.Short(Convert.ToString(item.Tag),100),
                            title=WordContext.Short(Convert.ToString(item.Title),150)});
                    }
                    catch { /* Word may expose invalid/unreadable source entries. */ }
                    finally{OfficeCom.Release(src);}
                }
                return Json(new{total=count,sources=result,
                    note="These entries are Word application-wide and may contain private bibliography metadata."});
            }
            finally{OfficeCom.Release(sources);OfficeCom.Release(bib);OfficeCom.Release(app);}
        });

    [McpServerTool, Description(
        "Insert a native Word CITATION field referencing an existing bibliography " +
        "source by exact safe source tag. Uses collapsed body position and exact " +
        "surrounding text, no source creation or arbitrary field code.")]
    public static string WordInsertExistingBibliographyCitation(
        int documentIndex,string expectedDocumentName,int position,
        string expectedLeftText,string expectedRightText,
        int sourceIndex,string expectedSourceTag,int expectedFieldsCount) =>
        WordContext.Write(documentIndex,expectedDocumentName,(ct,d)=>
        {
            if(position<0||expectedLeftText is null||expectedRightText is null ||
                expectedLeftText.Length>80||expectedRightText.Length>80 ||
                expectedLeftText.IndexOfAny(new[]{'\r','\n','\a','\0'})>=0 ||
                expectedRightText.IndexOfAny(new[]{'\r','\n','\a','\0'})>=0 ||
                sourceIndex is <1 or >10000 ||
                string.IsNullOrWhiteSpace(expectedSourceTag)||
                expectedSourceTag.Length>70 ||
                !expectedSourceTag.All(c=>char.IsAsciiLetterOrDigit(c)||c is '-' or '_') ||
                expectedFieldsCount is <0 or >100000)
                return WordContext.Error("invalid_citation","Use an existing alphanumeric source tag and exact insertion anchors.");
            object? app=null,bib=null,sources=null,source=null,body=null,range=null,created=null;
            try
            {
                app=d.Application;bib=((dynamic)app).Bibliography;
                sources=((dynamic)bib).Sources;
                if(sourceIndex>(int)((dynamic)sources).Count)
                    return WordContext.Error("source_missing","Bibliography source index missing.");
                source=((dynamic)sources).Item(sourceIndex);
                body=d.Content;
                if(position<expectedLeftText.Length||
                    position+expectedRightText.Length>=(int)((dynamic)body).End)
                    return WordContext.Error("invalid_range","Citation position outside Word body.");
                range=d.Range(position,position);
                dynamic r=range;
                bool Matches()
                {
                    object? a=null,b=null;
                    try
                    {
                        a=d.Range(position-expectedLeftText.Length,position);
                        b=d.Range(position,position+expectedRightText.Length);
                        return Convert.ToString(((dynamic)source).Tag)==expectedSourceTag &&
                            (int)d.Fields.Count==expectedFieldsCount &&
                            (int)r.Start==position&&(int)r.End==position &&
                            (int)r.Tables.Count==0 &&
                            (string)((dynamic)a).Text==expectedLeftText &&
                            (string)((dynamic)b).Text==expectedRightText;
                    }
                    catch{return false;}
                    finally{OfficeCom.Release(b);OfficeCom.Release(a);}
                }
                if(!Matches())return WordContext.Error("edit_conflict","Citation source or insertion context changed.");
                string path=(string)d.FullName;
                if(!WordContext.Approve("Insert Word bibliography citation",
                    "offset "+position+"; source "+expectedSourceTag,
                    "No new citation field",
                    "Word CITATION "+expectedSourceTag+" field, no bibliography store edit"))
                    return WordContext.Error("cancelled","User declined citation.");
                ct.ThrowIfCancellationRequested();
                if(!WordContext.IsWritableTarget(d,expectedDocumentName,path)||!Matches())
                    return WordContext.Error("scope_changed","Citation source or document changed.");
                try
                {
                    // wdFieldEmpty = -1; bounded safe text is not arbitrary agent-generated field code.
                    created=d.Fields.Add(Range:range,Type:-1,
                        Text:"CITATION "+expectedSourceTag,PreserveFormatting:true);
                    return Json(new{status=(int)d.Fields.Count>expectedFieldsCount?
                        "applied":"invoked_unverified",saved=false,
                        note="Inspect citation style and Word bibliography source resolution."});
                }
                catch{return WordContext.Error("partial_failure","Citation field may have been inserted; inspect fields.");}
            }
            finally
            {
                OfficeCom.Release(created);OfficeCom.Release(range);OfficeCom.Release(body);
                OfficeCom.Release(source);OfficeCom.Release(sources);OfficeCom.Release(bib);OfficeCom.Release(app);
            }
        });
}
