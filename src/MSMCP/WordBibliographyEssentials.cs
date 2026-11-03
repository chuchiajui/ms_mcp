using System.ComponentModel;
using System.Text.Json;
using System.Xml.Linq;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Work with document-local Word bibliography sources by safe source tags.
/// Never read or modify a user's application-wide source master list.
/// </summary>
[McpServerToolType]
public static class WordBibliographyEssentials
{
    private static string Json(object x)=>JsonSerializer.Serialize(x);

    [McpServerTool, Description(
        "List up to 30 tags and titles of the already-configured Word bibliography " +
        "sources for THIS document only. Read-only; bibliographic names may contain personal data.")]
    public static string WordListBibliographySources(int documentIndex,
        string expectedDocumentName,int startIndex=1,int maxItems=20) =>
        WordContext.Read(documentIndex,expectedDocumentName,d =>
        {
            if(startIndex is <1 or >10000||maxItems is <1 or >30)
                return WordContext.Error("invalid_page","Use positive index and 1–30 items.");
            object? bib=null,sources=null;
            try
            {
                bib=d.Bibliography;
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
                    note="Only current-document bibliography sources are listed; author metadata can be personal."});
            }
            finally{OfficeCom.Release(sources);OfficeCom.Release(bib);}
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
            object? bib=null,sources=null,source=null,body=null,range=null,created=null;
            try
            {
                bib=d.Bibliography;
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
                OfficeCom.Release(source);OfficeCom.Release(sources);OfficeCom.Release(bib);
            }
        });

    [McpServerTool, Description(
        "Add one native book bibliography source to the CURRENT allowlisted Word document, " +
        "not the global master list. Typed, XML-escaped fields; requires exact source count, " +
        "unique tag, local write opt-in, Windows Yes/No approval and read-back. No auto-save.")]
    public static string WordAddBibliographyBookSource(
        int documentIndex, string expectedDocumentName,
        int expectedSourceCount, string tag, string title,
        string authorLastName, string authorFirstName, int year,
        string city, string publisher) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            static bool Safe(string? value, int max) =>
                !string.IsNullOrWhiteSpace(value) && value.Length <= max &&
                value.IndexOfAny(new[] { '\\r', '\\n', '\\a', '\\0' }) < 0;
            if (expectedSourceCount is < 0 or > 2000 ||
                !Safe(tag, 40) ||
                !tag.All(ch => char.IsAsciiLetterOrDigit(ch) || ch is '-' or '_') ||
                !Safe(title, 250) || !Safe(authorLastName, 90) ||
                !Safe(authorFirstName, 90) || year is < 1000 or > 2100 ||
                !Safe(city, 100) || !Safe(publisher, 160))
                return WordContext.Error("invalid_bibliography_source",
                    "Use a unique safe tag, nonempty bounded book metadata and an exact source count.");

            object? bibliography = null, sources = null;
            try
            {
                bibliography = d.Bibliography;
                sources = ((dynamic)bibliography).Sources;
                dynamic all = sources;

                string? ExistingTitle()
                {
                    int n = (int)all.Count;
                    if (n > 2001) return "[source list too large]";
                    for (int i = 1; i <= n; i++)
                    {
                        object? source = null;
                        try
                        {
                            source = all.Item(i);
                            dynamic s = source;
                            if (string.Equals(Convert.ToString(s.Tag), tag, StringComparison.Ordinal))
                                return Convert.ToString(s.Title) ?? "";
                        }
                        finally { OfficeCom.Release(source); }
                    }
                    return null;
                }

                bool Matches() =>
                    (int)all.Count == expectedSourceCount && ExistingTitle() is null;
                if (!Matches())
                    return WordContext.Error("edit_conflict",
                        "Bibliography source count changed, list too large or tag already exists.");

                XNamespace b = "http://schemas.microsoft.com/office/word/2004/10/bibliography";
                string sourceXml = new XElement(b + "Source",
                    new XAttribute(XNamespace.Xmlns + "b", b.NamespaceName),
                    new XElement(b + "Tag", tag),
                    new XElement(b + "SourceType", "Book"),
                    new XElement(b + "Author",
                        new XElement(b + "Author",
                            new XElement(b + "NameList",
                                new XElement(b + "Person",
                                    new XElement(b + "Last", authorLastName),
                                    new XElement(b + "First", authorFirstName))))),
                    new XElement(b + "Title", title),
                    new XElement(b + "Year", year),
                    new XElement(b + "City", city),
                    new XElement(b + "Publisher", publisher)
                ).ToString(SaveOptions.DisableFormatting);

                string oldPath = (string)d.FullName;
                if (!WordContext.Approve("Add book bibliography source to this Word document",
                    "document " + expectedDocumentName + "; tag " + tag,
                    "No source with this tag; source count " + expectedSourceCount,
                    "Book: " + title + " / " + authorLastName + ", " +
                    authorFirstName + " (" + year + "); current-document sources only"))
                    return WordContext.Error("cancelled", "User declined bibliography source creation.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, oldPath) || !Matches())
                    return WordContext.Error("scope_changed",
                        "Document, source list or permission changed during confirmation.");
                try { all.Add(sourceXml); }
                catch
                {
                    return WordContext.Error("partial_failure",
                        "Word source creation failed or may be partial; inspect document sources before retrying.");
                }
                if ((int)all.Count != expectedSourceCount + 1 ||
                    !string.Equals(ExistingTitle(), title, StringComparison.Ordinal))
                    return WordContext.Error("verification_failed",
                        "Source count/title did not match on read-back. Inspect document sources.");
                return Json(new {
                    status = "applied", tag, title,
                    totalSources = (int)all.Count, saved = false,
                    note = "Source added to current document only; use an explicit Save operation to persist."
                });
            }
            finally { OfficeCom.Release(sources); OfficeCom.Release(bibliography); }
        });

}
