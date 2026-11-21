using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

[McpServerToolType]
public static class WordMoreEditingTools
{
    private static string Json(object x)=>JsonSerializer.Serialize(x);

    [McpServerTool, Description(
        "Move an exact plain-text (no paragraph/fields/tables/shapes) span and its " +
        "character formatting to a different nonoverlapping main-body offset. " +
        "Uses no global clipboard, local approval and both source/destination " +
        "anchors. Word Undo is available; no automatic rollback.")]
    public static string WordMoveFormattedTextSpan(int documentIndex,string expectedDocumentName,
        int sourceStart,string expectedSourceText,int destinationStart,
        string expectedDestLeft,string expectedDestRight)=>
        WordContext.Write(documentIndex,expectedDocumentName,(ct,d)=>
        {
            if(sourceStart<0||destinationStart<0||
                string.IsNullOrWhiteSpace(expectedSourceText)||
                expectedSourceText.Length>2000||
                expectedSourceText.IndexOfAny(new[]{'\r','\n','\a','\0'})>=0||
                expectedDestLeft is null||expectedDestRight is null||
                expectedDestLeft.Length>80||expectedDestRight.Length>80 ||
                expectedDestLeft.IndexOfAny(new[]{'\r','\a'})>=0 ||
                expectedDestRight.IndexOfAny(new[]{'\r','\a'})>=0 ||
                (destinationStart>=sourceStart &&
                    destinationStart<=sourceStart+expectedSourceText.Length))
                return WordContext.Error("invalid_move","Use nonoverlapping plain-text source and exact destination anchors.");
            object? source=null,target=null,body=null,styled=null;
            try
            {
                body=d.Content;
                int end=(int)((dynamic)body).End;
                if(sourceStart+expectedSourceText.Length>=end ||
                    destinationStart<expectedDestLeft.Length ||
                    destinationStart+expectedDestRight.Length>=end)
                    return WordContext.Error("invalid_range","Source/destination must be inside body.");
                source=d.Range(sourceStart,sourceStart+expectedSourceText.Length);
                target=d.Range(destinationStart,destinationStart);
                dynamic src=source,tgt=target;
                bool Matches()
                {
                    object? left=null,right=null;
                    try
                    {
                        left=d.Range(destinationStart-expectedDestLeft.Length,destinationStart);
                        right=d.Range(destinationStart,destinationStart+expectedDestRight.Length);
                        return (int)src.Start==sourceStart &&
                            (int)src.End==sourceStart+expectedSourceText.Length &&
                            (string)src.Text==expectedSourceText &&
                            (int)src.Fields.Count==0&&(int)src.Tables.Count==0 &&
                            (int)src.InlineShapes.Count==0 &&
                            (int)tgt.Start==destinationStart &&
                            (int)tgt.End==destinationStart &&
                            (int)tgt.Tables.Count==0 &&
                            (string)((dynamic)left).Text==expectedDestLeft &&
                            (string)((dynamic)right).Text==expectedDestRight;
                    }
                    catch{return false;}
                    finally{OfficeCom.Release(right);OfficeCom.Release(left);}
                }
                if(!Matches())return WordContext.Error("edit_conflict","Source/destination changed.");
                string path=(string)d.FullName;
                if(!WordContext.Approve("MOVE formatted Word text",
                    "from "+sourceStart+" to "+destinationStart,
                    WordContext.Short(expectedSourceText,300),
                    "Reinsert formatted text at destination, delete original"))
                    return WordContext.Error("cancelled","Move declined.");
                ct.ThrowIfCancellationRequested();
                if(!WordContext.IsWritableTarget(d,expectedDocumentName,path)||!Matches())
                    return WordContext.Error("scope_changed","Document/text changed.");
                try
                {
                    styled=src.FormattedText;
                    tgt.FormattedText=styled;
                    int length=expectedSourceText.Length;
                    object? removal=null;
                    try
                    {
                        // Destination before source shifts source by inserted length.
                        int updatedStart=destinationStart<sourceStart?sourceStart+length:sourceStart;
                        removal=d.Range(updatedStart,updatedStart+length);
                        if((string)((dynamic)removal).Text!=expectedSourceText)
                            return WordContext.Error("partial_failure",
                                "Insertion happened but the source moved unexpectedly. Inspect Word.");
                        ((dynamic)removal).Delete();
                    }
                    finally{OfficeCom.Release(removal);}
                    return Json(new{status="invoked_unverified",saved=false,
                        note="Verify formatting and both text positions; source span was removed after insertion."});
                }
                catch{return WordContext.Error("partial_failure",
                    "Text may be copied or moved partially. Inspect Word before retrying.");}
            }
            finally
            {
                OfficeCom.Release(styled);OfficeCom.Release(body);
                OfficeCom.Release(target);OfficeCom.Release(source);
            }
        });

    [McpServerTool, Description(
        "Set a native Word font animation effect on an exact text span (WdAnimation " +
        "0–6). Not all current Word versions render animated text. Native consent.")]
    public static string WordSetTextAnimation(int documentIndex,string expectedDocumentName,
        int start,string expectedText,int expectedEffect,int newEffect)=>
        WordContext.Write(documentIndex,expectedDocumentName,(ct,d)=>
        {
            if(start<0||string.IsNullOrWhiteSpace(expectedText)||expectedText.Length>2000||
                expectedText.IndexOfAny(new[]{'\r','\n','\a'})>=0 ||
                expectedEffect is <0 or >6 || newEffect is <0 or >6)
                return WordContext.Error("invalid_text_effect","Use a bounded span and native animation 0–6.");
            object? body=null,range=null,font=null;
            try
            {
                body=d.Content;
                if(start+expectedText.Length>=(int)((dynamic)body).End)
                    return WordContext.Error("invalid_range","Span includes final Word paragraph mark.");
                range=d.Range(start,start+expectedText.Length);
                font=((dynamic)range).Font;
                dynamic f=font,r=range;
                string Read()=>(int)r.Start==start&&(string)r.Text==expectedText
                    ? Convert.ToString((int)f.Animation) ?? "" : "[range changed]";
                void Write()=>f.Animation=newEffect;
                return WordContext.Apply(ct,(object)d,expectedDocumentName,
                    (string)d.FullName,"Set Word font Animation effect",
                    "span at "+start,
                    expectedEffect.ToString(),newEffect.ToString(),Read,Write);
            }
            finally{OfficeCom.Release(font);OfficeCom.Release(range);OfficeCom.Release(body);}
        });

    [McpServerTool, Description(
        "Apply an existing document-owned multi-level list template to one " +
        "built-in Heading 1–9 paragraph. Verifies localized built-in style by " +
        "style ID, original list type, template name and exact text.")]
    public static string WordApplyHeadingNumbering(int documentIndex,string expectedDocumentName,
        int paragraphIndex,int headingLevel,string expectedParagraphText,
        int expectedListType,int templateIndex,string expectedTemplateName)=>
        WordContext.Write(documentIndex,expectedDocumentName,(ct,d)=>
        {
            if(paragraphIndex is <1 or >10000||
                paragraphIndex>(int)d.Paragraphs.Count ||
                headingLevel is <1 or >9 ||
                string.IsNullOrWhiteSpace(expectedParagraphText)||
                expectedParagraphText.Length>3000 ||
                expectedListType is <0 or >9 ||
                templateIndex is <1 or >5000 ||
                templateIndex>(int)d.ListTemplates.Count||
                string.IsNullOrWhiteSpace(expectedTemplateName))
                return WordContext.Error("invalid_heading","Select a built-in heading and existing list template.");
            object? p=null,r=null,format=null,style=null,headingStyle=null,template=null;
            try
            {
                p=d.Paragraphs.Item(paragraphIndex);
                r=((dynamic)p).Range;format=((dynamic)r).ListFormat;
                style=((dynamic)r).Style;
                headingStyle=d.Styles.Item(-1-headingLevel); // Heading1=-2, ... Heading9=-10
                template=d.ListTemplates.Item(templateIndex);
                dynamic range=r,f=format,t=template;
                string currentStyle=Convert.ToString(((dynamic)style).NameLocal)??"";
                string headingName=Convert.ToString(((dynamic)headingStyle).NameLocal)??"";
                int start=(int)range.Start,end=(int)range.End;
                bool Matches()=>currentStyle==headingName &&
                    (int)range.Start==start&&(int)range.End==end &&
                    WordContext.CleanText((string)range.Text,3000)==expectedParagraphText &&
                    (int)f.ListType==expectedListType &&
                    (string)t.Name==expectedTemplateName;
                if(!Matches())return WordContext.Error("edit_conflict","Heading/list identity changed.");
                string path=(string)d.FullName;
                if(!WordContext.Approve("Apply Word HEADING numbering",
                    "paragraph "+paragraphIndex+" / level "+headingLevel,
                    expectedParagraphText,
                    "Use "+expectedTemplateName+" (may affect nearby lists)"))
                    return WordContext.Error("cancelled","Heading numbering declined.");
                ct.ThrowIfCancellationRequested();
                if(!WordContext.IsWritableTarget(d,expectedDocumentName,path)||!Matches())
                    return WordContext.Error("scope_changed","Heading/doc changed.");
                f.ApplyListTemplateWithLevel(ListTemplate:template,
                    ContinuePreviousList:false,ApplyLevel:headingLevel);
                return Json(new{status=(int)f.ListLevelNumber==headingLevel
                    ?"applied":"verification_failed",saved=false,
                    note="Inspect resulting heading numbering and shared list formatting."});
            }
            finally
            {
                OfficeCom.Release(template);OfficeCom.Release(headingStyle);OfficeCom.Release(style);
                OfficeCom.Release(format);OfficeCom.Release(r);OfficeCom.Release(p);
            }
        });
}
