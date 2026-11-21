using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>Word SmartArt native COM operations. No legacy diagram/OLE conversion.</summary>
[McpServerToolType]
public static class WordSmartArtEssentialTools
{
    private static string Json(object v)=>JsonSerializer.Serialize(v);

    [McpServerTool, Description("List up to 30 native Office SmartArt layouts available in Word, by numeric index/name. Read-only.")]
    public static string WordListSmartArtLayouts(int documentIndex,string expectedDocumentName,
        int startIndex=1,int maxItems=20)=>
        WordContext.Read(documentIndex,expectedDocumentName,d=>
        {
            if(startIndex is <1 or >10000||maxItems is <1 or >30)
                return WordContext.Error("invalid_page","Use startIndex 1+, maxItems 1–30.");
            object? app=null,layouts=null;
            try
            {
                app=d.Application;
                layouts=((dynamic)app).SmartArtLayouts;
                dynamic all=layouts;
                int count=(int)all.Count;
                var result=new List<object>();
                for(int i=startIndex;i<=Math.Min(count,startIndex+maxItems-1);i++)
                {
                    object? l=null;
                    try
                    {
                        l=all.Item(i);
                        dynamic item=l;
                        result.Add(new{index=i,name=WordContext.Short(Convert.ToString(item.Name),100),
                            id=WordContext.Short(Convert.ToString(item.Id),100)});
                    }
                    finally{OfficeCom.Release(l);}
                }
                return Json(new{count,layouts=result});
            }
            finally{OfficeCom.Release(layouts);OfficeCom.Release(app);}
        });

    [McpServerTool, Description("Inspect native inline Word SmartArt by exact shape index, including up to 30 bounded node texts. Read-only.")]
    public static string WordInspectInlineSmartArt(int documentIndex,string expectedDocumentName,
        int shapeIndex)=>
        WordContext.Read(documentIndex,expectedDocumentName,d=>
        {
            if(shapeIndex is <1 or >5000||shapeIndex>(int)d.InlineShapes.Count)
                return WordContext.Error("invalid_shape","Select a valid inline SmartArt shape.");
            object? shape=null,smart=null,range=null,nodes=null;
            try
            {
                shape=d.InlineShapes.Item(shapeIndex);
                dynamic sh=shape;
                if(!(bool)sh.HasSmartArt)
                    return WordContext.Error("not_smartart","This is not Word SmartArt.");
                smart=sh.SmartArt;range=sh.Range;
                nodes=((dynamic)smart).AllNodes;
                dynamic n=nodes;
                int count=(int)n.Count;
                var items=new List<object>();
                for(int i=1;i<=Math.Min(count,30);i++)
                {
                    object? node=null,frame=null,textRange=null;
                    try
                    {
                        node=n.Item(i);
                        frame=((dynamic)node).TextFrame2;
                        textRange=((dynamic)frame).TextRange;
                        items.Add(new{index=i,
                            text=WordContext.Short(Convert.ToString(((dynamic)textRange).Text),300)});
                    }
                    finally{OfficeCom.Release(textRange);OfficeCom.Release(frame);OfficeCom.Release(node);}
                }
                return Json(new{shapeIndex,anchorStart=(int)((dynamic)range).Start,
                    nodeCount=count,nodes=items,note="Long node text is preview-only; it cannot be used as an exact mutation precondition."});
            }
            finally{OfficeCom.Release(nodes);OfficeCom.Release(range);OfficeCom.Release(smart);OfficeCom.Release(shape);}
        });

    [McpServerTool, Description("Insert native Word inline SmartArt by inspected layout index and exact body text anchors, with local permission.")]
    public static string WordInsertInlineSmartArt(int documentIndex,string expectedDocumentName,
        int position,string expectedLeftText,string expectedRightText,
        int layoutIndex,string expectedLayoutName,int expectedInlineShapeCount)=>
        WordContext.Write(documentIndex,expectedDocumentName,(ct,d)=>
        {
            if(position<0||layoutIndex is <1 or >1000||
                expectedInlineShapeCount is <0 or >5000||
                string.IsNullOrWhiteSpace(expectedLayoutName)||expectedLayoutName.Length>100||
                expectedLeftText is null||expectedRightText is null||
                expectedLeftText.Length>80||expectedRightText.Length>80||
                expectedLeftText.IndexOfAny(new[]{'\r','\n','\a'})>=0||
                expectedRightText.IndexOfAny(new[]{'\r','\n','\a'})>=0)
                return WordContext.Error("invalid_smartart","Use an inspected layout and exact body anchors.");
            object? app=null,layouts=null,layout=null,body=null,range=null,created=null;
            try
            {
                app=d.Application;
                layouts=((dynamic)app).SmartArtLayouts;
                if(layoutIndex>(int)((dynamic)layouts).Count)
                    return WordContext.Error("layout_missing","Layout index missing.");
                layout=((dynamic)layouts).Item(layoutIndex);
                body=d.Content;
                if(position<expectedLeftText.Length||
                    position+expectedRightText.Length>=(int)((dynamic)body).End)
                    return WordContext.Error("invalid_anchor","SmartArt anchor outside body.");
                range=d.Range(position,position);
                dynamic l=layout,r=range;
                bool Matches()
                {
                    object? a=null,b=null;
                    try
                    {
                        a=d.Range(position-expectedLeftText.Length,position);
                        b=d.Range(position,position+expectedRightText.Length);
                        return (int)d.InlineShapes.Count==expectedInlineShapeCount &&
                            (int)r.Start==position&&(int)r.End==position &&
                            (string)l.Name==expectedLayoutName &&
                            (string)((dynamic)a).Text==expectedLeftText &&
                            (string)((dynamic)b).Text==expectedRightText;
                    }
                    catch{return false;}
                    finally{OfficeCom.Release(b);OfficeCom.Release(a);}
                }
                if(!Matches())return WordContext.Error("edit_conflict","Layout, shape count or anchor changed.");
                string path=(string)d.FullName;
                if(!WordContext.Approve("Insert inline Word SmartArt",
                    expectedDocumentName+" at "+position,
                    expectedInlineShapeCount+" existing inline shapes",
                    "Insert SmartArt layout: "+expectedLayoutName))
                    return WordContext.Error("cancelled","User declined SmartArt.");
                ct.ThrowIfCancellationRequested();
                if(!WordContext.IsWritableTarget(d,expectedDocumentName,path)||!Matches())
                    return WordContext.Error("scope_changed","Layout or document changed.");
                try
                {
                    created=d.InlineShapes.AddSmartArt(Layout:layout,Range:range);
                    return Json(new{status=(int)d.InlineShapes.Count==expectedInlineShapeCount+1
                        ?"created_unverified":"verification_failed",saved=false,
                        note="Inspect SmartArt nodes/layout; Word may generate placeholder text."});
                }
                catch{return WordContext.Error("partial_failure","SmartArt insertion may have partly succeeded. Inspect Word.");}
            }
            finally
            {
                OfficeCom.Release(created);OfficeCom.Release(range);OfficeCom.Release(body);
                OfficeCom.Release(layout);OfficeCom.Release(layouts);OfficeCom.Release(app);
            }
        });

    [McpServerTool, Description("Change one native Word SmartArt node's exact untruncated text after verifying shape anchor, node index/count and consent.")]
    public static string WordSetSmartArtNodeText(int documentIndex,string expectedDocumentName,
        int shapeIndex,int expectedShapeStart,int nodeIndex,int expectedNodeCount,
        string expectedText,string newText)=>
        WordContext.Write(documentIndex,expectedDocumentName,(ct,d)=>
        {
            if(shapeIndex is <1 or >5000||shapeIndex>(int)d.InlineShapes.Count||
                expectedShapeStart<0||nodeIndex is <1 or >100||
                expectedNodeCount is <1 or >100||nodeIndex>expectedNodeCount||
                expectedText is null||newText is null||
                expectedText.Length>1000||newText.Length>1000||
                newText.IndexOfAny(new[]{'\r','\a','\0'})>=0)
                return WordContext.Error("invalid_smartart_node","Inspect exact SmartArt node first.");
            object? sh=null,smart=null,nodes=null,node=null,frame=null,textRange=null,range=null;
            try
            {
                sh=d.InlineShapes.Item(shapeIndex);
                if(!(bool)((dynamic)sh).HasSmartArt)
                    return WordContext.Error("not_smartart","Shape is not native SmartArt.");
                smart=((dynamic)sh).SmartArt;
                nodes=((dynamic)smart).AllNodes;
                if((int)((dynamic)nodes).Count!=expectedNodeCount)
                    return WordContext.Error("edit_conflict","SmartArt node count changed.");
                node=((dynamic)nodes).Item(nodeIndex);
                frame=((dynamic)node).TextFrame2;
                textRange=((dynamic)frame).TextRange;
                range=((dynamic)sh).Range;
                dynamic text=textRange,r=range;
                string Read()=>(int)r.Start==expectedShapeStart &&
                    (int)((dynamic)nodes).Count==expectedNodeCount
                        ? (string)text.Text:"[SmartArt identity changed]";
                void Write()=>text.Text=newText;
                return WordContext.Apply(ct,(object)d,expectedDocumentName,
                    (string)d.FullName,"Set SmartArt node text",
                    "shape "+shapeIndex+" node "+nodeIndex,
                    expectedText,newText,Read,Write);
            }
            finally
            {
                OfficeCom.Release(range);OfficeCom.Release(textRange);OfficeCom.Release(frame);
                OfficeCom.Release(node);OfficeCom.Release(nodes);OfficeCom.Release(smart);OfficeCom.Release(sh);
            }
        });
}
