using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Native threaded comments. Some modern Word builds present comments
/// differently; Done may not visibly resolve redesigned comments.
/// </summary>
[McpServerToolType]
public static class WordCommentThreadTools
{
    private static string Json(object x) => JsonSerializer.Serialize(x);

    [McpServerTool, Description("List bounded Word root comment threads with reply counts and Done status. No edits.")]
    public static string WordListCommentThreads(int documentIndex,
        string expectedDocumentName, int startIndex=1, int pageSize=20) =>
        WordContext.Read(documentIndex,expectedDocumentName,d=>
        {
            if(startIndex is <1 or >10000 || pageSize is <1 or >30)
                return WordContext.Error("invalid_page","Use a positive 1-based start and page size 1–30.");
            int count=(int)d.Comments.Count;
            var items=new List<object>();
            for(int i=startIndex;i<=Math.Min(count,startIndex+pageSize-1);i++)
            {
                object? root=null,replies=null,range=null;
                try
                {
                    root=d.Comments.Item(i);
                    dynamic c=root;
                    replies=c.Replies;
                    range=c.Range;
                    items.Add(new{commentIndex=i,
                        author=WordContext.Short(Convert.ToString(c.Author),100),
                        text=WordContext.Short((string)((dynamic)range).Text,600),
                        replyCount=(int)((dynamic)replies).Count,
                        done=(bool)c.Done});
                }
                catch{/* Unsupported comments are excluded. */}
                finally{OfficeCom.Release(range);OfficeCom.Release(replies);OfficeCom.Release(root);}
            }
            return Json(new{count,threads=items,
                note="Names and comment text are private; redesigned comments may display Done differently."});
        });

    [McpServerTool, Description("Read one Word comment thread's complete bounded root text and first 30 replies. Read-only.")]
    public static string WordInspectCommentThread(int documentIndex,
        string expectedDocumentName,int commentIndex) =>
        WordContext.Read(documentIndex,expectedDocumentName,d=>
        {
            if(commentIndex is <1 or >10000 || commentIndex>(int)d.Comments.Count)
                return WordContext.Error("invalid_comment","Comment index not available.");
            object? c=null,r=null,replies=null,scope=null;
            try
            {
                c=d.Comments.Item(commentIndex);
                dynamic comment=c;
                r=comment.Range;
                scope=comment.Scope;
                replies=comment.Replies;
                string rootText=(string)((dynamic)r).Text;
                if(rootText.Length>3000)return WordContext.Error("comment_too_large","Comment exceeds exact 3000-character snapshot limit.");
                int count=(int)((dynamic)replies).Count;
                var items=new List<object>();
                for(int i=1;i<=Math.Min(count,30);i++)
                {
                    object? reply=null,rr=null;
                    try
                    {
                        reply=((dynamic)replies).Item(i);
                        dynamic child=reply;
                        rr=child.Range;
                        items.Add(new{index=i,author=WordContext.Short(Convert.ToString(child.Author),100),
                            text=WordContext.Short((string)((dynamic)rr).Text,1000)});
                    }
                    finally{OfficeCom.Release(rr);OfficeCom.Release(reply);}
                }
                return Json(new{commentIndex,text=rootText,
                    author=WordContext.Short(Convert.ToString(comment.Author),100),
                    done=(bool)comment.Done,replyCount=count,replies=items,
                    scopeStart=(int)((dynamic)scope).Start,
                    scopeEnd=(int)((dynamic)scope).End,
                    note="Comments and author data are private. Some modern Word comment UIs do not honor the Done flag."});
            }
            finally{OfficeCom.Release(scope);OfficeCom.Release(replies);OfficeCom.Release(r);OfficeCom.Release(c);}
        });

    [McpServerTool, Description(
        "Reply to an existing Word root comment using its exact root text, author, " +
        "reply count and scope. Requires local consent and checks again afterwards. " +
        "May be unsupported in redesigned comments; no auto-save.")]
    public static string WordReplyToCommentThread(int documentIndex,string expectedDocumentName,
        int commentIndex,string expectedAuthor,string expectedRootText,
        int expectedReplyCount,int expectedScopeStart,string replyText) =>
        WordContext.Write(documentIndex,expectedDocumentName,(ct,d)=>
        {
            if(commentIndex is <1 or >10000 || commentIndex>(int)d.Comments.Count ||
                string.IsNullOrWhiteSpace(expectedAuthor)||expectedAuthor.Length>100 ||
                string.IsNullOrWhiteSpace(expectedRootText)||expectedRootText.Length>3000 ||
                expectedReplyCount is <0 or >100 || expectedScopeStart<0 ||
                string.IsNullOrWhiteSpace(replyText)||replyText.Length>1000 ||
                replyText.IndexOfAny(new[]{'\r','\a','\0'})>=0)
                return WordContext.Error("invalid_reply","Inspect exact thread first; reply must be 1–1000 characters.");
            object? root=null,range=null,scope=null,replies=null,created=null;
            try
            {
                root=d.Comments.Item(commentIndex);
                dynamic c=root;
                range=c.Range; scope=c.Scope; replies=c.Replies;
                bool Matches()
                {
                    try{return (string)c.Author==expectedAuthor &&
                        (string)((dynamic)range).Text==expectedRootText &&
                        (int)((dynamic)scope).Start==expectedScopeStart &&
                        (int)((dynamic)replies).Count==expectedReplyCount &&
                        !(bool)c.Done;}
                    catch{return false;}
                }
                if(!Matches())return WordContext.Error("edit_conflict","Thread changed or was marked Done.");
                string path=(string)d.FullName;
                if(!WordContext.Approve("Reply to Word comment thread",
                    "comment "+commentIndex+" by "+expectedAuthor,
                    WordContext.Short(expectedRootText,250),
                    "Add reply: "+WordContext.Short(replyText,500)))
                    return WordContext.Error("cancelled","User declined comment reply.");
                ct.ThrowIfCancellationRequested();
                if(!WordContext.IsWritableTarget(d,expectedDocumentName,path)||!Matches())
                    return WordContext.Error("scope_changed","Comment or document changed.");
                try
                {
                    created=((dynamic)replies).Add(Range:scope,Text:replyText);
                    return Json(new{status=(int)((dynamic)replies).Count==expectedReplyCount+1
                        ?"applied":"invoked_unverified",
                        replyCount=(int)((dynamic)replies).Count,saved=false,
                        note="Inspect reply visibility in the native Word comment UI."});
                }
                catch{return WordContext.Error("partial_failure","A reply may have been added; inspect before retrying.");}
            }
            finally{OfficeCom.Release(created);OfficeCom.Release(replies);OfficeCom.Release(scope);
                OfficeCom.Release(range);OfficeCom.Release(root);}
        });

    [McpServerTool, Description(
        "Set a Word root comment's legacy Done flag using exact old author/text/reply count. " +
        "May not visibly resolve the redesigned comments UI. Requires native approval.")]
    public static string WordSetCommentThreadDone(int documentIndex,string expectedDocumentName,
        int commentIndex,string expectedAuthor,string expectedRootText,
        int expectedReplyCount,bool expectedDone,bool newDone) =>
        WordContext.Write(documentIndex,expectedDocumentName,(ct,d)=>
        {
            if(commentIndex is <1 or >10000 || commentIndex>(int)d.Comments.Count ||
                string.IsNullOrWhiteSpace(expectedAuthor)||expectedAuthor.Length>100 ||
                string.IsNullOrWhiteSpace(expectedRootText)||expectedRootText.Length>3000 ||
                expectedReplyCount is <0 or >100)
                return WordContext.Error("invalid_thread","Inspect thread before changing Done status.");
            object? root=null,range=null,replies=null;
            try
            {
                root=d.Comments.Item(commentIndex);
                dynamic c=root;
                range=c.Range;replies=c.Replies;
                string Read()=>(string)c.Author==expectedAuthor &&
                    (string)((dynamic)range).Text==expectedRootText &&
                    (int)((dynamic)replies).Count==expectedReplyCount
                        ? ((bool)c.Done?"true":"false"):"[thread identity changed]";
                void Write()=>c.Done=newDone;
                string result=WordContext.Apply(ct,(object)d,expectedDocumentName,
                    (string)d.FullName,"Change Word comment Done flag",
                    "comment "+commentIndex+" by "+expectedAuthor,
                    expectedDone?"true":"false",newDone?"true":"false",Read,Write);
                return result;
            }
            finally{OfficeCom.Release(replies);OfficeCom.Release(range);OfficeCom.Release(root);}
        });
}
