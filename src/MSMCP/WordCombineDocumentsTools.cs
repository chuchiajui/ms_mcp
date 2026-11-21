using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Copy source Word documents to a NEW UNSAVED document. Never merge tracked
/// changes into the original, never overwrite either input document.
/// </summary>
[McpServerToolType]
public static class WordCombineDocumentsTools
{
    [McpServerTool, Description(
        "Append the formatted main-body contents of two already-open saved, " +
        "distinct allowlisted .docx files into a NEW UNSAVED document separated " +
        "by a page break. Does not copy headers/footers or modify originals; " +
        "single-story files only, exact identities and native approval.")]
    public static string WordCombineOpenDocumentsToNew(int documentIndex,
        string expectedDocumentName,int secondDocumentIndex,
        string expectedSecondName,int expectedOpenDocumentCount) =>
        WordContext.Write(documentIndex,expectedDocumentName,(ct,first) =>
        {
            if(secondDocumentIndex is <1 or >100 ||
                secondDocumentIndex==documentIndex ||
                string.IsNullOrWhiteSpace(expectedSecondName) ||
                expectedOpenDocumentCount is <2 or >100)
                return WordContext.Error("invalid_combine","Use two distinct open Word DOCX files.");
            object? app=null,other=null,sourceOne=null,sourceTwo=null;
            object? combined=null,target=null,separator=null;
            try
            {
                app=first.Application;
                dynamic word=app;
                if((int)word.Documents.Count!=expectedOpenDocumentCount)
                    return WordContext.Error("edit_conflict","Number of open Word documents changed.");
                other=word.Documents.Item(secondDocumentIndex);
                dynamic second=other;
                string firstPath=(string)first.FullName;
                string secondPath=(string)second.FullName;
                bool Matches()
                {
                    try
                    {
                        return (int)word.Documents.Count==expectedOpenDocumentCount &&
                            (string)first.Name==expectedDocumentName &&
                            (string)second.Name==expectedSecondName &&
                            (string)first.FullName==firstPath &&
                            (string)second.FullName==secondPath &&
                            (bool)first.Saved && (bool)second.Saved &&
                            (int)first.StoryRanges.Count==1 &&
                            (int)second.StoryRanges.Count==1 &&
                            string.Equals(Path.GetExtension(firstPath),".docx",StringComparison.OrdinalIgnoreCase) &&
                            string.Equals(Path.GetExtension(secondPath),".docx",StringComparison.OrdinalIgnoreCase) &&
                            !string.Equals(firstPath,secondPath,StringComparison.OrdinalIgnoreCase) &&
                            DocumentAccessPolicy.IsAllowed(firstPath) &&
                            DocumentAccessPolicy.IsAllowed(secondPath);
                    }
                    catch{return false;}
                }
                if(!Matches())
                    return WordContext.Error("edit_conflict",
                        "Both documents must be saved, distinct, main-story only, and separately allowlisted.");
                sourceOne=first.Content;
                sourceTwo=second.Content;
                string one=(string)((dynamic)sourceOne).Text,two=(string)((dynamic)sourceTwo).Text;
                if(one.Length>100_000||two.Length>100_000)
                    return WordContext.Error("too_large","Combine limited to two 100k-character main stories.");
                string path=firstPath;
                if(!WordContext.Approve("COMBINE two Word documents into NEW document",
                    expectedDocumentName+" + "+expectedSecondName,
                    "Two saved .docx files (unchanged)",
                    "Create NEW UNSAVED document: first body + page break + second body"))
                    return WordContext.Error("cancelled","User declined document combination.");
                ct.ThrowIfCancellationRequested();
                if(!WordContext.IsWritableTarget(first,expectedDocumentName,path)||!Matches()||
                    (string)((dynamic)sourceOne).Text!=one ||
                    (string)((dynamic)sourceTwo).Text!=two)
                    return WordContext.Error("scope_changed","Document content/identity changed.");
                try
                {
                    combined=word.Documents.Add();
                    dynamic output=combined;
                    target=output.Range(0,0);
                    ((dynamic)target).FormattedText=((dynamic)sourceOne).FormattedText;
                    int last=(int)output.Content.End-1;
                    separator=output.Range(last,last);
                    ((dynamic)separator).InsertBreak(7); // wdPageBreak
                    OfficeCom.Release(separator);separator=null;
                    int next=(int)output.Content.End-1;
                    separator=output.Range(next,next);
                    ((dynamic)separator).FormattedText=((dynamic)sourceTwo).FormattedText;
                    return JsonSerializer.Serialize(new {
                        status="created_unverified",
                        resultDocumentName=WordContext.Short((string)output.Name,100),
                        resultSaved=false,
                        sourceFilesModifiedByMsmcp=false,
                        note="Only main-body content is combined; verify headings, tables, fields and layout. Output is outside allowlist and must be saved manually."});
                }
                catch
                {
                    return WordContext.Error("partial_failure",
                        "New unsaved document may contain only partial content. Inspect open Word windows.");
                }
            }
            finally
            {
                OfficeCom.Release(separator);OfficeCom.Release(target);OfficeCom.Release(combined);
                OfficeCom.Release(sourceTwo);OfficeCom.Release(sourceOne);
                OfficeCom.Release(other);OfficeCom.Release(app);
            }
        });
}
