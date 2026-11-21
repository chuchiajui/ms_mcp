using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Bounded Word text-search and paragraph/document-structure operations.
/// All document mutations are exact-target, consent-gated, revalidated after
/// consent, read back, and never auto-saved. Search/selection only operate on
/// the main document story; clipboard, global undo/redo and arbitrary COM are
/// deliberately not exposed.
/// </summary>
[McpServerToolType]
public static class WordTextOperationTools
{
    private const int MaxDocumentScan = 400_000;
    private const int MaxMatches = 100;

    private sealed record MatchSpan(int Start, int End, string Text);

    [McpServerTool, Description(
        "Find Word text using Word wildcard syntax in the main document body only. " +
        "Returns exact Word Range.Start/End offsets; read-only and capped at 100 matches.")]
    public static string WordFindTextWithWildcards(int documentIndex,
        string expectedDocumentName, string wildcardPattern,
        bool matchCase = false, bool matchWholeWord = false, int maxMatches = 20) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (string.IsNullOrWhiteSpace(wildcardPattern) ||
                wildcardPattern.Length > 255 ||
                wildcardPattern.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0 ||
                maxMatches is < 1 or > MaxMatches)
                return WordContext.Error("invalid_query",
                    "Provide a 1–255 character wildcard pattern without paragraph/cell marks and maxMatches 1–100.");

            List<MatchSpan> matches = ScanMatches((object)d, wildcardPattern, true,
                matchCase, matchWholeWord, maxMatches + 1,
                out int scannedEnd, out bool scanTruncated, out _,
                out bool invalidRange);
            if (invalidRange)
                return WordContext.Error("invalid_find_range",
                    "Word Find returned a zero-length, backward or out-of-scope range.");
            bool resultLimited = matches.Count > maxMatches;
            if (resultLimited) matches.RemoveAt(matches.Count - 1);

            var previews = matches.Select(m => new
            {
                start = m.Start,
                end = m.End,
                text = WordContext.Short(m.Text, 300),
                textTruncated = m.Text.Length > 300
            });
            return JsonSerializer.Serialize(new
            {
                matches = previews,
                scannedWordPositionEnd = scannedEnd,
                scanTruncated,
                resultLimited,
                scope = "main document story only",
                coordinateSystem = "Word Range.Start / Range.End",
                wildcardSyntax = "Microsoft Word Find wildcard syntax"
            });
        });

    [McpServerTool, Description(
        "Replace all literal occurrences of one text string in the main document body. " +
        "Requires the exact expected occurrence count (1–100), local approval and unchanged match offsets. " +
        "Replacement text is applied uniformly; Word's automatic case-preservation behavior is not used.")]
    public static string WordReplaceAllOccurrences(int documentIndex,
        string expectedDocumentName, string searchText, string replacementText,
        int expectedMatchCount, bool matchCase = false, bool matchWholeWord = false) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (string.IsNullOrEmpty(searchText) || searchText.Length > 500 ||
                searchText.IndexOfAny(new[] { '^', '\r', '\n', '\a' }) >= 0 ||
                replacementText is null || replacementText.Length > 2000 ||
                replacementText.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0 ||
                expectedMatchCount is < 1 or > MaxMatches)
                return WordContext.Error("invalid_replace",
                    "Use a literal 1–500 character search string (no Word ^ codes), plain replacement text up to 2000 characters, and expectedMatchCount 1–100.");

            List<MatchSpan> matches = ScanMatches((object)d, searchText, false,
                matchCase, matchWholeWord, MaxMatches + 1,
                out int scannedEnd, out bool scanTruncated, out _,
                out bool invalidRange);
            if (invalidRange)
                return WordContext.Error("invalid_find_range", "Word Find returned an invalid range.");
            if (scanTruncated)
                return WordContext.Error("scan_incomplete",
                    "The document body exceeds the 400,000-character scan limit; refusing a partial replace-all.");
            if (matches.Count > MaxMatches)
                return WordContext.Error("too_many_matches",
                    "Replace-all is limited to 100 occurrences per call.");
            if (matches.Count != expectedMatchCount)
                return WordContext.Error("edit_conflict",
                    $"Expected {expectedMatchCount} occurrences but Word currently finds {matches.Count}.");

            string originalPath = (string)d.FullName;
            string before = $"{matches.Count} literal occurrence(s) of “{WordContext.Short(searchText, 100)}”";
            string after = $"{matches.Count} occurrence(s) replaced with “{WordContext.Short(replacementText, 100)}”";
            if (!WordContext.Approve("Replace all Word text occurrences",
                $"main document body; {matches.Count} ranges", before, after))
                return WordContext.Error("cancelled", "User declined the replace-all operation.");

            ct.ThrowIfCancellationRequested();
            if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalPath))
                return WordContext.Error("scope_changed",
                    "Document identity, allowlist, protection or write opt-in changed during confirmation.");

            List<MatchSpan> current = ScanMatches((object)d, searchText, false,
                matchCase, matchWholeWord, MaxMatches + 1,
                out int currentEnd, out bool currentTruncated, out _,
                out bool currentInvalid);
            if (currentInvalid || currentTruncated || currentEnd != scannedEnd ||
                !SameMatches(matches, current))
                return WordContext.Error("edit_conflict",
                    "The document or match positions changed during confirmation; nothing was replaced.");

            int applied = 0;
            int attempted = 0;
            try
            {
                foreach (MatchSpan match in matches.OrderByDescending(x => x.Start))
                {
                    object? target = null;
                    object? verify = null;
                    try
                    {
                        target = d.Range(match.Start, match.End);
                        dynamic r = target;
                        if ((int)r.Start != match.Start || (int)r.End != match.End ||
                            !string.Equals((string)r.Text, match.Text, StringComparison.Ordinal))
                            return JsonSerializer.Serialize(new
                            {
                                status = applied == 0 ? "edit_conflict" : "partial_failure",
                                appliedCount = applied,
                                saved = false,
                                automaticRollback = false,
                                message = "A match changed while applying replacements. Inspect the document manually."
                            });

                        attempted++;
                        r.Text = replacementText;
                        verify = d.Range(match.Start, match.Start + replacementText.Length);
                        if (!string.Equals((string)((dynamic)verify).Text,
                            replacementText, StringComparison.Ordinal))
                            return JsonSerializer.Serialize(new
                            {
                                status = "partial_failure",
                                appliedCount = applied,
                                attemptedCount = attempted,
                                currentReplacementMayHaveApplied = true,
                                saved = false,
                                automaticRollback = false,
                                message = "Read-back failed after a replacement. Inspect the document manually."
                            });
                        applied++;
                    }
                    finally
                    {
                        OfficeCom.Release(verify);
                        OfficeCom.Release(target);
                    }
                }
            }
            catch
            {
                return JsonSerializer.Serialize(new
                {
                    status = "partial_failure",
                    appliedCount = applied,
                    attemptedCount = attempted,
                    currentReplacementMayHaveApplied = attempted > applied,
                    saved = false,
                    automaticRollback = false,
                    message = "Word stopped during replace-all. Some replacements may already be applied; inspect the document before retrying."
                });
            }

            return JsonSerializer.Serialize(new
            {
                status = "applied",
                replacedCount = applied,
                saved = false,
                verified = applied == matches.Count,
                formattingNote = "Range.Text replacement formatting must be checked in Word; no automatic case preservation is applied.",
                automaticRollback = false
            });
        });

    [McpServerTool, Description(
        "Insert plain text immediately before an exact Word text anchor. " +
        "Requires exact offsets/text, local approval and post-insert anchor verification. Does not insert paragraph breaks.")]
    public static string WordInsertTextBefore(int documentIndex,
        string expectedDocumentName, int start, string expectedAnchorText,
        string insertText) =>
        InsertAroundAnchor(documentIndex, expectedDocumentName, start,
            expectedAnchorText, insertText, insertBefore: true);

    [McpServerTool, Description(
        "Insert plain text immediately after an exact Word text anchor. " +
        "Requires exact offsets/text, local approval and post-insert anchor verification. Does not insert paragraph breaks.")]
    public static string WordInsertTextAfter(int documentIndex,
        string expectedDocumentName, int start, string expectedAnchorText,
        string insertText) =>
        InsertAroundAnchor(documentIndex, expectedDocumentName, start,
            expectedAnchorText, insertText, insertBefore: false);

    [McpServerTool, Description(
        "Delete an exact Word text range by start/end offsets and expected text. " +
        "Paragraph marks and table-cell markers are protected; local approval and read-back are required.")]
    public static string WordDeleteSelectedText(int documentIndex,
        string expectedDocumentName, int start, int end, string expectedText) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (start < 0 || end <= start || expectedText is null ||
                expectedText.Length > 5000 || end - start != expectedText.Length ||
                expectedText.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0)
                return WordContext.Error("invalid_range",
                    "Deletion requires a nonempty plain-text range of at most 5000 characters.");

            int documentEnd = DocumentEnd(d);
            if (end >= documentEnd)
                return WordContext.Error("protected_document_mark",
                    "The final paragraph mark and document-end markers cannot be deleted.");
            if (!string.Equals(ReadRange(d, start, end), expectedText, StringComparison.Ordinal))
                return WordContext.Error("edit_conflict", "The exact text at the supplied offsets does not match.");

            string originalPath = (string)d.FullName;
            string context = ReadRange(d, Math.Max(0, start - 40),
                Math.Min(documentEnd, end + 40));
            if (!WordContext.Approve("Delete selected Word text",
                $"characters {start}–{end}", expectedText, ""))
                return WordContext.Error("cancelled", "User declined text deletion.");

            ct.ThrowIfCancellationRequested();
            if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalPath))
                return WordContext.Error("scope_changed", "Document identity or write permission changed during confirmation.");
            if (DocumentEnd(d) != documentEnd ||
                !string.Equals(ReadRange(d, start, end), expectedText, StringComparison.Ordinal) ||
                !string.Equals(ReadRange(d, Math.Max(0, start - 40),
                    Math.Min(documentEnd, end + 40)), context, StringComparison.Ordinal))
                return WordContext.Error("edit_conflict", "The target or surrounding context changed during confirmation.");

            object? range = null;
            try
            {
                range = d.Range(start, end);
                ((dynamic)range).Text = "";
                string expectedAfterContext = context.Remove(start - Math.Max(0, start - 40), end - start);
                int afterContextStart = Math.Max(0, start - 40);
                bool verified = DocumentEnd(d) == documentEnd - (end - start) &&
                    string.Equals(ReadRange(d, start, start), "", StringComparison.Ordinal) &&
                    string.Equals(ReadRange(d, afterContextStart,
                        afterContextStart + expectedAfterContext.Length),
                        expectedAfterContext, StringComparison.Ordinal);
                return JsonSerializer.Serialize(new
                {
                    status = verified ? "applied" : "verification_failed",
                    start,
                    deletedLength = end - start,
                    saved = false,
                    verified,
                    automaticRollback = false
                });
            }
            finally { OfficeCom.Release(range); }
        });

    [McpServerTool, Description(
        "Select an exact text range or collapsed cursor position in the open Word document. " +
        "This changes the visible Word selection only; it does not edit document content.")]
    public static string WordSelectCursorRange(int documentIndex,
        string expectedDocumentName, int start, int end, string expectedText) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (start < 0 || end < start || end - start > 5000 ||
                expectedText is null || expectedText.Length != end - start)
                return WordContext.Error("invalid_range",
                    "Use a valid range of at most 5000 characters; start=end selects a cursor position.");
            int documentEnd = DocumentEnd(d);
            if (end > documentEnd ||
                !string.Equals(ReadRange(d, start, end), expectedText, StringComparison.Ordinal))
                return WordContext.Error("edit_conflict",
                    "The supplied range does not match the current document text.");

            object? range = null;
            try
            {
                range = d.Range(start, end);
                ((dynamic)range).Select();
                return JsonSerializer.Serialize(new
                {
                    status = "selected",
                    start,
                    end,
                    text = expectedText,
                    documentChanged = false
                });
            }
            finally { OfficeCom.Release(range); }
        });

    [McpServerTool, Description(
        "Split one ordinary body paragraph at a UTF-16 character offset by inserting a paragraph mark. " +
        "Tables are excluded; exact paragraph text and count are rechecked after local approval.")]
    public static string WordSplitParagraph(int documentIndex,
        string expectedDocumentName, int paragraphIndex,
        string expectedParagraphText, int splitAtCharacterIndex) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (paragraphIndex < 1 || paragraphIndex > (int)d.Paragraphs.Count ||
                string.IsNullOrEmpty(expectedParagraphText) ||
                expectedParagraphText.Length > 10000 ||
                expectedParagraphText.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0 ||
                splitAtCharacterIndex < 1 ||
                splitAtCharacterIndex >= expectedParagraphText.Length ||
                !IsSafeUtf16Boundary(expectedParagraphText, splitAtCharacterIndex))
                return WordContext.Error("invalid_split",
                    "Choose an interior UTF-16 boundary in a plain paragraph of at most 10000 characters.");

            object? paragraph = null;
            object? range = null;
            object? listFormat = null;
            object? point = null;
            try
            {
                paragraph = d.Paragraphs.Item(paragraphIndex);
                dynamic p = paragraph;
                range = p.Range;
                dynamic r = range;
                if ((bool)r.Information(12))
                    return WordContext.Error("table_paragraph_unsupported",
                        "Paragraph splitting inside tables is not supported by this operation.");
                listFormat = r.ListFormat;
                if ((int)((dynamic)listFormat).ListType != 0)
                    return WordContext.Error("list_paragraph_unsupported",
                        "Paragraph splitting in a numbered or bulleted list is refused to avoid changing list numbering.");
                int start = (int)r.Start;
                int end = (int)r.End;
                int count = (int)d.Paragraphs.Count;
                if (!string.Equals(WordContext.CleanText((string)r.Text, 20000),
                    expectedParagraphText, StringComparison.Ordinal))
                    return WordContext.Error("edit_conflict", "Paragraph text changed.");
                int position = start + splitAtCharacterIndex;
                if (position <= start || position >= end - 1 || position >= DocumentEnd(d) - 1)
                    return WordContext.Error("invalid_split", "Split point would touch a paragraph/document marker.");

                string left = expectedParagraphText[..splitAtCharacterIndex];
                string right = expectedParagraphText[splitAtCharacterIndex..];
                string originalPath = (string)d.FullName;
                if (!WordContext.Approve("Split Word paragraph",
                    $"paragraph {paragraphIndex} at character {splitAtCharacterIndex}",
                    expectedParagraphText, left + "\n" + right))
                    return WordContext.Error("cancelled", "User declined paragraph splitting.");

                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalPath))
                    return WordContext.Error("scope_changed", "Document identity or write permission changed during confirmation.");
                if ((int)d.Paragraphs.Count != count ||
                    (int)((dynamic)listFormat).ListType != 0 ||
                    !ParagraphMatches(d, paragraphIndex, start, end, expectedParagraphText))
                    return WordContext.Error("edit_conflict", "Paragraph text, list state or range changed during confirmation.");

                point = d.Range(position, position);
                ((dynamic)point).Text = "\r";
                object? first = null;
                object? second = null;
                object? firstRange = null;
                object? secondRange = null;
                try
                {
                    first = d.Paragraphs.Item(paragraphIndex);
                    second = d.Paragraphs.Item(paragraphIndex + 1);
                    firstRange = ((dynamic)first).Range;
                    secondRange = ((dynamic)second).Range;
                    string firstText = WordContext.CleanText((string)((dynamic)firstRange).Text, 20000);
                    string secondText = WordContext.CleanText((string)((dynamic)secondRange).Text, 20000);
                    bool verified = (int)d.Paragraphs.Count == count + 1 &&
                        firstText == left && secondText == right;
                    return JsonSerializer.Serialize(new
                    {
                        status = verified ? "applied" : "verification_failed",
                        paragraphIndex,
                        newParagraphCount = (int)d.Paragraphs.Count,
                        saved = false,
                        verified,
                        automaticRollback = false
                    });
                }
                finally
                {
                    OfficeCom.Release(secondRange);
                    OfficeCom.Release(firstRange);
                    OfficeCom.Release(second);
                    OfficeCom.Release(first);
                }
            }
            finally
            {
                OfficeCom.Release(point);
                OfficeCom.Release(listFormat);
                OfficeCom.Release(range);
                OfficeCom.Release(paragraph);
            }
        });

    [McpServerTool, Description(
        "Merge two adjacent ordinary body paragraphs by deleting their shared paragraph mark. " +
        "Tables and numbered/bulleted paragraphs are excluded; the first paragraph's style/formatting wins.")]
    public static string WordMergeParagraphs(int documentIndex,
        string expectedDocumentName, int firstParagraphIndex,
        string expectedFirstParagraphText, string expectedFirstStyle,
        string expectedSecondParagraphText, string expectedSecondStyle) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (firstParagraphIndex < 1 ||
                firstParagraphIndex >= (int)d.Paragraphs.Count ||
                string.IsNullOrEmpty(expectedFirstParagraphText) ||
                string.IsNullOrEmpty(expectedSecondParagraphText) ||
                expectedFirstParagraphText.Length > 10000 ||
                expectedSecondParagraphText.Length > 10000 ||
                expectedFirstParagraphText.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0 ||
                expectedSecondParagraphText.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0 ||
                expectedFirstStyle is null || expectedSecondStyle is null)
                return WordContext.Error("invalid_merge", "Invalid adjacent paragraph target or expected style.");

            object? first = null;
            object? second = null;
            object? firstRange = null;
            object? secondRange = null;
            object? marker = null;
            object? firstList = null;
            object? secondList = null;
            try
            {
                first = d.Paragraphs.Item(firstParagraphIndex);
                second = d.Paragraphs.Item(firstParagraphIndex + 1);
                dynamic p1 = first;
                dynamic p2 = second;
                firstRange = p1.Range;
                secondRange = p2.Range;
                dynamic r1 = firstRange;
                dynamic r2 = secondRange;
                if ((bool)r1.Information(12) || (bool)r2.Information(12))
                    return WordContext.Error("table_paragraph_unsupported",
                        "Paragraph merging inside tables is not supported.");
                int start1 = (int)r1.Start, end1 = (int)r1.End;
                int start2 = (int)r2.Start, end2 = (int)r2.End;
                int paragraphCount = (int)d.Paragraphs.Count;
                string text1 = WordContext.CleanText((string)r1.Text, 20000);
                string text2 = WordContext.CleanText((string)r2.Text, 20000);
                string style1 = Convert.ToString(p1.Style) ?? "";
                string style2 = Convert.ToString(p2.Style) ?? "";
                firstList = r1.ListFormat;
                secondList = r2.ListFormat;
                int listType1 = (int)((dynamic)firstList).ListType;
                int listType2 = (int)((dynamic)secondList).ListType;

                if (text1 != expectedFirstParagraphText ||
                    text2 != expectedSecondParagraphText ||
                    style1 != expectedFirstStyle || style2 != expectedSecondStyle ||
                    start2 != end1 || end1 <= start1 ||
                    listType1 != 0 || listType2 != 0 ||
                    !((string)r1.Text).EndsWith("\r", StringComparison.Ordinal))
                    return WordContext.Error("edit_conflict",
                        "Paragraph text, style, adjacency or list state does not match the supplied preconditions.");

                marker = d.Range(end1 - 1, end1);
                if (!string.Equals((string)((dynamic)marker).Text, "\r", StringComparison.Ordinal))
                    return WordContext.Error("invalid_paragraph_marker",
                        "The shared range is not a plain paragraph mark.");

                string originalPath = (string)d.FullName;
                string before = $"First ({style1}): {text1}\nSecond ({style2}): {text2}";
                string after = text1 + text2 + $"\nStyle retained: {style1}";
                if (!WordContext.Approve("Merge adjacent Word paragraphs",
                    $"paragraphs {firstParagraphIndex} and {firstParagraphIndex + 1}",
                    before, after))
                    return WordContext.Error("cancelled", "User declined paragraph merging.");

                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalPath))
                    return WordContext.Error("scope_changed", "Document identity or write permission changed during confirmation.");
                if ((int)d.Paragraphs.Count != paragraphCount ||
                    !ParagraphMatches(d, firstParagraphIndex, start1, end1, expectedFirstParagraphText) ||
                    !ParagraphMatches(d, firstParagraphIndex + 1, start2, end2, expectedSecondParagraphText) ||
                    Convert.ToString(p1.Style) != expectedFirstStyle ||
                    Convert.ToString(p2.Style) != expectedSecondStyle ||
                    (int)((dynamic)firstList).ListType != 0 ||
                    (int)((dynamic)secondList).ListType != 0 ||
                    !string.Equals((string)((dynamic)marker).Text, "\r", StringComparison.Ordinal))
                    return WordContext.Error("edit_conflict", "Paragraph text, style, list state or shared mark changed during confirmation.");

                ((dynamic)marker).Text = "";
                object? merged = null;
                try
                {
                    merged = d.Paragraphs.Item(firstParagraphIndex);
                    string mergedText = WordContext.CleanText(
                        (string)((dynamic)((dynamic)merged).Range).Text, 20000);
                    bool verified = (int)d.Paragraphs.Count == paragraphCount - 1 &&
                        mergedText == text1 + text2;
                    return JsonSerializer.Serialize(new
                    {
                        status = verified ? "applied" : "verification_failed",
                        paragraphIndex = firstParagraphIndex,
                        mergedText,
                        retainedStyle = style1,
                        lostSecondParagraphStyle = style2,
                        saved = false,
                        verified,
                        automaticRollback = false
                    });
                }
                finally { OfficeCom.Release(merged); }
            }
            finally
            {
                OfficeCom.Release(secondList);
                OfficeCom.Release(firstList);
                OfficeCom.Release(marker);
                OfficeCom.Release(secondRange);
                OfficeCom.Release(firstRange);
                OfficeCom.Release(second);
                OfficeCom.Release(first);
            }
        });

    [McpServerTool, Description(
        "Insert a page break at a collapsed position between exact left/right context strings. " +
        "Does not replace text; local approval and the Word page-break marker are verified.")]
    public static string WordInsertPageBreak(int documentIndex,
        string expectedDocumentName, int position,
        string expectedLeftContext, string expectedRightContext) =>
        InsertPageBreakAtOffset(documentIndex, expectedDocumentName,
            position, expectedLeftContext, expectedRightContext,
            breakType: 7);

    [McpServerTool, Description(
        "Insert a section break before or after an exact ordinary body paragraph. " +
        "Supports nextPage, continuous, evenPage and oddPage; section count and SectionStart are read back.")]
    public static string WordInsertSectionBreak(int documentIndex,
        string expectedDocumentName, int paragraphIndex,
        string expectedParagraphText, string placement,
        string breakType, int expectedSectionCount) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            int type = breakType switch
            {
                "nextPage" => 2,       // wdSectionBreakNextPage
                "continuous" => 3,     // wdSectionBreakContinuous
                "evenPage" => 4,       // wdSectionBreakEvenPage
                "oddPage" => 5,        // wdSectionBreakOddPage
                _ => 0
            };
            // PageSetup.SectionStart uses WdSectionStart, not WdBreakType.
            int expectedSectionStart = type switch
            {
                2 => 2, // wdSectionNewPage
                3 => 0, // wdSectionContinuous
                4 => 3, // wdSectionEvenPage
                5 => 4, // wdSectionOddPage
                _ => -1
            };
            if (type == 0 || (placement != "before" && placement != "after") ||
                paragraphIndex < 1 || paragraphIndex > (int)d.Paragraphs.Count ||
                string.IsNullOrEmpty(expectedParagraphText) ||
                expectedParagraphText.Length > 10000 ||
                expectedParagraphText.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0 ||
                expectedSectionCount < 1 || expectedSectionCount > 1000 ||
                (int)d.Sections.Count != expectedSectionCount)
                return WordContext.Error("invalid_section_break",
                    "Use a valid paragraph, placement, breakType (nextPage/continuous/evenPage/oddPage) and current section count.");

            object? paragraph = null;
            object? range = null;
            object? listFormat = null;
            object? point = null;
            try
            {
                paragraph = d.Paragraphs.Item(paragraphIndex);
                dynamic p = paragraph;
                range = p.Range;
                dynamic r = range;
                if ((bool)r.Information(12))
                    return WordContext.Error("table_paragraph_unsupported",
                        "Section breaks inside tables are not supported.");
                listFormat = r.ListFormat;
                if ((int)((dynamic)listFormat).ListType != 0)
                    return WordContext.Error("list_paragraph_unsupported",
                        "Section breaks inside numbered or bulleted paragraphs are refused.");
                int start = (int)r.Start, end = (int)r.End;
                if (WordContext.CleanText((string)r.Text, 20000) != expectedParagraphText)
                    return WordContext.Error("edit_conflict", "Paragraph text changed.");
                int position = placement == "before" ? start : end - 1;
                if (position < start || position >= end)
                    return WordContext.Error("invalid_section_break", "Could not determine a safe paragraph boundary.");

                string originalPath = (string)d.FullName;
                if (!WordContext.Approve("Insert Word section break",
                    $"{breakType} {placement} paragraph {paragraphIndex}",
                    $"{expectedSectionCount} sections; {expectedParagraphText}",
                    $"{expectedSectionCount + 1} sections; section break {breakType}"))
                    return WordContext.Error("cancelled", "User declined section-break insertion.");

                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalPath))
                    return WordContext.Error("scope_changed", "Document identity or write permission changed during confirmation.");
                if ((int)d.Sections.Count != expectedSectionCount ||
                    (int)((dynamic)listFormat).ListType != 0 ||
                    !ParagraphMatches(d, paragraphIndex, start, end, expectedParagraphText))
                    return WordContext.Error("edit_conflict", "Paragraph, list state or section count changed during confirmation.");

                point = d.Range(position, position);
                ((dynamic)point).InsertBreak(type);
                if ((int)d.Sections.Count != expectedSectionCount + 1)
                    return JsonSerializer.Serialize(new
                    {
                        status = "verification_failed",
                        sections = (int)d.Sections.Count,
                        saved = false,
                        automaticRollback = false
                    });

                object? newSection = null;
                object? setup = null;
                try
                {
                    newSection = d.Sections.Item(expectedSectionCount + 1);
                    setup = ((dynamic)newSection).PageSetup;
                    int observedType = (int)((dynamic)setup).SectionStart;
                    bool verified = observedType == expectedSectionStart;
                    return JsonSerializer.Serialize(new
                    {
                        status = verified ? "applied" : "verification_failed",
                        sectionIndex = expectedSectionCount + 1,
                        requestedBreakType = breakType,
                        observedSectionStart = observedType,
                        saved = false,
                        verified,
                        warning = "Section breaks can change page layout and header/footer behavior; inspect the affected sections.",
                        automaticRollback = false
                    });
                }
                finally
                {
                    OfficeCom.Release(setup);
                    OfficeCom.Release(newSection);
                }
            }
            finally
            {
                OfficeCom.Release(point);
                OfficeCom.Release(listFormat);
                OfficeCom.Release(range);
                OfficeCom.Release(paragraph);
            }
        });

    private static string InsertAroundAnchor(int documentIndex, string documentName,
        int start, string anchorText, string insertText, bool insertBefore) =>
        WordContext.Write(documentIndex, documentName, (ct, d) =>
        {
            if (start < 0 || string.IsNullOrEmpty(anchorText) || anchorText.Length > 5000 ||
                anchorText.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0 ||
                string.IsNullOrEmpty(insertText) || insertText.Length > 5000 ||
                insertText.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0)
                return WordContext.Error("invalid_insert",
                    "Anchor and inserted text must be nonempty plain text, each no longer than 5000 characters.");

            int end = start + anchorText.Length;
            int documentEnd = DocumentEnd(d);
            if (end >= documentEnd ||
                !string.Equals(ReadRange(d, start, end), anchorText, StringComparison.Ordinal))
                return WordContext.Error("edit_conflict", "The exact anchor text does not match the supplied offsets.");
            int position = insertBefore ? start : end;
            string originalPath = (string)d.FullName;
            int contextStart = Math.Max(0, start - 40);
            int contextEnd = Math.Min(documentEnd, end + 40);
            string context = ReadRange(d, contextStart, contextEnd);
            string action = insertBefore ? "Insert Word text before anchor" : "Insert Word text after anchor";
            if (!WordContext.Approve(action, $"characters {start}–{end}",
                anchorText, insertBefore ? insertText + anchorText : anchorText + insertText))
                return WordContext.Error("cancelled", "User declined text insertion.");

            ct.ThrowIfCancellationRequested();
            if (!WordContext.IsWritableTarget(d, documentName, originalPath))
                return WordContext.Error("scope_changed", "Document identity or write permission changed during confirmation.");
            if (DocumentEnd(d) != documentEnd ||
                !string.Equals(ReadRange(d, start, end), anchorText, StringComparison.Ordinal) ||
                !string.Equals(ReadRange(d, contextStart, contextEnd), context, StringComparison.Ordinal))
                return WordContext.Error("edit_conflict", "Anchor or surrounding context changed during confirmation.");

            object? point = null;
            object? inserted = null;
            object? anchor = null;
            try
            {
                point = d.Range(position, position);
                ((dynamic)point).Text = insertText;
                int insertedStart = insertBefore ? start : end;
                int anchorStart = insertBefore ? start + insertText.Length : start;
                inserted = d.Range(insertedStart, insertedStart + insertText.Length);
                anchor = d.Range(anchorStart, anchorStart + anchorText.Length);
                bool verified = string.Equals((string)((dynamic)inserted).Text,
                        insertText, StringComparison.Ordinal) &&
                    string.Equals((string)((dynamic)anchor).Text,
                        anchorText, StringComparison.Ordinal);
                return JsonSerializer.Serialize(new
                {
                    status = verified ? "applied" : "verification_failed",
                    insertion = insertBefore ? "before" : "after",
                    insertedStart,
                    insertedLength = insertText.Length,
                    saved = false,
                    verified,
                    automaticRollback = false
                });
            }
            finally
            {
                OfficeCom.Release(anchor);
                OfficeCom.Release(inserted);
                OfficeCom.Release(point);
            }
        });

    private static string InsertPageBreakAtOffset(int documentIndex,
        string documentName, int position, string leftContext,
        string rightContext, int breakType) =>
        WordContext.Write(documentIndex, documentName, (ct, d) =>
        {
            if (position < 0 || (leftContext is null) || (rightContext is null) ||
                leftContext.Length > 80 || rightContext.Length > 80 ||
                (leftContext.Length + rightContext.Length == 0) ||
                leftContext.IndexOfAny(new[] { '\a' }) >= 0 ||
                rightContext.IndexOfAny(new[] { '\a' }) >= 0)
                return WordContext.Error("invalid_break", "Provide a valid insertion offset and up to 80 characters of exact context on either side.");

            int documentEnd = DocumentEnd(d);
            if (position >= documentEnd)
                return WordContext.Error("invalid_break", "Cannot insert a page break at or beyond the final document marker.");
            int leftStart = position - leftContext.Length;
            int rightEnd = position + rightContext.Length;
            if (leftStart < 0 || rightEnd >= documentEnd ||
                !string.Equals(ReadRange(d, leftStart, position), leftContext, StringComparison.Ordinal) ||
                !string.Equals(ReadRange(d, position, rightEnd), rightContext, StringComparison.Ordinal))
                return WordContext.Error("edit_conflict", "The exact left/right context does not match this insertion point.");

            object? probe = null;
            try
            {
                probe = d.Range(position, Math.Min(position + 1, documentEnd));
                if ((bool)((dynamic)probe).Information(12))
                    return WordContext.Error("table_break_unsupported",
                        "Page breaks inside table cells are not supported by this operation.");
            }
            finally { OfficeCom.Release(probe); }

            string originalPath = (string)d.FullName;
            if (!WordContext.Approve("Insert Word page break",
                $"character offset {position}", leftContext + "|" + rightContext,
                leftContext + "|[PAGE BREAK]|" + rightContext))
                return WordContext.Error("cancelled", "User declined page-break insertion.");

            ct.ThrowIfCancellationRequested();
            if (!WordContext.IsWritableTarget(d, documentName, originalPath))
                return WordContext.Error("scope_changed", "Document identity or write permission changed during confirmation.");
            if (DocumentEnd(d) != documentEnd ||
                !string.Equals(ReadRange(d, leftStart, position), leftContext, StringComparison.Ordinal) ||
                !string.Equals(ReadRange(d, position, rightEnd), rightContext, StringComparison.Ordinal))
                return WordContext.Error("edit_conflict", "The insertion context changed during confirmation.");

            object? point = null;
            object? marker = null;
            try
            {
                point = d.Range(position, position);
                ((dynamic)point).InsertBreak(breakType);
                marker = d.Range(position, position + 1);
                string observed = (string)((dynamic)marker).Text;
                bool verified = observed == "\f";
                return JsonSerializer.Serialize(new
                {
                    status = verified ? "applied" : "verification_failed",
                    position,
                    observedMarker = observed,
                    saved = false,
                    verified,
                    automaticRollback = false
                });
            }
            finally
            {
                OfficeCom.Release(marker);
                OfficeCom.Release(point);
            }
        });

    private static List<MatchSpan> ScanMatches(dynamic document, string pattern,
        bool wildcards, bool matchCase, bool matchWholeWord, int limit,
        out int scanEnd, out bool scanTruncated, out bool resultLimited,
        out bool invalidRange)
    {
        object? content = null;
        var matches = new List<MatchSpan>();
        scanEnd = 0;
        scanTruncated = false;
        resultLimited = false;
        invalidRange = false;
        try
        {
            content = document.Content;
            int documentEnd = (int)((dynamic)content).End;
            scanEnd = Math.Min(documentEnd, MaxDocumentScan);
            scanTruncated = documentEnd > scanEnd;
            int cursor = 0;
            while (cursor < scanEnd && matches.Count < limit)
            {
                object? range = null;
                object? find = null;
                try
                {
                    range = document.Range(cursor, scanEnd);
                    dynamic r = range;
                    find = r.Find;
                    dynamic f = find;
                    f.ClearFormatting();
                    f.Text = pattern;
                    f.MatchCase = matchCase;
                    f.MatchWholeWord = matchWholeWord;
                    f.MatchWildcards = wildcards;
                    f.MatchSoundsLike = false;
                    f.MatchAllWordForms = false;
                    f.Forward = true;
                    f.Wrap = 0; // wdFindStop
                    f.Format = false;
                    if (!(bool)f.Execute()) break;

                    int start = (int)r.Start;
                    int end = (int)r.End;
                    if (start < cursor || end <= start || end > scanEnd)
                    {
                        invalidRange = true;
                        break;
                    }
                    matches.Add(new MatchSpan(start, end, (string)r.Text));
                    cursor = end;
                }
                finally
                {
                    OfficeCom.Release(find);
                    OfficeCom.Release(range);
                }
            }
            resultLimited = matches.Count >= limit;
            return matches;
        }
        finally { OfficeCom.Release(content); }
    }

    private static bool SameMatches(IReadOnlyList<MatchSpan> left,
        IReadOnlyList<MatchSpan> right)
    {
        if (left.Count != right.Count) return false;
        for (int i = 0; i < left.Count; i++)
            if (left[i].Start != right[i].Start || left[i].End != right[i].End ||
                !string.Equals(left[i].Text, right[i].Text, StringComparison.Ordinal))
                return false;
        return true;
    }

    private static int DocumentEnd(dynamic document)
    {
        object? content = null;
        try
        {
            content = document.Content;
            return (int)((dynamic)content).End;
        }
        finally { OfficeCom.Release(content); }
    }

    private static string ReadRange(dynamic document, int start, int end)
    {
        object? range = null;
        try
        {
            range = document.Range(start, end);
            return (string)((dynamic)range).Text;
        }
        finally { OfficeCom.Release(range); }
    }

    private static bool ParagraphMatches(dynamic document, int index,
        int expectedStart, int expectedEnd, string expectedText)
    {
        object? paragraph = null;
        object? range = null;
        try
        {
            paragraph = document.Paragraphs.Item(index);
            range = ((dynamic)paragraph).Range;
            dynamic r = range;
            return (int)r.Start == expectedStart && (int)r.End == expectedEnd &&
                string.Equals(WordContext.CleanText((string)r.Text, 20000),
                    expectedText, StringComparison.Ordinal);
        }
        catch { return false; }
        finally
        {
            OfficeCom.Release(range);
            OfficeCom.Release(paragraph);
        }
    }

    private static bool IsSafeUtf16Boundary(string value, int index) =>
        !(char.IsHighSurrogate(value[index - 1]) && char.IsLowSurrogate(value[index]));
}
