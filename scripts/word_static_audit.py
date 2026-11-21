#!/usr/bin/env python3
"""Repository-only Word MCP catalog consistency checks; does NOT test Microsoft Word.

All operations are repository-only source checks. Hosted CI cannot replace live Word acceptance.
"""
from __future__ import annotations

import csv
from collections import Counter
import pathlib
import re
import sys

ROOT = pathlib.Path(__file__).resolve().parents[1]
CODE_DIR = ROOT / "src" / "MSMCP"
CATALOG = ROOT / "docs" / "WORD_CAPABILITY_MATRIX.csv"
WORD_SOURCE = [
    "WordReadTools.cs",
    "WordAdvancedReadTools.cs",
    "WordWriteTools.cs",
    "WordStructureTools.cs",
    "WordReferenceTools.cs",
    "WordTableStructureTools.cs",
    "WordShapeTools.cs",
    "WordStyleTools.cs",
    "WordFontAdvancedTools.cs",
    "WordTextOperationTools.cs",
    "WordViewLayoutTools.cs",
    "WordListBatchTools.cs",
    "WordFormBatchTools.cs",
    "WordReviewBatchTools.cs",
    "WordContext.cs",
    "WordCoreTools.cs",
    "WordFileLifecycleTools.cs",
    "WordTableEssentialTools.cs",
    "WordLayoutEssentialTools.cs",
    "WordRevisionEssentialTools.cs",
    "WordEverydayFormattingTools.cs",
    "WordProofingEssentialTools.cs",
    "WordGraphicsEssentialTools.cs",
    "WordVariableTools.cs",
    "WordPrintEssentialTools.cs",
    "WordCaptionTools.cs",
    "WordExportEssentialTools.cs",
    "WordRichTextEssentialTools.cs",
    "WordTableConversionTools.cs",
    "WordAcademicReferencesTools.cs",
    "WordDocumentStructureTools.cs",
    "WordPageAndProofingTools.cs",
    "WordPictureReplacementTools.cs",
    "WordStylePageEssentials.cs",
    "WordCompareEssentialTools.cs",
    "WordLegacyFormTools.cs",
    "WordInspectionAndLanguageTools.cs",
    "WordListNavigationEssentials.cs",
    "WordEquationEditTools.cs",
    "WordAdvancedListTools.cs",
    "WordAdvancedContentControlTools.cs",
    "WordNativeChartTools.cs",
    "WordCommentThreadTools.cs",
    "WordAttachedTemplateTools.cs",
    "WordViewVisibilityTools.cs",
    "WordDocumentAuditTools.cs",
    "WordFinishEssentials.cs",
    "WordSmartArtEssentialTools.cs",
    "WordLocalMailMergeTools.cs",
    "WordFinalLayoutTools.cs",
    "WordEmbeddedChartDataTools.cs",
    "WordBibliographyEssentials.cs",
    "WordProtectionEssentialTools.cs",
    "WordCompletionNativeTools.cs",
    "WordMathMlImportTools.cs",
    "WordContentValidationTools.cs",
    "WordLanguageServiceTools.cs",
    "WordImageOptimizationTools.cs",
    "WordOoXmlAccessibilityTools.cs",
    "WordRecoveryCandidateTools.cs",
    "WordMoreEditingTools.cs",
    "WordCombineDocumentsTools.cs",
    "WordWatermarkEssentials.cs",
    "WordVectorIconTools.cs",
    "WordCustomXmlEssentials.cs",
    "WordBuildingBlockEssentials.cs",
]
errors = []

def check(condition: bool, message: str) -> None:
    if not condition:
        errors.append(message)

rows = list(csv.DictReader(CATALOG.open(encoding="utf-8-sig", newline="")))
check(len(rows) >= 260, "Word capability catalog unexpectedly short")
check(len({r["ID"] for r in rows}) == len(rows), "Duplicate Word capability ID")
check(len({r["Category"] for r in rows}) == 16, "Catalog must cover 16 Word domains")

source = "\n".join((CODE_DIR / f).read_text(encoding="utf-8")
                   for f in WORD_SOURCE)
tool_methods = re.findall(r"public static string\s+(Word\w+)\s*\(", source)
tools = set(tool_methods)
check(len(tools) >= 40, "Word MCP tool count unexpectedly low")
duplicate_names = sorted(name for name, count in Counter(tool_methods).items() if count > 1)
check(not duplicate_names,
      "Duplicate Word MCP tool method name(s): " + ", ".join(duplicate_names))
check({"WordSetFloatingShapeAltText", "WordSetFloatingShapeAltTextByAnchorStart"} <= tools,
      "Both scoped floating-shape alt-text methods must keep distinct MCP names")
decorated_methods = re.findall(
    r"\[McpServerTool[^\]]*\][\s\S]{0,350}?public static string\s+(Word\w+)\s*\(",
    source)
check(len(decorated_methods) == len(tool_methods),
      "Every public Word tool method must be MCP-registered")
advanced_font_tools = {
    "WordSetRangeHighlightColor", "WordSetFontStrikeThrough",
    "WordSetFontDoubleStrikeThrough", "WordSetFontSuperscript",
    "WordSetFontSubscript", "WordSetFontCharacterSpacing",
    "WordSetFontScaling", "WordSetFontSmallCaps", "WordSetFontAllCaps",
    "WordSetEastAsianFont",
}
check(advanced_font_tools <= tools, "One or more advanced font tools are missing")
text_operation_tools = {
    "WordFindTextWithWildcards", "WordReplaceAllOccurrences",
    "WordInsertTextBefore", "WordInsertTextAfter",
    "WordDeleteSelectedText", "WordSelectCursorRange",
    "WordSplitParagraph", "WordMergeParagraphs",
    "WordInsertPageBreak", "WordInsertSectionBreak",
}
check(text_operation_tools <= tools, "One or more guarded text-operation tools are missing")
section_layout_tools = {
    "WordSetSectionVerticalAlignment", "WordSetSectionStartMode",
    "WordSetSectionColumnCount",
}
check(section_layout_tools <= tools, "One or more section layout tools are missing")
third_batch_tools = {
    "WordSetViewPrintLayout", "WordSetViewOutline", "WordSetViewDraft",
    "WordSetShowFormattingMarks", "WordSetShowFieldCodes",
    "WordSetParagraphReadingDirection", "WordSetRangeProofingLanguage",
    "WordSetPageGutter", "WordInsertUnicodeSymbol", "WordRemoveHyperlink",
}
check(third_batch_tools <= tools, "Word view/language/layout batch is incomplete")
fourth_batch_tools = {
    "WordAdjustListLevel", "WordRestartNumbering",
    "WordInsertRichTextControl", "WordInsertPlainTextControl",
    "WordInsertDateControl", "WordInsertDropdownControl",
    "WordSetContentControlTitleTag", "WordSetContentControlLocks",
    "WordDeleteComment", "WordInspectReviewerInfo",
}
check(fourth_batch_tools <= tools, "Word list/form/review batch is incomplete")
for fourth_file in ("WordListBatchTools.cs", "WordFormBatchTools.cs", "WordReviewBatchTools.cs"):
    fourth_source = (CODE_DIR / fourth_file).read_text(encoding="utf-8")
    check("WordContext." in fourth_source and
          not re.search(r"\b(?:Shell|Process|Clipboard)\s*\.", fourth_source),
          "Fourth batch must use Word scope and cannot use process/clipboard APIs: " + fourth_file)
check("DeleteRecursively" in (CODE_DIR / "WordReviewBatchTools.cs").read_text(encoding="utf-8"),
      "Word comment delete must use the documented COM API")
check("threaded_comment_unsupported" in (CODE_DIR / "WordReviewBatchTools.cs").read_text(encoding="utf-8"),
      "Comment deletion must refuse threads with replies")
list_source = (CODE_DIR / "WordListBatchTools.cs").read_text(encoding="utf-8")
check("is not (3 or 4 or 5)" in list_source and
      "CanContinuePreviousList" in list_source and
      "ApplyListTemplateWithLevel" in list_source,
      "List restart must constrain list types and check continuation before mutation")
form_source = (CODE_DIR / "WordFormBatchTools.cs").read_text(encoding="utf-8")
check(all(f"controlType: {type_id}" in form_source for type_id in (0, 1, 4, 6)),
      "Form tools must use documented rich/plain/dropdown/date control type IDs")
check("WordContext.Approve" in form_source and
      "WordContext.IsWritableTarget" in form_source and
      "WordContext.Apply" in form_source,
      "Form tools must verify user approval and document identity before mutation")
third_batch_source = (CODE_DIR / "WordViewLayoutTools.cs").read_text(encoding="utf-8")
check("WordContext.Apply" in third_batch_source and
      "WordContext.Approve" in third_batch_source and
      "WordContext.IsWritableTarget" in third_batch_source,
      "Third batch must use approval and post-consent identity checks")
check(not re.search(r"\b(?:Shell|Process|Clipboard)\s*\.", third_batch_source),
      "Third batch must not use shell, process or clipboard commands")
text_source = (CODE_DIR / "WordTextOperationTools.cs").read_text(encoding="utf-8")
check("MaxDocumentScan = 400_000" in text_source and "MaxMatches = 100" in text_source,
      "Word text search/replace bounds are missing")
check("WordContext.Approve" in text_source and
      "WordContext.IsWritableTarget" in text_source and
      "ct.ThrowIfCancellationRequested()" in text_source,
      "Text mutations must require local approval, post-consent scope recheck and cancellation")
check(not re.search(r"\bClipboard\s*\.", text_source),
      "Text operation tools must not access the global clipboard")
# File operations must be confined to the two reviewed classes. Existing tools
# may neither Save/SaveAs nor run macros. All file I/O remains opt-in.
non_file_source = "\n".join((CODE_DIR / f).read_text(encoding="utf-8")
                            for f in WORD_SOURCE
                            if f not in {"WordCoreTools.cs", "WordFileLifecycleTools.cs"})
# JPEG encoder writes a new in-memory image stream; it is not Office COM Save.
# Allow exactly this narrowly audited System.Drawing.Image.Save invocation.
jpeg_encoder_call = "image.Save(output, codec, parameters);"
check(non_file_source.count(jpeg_encoder_call) == 1,
      "JPEG encoder call differs; review file writes and prohibit Office Save")
non_file_source = non_file_source.replace(jpeg_encoder_call, "", 1)
core_source = (CODE_DIR / "WordCoreTools.cs").read_text(encoding="utf-8")
lifecycle_source = (CODE_DIR / "WordFileLifecycleTools.cs").read_text(encoding="utf-8")
check(not re.search(r"\.\s*(?:Save|SaveAs|SaveAs2|Run)\s*\(", non_file_source),
      "Unexpected direct save/SaveAs or macro-run outside reviewed file-I/O tools")
check(len(re.findall(r"\bd\.Save\(\)", core_source)) == 1 and
      not re.search(r"\.\s*(?:SaveAs|SaveAs2|Run)\s*\(", core_source) and
      all(x in core_source for x in (
          "MSMCP_ENABLE_FILE_IO", "WordContext.Approve",
          "WordContext.IsWritableTarget")),
      "Core Word Save must require a separate opt-in, consent, and scope recheck")
check(len(re.findall(r"\.SaveAs2\s*\(", lifecycle_source)) == 2 and
      not re.search(r"\.\s*(?:SaveAs|Run)\s*\(", lifecycle_source) and
      all(x in lifecycle_source for x in (
          "MSMCP_ALLOWED_NEW_FILES", "MSMCP_ENABLE_FILE_IO",
          "MSMCP_ENABLE_WRITES", "WordContext.Approve",
          "File.Move(temporary, path, overwrite: false)",
          "File.Copy(source, destination, overwrite: false)")),
      "File lifecycle must use explicit creation permission and no-overwrite publication")
check(all(name in tools for name in (
    "WordSaveDocument", "WordInsertInlinePicture",
    "WordMergeAdjacentCells", "WordConvertTextToEquation",
    "WordOpenDocument", "WordCreateDocument", "WordCloseSavedDocument",
    "WordSaveAsNewDocx",
    "WordCopySavedDocument", "WordInspectTableSnapshot", "WordDeleteTable",
    "WordDeleteTableRow", "WordDeleteTableColumn", "WordSplitTableCell")),
      "A core Word editing or file workflow tool is missing")
check("Fingerprint(contents)" in source and
      "WordContext.IsWritableTarget" in
          (CODE_DIR / "WordTableEssentialTools.cs").read_text(encoding="utf-8"),
      "Destructive table edits must revalidate the snapshot and document scope")

check(all(name in tools for name in (
    "WordInsertTableAtPosition", "WordSetPaperSizePreset",
    "WordInsertTextBox", "WordSetTextBoxText",
    "WordSetFloatingShapeWrap")),
      "A core Word layout tool is missing")
layout_source = (CODE_DIR / "WordLayoutEssentialTools.cs").read_text(encoding="utf-8")
check("WordContext.IsWritableTarget" in layout_source and
      "WordContext.Approve" in layout_source and
      "WordContext.Apply" in layout_source and
      not re.search(r"\.\s*(?:Save|SaveAs|SaveAs2|Run)\s*\(", layout_source),
      "Word layout tools must use scope and local consent without direct save")
check(all(name in tools for name in (
    "WordRevisionSnapshot",
    "WordAcceptSelectedRevision",
    "WordRejectSelectedRevision",
    "WordAcceptAllRevisions",
    "WordRejectAllRevisions",
    "WordClearDirectCharacterFormatting",
    "WordApplyCharacterStyle",
    "WordSetParagraphBulletOrNumbering",
    "WordConvertEquationDisplay",
    "WordInspectProofingErrors",
    "WordSpellingSuggestions",
    "WordSetInlinePictureCrop",
    "WordMoveFloatingShape",
    "WordInsertBasicShape",
    "WordSetShapeRgbColor",
    "WordListDocumentVariables",
    "WordSetDocumentVariable",
    "WordAddDocumentVariable",
    "WordPrintOneCopy",
    "WordShowPrintPreview",
    "WordInsertTableCaption",
)), "Everyday Word editor tools must be MCP registered")
for file in ("WordRevisionEssentialTools.cs", "WordEverydayFormattingTools.cs",
             "WordGraphicsEssentialTools.cs", "WordVariableTools.cs",
             "WordPrintEssentialTools.cs", "WordCaptionTools.cs"):
    contents = (CODE_DIR / file).read_text(encoding="utf-8")
    check("WordContext.Approve" in contents or "WordContext.Apply" in contents,
          file + " lacks native local approval")
    check(not re.search(r"\.\s*(?:Save|SaveAs|SaveAs2|Run)\s*\(", contents),
          file + " unexpectedly saves or executes macros")
review_source = (CODE_DIR / "WordRevisionEssentialTools.cs").read_text(encoding="utf-8")
check("unsupported_multistory_review" in review_source and
      "revisionText.Length > 3000" in review_source,
      "Revision snapshot and bulk decisions must fail closed on unexamined text")
check("MSMCP_ENABLE_PRINTING" in (CODE_DIR / "WordPrintEssentialTools.cs").read_text(encoding="utf-8"),
      "Physical printing must have a separate opt-in")
check(all(name in tools for name in (
    "WordExportXps", "WordDuplicateFormattedText",
    "WordConvertTableToText", "WordConvertTextToTable")),
      "XPS/rich-text/table-conversion tools must be registered")
rich_source = (CODE_DIR / "WordRichTextEssentialTools.cs").read_text(encoding="utf-8")
check("FormattedText" in rich_source and
      not re.search(r"\bClipboard\s*\.", rich_source),
      "Rich-text copying must not use system clipboard")
xps_source = (CODE_DIR / "WordExportEssentialTools.cs").read_text(encoding="utf-8")
check("ExportAsFixedFormat" in xps_source and
      "File.Move(temp, destination, overwrite: false)" in xps_source and
      "WordContext.IsWritableTarget" in xps_source and
      not re.search(r"\.\s*(?:Save|SaveAs|SaveAs2|Run)\s*\(", xps_source),
      "XPS export must be scope-gated, no-overwrite and never save source DOCX")
table_conversion_source = (CODE_DIR / "WordTableConversionTools.cs").read_text(encoding="utf-8")
check("WordContext.Approve" in table_conversion_source and
      "WordContext.IsWritableTarget" in table_conversion_source,
      "Table conversion must be native-consent and scope gated")
check(all(name in tools for name in (
    "WordInsertBookmarkCrossReference", "WordListCrossReferenceTargets",
    "WordInsertCrossReferenceToTarget", "WordInsertTableOfFigures",
    "WordMarkIndexEntry", "WordInsertAlphabeticIndex",
    "WordSortTableByColumn", "WordSetCustomStyleBase",
    "WordContinuePreviousList"
)), "Word academic references, table sorting and style/list tools must be registered")
academic_source = (CODE_DIR / "WordAcademicReferencesTools.cs").read_text(encoding="utf-8")
structure_source = (CODE_DIR / "WordDocumentStructureTools.cs").read_text(encoding="utf-8")
check("WordContext.Approve" in academic_source and
      "WordContext.IsWritableTarget" in academic_source and
      "GetCrossReferenceItems" in academic_source and
      "TablesOfFigures.Add" in academic_source and
      "Indexes.MarkEntry" in academic_source and
      "Indexes.Add" in academic_source,
      "Academic references must be Word-native, confirmed and scope-checked")
check("WordContext.Approve" in structure_source and
      "WordContext.IsWritableTarget" in structure_source and
      "expectedTableTextSha256" in structure_source and
      "style_base_depth" in structure_source and
      "CanContinuePreviousList" in structure_source,
      "Table sort, style inheritance and list continuation guards missing")
check(all(name in tools for name in (
    "WordConfigureSectionLineNumbering", "WordReadabilityStatistics")),
    "Line numbering/readability tools not registered")
line_source = (CODE_DIR / "WordPageAndProofingTools.cs").read_text(encoding="utf-8")
check("WordContext.Apply" in line_source and
      "WordContext.Read" in line_source and
      "LineNumbering" in line_source and
      "ReadabilityStatistics" in line_source,
      "Line numbering/readability implementation missing or unguarded")
check("bookmark_too_large" in academic_source and
      "eligibleForInsertion" in academic_source and
      "Convert.ToString(items.GetValue(targetIndex))" in academic_source,
      "Cross-reference target checks must not trust truncated text previews")
check("WordReplaceInlinePicture" in tools,
      "Embedded Word picture replacement must be registered")
picture_source = (CODE_DIR / "WordPictureReplacementTools.cs").read_text(encoding="utf-8")
check("WordCoreTools.ApprovedImagePath" in picture_source and
      "WordCoreTools.ImageHash" in picture_source and
      "WordContext.Approve" in picture_source and
      "WordContext.IsWritableTarget" in picture_source and
      "InlineShapes.AddPicture" in picture_source,
      "Image replacement must be exact-allowlisted, content-bound and consent gated")
check(all(name in tools for name in (
    "WordDeleteCustomStyle", "WordSetSectionColumnLayout",
    "WordSetSectionPageBorder", "WordCompareOpenDocuments")),
      "Word page/style/comparison tools must be MCP registered")
page_style_source = (CODE_DIR / "WordStylePageEssentials.cs").read_text(encoding="utf-8")
compare_source = (CODE_DIR / "WordCompareEssentialTools.cs").read_text(encoding="utf-8")
check("WordContext.Apply" in page_style_source and
      "WordContext.IsWritableTarget" in page_style_source and
      "WordContext.Approve" in page_style_source and
      "st.Delete()" in page_style_source and
      "TextColumns" in page_style_source and
      "LineStyle" in page_style_source,
      "Custom style deletion, section columns and page border must preserve consent/scope")
check("WordContext.Approve" in compare_source and
      "WordContext.IsWritableTarget" in compare_source and
      "DocumentAccessPolicy.IsAllowed(originalPath)" in compare_source and
      "DocumentAccessPolicy.IsAllowed(revisedPath)" in compare_source and
      "Destination: 2" in compare_source and
      "CompareDocuments" in compare_source and
      ".Saved" in compare_source and
      not re.search(r"\.\s*(?:Save|SaveAs|SaveAs2|Run)\s*\(", compare_source),
      "Native comparison must use a NEW result and protect both allowlisted originals")
check(all(name in tools for name in (
    "WordListLegacyFormFields", "WordInsertLegacyCheckbox",
    "WordInsertLegacyTextInput", "WordSetLegacyCheckboxState")),
      "Legacy form tools must be discoverable as MCP methods")
legacy_source = (CODE_DIR / "WordLegacyFormTools.cs").read_text(encoding="utf-8")
check("WordContext.Read" in legacy_source and
      "WordContext.Apply" in legacy_source and
      "WordContext.Approve" in legacy_source and
      "WordContext.IsWritableTarget" in legacy_source and
      "Type: fieldType" in legacy_source and
      "InsertLegacyField(" in legacy_source,
      "Legacy form tools must use one consent-gated insertion path")
check(all(name in tools for name in (
    "WordInspectCompatibilityMode", "WordInspectRangeProofingLanguage",
    "WordInspectPermissionStatus", "WordInspectPrivacyMetadata",
    "WordThesaurusSuggestions", "WordSetLegacyTextInputResult",
    "WordInspectLegacyTextInputOptions", "WordSetLegacyTextInputDefault")),
      "Word inspection and legacy text input tools must be registered")
inspection_source = (CODE_DIR / "WordInspectionAndLanguageTools.cs").read_text(encoding="utf-8")
check(inspection_source.count("WordContext.Read(") >= 6 and
      inspection_source.count("WordContext.Apply(") == 2 and
      "WordContext.Write(" in inspection_source and
      not re.search(r"\.\s*(?:Save|SaveAs|SaveAs2|Run)\s*\(", inspection_source),
      "Word inspection tools must be read-only except for opt-in legacy text edits")
check(all(x in inspection_source for x in (
    "d.CompatibilityMode", "r.LanguageIDFarEast",
    "d.Permission", "d.BuiltInDocumentProperties",
    "SynonymInfo(", "f.Result = newResult", "t.Default = newDefault")),
      "Word diagnostic and legacy text tools must use native COM operations")
check(all(name in tools for name in (
    "WordInspectListLevelIndents", "WordSetListLevelIndents", "WordSetNavigationPane",
    "WordReplaceEquationExpression")),
      "List/navigation/equation tools missing from registered Word surface")
list_nav_source = (CODE_DIR / "WordListNavigationEssentials.cs").read_text(encoding="utf-8")
math_edit_source = (CODE_DIR / "WordEquationEditTools.cs").read_text(encoding="utf-8")
check("WordContext.Apply" in list_nav_source and
      "WordContext.Write" in list_nav_source and
      "ListLevels" in list_nav_source,
      "List indentation/navigation must be scoped and read-back checked")
check("WordContext.Approve" in math_edit_source and
      "WordContext.IsWritableTarget" in math_edit_source and
      "partial_failure" in math_edit_source and
      "BuildUp()" in math_edit_source,
      "Equation replacement must be consented with partial-failure reporting")
check(all(name in tools for name in (
    "WordInspectDocumentListTemplates",
    "WordInspectDocumentListLevel",
    "WordCreateOutlineListTemplate",
    "WordApplyDocumentListTemplate",
    "WordSetListLevelNumberFormat",
    "WordSetListLevelNumberStyle",
    "WordSetListLevelTrailingCharacter",
    "WordSetListLevelStartAt",
    "WordSetListLevelTabPosition",
    "WordSetListLevelNumberAlignment",
    "WordInspectContentControlOptions",
    "WordAddContentControlOption",
    "WordRenameContentControlOption",
    "WordSetContentControlOptionValue",
    "WordDeleteContentControlOption",
    "WordClearContentControlOptions",
    "WordSelectContentControlOption",
    "WordMoveContentControlOptionUp",
    "WordMoveContentControlOptionDown",
    "WordInspectAdvancedControlSettings",
    "WordSetContentControlAppearance",
    "WordSetContentControlColor",
    "WordSetDateControlDisplayFormat",
    "WordSetDateControlStorageFormat",
    "WordSetDateControlLocale",
)), "Advanced list/content-control tool count or registration incomplete")
advanced_lists = (CODE_DIR / "WordAdvancedListTools.cs").read_text(encoding="utf-8")
advanced_controls = (CODE_DIR / "WordAdvancedContentControlTools.cs").read_text(encoding="utf-8")
check("d.ListTemplates" in advanced_lists and
      "WordContext.Apply" in advanced_lists and
      "WordContext.Approve" in advanced_lists and
      "WordContext.IsWritableTarget" in advanced_lists and
      "ApplyListTemplateWithLevel" in advanced_lists and
      "ListLevels" in advanced_lists,
      "Advanced list template operations must be bounded and consented")
check("SHA256.HashData" in advanced_controls and
      "WordContext.Approve" in advanced_controls and
      "WordContext.IsWritableTarget" in advanced_controls and
      "XMLMapping" in advanced_controls and
      "mapped_xml_unsupported" in advanced_controls and
      "invoked_unverified" in advanced_controls and
      "DropdownChange(" in advanced_controls,
      "Dropdown changes must compare complete option snapshots and reject mapped XML")
check(all(x in advanced_controls for x in (
      "e.Delete()", "e.MoveUp()", "e.MoveDown()", "e.Select()",
      "options.Add(", "DateDisplayFormat", "DateStorageFormat",
      "DateDisplayLocale", "Appearance", "Color")),
      "Dropdown/date-control operations must use native Word APIs")
check(all(name in tools for name in (
    "WordListNativeCharts",
    "WordInspectNativeInlineChart",
    "WordInspectNativeFloatingChart",
    "WordInsertNativeInlineChart",
    "WordInsertNativeFloatingChart",
    "WordSetNativeChartType",
    "WordSetNativeChartStyle",
    "WordSetNativeChartTitleVisibility",
    "WordSetNativeChartTitleText",
    "WordSetNativeChartLegendVisibility",
    "WordSetNativeChartLegendPosition",
    "WordSetNativeChartPlotBy",
    "WordListCommentThreads",
    "WordInspectCommentThread",
    "WordReplyToCommentThread",
    "WordSetCommentThreadDone",
    "WordInspectAttachedTemplate",
    "WordListAttachedTemplateAutoText",
    "WordAttachLocalDotx",
    "WordInspectViewVisibility",
    "WordSetViewShowBookmarks",
    "WordSetViewShowHiddenText",
)), "New native chart/comment/template/view MCP tools missing")
check(all("WordContext." in (CODE_DIR / name).read_text(encoding="utf-8")
          for name in ("WordNativeChartTools.cs", "WordCommentThreadTools.cs",
                       "WordAttachedTemplateTools.cs", "WordViewVisibilityTools.cs")),
      "New Word tools must use centralized Word document scope")
check(all(x in (CODE_DIR / "WordAttachedTemplateTools.cs").read_text(encoding="utf-8")
          for x in ("MSMCP_ALLOWED_TEMPLATES", "SHA256.HashData",
                    "FileAttributes.ReparsePoint", "WordContext.Approve")),
      "New template attachment requires exact path/hash/consent")
check(all(x in (CODE_DIR / "WordNativeChartTools.cs").read_text(encoding="utf-8")
          for x in ("InlineShapes.AddChart(", "Shapes.AddChart2(",
                    "WordContext.Approve", "WordContext.Apply")),
      "Chart insert/format must be consent gated")
check(all(name in tools for name in (
    "WordAuditInlinePictureAltText",
    "WordSetInlinePictureAltText",
    "WordAuditFloatingShapeAltText",
    "WordSetFloatingShapeAltText",
    "WordInspectDocumentNormalStyle",
    "WordInspectMailMergeConfiguration",
    "WordInspectContentControlValidity",
)), "Word document diagnostics and alt-text tools not registered")
audit_source = (CODE_DIR / "WordDocumentAuditTools.cs").read_text(encoding="utf-8")
check("WordContext.Apply" in audit_source and
      "WordContext.Read" in audit_source and
      "WordContext.Write" in audit_source and
      "WordContext.IsWritableTarget" not in audit_source and
      "WordContext.Apply(ct" in audit_source and
      "AlternativeText" in audit_source and
      "MailMerge" in audit_source,
      "Audit tool writes must use centralized scoped consent and read-back")
check(all(name in tools for name in (
    "WordInspectActiveTheme",
    "WordApplyInstalledTheme",
    "WordInspectFinalStatus",
    "WordMarkDocumentFinal",
    "WordUndoRedoSnapshot",
    "WordUndoLastAction",
    "WordRedoLastAction",
    "WordSetDocumentNormalFontName",
    "WordSetDocumentNormalFontSize",
    "WordAddRubyPhoneticGuide",
    "WordListSmartArtLayouts",
    "WordInspectInlineSmartArt",
    "WordInsertInlineSmartArt",
    "WordSetSmartArtNodeText",
    "WordInspectMergeReady",
    "WordAttachLocalCsvMergeSource",
    "WordMergeCsvToNewDocument",
    "WordSetTwoLinesInOne",
    "WordGroupTwoFloatingShapes",
    "WordInsertNestedTable",
    "WordApplyLocalDocumentTheme",
    "WordApplyQuickStyleSet",
    "WordInspectEmbeddedChartCell",
    "WordSetEmbeddedChartCellNumber",
    "WordListBibliographySources",
    "WordInsertExistingBibliographyCitation",
    "WordAddBibliographyBookSource",
    "WordEnforceLocalPasswordProtection",
    "WordRemoveLocalPasswordProtection",
)), "Completion batch's 28 native Word tools must all be MCP registered")
for code_file in (
    "WordFinishEssentials.cs", "WordSmartArtEssentialTools.cs",
    "WordLocalMailMergeTools.cs", "WordFinalLayoutTools.cs",
    "WordEmbeddedChartDataTools.cs", "WordBibliographyEssentials.cs",
    "WordProtectionEssentialTools.cs",
):
    code = (CODE_DIR / code_file).read_text(encoding="utf-8")
    check("WordContext." in code, code_file + " must use document access policy")
    check(not re.search(r"\.\s*(?:Save|SaveAs|SaveAs2|Run)\s*\(",code),
          code_file + " must not automatically save or execute macros")
bibliography_source = (CODE_DIR / "WordBibliographyEssentials.cs").read_text(encoding="utf-8")
check("d.Bibliography" in bibliography_source and
      "app=d.Application" not in bibliography_source and
      "WordContext.Approve" in bibliography_source and
      "WordContext.IsWritableTarget" in bibliography_source and
      "new XElement(" in bibliography_source,
      "Bibliography sources must be document-scoped, consented and XML-escaped")

completion_source = (CODE_DIR / "WordCompletionNativeTools.cs").read_text(encoding="utf-8")
check(all(name in tools for name in (
    "WordInspectAutoRecoverConfiguration",
    "WordCheckGrammarText",
    "WordInspectDigitalSignatures",
    "WordSignWithCertificatePicker",
    "WordOpenPictureCompressionDialog",
    "WordOpenAccessibilityChecker",
    "WordInspectScreenReaderNavigation",
    "WordValidateContentControlStructure",
)), "Native Word completion batch must be MCP-registered")
check("MSMCP_ENABLE_SIGNATURE_IO" in completion_source and
      "MSMCP_ENABLE_FILE_IO" in completion_source and
      "WordContext.IsWritableTarget" in completion_source and
      "WordContext.Approve" in completion_source,
      "Digital signatures must require separate file and signature opt-ins")
check("MSMCP_ENABLE_NATIVE_UI" in completion_source and
      "ui_invoked_not_verified" in completion_source,
      "Native Office dialogs must not claim successful document transformation")


language_code = (CODE_DIR / "WordLanguageServiceTools.cs").read_text(encoding="utf-8")
check("WordAzureTranslateRange" in tools and
      "MSMCP_ENABLE_TRANSLATION_NETWORK" in language_code and
      "MSMCP_AZURE_TRANSLATOR_KEY" in language_code and
      "WordContext.Approve" in language_code and
      "WordContext.Read" in language_code and
      "WordLocalGrammarSuggestions" in tools and
      "127.0.0.1:8081" in language_code and
      "UseProxy = false" in language_code and
      "AllowAutoRedirect = false" in language_code and
      "preview_only" in language_code and
      "suggestions_only" in language_code,
      "Language services require opt-ins, exact scope, fixed providers and no auto-edits")
image_code = (CODE_DIR / "WordImageOptimizationTools.cs").read_text(encoding="utf-8")
check("WordOptimizeEmbeddedJpegsToNewDocx" in tools and
      "MSMCP_ENABLE_IMAGE_REENCODE" in image_code and
      "FileMode.CreateNew" in image_code and
      "SHA256.HashData" in image_code and
      "WordContext.Approve" in image_code and
      "ZipArchive" in image_code and
      "originalModified = false" in image_code,
      "Image compression must be opt-in, non-overwriting and integrity checked")
accessibility_code = (CODE_DIR / "WordOoXmlAccessibilityTools.cs").read_text(encoding="utf-8")
check("WordAuditSavedDocxAccessibility" in tools and
      "WordListSavedDocxLandmarks" in tools and
      "DtdProcessing.Prohibit" in accessibility_code and
      "WordContext.Read" in accessibility_code and
      "saved_docx_only" in accessibility_code and
      "partial_ooxml_accessibility_audit" in accessibility_code,
      "Accessibility inspection must be read-only, XML-safe and scoped")
recovery_code = (CODE_DIR / "WordRecoveryCandidateTools.cs").read_text(encoding="utf-8")
check("WordPreserveAutoRecoverCandidate" in tools and
      "WordOpenApprovedRecoveryCandidate" in tools and
      "MSMCP_ENABLE_RECOVERY_IO" in recovery_code and
      "MSMCP_ALLOWED_RECOVERY_FILES" in recovery_code and
      "FileMode.CreateNew" in recovery_code and
      "SHA256.HashData" in recovery_code and
      "WordContext.Approve" in recovery_code and
      "ReadOnly: true" in recovery_code,
      "Recovery must be exact-scope, consented, read-only and non-overwriting")
control_validator = (CODE_DIR / "WordContentValidationTools.cs").read_text(encoding="utf-8")
check("WordValidateContentControlValue" in tools and
      "expectedControlId" in control_validator and
      "RegexOptions.CultureInvariant" in control_validator and
      "TimeSpan.FromMilliseconds(100)" in control_validator and
      "WordContext.Read" in control_validator and
      "bounded_rule_validation_only" in control_validator and
      "code_present_unverified" in {r["MSMCP status"] for r in rows},
      "Content-control rule validation must be bounded, scoped, timeout-limited and honestly labeled")
mathml_source = (CODE_DIR / "WordMathMlImportTools.cs").read_text(encoding="utf-8")
check("WordImportMathMlFromClipboard" in tools and
      "DtdProcessing.Prohibit" in mathml_source and
      "MSMCP_ENABLE_CLIPBOARD_IO" in mathml_source and
      "Clipboard.GetDataObject()" in mathml_source and
      "Clipboard.SetDataObject" in mathml_source and
      "WordContext.IsWritableTarget" in mathml_source and
      "WordContext.Approve" in mathml_source and
      "native_equation_present_unverified" in mathml_source,
      "MathML importer must guard DTD, clipboard, explicit consent, stale document and read-back")
check("recoveryPathConfigured" in completion_source and
      "grammarPassed" in completion_source and
      "navigation_outline_only" in completion_source,
      "Diagnostic tools must explicitly bound their coverage and claims")
check("PasswordDialog" in (CODE_DIR / "WordProtectionEssentialTools.cs").read_text(encoding="utf-8"),
      "Password protection needs a native masked dialog, not MCP arguments")
check("IsLinked" in (CODE_DIR / "WordEmbeddedChartDataTools.cs").read_text(encoding="utf-8"),
      "Chart data must reject external linked Excel workbooks")
check(all(name in tools for name in (
    "WordMoveFormattedTextSpan",
    "WordSetTextAnimation",
    "WordApplyHeadingNumbering",
)), "Move/animation/heading methods must be registered")
check(all(name in tools for name in (
    "WordCombineOpenDocumentsToNew",
    "WordInsertPrimaryHeaderTextWatermark",
    "WordInsertPrimaryHeaderImageWatermark",
    "WordInsertSanitizedSvgIcon",
)), "Word combine/watermark/SVG icons must be MCP-registered")
check(all(name in tools for name in (
    "WordListDocumentCustomXmlParts", "WordAddDocumentCustomXmlPart",
    "WordBindControlToCustomXmlPart", "WordListAttachedBuildingBlocks",
    "WordInsertAttachedBuildingBlock"
)), "Word Custom XML/BuildingBlock methods must be registered")
check("DtdProcessing.Prohibit" in (CODE_DIR / "WordCustomXmlEssentials.cs").read_text(encoding="utf-8") and
      "MSMCP_ENABLE_CUSTOM_XML" in (CODE_DIR / "WordCustomXmlEssentials.cs").read_text(encoding="utf-8"),
      "Custom XML writes must reject DTD and require independent opt-in")
check("MSMCP_ENABLE_BUILDING_BLOCKS" in
      (CODE_DIR / "WordBuildingBlockEssentials.cs").read_text(encoding="utf-8"),
      "BuildingBlock insertion must be explicitly enabled")
check("ExportAsFixedFormat" in source, "PDF export API missing")
check("WordAppendTableRow" in source and "WordAppendTableColumn" in source,
      "Word table structure editing tools missing")
check("WordInspectTableCellFormatting" in source and "WordSetTableCellShadingColor" in source and
      "WordSetTableCellBorderStyle" in source,
      "Word table cell formatting tools missing")
check("WordUnlinkField" in source,
      "Word field unlink tool missing")
check("WordInsertSafeField" in source,
      "Safe Word field insertion tool missing")
check("WordUpdateSafeFields" in source,
      "Safe Word field update tool missing")
check("WordReadDocumentProperties" in source and "WordReadDocumentProtection" in source,
      "Word document metadata/protection read tools missing")
check("WordSetSectionHeaderFooterMode" in source and "WordSetHeaderFooterLinkToPrevious" in source,
      "Word section header/footer mode and linkage tools missing")
check("WordInsertPageNumberField" in source,
      "Word page field insertion tool missing")
check("WordSetParagraphBorderLineStyle" in source,
      "Word paragraph border line-style tool missing")
check("WordSetParagraphShadingColor" in source and "WordAddParagraphTabStop" in source,
      "Word paragraph shading/tab-stop tools missing")
check("WordSetTableAutoFitBehavior" in source,
      "Word table AutoFit behavior tool missing")
check("WordSetTableRowHeight" in source and "WordSetTableColumnWidth" in source and
      "WordSetFirstRowRepeatHeader" in source, "Word table dimension tools missing")
check("WordRenameCustomParagraphStyle" in source,
      "Word custom paragraph style rename missing")
check("WordCreateParagraphStyle" in source and "WordSetCustomParagraphStyleFont" in source,
      "Word custom style editing tools missing")
check("WordResizeInlineShapeWidth" in source and "WordSetFloatingShapeAltText" in source,
      "Word shape editing tools missing")
check("File.Move(temporary, path, overwrite: false)" in source,
      "Safe, no-overwrite PDF export commit is missing")
check("IsWritableTarget(d, " in source, "Post-confirmation document identity gate missing")
check("WordContext.Write" in source, "Write entrypoint missing")
check("WordContext.Read" in source, "Read entrypoint missing")

mapped = {r["MCP tool"] for r in rows if r["MCP tool"]}
for name in sorted(mapped - tools):
    errors.append("Catalog maps to non-existent Word tool: " + name)
for row in rows:
    check(row["MSMCP status"] in {
        "not_implemented", "code_present_unverified",
        "locally_verified", "release_verified", "unsupported"},
        "Unknown catalog status at " + row["ID"])
    if row["MSMCP status"] == "code_present_unverified":
        check(bool(row["MCP tool"]), "Source-mapped row has no tool: " + row["ID"])
    if row["MSMCP status"] in {"locally_verified", "release_verified"}:
        errors.append("Verified status has no attached Windows/Word acceptance proof: " + row["ID"])

context = (CODE_DIR / "WordContext.cs").read_text(encoding="utf-8")
check("DocumentAccessPolicy.IsAllowed" in context, "Word path scope gate missing")
check("MSMCP_ENABLE_WRITES" in context, "Word write opt-in gate missing")
check("MessageBoxDefaultButton.Button2" in context, "Local confirmation must default to No")
check("ct.ThrowIfCancellationRequested()" in context, "Cancellation gate missing")
check("edit_conflict" in context, "Conflict detection missing")
check("verification_failed" in context, "Read-after-write verification missing")
check("OfficeCom.RunInSta" in context, "COM calls must be serialized")

# Prevent a regression discovered by real Windows /warnaserror compilation:
# passing a dynamic COM document into an otherwise static Apply call makes
# C# dynamically dispatch the whole invocation and rejects delegate arguments.
check(not re.search(
    r"WordContext\.Apply\(ct,\s*(?:d|doc|document)\s*,", source),
    "WordContext.Apply must statically bind the document argument (cast to object)")
text_ops = (CODE_DIR / "WordTextOperationTools.cs").read_text(encoding="utf-8")
check(not re.search(r"ScanMatches\(d\s*,", text_ops),
      "ScanMatches must statically bind its out/discard arguments")


# The MCP smoke test must not silently revert to the obsolete 302-tool count.
smoke = (ROOT / "scripts" / "smoke.py").read_text(encoding="utf-8")
check('len(source_methods) == 313' in smoke and
      'len(expected_names) == 320' in smoke and
      'expected_names - normalized' in smoke and
      'normalized - expected_names' in smoke and
      'MSMCP_ENABLE_TRANSLATION_NETWORK' in smoke and
      'MSMCP_AZURE_TRANSLATOR_KEY' in smoke,
      "MCP smoke test must compare full source names with all 320 tools and clear network secrets")

if errors:
    for error in errors:
        print("FAIL:", error, file=sys.stderr)
    raise SystemExit(1)

impl = sum(r["MSMCP status"] == "code_present_unverified" for r in rows)
print(f"PASS: {len(rows)} catalog entries / 16 domains, "
      f"{impl} code-present (UNVERIFIED), {len(tools)} Word tool methods.")
print("This is a source audit only. Compile and real Word tests remain required.")
