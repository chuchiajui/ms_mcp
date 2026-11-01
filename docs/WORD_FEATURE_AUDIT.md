# Word capability coverage — source-grounded development matrix

Source-of-truth catalog: [WORD_CAPABILITY_MATRIX.csv](WORD_CAPABILITY_MATRIX.csv) (264 fine-grained capability records, in 16 product domains).

- **52** rows have an MSMCP implementation **in source only**, not Windows/Word verified.
- **212** rows are not yet implemented.
- The first 3 document-discovery / preview tools are shared Office functions and are not separately counted as Word-only features.
- This is a **curated implementation backlog**, not a verbatim transcription of every Excel row in Microsoft's command-ID workbook.
- Word Fluent UI command IDs identify controls, **not guarantees of equivalent public COM automation**.
- Some features may require Office UI automation, Office.js, service APIs or will remain explicitly unsupported.

Official primary data:
- Ribbon UI control IDs: https://github.com/OfficeDev/office-fluent-ui-command-identifiers/blob/main/Microsoft%20365/Current%20Channel/wordcontrols.xlsx
- Word COM/VBA object model: https://learn.microsoft.com/en-us/office/vba/api/overview/word/object-model
- Word VBA documentation: https://learn.microsoft.com/en-us/office/vba/api/word.document

## Status policy

| Status | Meaning |
| --- | --- |
| not_implemented | No dedicated verified capability, even if Word itself offers it |
| code_present_unverified | Tool code exists, but has not passed real Windows/Word integration test |
| locally_verified | Build + relevant targeted fixture tests executed on interactive Windows Word |
| release_verified | Regression, privacy, content preservation and failure-mode acceptance reviewed |
| unsupported | API/provider limitation confirmed and documented |

**Never treat code_present_unverified as production ready.**
**GitHub Actions are forbidden**; do not add workflows or hosted CI. Build and test locally.

## Definition of done for EACH capability

1. Map to a concrete Word object/method, feature ID or other backend.
2. Validate target identity and allowed file boundary before touching it.
3. Document typed parameters, limits, COM restrictions and failure conditions.
4. For mutations require opt-in and local Yes/No confirmation (default No).
5. Compare expected state, apply once, read back, handle non-atomic failure.
6. Test with empty, rich-formatted, tracked-change and protected document fixtures where relevant.
7. Ensure no unintended Save/SaveAs, macro execution or hidden secondary side effects.
8. Record Windows/Office version, build, and acceptance evidence.
9. Only then change the CSV row to locally_verified or release_verified.

## Major gaps still outstanding

Creating/opening/saving/exporting Word documents, print, rich text preservation,
font complex typography, list numbering, sections, headers/footers, table structural
edits, inline images, SmartArt, equations, citations, index, mail merge,
collaboration, accessibility and view/protection settings.

The source implementation is substantially broader than the first prototype,
but **MSMCP does not yet provide full functional parity with Word**.
