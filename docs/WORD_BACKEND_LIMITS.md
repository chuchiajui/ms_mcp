# Word MCP provider limits and unimplemented capabilities

Status: source-only development on PR #4. There are 306 Word-specific MCP
method definitions. The 280-row **curated** matrix currently has 274
`code_present_unverified` rows and six `not_implemented` rows. This is NOT a
complete inventory of every Word UI command, nor a verified Word release.

## Still not implemented to full user-visible semantics

| Matrix | Capability | Current partial path | Why it is not marked implemented | Required acceptance |
| --- | --- | --- | --- | --- |
| W-01-018 | Recover AutoRecover files | `WordInspectAutoRecoverConfiguration` only inspects configured interval/path, and hides path unless opted in | No reliable COM recovery-file identity, consent or in-place restoration workflow | Recover a synthetic unsaved document after a controlled crash, distinguish unrelated recovery candidates, guard original bytes and backups |
| W-10-019 | Picture compression | `WordOpenPictureCompressionDialog` opens the native dialog with consent | User, not MCP, selects compression profile and result; the tool does not verify image payload quality or document size | Validate original/cropped versions, effective resolution, size and image preservation using disposable files |
| W-15-004 | Grammar correction suggestions | `WordCheckGrammarText` returns the native Boolean and `WordInspectProofingErrors` provides error ranges | Word COM does not expose Microsoft Editor's full suggestions with reliable replacement metadata | Implement tested Editor-compatible provider or a separately declared model/provider with privacy, locale and provenance boundaries |
| W-15-007 | Complete accessibility check | `WordOpenAccessibilityChecker` opens Word's native checker; alt-text diagnostics also exist | No complete machine-readable inspection result for Word's whole checker, including all story ranges and layout/contrast | Full official rule set, issue location, severity and verified fixes compared against Word |
| W-15-010 | Translation service | No translation provider connected | Requires separately configured service, language pairs, credentials, explicit network permission and data minimization | Secure provider contract, no transmission until explicit consent, error handling and translation QA |
| W-16-015 | Screen reader landmarks | `WordInspectScreenReaderNavigation` inspects headings and bookmarks | Word document structure is not identical to HTML/ARIA landmark navigation; this does not validate output across screen readers | Define output contract and test with Narrator/NVDA and accessible exported formats |

## Source-present but *not* desktop-verified additions

- **Digital signatures:** `WordInspectDigitalSignatures` and `WordSignWithCertificatePicker` use document `Signatures`, certificate picker and `Commit`. Signing requires `MSMCP_ENABLE_WRITES=1`, `MSMCP_ENABLE_FILE_IO=1`, `MSMCP_ENABLE_SIGNATURE_IO=1`, exact document scope and native approval. Never use a real customer certificate during initial testing.
- **Presentation MathML:** `WordImportMathMlFromClipboard` accepts only bounded validated MathML without DTD/external resources. Requires `MSMCP_ENABLE_CLIPBOARD_IO=1`, exact text anchors, explicit consent and attempts to restore the user's clipboard. MathML import uses Word's documented clipboard route. Real conversion and clipboard recovery must be verified.
- **Content controls:** `WordValidateContentControlValue` supports predefined length, required, numeric, date, email and dropdown rules. It is **not** arbitrary XSD, business logic or Custom XML schema validation.

No tool should be marked `locally_verified` without real Windows Word evidence. A passing `npm test` is a source/build/protocol gate, not actual Word integration acceptance.

## Authoritative technical references

- Word COM object model: https://learn.microsoft.com/en-us/office/vba/api/overview/word/object-model
- Document.Signatures: https://learn.microsoft.com/en-us/office/vba/api/word.document.signatures
- Microsoft 365 MathML import and clipboard: https://learn.microsoft.com/en-us/office/math/mathml
- Word Range.Paste: https://learn.microsoft.com/en-us/office/vba/api/word.range.paste
- Word Application.CheckGrammar: https://learn.microsoft.com/en-us/office/vba/api/word.application.checkgrammar
- Office CommandBars.ExecuteMso: https://learn.microsoft.com/en-us/office/vba/api/office.commandbars.executemso
- Microsoft accessibility checker: https://support.microsoft.com/en-us/accessibility/office-accessibility/improve-accessibility-with-the-accessibility-checker
