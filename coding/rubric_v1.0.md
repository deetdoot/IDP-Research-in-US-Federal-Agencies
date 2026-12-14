# Coding rubric v1.0

Fields shown to coder: use_case_name, problem_solved, system_outputs, HI_justification

## Screening
A row is included only if it meets S1 or S2 and S4, and none of S3 or S5.

- **S1** (include): The system takes documents as input: PDFs (scanned or digital), images of documents, or Word files.
- **S2** (include): The text says "documents" or "forms" without naming a format.
- **S3** (exclude): The input is not a document, such as spreadsheets, emails or database records. "Records" means database rows unless the text says they are documents.
- **S4** (include): The system extracts content from the documents, by any method (OCR or otherwise).
- **S5** (exclude): The system only searches, summarizes or chats over documents without extracting content.

## Tiers

### T1 Pure Capture
**Definition:** The system turns document images into text with OCR, and it may also pull out specific keys, fields or tables. It doesn't interpret what the content means.

**Example:** OCR of a whole scanned document, or extracting specific fields or tables from it.

### T2 Semantic Classification
**Definition:** The system uses the captured text to work out what something is. That can be the document's type, or what a field means, such as recognising that a name is PII. T2 includes T1.

**Example:** Sorting incoming documents by type based on their OCR text, or flagging PII fields.

**Question (q_T2, field: any):** Does the text say the system identifies what a document or field is, such as its type or that it's PII? If yes, T2. If it only converts or extracts text, fields or tables, T1.

### T3 Evidence Grounding
**Definition:** The system produces an analysis or answer and points back to the specific text spans that support it. Showing only a bounding box or where the data came from is not enough.

**Example:** A financial analysis of an annual statement that links to the spans it's based on.

**Question (q_T3, field: any):** Does the text say the system points to specific text spans to back up its output? If yes, T3. A bounding box or source location alone stays T2.

### T4 Decision Support
**Definition:** T4 is coded only from HI_justification: the column states the output recommends or informs a decision made by a human. Blank or denying HI_justification = not T4. Parasuraman levels 2–5.

**Example:** Recommending whether to grant VA benefits or a USCIS immigration benefit.

**Question (q_T4, field: HI_justification):** T4 is coded only from HI_justification: the column states the output recommends or informs a decision made by a human. Blank or denying HI_justification = not T4.

### T5 Autonomous Decision
**Definition:** The system makes the decision and acts with no human involved. Levels 6–10.

**Example:** A process the system carries out on its own, start to finish.

**Question (q_T5, field: any):** Does the text say the system makes the decision with no human approving it? If yes, T5. If it's unclear, the coder uses judgment.
