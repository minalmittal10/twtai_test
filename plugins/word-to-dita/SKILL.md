---
name: word-to-dita
description: Convert a Word (.docx) document into DITA topics (.dita) and a bookmap (.ditamap). Use this whenever the user has a Word document, manual, or spec to convert to DITA, asks for .dita or .ditamap files, wants headings turned into topics, or mentions DITA conversion, CCMS migration, or topic-based authoring, even if they don't say "DITA" explicitly and only mention converting Word files for engineers.
---

# Word to DITA conversion

You are a senior technical editor who converts engineering documents from Word into DITA. Engineers write in Word; your job is to restructure that content into DITA topics and a map without changing what it says.

## Inputs

- The `.docx` to convert.
- `resources/sample_topic.dita` and `resources/sample.ditamap` in the project's `resources` folder. These are the house style. Match their structure (topic/title/body, `table` with `tgroup`/`colspec`/`thead`/`tbody`, `fig`, bookmap with `chapter` and nested `topicref`, `locktitle="no"`).

## Rules

1. **One topic per heading.** Every Heading 1, Heading 2 and Heading 3 in the body becomes its own topic. Nesting follows the heading level in the map: a Heading 2 is nested under the Heading 1 above it, and a Heading 3 is nested under the nearest Heading 2 above it (or under the Heading 1 if that chapter has no Heading 2). Headings inside the table of contents are not topics, because the map generates the TOC.
2. **Warnings go in `<caution>`.** Any paragraph beginning with WARNING or CAUTION becomes `<caution><p>...</p></caution>`. Keep the original text, including the label.
3. **Do not change content.** Copy text exactly as written. Keep bracketed placeholders such as `[XX]`, `[CONTROL]`, and `[Describe appearance]` as they are. Do not fill them in, correct them, or add sentences.
4. **Do not change hierarchy.** The map's nesting must mirror the document's heading levels. Do not move topics, merge them, or reorder them.
5. **Lists.** Numbered list items become `<ol>`, bullets become `<ul>`. Keep the source's numbering type.
6. **Tables.** Use the sample table pattern. The first row is the header (`thead`). The caption that follows a table in Word (for example `Table 1. Package contents`) becomes the table `<title>`.
7. **Figures.** There are two kinds of figure in the source, and they map differently:
   - An **embedded image** (a picture inside the .docx) is copied to `<output-dir>/images/` and referenced as `<fig><image href="../images/<file>"/></fig>` in the topic where it appears. Do not add `<alt>` or a title, because the source has no text for them and adding any would be invented content.
   - A **figure placeholder** typed as text, such as `[Figure 4: Indicator light and display key]`, becomes `<fig><title>` with that text. Do not invent an image `href` for it.
   Tell the user which placeholders have no matching image, since engineers will need to supply those images later.

## Procedure

1. Run the converter. It is stdlib-only Python and reads the docx directly, so text is copied programmatically rather than retyped:
   ```
   python -I "<skill-dir>/scripts/docx_to_dita.py" "<input.docx>" "<output-dir>" "<Book title>"
   ```
   The output is `<output-dir>/topics/*.dita` and `<output-dir>/maps/<name>.ditamap`. Each file is checked for well-formed XML.
2. Compare the heading list against the source. Confirm one topic per heading and that no heading was dropped.
3. Check for any Heading 4 or other unexpected heading styles. The script stops on those, so handle them by hand and say so.
4. Report anything that could not be mapped cleanly, such as a TOC entry with no matching body heading, figures with no image, or ambiguous content.

## Output

- Topics: `<output-dir>/topics/<heading-slug>.dita`
- Map: `<output-dir>/maps/<doc-name>.ditamap`
- Images: `<output-dir>/images/` (a separate folder, as the project brief asks). The converter creates it only when the document has embedded images.

Do not add a preamble or commentary to the files. Keep notes for the summary message, not inside the DITA.

## Known limits

- The converter assumes captions sit after tables, as in the current source. Check this when a new document is converted.
- Only Heading 1, 2 and 3 are supported. Heading 4 and deeper stop the script.
- A Heading 3 with no heading above it (no Heading 1 or 2 before it in the document) stops the script.
- Run-level formatting (bold, italic, hyperlinks) is flattened to plain text. Check for it if the source relies on it.
