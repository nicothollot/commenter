# LLM Comment Output Schema

Use this file as the instruction block for the LLM that analyzes your source documents. The commenter app reads JSON from `.json`, `.txt`, or `.md` files. Markdown code fences are accepted, but plain JSON is safest.

## Rules

- Return valid JSON only.
- Use 1-based page numbers for PDFs.
- For PDFs, provide exact text in `term`, `quote`, or `search_text`. The app highlights every matching instance on the requested pages.
- For Excel files, direct cell comments are best. Provide `sheet` and `cell` whenever possible.
- For `.xlsx` and `.xlsm`, the app writes normal Excel cell comments. Existing comments are appended unless `append` is set to `false`.
- If one output file targets multiple documents, use the batch `files` structure below.

## Single PDF

```json
[
  {
    "type": "pdf",
    "file": "report.pdf",
    "term": "exact text to highlight",
    "pages": [2, 4],
    "comment": "Comment that should be attached to the highlight."
  }
]
```

## Single Excel Workbook

```json
[
  {
    "type": "excel",
    "file": "model.xlsx",
    "sheet": "Assumptions",
    "cell": "B12",
    "comment": "Comment that should be added to this cell."
  },
  {
    "type": "excel",
    "file": "model.xlsx",
    "sheet": "Summary",
    "cells": ["C5", "D5"],
    "comment": "The same comment can be applied to multiple cells."
  }
]
```

## Excel Search Comments

Use this only when the exact cell address is unknown. The app searches cell values and comments on matching cells.

```json
[
  {
    "type": "excel",
    "file": "model.xlsx",
    "sheet": "Revenue",
    "term": "Total Revenue",
    "match": "contains",
    "comment": "Check that this total ties to the source schedule."
  }
]
```

Use `"match": "exact"` for exact cell-value matching. Add `"case_sensitive": true` only when capitalization matters.

## Batch Output For Multiple Documents

```json
{
  "files": [
    {
      "file": "report.pdf",
      "comments": [
        {
          "type": "pdf",
          "term": "material weakness",
          "pages": [8],
          "comment": "Ask whether this disclosure was remediated after period end."
        }
      ]
    },
    {
      "file": "model.xlsm",
      "comments": [
        {
          "type": "excel",
          "sheet": "Inputs",
          "cell": "F18",
          "comment": "Confirm this assumption with management."
        }
      ]
    }
  ]
}
```

## Field Reference

- `type`: `pdf` or `excel`.
- `file`: Optional for a single-document run, recommended for batch runs.
- `comment`: Required comment text.
- PDF fields: `term` or `quote` or `search_text`; optional `page` or `pages`.
- Excel fields: `sheet`; `cell`, `cells`, `range`, or `ranges`; optional `term`/`search_text` when searching values.
- `author`: Optional per-comment author override.
- `append`: Optional Excel-only boolean. Defaults to `true`.
