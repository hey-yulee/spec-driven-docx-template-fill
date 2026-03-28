# Locator Guide

This project supports several ways to locate editable content inside a DOCX template.

## `paraId`

Best when the Word paragraph IDs are stable and already known.

Use when:

- the template version is controlled
- you analyzed the DOCX once and want deterministic filling

Pros:

- precise
- fast
- reliable for fixed templates

Risk:

- template revisions may change the IDs

## `text_anchor`

Find a paragraph by visible text and then target either:

- the anchor itself
- the next paragraph
- content inserted after the anchor

Use when:

- the visible labels are stable
- `paraId` is not available or not trusted

Good for:

- “Student Name”
- “Purpose”
- “Instructor Comment”

## `bookmark`

Use Word bookmarks as anchors when the source template already contains them.

Good for:

- templates prepared specifically for automation
- publisher-controlled templates

## `content_control`

Use structured document tags (`w:sdt`) when the template contains content controls.

Good for:

- enterprise forms
- Word templates authored with content control tooling

## `xpath`

Use XPath-like XML selection when the other locators are not expressive enough.

Good for:

- advanced edge cases
- debugging and migration

Use carefully because it is more coupled to the document XML shape.

## Fallback strategy

A practical pattern is:

1. primary locator: `paraId`
2. fallback: `text_anchor`

This gives you deterministic behavior on known template versions, while still allowing a graceful recovery path for template revisions.
