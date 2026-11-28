---
title: Markdown fixture
tags: [docs, test]
---

# Markdown fixture

A paragraph with **bold**, *italic*, `inline code`, ~~strikethrough~~ and a [link](https://example.org).

## Lists

- Item one
- Item two
  - Nested item

1. First
2. Second

- [x] Done task
- [ ] Open task

## Table

| Format | Engine | Fidelity |
|:--|:--|--:|
| PDF | PDF.js | native |
| DOCX | docx-preview | high |

## Code

```ts
const doc = await renderDocument(el, file);
```

> A blockquote with the searchable needle phrase.

<script>alert('xss')</script>
<img src=x onerror="alert('xss')">
