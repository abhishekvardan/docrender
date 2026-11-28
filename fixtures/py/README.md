---
title: Release notes
version: 2.4.0
---
# Release notes 2.4.0

> Highlights of this release.

## Features

- [x] Streaming exports
- [x] **Bold** and *italic* and ~~strike~~
- [ ] Offline mode

## Compatibility

| Platform | Status | Notes |
|---|:---:|---|
| Windows | ✅ | 10 and 11 |
| macOS | ✅ | 13+ |
| Linux | ⚠️ | glibc 2.31+ |

## Code

```ts
import { renderDocument } from 'docrender';
await renderDocument(el, file);
```

Raw HTML is sanitised: <span style="color:red">red</span> <img src=x onerror=alert(1)>

Autolink: https://example.org
