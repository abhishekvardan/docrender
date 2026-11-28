# Writing adapters and conversion services

## A custom adapter

```ts
import { registry, type RenderAdapter } from '@abhishekvardanbotta/docrender';

const dicomAdapter: RenderAdapter = {
  id: 'dicom',
  name: 'DICOM viewer',
  formats: ['dicom'],
  fidelity: 'native',
  priority: 10,
  canRender: ({ source }) => source.size === undefined || source.size < 2e9 || 'file too large',
  async render(ctx) {
    const bytes = await ctx.source.bytes();          // or ctx.source.url for streaming
    ctx.progress({ phase: 'parse' });
    const canvas = document.createElement('canvas');
    ctx.container.append(canvas);                     // you own ctx.container (a .dr-surface)
    /* … draw … */
    return {
      pageCount: frames,
      pageUnit: 'page',
      goToPage: (i) => showFrame(i),
      setZoom: (z) => redraw(z),                       // omit → engine applies CSS zoom
      search: undefined,                               // omit → engine searches rendered DOM text
      destroy: () => canvas.remove(),
    };
  },
};

// Lazy registration keeps the engine out of the main bundle:
registry.register({ id: 'dicom', name: 'DICOM viewer', formats: ['dicom'], fidelity: 'native', load: () => import('./dicom-adapter') });
```

## Teaching detection a new format

Detection sniffs magic bytes, containers and text, then falls back to the extension. For a new binary format, pass `format: 'dicom'` in the render options, or run your own `detectFormat` first. Registering a format under `'*'` makes an adapter a catch-all fallback.

## Rules for adapters

1. **Own only `ctx.container`.** Never touch `document.body`, global styles or other ancestors. Scope CSS with your own class prefix.
2. **Release everything in `destroy()`:** object URLs (use `UrlPool`), observers, workers, timers and listeners.
3. **Throw to fall back.** If you throw, the engine clears the surface and tries the next adapter. Return a reason string from `canRender` to decline without counting as a failure.
4. **Report degradations** with `ctx.warn(message)` (unsupported features, approximations) so hosts can show them.
5. **Virtualise.** Mount content near the viewport (`LazyMount`, `VirtualList`) and implement `search` over your model, so content that isn't mounted is still searchable.
6. **Never execute document code.** Sanitise HTML (DOMPurify, plus `verifySanitized`), use sandboxed iframes without `allow-scripts`, and add `rel="noopener noreferrer"` to links.

## Off-main-thread parsing

Add a pure function to `src/worker/tasks.ts` (structured-clonable input and output, no DOM) and call it with `runTask('name', input, { workers: ctx.workers })`. It runs in the shared module worker, or in-thread when workers are unavailable.

## Conversion service contract (`conversionEndpoint`)

The `conversion` adapter is used for legacy binary Office files when an endpoint is configured.

- **Request:** `POST <endpoint>`, `multipart/form-data`, with fields `file` (the document) and `format` (the detected format id).
- **Response:** `200` with the converted PDF bytes (any content type). Anything else makes the engine fall back to in-browser recovery.

A minimal LibreOffice-based service (Node):

```js
import express from 'express';
import multer from 'multer';
import { execFile } from 'node:child_process';
import { mkdtemp, readFile, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const app = express();
app.post('/convert', multer({ limits: { fileSize: 100e6 } }).single('file'), async (req, res) => {
  const dir = await mkdtemp(join(tmpdir(), 'conv-'));
  const input = join(dir, `in.${req.body.format.replace(/[^a-z0-9]/gi, '')}`);
  await writeFile(input, req.file.buffer);
  execFile('soffice', ['--headless', '--norestore', '--convert-to', 'pdf', '--outdir', dir, input], { timeout: 120_000 }, async (err) => {
    if (err) return res.status(422).end();
    res.type('application/pdf').send(await readFile(join(dir, 'in.pdf')));
  });
});
app.listen(3001);
```

Gotenberg (`/forms/libreoffice/convert`) and ONLYOFFICE Document Server's ConvertService work too, with a thin wrapper. Run converters in an isolated container, with no network access, CPU and memory limits, and a request timeout. Office files are untrusted input.

Per-request auth headers can be set with `adapterOptions.conversion.headers`.
