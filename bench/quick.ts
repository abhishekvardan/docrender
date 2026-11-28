// Baseline: the "just write a piece of code" approach. One popular library per format, the
// way a developer would do it in an afternoon. Deliberately typical, not deliberately bad.
import * as XLSX from '@e965/xlsx';
import { unzipSync, strFromU8 } from 'fflate';
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs';

export async function quickExtract(name: string, bytes: Uint8Array): Promise<string> {
  const ext = name.split('.').pop()!.toLowerCase();

  if (ext === 'xlsx') {
    // SheetJS: every sheet to CSV.
    const wb = XLSX.read(bytes);
    return wb.SheetNames.map((n) => `# ${n}\n${XLSX.utils.sheet_to_csv(wb.Sheets[n])}`).join('\n\n');
  }

  if (ext === 'pptx') {
    // Unzip and pull every <a:t> run out of each slide.
    const files = unzipSync(bytes);
    const slides = Object.keys(files).filter((f) => /^ppt\/slides\/slide\d+\.xml$/.test(f))
      .sort((a, b) => Number(a.match(/\d+/)![0]) - Number(b.match(/\d+/)![0]));
    return slides.map((f, i) => {
      const text = [...strFromU8(files[f]).matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1]).join(' ');
      return `Slide ${i + 1}: ${text}`;
    }).join('\n\n');
  }

  if (ext === 'pdf') {
    // pdf.js: text content per page.
    const task = getDocument({ data: bytes.slice(), verbosity: 0 });
    const doc = await task.promise;
    const pages: string[] = [];
    for (let p = 1; p <= doc.numPages; p++) {
      const tc = await (await doc.getPage(p)).getTextContent();
      pages.push(tc.items.map((it) => ('str' in it ? it.str : '')).join(' '));
    }
    await task.destroy();
    return pages.join('\n\n');
  }
  throw new Error(`quick script: unsupported ${ext}`);
}
