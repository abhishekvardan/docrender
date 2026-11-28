// Built-in adapter registrations. Each `load` is a dynamic import, so bundlers split every
// engine into its own chunk and an application only downloads what it opens.
import type { AdapterRegistration } from '../core/types';

const pick = <K extends string>(key: K) => (m: Record<K, unknown>) => m[key] as never;

export const BUILTIN_ADAPTERS: AdapterRegistration[] = [
  { id: 'pdfjs', name: 'PDF.js', formats: ['pdf'], fidelity: 'native', priority: 100, load: () => import('./pdf').then(pick('pdfAdapter')) },
  { id: 'docx-preview', name: 'docx-preview', formats: ['docx'], fidelity: 'high', priority: 50, load: () => import('./docx').then(pick('docxAdapter')) },
  { id: 'docrender-xlsx', name: 'docrender SpreadsheetML renderer', formats: ['xlsx'], fidelity: 'high', priority: 10, load: () => import('./sheet/index').then(pick('xlsxAdapter')) },
  { id: 'sheetjs', name: 'SheetJS CE (values & layout)', formats: ['xls', 'ods', 'xlsx'], fidelity: 'structural', priority: 0, load: () => import('./sheet/index').then(pick('sheetjsAdapter')) },
  { id: 'docrender-pptx', name: 'docrender PresentationML renderer', formats: ['pptx'], fidelity: 'high', priority: 10, load: () => import('./pptx/index').then(pick('pptxAdapter')) },
  { id: 'docrender-odt', name: 'docrender OpenDocument Text renderer', formats: ['odt'], fidelity: 'high', priority: 10, load: () => import('./odf').then(pick('odtAdapter')) },
  { id: 'docrender-odp', name: 'docrender OpenDocument Presentation renderer', formats: ['odp'], fidelity: 'high', priority: 10, load: () => import('./odf').then(pick('odpAdapter')) },
  { id: 'docrender-rtf', name: 'docrender RTF renderer', formats: ['rtf'], fidelity: 'high', priority: 10, load: () => import('./rtf').then(pick('rtfAdapter')) },
  { id: 'docrender-epub', name: 'docrender EPUB renderer', formats: ['epub'], fidelity: 'native', priority: 10, load: () => import('./epub').then(pick('epubAdapter')) },
  { id: 'conversion', name: 'Server conversion → PDF', formats: ['doc', 'ppt', 'xls'], fidelity: 'high', priority: -100, load: () => import('./conversion').then(pick('conversionAdapter')) },
  { id: 'legacy-doc-text', name: 'Word 97-2003 text recovery', formats: ['doc'], fidelity: 'text', load: () => import('./legacy').then(pick('legacyDocAdapter')) },
  { id: 'legacy-ppt-text', name: 'PowerPoint 97-2003 content recovery', formats: ['ppt'], fidelity: 'text', load: () => import('./legacy').then(pick('legacyPptAdapter')) },
  { id: 'text', name: 'Plain text', formats: ['txt'], fidelity: 'native', load: () => import('./text/index').then(pick('textAdapter')) },
  { id: 'markdown-it', name: 'Markdown (markdown-it)', formats: ['md'], fidelity: 'native', load: () => import('./rich').then(pick('markdownAdapter')) },
  { id: 'json-tree', name: 'JSON tree', formats: ['json'], fidelity: 'native', load: () => import('./text/index').then(pick('jsonAdapter')) },
  { id: 'xml-tree', name: 'XML tree', formats: ['xml'], fidelity: 'native', load: () => import('./text/index').then(pick('xmlAdapter')) },
  { id: 'csv-grid', name: 'Delimited table', formats: ['csv', 'tsv'], fidelity: 'native', load: () => import('./text/index').then(pick('csvAdapter')) },
  { id: 'yaml-tree', name: 'YAML tree', formats: ['yaml'], fidelity: 'native', load: () => import('./text/index').then(pick('yamlAdapter')) },
  { id: 'html-sandbox', name: 'HTML (sandboxed)', formats: ['html'], fidelity: 'native', load: () => import('./rich').then(pick('htmlAdapter')) },
  { id: 'image', name: 'Image', formats: ['image'], fidelity: 'native', load: () => import('./rich').then(pick('imageAdapter')) },
  // Text-family fallbacks: any text format can always be shown as plain text.
  { id: 'text-fallback', name: 'Plain text (fallback)', formats: ['md', 'json', 'xml', 'yaml', 'csv', 'tsv', 'html', 'rtf'], fidelity: 'text', priority: -50, load: () => import('./text/index').then(pick('textAdapter')).then((a: import('../core/types').RenderAdapter) => ({ ...a, id: 'text-fallback', fidelity: 'text' as const })) },
  { id: 'raw', name: 'Raw content', formats: ['*'], fidelity: 'text', priority: -1000, load: () => import('./conversion').then(pick('rawAdapter')) },
];
