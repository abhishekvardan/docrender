// Built-in PowerPoint table styles.
//
// A table names its style by GUID (<a:tableStyleId>). PowerPoint itself writes the definition into
// ppt/tableStyles.xml when it saves, but many producers (python-pptx, Aspose, Google Slides exports,
// hand-built decks) only write the GUID and rely on the application's built-in presets. Without a
// definition the table would render unstyled. These are the presets that dominate real files: the
// "Medium Style 2" family (PowerPoint's default for new tables) and the two "No Style" variants.
// The XML mirrors Office's presetTableStyles.xml so it flows through the normal table-style code.
import { parseXml, root, type XNode } from '../../core/xml';

const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const ln = (w: number, clr: string) => `<a:ln w="${w}" cmpd="sng"><a:solidFill>${clr}</a:solidFill></a:ln>`;
const scheme = (v: string, tint?: number) => `<a:schemeClr val="${v}">${tint ? `<a:tint val="${tint}"/>` : ''}</a:schemeClr>`;
const txt = (clr: string, bold = false) => `<a:tcTxStyle${bold ? ' b="on"' : ''}><a:fontRef idx="minor"><a:prstClr val="black"/></a:fontRef>${clr}</a:tcTxStyle>`;
const fill = (clr: string) => `<a:fill><a:solidFill>${clr}</a:solidFill></a:fill>`;

function mediumStyle2(id: string, name: string, accent: string): string {
  const lt1 = scheme('lt1');
  const all = ['left', 'right', 'top', 'bottom', 'insideH', 'insideV'].map((s) => `<a:${s}>${ln(12700, lt1)}</a:${s}>`).join('');
  const band = `<a:tcStyle><a:tcBdr/>${fill(scheme(accent, 40000))}</a:tcStyle>`;
  const strong = (extraBdr = '') => `${txt(lt1, true)}<a:tcStyle><a:tcBdr>${extraBdr}</a:tcBdr>${fill(scheme(accent))}</a:tcStyle>`;
  return `<a:tblStyle ${NS} styleId="${id}" styleName="${name}">`
    + `<a:wholeTbl>${txt(scheme('dk1'))}<a:tcStyle><a:tcBdr>${all}</a:tcBdr>${fill(scheme(accent, 20000))}</a:tcStyle></a:wholeTbl>`
    + `<a:band1H>${band}</a:band1H><a:band2H><a:tcStyle><a:tcBdr/></a:tcStyle></a:band2H>`
    + `<a:band1V>${band}</a:band1V><a:band2V><a:tcStyle><a:tcBdr/></a:tcStyle></a:band2V>`
    + `<a:lastCol>${strong()}</a:lastCol><a:firstCol>${strong()}</a:firstCol>`
    + `<a:lastRow>${strong(`<a:top>${ln(38100, lt1)}</a:top>`)}</a:lastRow>`
    + `<a:firstRow>${strong(`<a:bottom>${ln(38100, lt1)}</a:bottom>`)}</a:firstRow>`
    + '</a:tblStyle>';
}

const tableGrid = (id: string) => {
  const tx1 = scheme('tx1');
  const all = ['left', 'right', 'top', 'bottom', 'insideH', 'insideV'].map((s) => `<a:${s}>${ln(12700, tx1)}</a:${s}>`).join('');
  return `<a:tblStyle ${NS} styleId="${id}" styleName="No Style, Table Grid"><a:wholeTbl>${txt(scheme('tx1'))}<a:tcStyle><a:tcBdr>${all}</a:tcBdr><a:fill><a:noFill/></a:fill></a:tcStyle></a:wholeTbl></a:tblStyle>`;
};

const SOURCES: Record<string, () => string> = {
  '{073A0DAA-6AF3-43AB-8588-CEC1D06C72B9}': () => mediumStyle2('{073A0DAA-6AF3-43AB-8588-CEC1D06C72B9}', 'Medium Style 2', 'dk1'),
  '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}': () => mediumStyle2('{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}', 'Medium Style 2 - Accent 1', 'accent1'),
  '{21E4AEA4-8DFA-4A89-87EB-49C32662AFE8}': () => mediumStyle2('{21E4AEA4-8DFA-4A89-87EB-49C32662AFE8}', 'Medium Style 2 - Accent 2', 'accent2'),
  '{F5AB1C69-6EDB-4FF4-983F-18BD219EF322}': () => mediumStyle2('{F5AB1C69-6EDB-4FF4-983F-18BD219EF322}', 'Medium Style 2 - Accent 3', 'accent3'),
  '{00A15C55-8517-42AA-B614-E9B94910E393}': () => mediumStyle2('{00A15C55-8517-42AA-B614-E9B94910E393}', 'Medium Style 2 - Accent 4', 'accent4'),
  '{7DF18680-E054-41AD-8BC1-D1AEF772440D}': () => mediumStyle2('{7DF18680-E054-41AD-8BC1-D1AEF772440D}', 'Medium Style 2 - Accent 5', 'accent5'),
  '{93296810-A885-4BE3-A3E7-6D5BEEA58F35}': () => mediumStyle2('{93296810-A885-4BE3-A3E7-6D5BEEA58F35}', 'Medium Style 2 - Accent 6', 'accent6'),
  '{2D5ABB26-0587-4C30-8999-92F81FD0307C}': () => `<a:tblStyle ${NS} styleId="{2D5ABB26-0587-4C30-8999-92F81FD0307C}" styleName="No Style, No Grid"><a:wholeTbl>${txt(scheme('tx1'))}<a:tcStyle><a:tcBdr/><a:fill><a:noFill/></a:fill></a:tcStyle></a:wholeTbl></a:tblStyle>`,
  '{5940675A-B579-460E-94D1-54222C63F5DA}': () => tableGrid('{5940675A-B579-460E-94D1-54222C63F5DA}'),
};

const cache = new Map<string, XNode>();

/** The built-in definition for a table style GUID, or undefined if it is not one we carry. */
export function builtinTableStyle(id: string): XNode | undefined {
  const key = id.toUpperCase();
  const src = SOURCES[key];
  if (!src) return undefined;
  let n = cache.get(key);
  if (!n) { n = root(parseXml(src())); if (n) cache.set(key, n); }
  return n;
}
