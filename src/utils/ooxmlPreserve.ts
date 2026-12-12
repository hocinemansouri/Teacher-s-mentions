import JSZip from 'jszip';
import { CellPatch, CellValue, SheetProtectionMeta } from '../types';

export function colIndexToLetter(index: number): string {
  let letter = '';
  let n = index;
  while (n >= 0) {
    letter = String.fromCharCode((n % 26) + 65) + letter;
    n = Math.floor(n / 26) - 1;
  }
  return letter;
}

export function letterToColIndex(letters: string): number {
  let col = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    col = col * 26 + (upper.charCodeAt(i) - 64);
  }
  return col - 1;
}

function parseCellRef(ref: string): { col: number; row: number } | null {
  const match = /^([A-Z]+)(\d+)$/i.exec(ref.trim());
  if (!match) return null;
  return {
    col: letterToColIndex(match[1]),
    row: Number(match[2]) - 1,
  };
}

function resolveRelTarget(target: string): string {
  const cleaned = target.replace(/^\/+/, '');
  if (cleaned.startsWith('xl/')) return cleaned;
  return `xl/${cleaned}`;
}

async function getSheetXmlPaths(zip: JSZip): Promise<Record<string, string>> {
  const map: Record<string, string> = {};
  const wbXmlStr = await zip.file('xl/workbook.xml')?.async('string');
  const relsXmlStr = await zip.file('xl/_rels/workbook.xml.rels')?.async('string');
  if (!wbXmlStr || !relsXmlStr) return map;

  const parser = new DOMParser();
  const wbDoc = parser.parseFromString(wbXmlStr, 'application/xml');
  const relsDoc = parser.parseFromString(relsXmlStr, 'application/xml');

  const relMap: Record<string, string> = {};
  const relEls = Array.from(relsDoc.getElementsByTagName('Relationship'));
  for (const rel of relEls) {
    const id = rel.getAttribute('Id');
    const target = rel.getAttribute('Target');
    if (id && target) {
      relMap[id] = resolveRelTarget(target);
    }
  }

  const sheetEls = Array.from(wbDoc.getElementsByTagName('sheet'));
  for (const sEl of sheetEls) {
    const name = sEl.getAttribute('name');
    const rId =
      sEl.getAttribute('r:id') ||
      sEl.getAttributeNS(
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
        'id'
      );
    if (name && rId && relMap[rId]) {
      map[name] = relMap[rId];
    }
  }
  return map;
}

export async function inspectXlsxProtection(
  buffer: ArrayBuffer
): Promise<Record<string, SheetProtectionMeta>> {
  const result: Record<string, SheetProtectionMeta> = {};

  try {
    const zip = await JSZip.loadAsync(buffer);
    const sheetPaths = await getSheetXmlPaths(zip);
    const parser = new DOMParser();

    // Parse unlocked cell style indices from xl/styles.xml
    const unlockedXfIndices = new Set<number>();
    const stylesStr = await zip.file('xl/styles.xml')?.async('string');
    if (stylesStr) {
      const stylesDoc = parser.parseFromString(stylesStr, 'application/xml');
      const cellStyleXfsEl = stylesDoc.getElementsByTagName('cellStyleXfs')[0];
      const baseUnlocked = new Set<number>();
      if (cellStyleXfsEl) {
        const baseXfs = Array.from(cellStyleXfsEl.getElementsByTagName('xf'));
        baseXfs.forEach((xf, idx) => {
          const prot = xf.getElementsByTagName('protection')[0];
          if (prot && prot.getAttribute('locked') === '0') {
            baseUnlocked.add(idx);
          }
        });
      }

      const cellXfsEl = stylesDoc.getElementsByTagName('cellXfs')[0];
      if (cellXfsEl) {
        const xfs = Array.from(cellXfsEl.getElementsByTagName('xf'));
        xfs.forEach((xf, idx) => {
          const prot = xf.getElementsByTagName('protection')[0];
          if (prot) {
            const lockedAttr = prot.getAttribute('locked');
            if (lockedAttr === '0' || lockedAttr === 'false') {
              unlockedXfIndices.add(idx);
            }
          } else if (xf.getAttribute('applyProtection') !== '1') {
            const xfId = Number(xf.getAttribute('xfId'));
            if (Number.isFinite(xfId) && baseUnlocked.has(xfId)) {
              unlockedXfIndices.add(idx);
            }
          }
        });
      }
    }

    for (const [sheetName, xmlPath] of Object.entries(sheetPaths)) {
      const unlockedCells = new Set<string>();
      const formulaCells = new Set<string>();
      const unlockedColumns = new Set<number>();
      let isProtected = false;

      const sheetStr = await zip.file(xmlPath)?.async('string');
      if (sheetStr) {
        const sheetDoc = parser.parseFromString(sheetStr, 'application/xml');
        const protEl = sheetDoc.getElementsByTagName('sheetProtection')[0];
        if (protEl) {
          const sheetAttr = protEl.getAttribute('sheet');
          if (sheetAttr !== '0' && sheetAttr !== 'false') {
            isProtected = true;
          }
        }

        const cells = Array.from(sheetDoc.getElementsByTagName('c'));
        for (const cEl of cells) {
          const ref = cEl.getAttribute('r');
          if (!ref) continue;

          if (cEl.getElementsByTagName('f').length > 0) {
            formulaCells.add(ref.toUpperCase());
          }

          if (isProtected) {
            const sAttr = cEl.getAttribute('s');
            if (sAttr !== null) {
              const sIdx = Number(sAttr);
              if (unlockedXfIndices.has(sIdx)) {
                unlockedCells.add(ref.toUpperCase());
                const parsed = parseCellRef(ref);
                if (parsed) {
                  unlockedColumns.add(parsed.col);
                }
              }
            }
          }
        }
      }

      result[sheetName] = {
        isProtected,
        unlockedCells,
        formulaCells,
        unlockedColumns,
      };
    }
  } catch {
    // Graceful fallback if XML inspection fails
  }

  return result;
}

/**
 * Surgically patches ONLY the specified cell values inside the original .xlsx ZIP,
 * preserving 100% of sheet protection, cell lock flags, styles, borders, fonts,
 * formulas, merged cells, column widths, RTL views, and print preferences.
 */
export async function patchXlsxPreservingOriginal(
  originalBuffer: ArrayBuffer,
  patchesBySheet: Record<string, CellPatch[]>
): Promise<Blob> {
  const zip = await JSZip.loadAsync(originalBuffer);
  const sheetPaths = await getSheetXmlPaths(zip);
  const parser = new DOMParser();
  const serializer = new XMLSerializer();

  for (const [sheetName, patches] of Object.entries(patchesBySheet)) {
    if (!patches || patches.length === 0) continue;
    const xmlPath = sheetPaths[sheetName];
    if (!xmlPath) continue;

    const xmlStr = await zip.file(xmlPath)?.async('string');
    if (!xmlStr) continue;

    const doc = parser.parseFromString(xmlStr, 'application/xml');
    const ns =
      doc.documentElement.namespaceURI ||
      'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

    const sheetDataEl = doc.getElementsByTagName('sheetData')[0];
    if (!sheetDataEl) continue;

    // Index existing <row> elements by 1-based row number
    const rowMap = new Map<number, Element>();
    const existingRows = Array.from(sheetDataEl.getElementsByTagName('row'));
    for (const rEl of existingRows) {
      const rNum = Number(rEl.getAttribute('r'));
      if (Number.isFinite(rNum)) {
        rowMap.set(rNum, rEl);
      }
    }

    const getOrCreateRow = (row1: number): Element => {
      const existing = rowMap.get(row1);
      if (existing) return existing;

      const newRow = doc.createElementNS(ns, 'row');
      newRow.setAttribute('r', String(row1));

      // Insert in ascending r order
      const rowsNow = Array.from(sheetDataEl.getElementsByTagName('row'));
      const insertBeforeEl = rowsNow.find((el) => Number(el.getAttribute('r')) > row1);
      if (insertBeforeEl) {
        sheetDataEl.insertBefore(newRow, insertBeforeEl);
      } else {
        sheetDataEl.appendChild(newRow);
      }
      rowMap.set(row1, newRow);
      return newRow;
    };

    for (const patch of patches) {
      const row1 = patch.row + 1;
      const colLetter = colIndexToLetter(patch.col);
      const cellRef = `${colLetter}${row1}`;
      const rowEl = getOrCreateRow(row1);

      const rowCells = Array.from(rowEl.getElementsByTagName('c'));
      let cellEl = rowCells.find((c) => c.getAttribute('r')?.toUpperCase() === cellRef);

      // Never overwrite formula cells
      if (cellEl && cellEl.getElementsByTagName('f').length > 0) {
        continue;
      }

      if (!cellEl) {
        cellEl = doc.createElementNS(ns, 'c');
        cellEl.setAttribute('r', cellRef);
        // Insert in ascending column order
        const insertBeforeCell = rowCells.find((c) => {
          const parsed = parseCellRef(c.getAttribute('r') || '');
          return parsed ? parsed.col > patch.col : false;
        });
        if (insertBeforeCell) {
          rowEl.insertBefore(cellEl, insertBeforeCell);
        } else {
          rowEl.appendChild(cellEl);
        }
      }

      // Clear previous value nodes (<v>, <is>) while keeping `s` (style/lock) intact
      for (const tag of ['v', 'is']) {
        const oldNodes = Array.from(cellEl.getElementsByTagName(tag));
        for (const node of oldNodes) {
          cellEl.removeChild(node);
        }
      }

      const val = patch.value;
      if (val === '' || val === null || val === undefined) {
        cellEl.removeAttribute('t');
      } else if (typeof val === 'number' && Number.isFinite(val)) {
        cellEl.removeAttribute('t');
        const vEl = doc.createElementNS(ns, 'v');
        vEl.textContent = String(val);
        cellEl.appendChild(vEl);
      } else {
        cellEl.setAttribute('t', 'inlineStr');
        const isEl = doc.createElementNS(ns, 'is');
        const tEl = doc.createElementNS(ns, 't');
        const strVal = String(val);
        if (/^\s|\s$/.test(strVal)) {
          tEl.setAttribute('xml:space', 'preserve');
        }
        tEl.textContent = strVal;
        isEl.appendChild(tEl);
        cellEl.appendChild(isEl);
      }
    }

    const updatedXml = serializer.serializeToString(doc);
    zip.file(xmlPath, updatedXml);
  }

  return await zip.generateAsync({
    type: 'blob',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
}
