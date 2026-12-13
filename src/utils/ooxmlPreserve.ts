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
  const cleaned = ref.trim().replace(/\$/g, '');
  const match = /^([A-Z]+)(\d+)$/i.exec(cleaned);
  if (!match) return null;
  return {
    col: letterToColIndex(match[1]),
    row: Number(match[2]) - 1,
  };
}

function parseSqrefIntoCells(
  sqref: string,
  unlockedCells: Set<string>,
  unlockedColumns: Set<number>,
  maxRowHint = 500
): void {
  const parts = sqref.trim().split(/\s+/);
  for (const part of parts) {
    if (!part) continue;
    const cleanedPart = part.replace(/\$/g, '');
    const [startStr, endStr] = cleanedPart.split(':');

    // Whole-column range e.g. I:I or E:J
    if (/^[A-Z]+$/i.test(startStr) && (!endStr || /^[A-Z]+$/i.test(endStr))) {
      const c1 = letterToColIndex(startStr);
      const c2 = endStr ? letterToColIndex(endStr) : c1;
      const minC = Math.min(c1, c2);
      const maxC = Math.min(Math.max(c1, c2), minC + 100);
      for (let c = minC; c <= maxC; c++) {
        unlockedColumns.add(c);
        const letter = colIndexToLetter(c);
        for (let r = 0; r < maxRowHint; r++) {
          unlockedCells.add(`${letter}${r + 1}`.toUpperCase());
        }
      }
      continue;
    }

    // Whole-row range e.g. 6:40
    if (/^\d+$/.test(startStr) && (!endStr || /^\d+$/.test(endStr))) {
      const r1 = Math.max(0, Number(startStr) - 1);
      const r2 = endStr ? Math.max(0, Number(endStr) - 1) : r1;
      const minR = Math.min(r1, r2);
      const maxR = Math.min(Math.max(r1, r2), minR + 2000);
      for (let c = 0; c < 30; c++) {
        const letter = colIndexToLetter(c);
        for (let r = minR; r <= maxR; r++) {
          unlockedCells.add(`${letter}${r + 1}`.toUpperCase());
        }
      }
      continue;
    }

    const s = parseCellRef(startStr);
    const e = endStr ? parseCellRef(endStr) : s;
    if (!s || !e) continue;

    const minR = Math.min(s.row, e.row);
    const maxR = Math.min(Math.max(s.row, e.row), minR + 2000);
    const minC = Math.min(s.col, e.col);
    const maxC = Math.min(Math.max(s.col, e.col), minC + 100);

    for (let c = minC; c <= maxC; c++) {
      unlockedColumns.add(c);
      const letter = colIndexToLetter(c);
      for (let r = minR; r <= maxR; r++) {
        unlockedCells.add(`${letter}${r + 1}`.toUpperCase());
      }
    }
  }
}

function byLocalName(root: Document | Element, localName: string): Element[] {
  return Array.from(root.getElementsByTagNameNS('*', localName));
}

function resolveRelTarget(target: string): string {
  const rawParts = target.replace(/\\/g, '/').replace(/^\/+/, '').split('/');
  const combined = rawParts[0] === 'xl' ? rawParts : ['xl', ...rawParts];
  const resolved: string[] = [];
  for (const part of combined) {
    if (!part || part === '.') continue;
    if (part === '..') {
      resolved.pop();
    } else {
      resolved.push(part);
    }
  }
  return resolved.join('/');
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
  for (const rel of byLocalName(relsDoc, 'Relationship')) {
    const id = rel.getAttribute('Id');
    const target = rel.getAttribute('Target');
    if (id && target) {
      relMap[id] = resolveRelTarget(target);
    }
  }

  for (const sEl of byLocalName(wbDoc, 'sheet')) {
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
      const cellStyleXfsEl = byLocalName(stylesDoc, 'cellStyleXfs')[0];
      const baseUnlocked = new Set<number>();
      if (cellStyleXfsEl) {
        const baseXfs = byLocalName(cellStyleXfsEl, 'xf');
        baseXfs.forEach((xf, idx) => {
          const prot = byLocalName(xf, 'protection')[0];
          const lockedAttr = prot?.getAttribute('locked');
          if (lockedAttr === '0' || lockedAttr === 'false') {
            baseUnlocked.add(idx);
          }
        });
      }

      const cellXfsEl = byLocalName(stylesDoc, 'cellXfs')[0];
      if (cellXfsEl) {
        const xfs = byLocalName(cellXfsEl, 'xf');
        xfs.forEach((xf, idx) => {
          const prot = byLocalName(xf, 'protection')[0];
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
        const protEl = byLocalName(sheetDoc, 'sheetProtection')[0];
        if (protEl) {
          const sheetAttr = protEl.getAttribute('sheet');
          if (sheetAttr === '1' || sheetAttr === 'true') {
            isProtected = true;
          }
        }

        const unlockedColsFromColDef = new Set<number>();
        const lockedColsFromColDef = new Set<number>();
        for (const colEl of byLocalName(sheetDoc, 'col')) {
          const minCol = Number(colEl.getAttribute('min'));
          const maxCol = Number(colEl.getAttribute('max'));
          const styleAttr = colEl.getAttribute('style');
          if (Number.isFinite(minCol) && Number.isFinite(maxCol) && styleAttr !== null) {
            const sIdx = Number(styleAttr);
            for (let c1 = minCol; c1 <= maxCol; c1++) {
              const c0 = c1 - 1;
              if (unlockedXfIndices.has(sIdx)) {
                unlockedColsFromColDef.add(c0);
                if (isProtected) unlockedColumns.add(c0);
              } else {
                lockedColsFromColDef.add(c0);
              }
            }
          }
        }

        const rowElements = byLocalName(sheetDoc, 'row');
        const maxRowFromXml = rowElements.reduce((max, rEl) => {
          const rNum = Number(rEl.getAttribute('r'));
          return Number.isFinite(rNum) ? Math.max(max, rNum) : max;
        }, 0);

        const defaultStyleUnlocked = unlockedXfIndices.has(0);

        if (isProtected && unlockedColsFromColDef.size > 0) {
          for (let r1 = 1; r1 <= Math.max(maxRowFromXml, 200); r1++) {
            for (const c0 of unlockedColsFromColDef) {
              unlockedCells.add(`${colIndexToLetter(c0)}${r1}`.toUpperCase());
            }
          }
        }

        for (const rEl of rowElements) {
          const rNum = Number(rEl.getAttribute('r'));
          const rowStyleAttr = rEl.getAttribute('s');
          const rowCustomFormat = rEl.getAttribute('customFormat') === '1';
          const rowUnlocked =
            rowCustomFormat &&
            rowStyleAttr !== null &&
            unlockedXfIndices.has(Number(rowStyleAttr));

          for (const cEl of byLocalName(rEl, 'c')) {
            const ref = cEl.getAttribute('r');
            if (!ref) continue;
            const upperRef = ref.toUpperCase();

            if (byLocalName(cEl, 'f').length > 0) {
              formulaCells.add(upperRef);
            }

            if (isProtected) {
              const parsed = parseCellRef(upperRef);
              const sAttr = cEl.getAttribute('s');
              if (sAttr !== null) {
                const sIdx = Number(sAttr);
                if (unlockedXfIndices.has(sIdx)) {
                  unlockedCells.add(upperRef);
                  if (parsed) unlockedColumns.add(parsed.col);
                } else {
                  unlockedCells.delete(upperRef);
                }
              } else if (rowUnlocked) {
                unlockedCells.add(upperRef);
                if (parsed) unlockedColumns.add(parsed.col);
              } else if (parsed && unlockedColsFromColDef.has(parsed.col)) {
                unlockedCells.add(upperRef);
              } else if (
                defaultStyleUnlocked &&
                parsed &&
                !lockedColsFromColDef.has(parsed.col)
              ) {
                unlockedCells.add(upperRef);
                unlockedColumns.add(parsed.col);
              }
            }
          }

          if (isProtected && rowUnlocked && Number.isFinite(rNum)) {
            for (let c0 = 0; c0 < 26; c0++) {
              if (!lockedColsFromColDef.has(c0)) {
                const ref = `${colIndexToLetter(c0)}${rNum}`.toUpperCase();
                if (!formulaCells.has(ref)) {
                  unlockedCells.add(ref);
                }
              }
            }
          }
        }

        // Also include protectedRanges (Excel "Allow Users to Edit Ranges")
        if (isProtected) {
          for (const prEl of byLocalName(sheetDoc, 'protectedRange')) {
            const sqref = prEl.getAttribute('sqref');
            if (sqref) {
              parseSqrefIntoCells(
                sqref,
                unlockedCells,
                unlockedColumns,
                Math.max(maxRowFromXml, 500)
              );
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

    const sheetDataEl = byLocalName(doc, 'sheetData')[0];
    if (!sheetDataEl) continue;

    const rowMap = new Map<number, Element>();
    for (const rEl of byLocalName(sheetDataEl, 'row')) {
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

      const rowsNow = byLocalName(sheetDataEl, 'row');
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

      const rowCells = byLocalName(rowEl, 'c');
      let cellEl = rowCells.find((c) => c.getAttribute('r')?.toUpperCase() === cellRef);

      if (cellEl && byLocalName(cellEl, 'f').length > 0) {
        continue;
      }

      if (!cellEl) {
        cellEl = doc.createElementNS(ns, 'c');
        cellEl.setAttribute('r', cellRef);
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

      for (const tag of ['v', 'is']) {
        for (const node of byLocalName(cellEl, tag)) {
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
