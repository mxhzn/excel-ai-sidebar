import type { CellValue } from '../../types/excel';

export interface ParsedAddress {
  sheetName?: string;
  rangeAddress: string;
}

export function splitSheetAndRange(address: string): ParsedAddress {
  const trimmed = address.trim();
  const bangIdx = trimmed.lastIndexOf('!');
  if (bangIdx === -1) {
    return { rangeAddress: trimmed };
  }
  let rawSheet = trimmed.slice(0, bangIdx).trim();
  if (rawSheet.startsWith("'") && rawSheet.endsWith("'") && rawSheet.length >= 2) {
    rawSheet = rawSheet.slice(1, -1).replace(/''/g, "'");
  }
  return {
    sheetName: rawSheet || undefined,
    rangeAddress: trimmed.slice(bangIdx + 1).trim(),
  };
}

export function letterToColIndex(letters: string): number {
  let index = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    index = index * 26 + (upper.charCodeAt(i) - 64);
  }
  return index - 1;
}

export function colIndexToLetter(index: number): string {
  let n = index + 1;
  let result = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result;
}

export interface RangeBounds {
  startCol: number;
  startRow: number; // 1-based Excel row
  endCol: number;
  endRow: number; // 1-based Excel row
}

export function parseA1Bounds(rangeAddress: string): RangeBounds | null {
  const { rangeAddress: clean } = splitSheetAndRange(rangeAddress);
  const parts = clean.split(':');
  const cellRegex = /^\$?([A-Za-z]{1,3})\$?(\d+)$/;

  const startMatch = parts[0]?.trim().match(cellRegex);
  if (!startMatch) return null;

  const startCol = letterToColIndex(startMatch[1]);
  const startRow = parseInt(startMatch[2], 10);

  if (parts.length === 1) {
    return { startCol, startRow, endCol: startCol, endRow: startRow };
  }

  const endMatch = parts[1]?.trim().match(cellRegex);
  if (!endMatch) {
    return { startCol, startRow, endCol: startCol, endRow: startRow };
  }

  return {
    startCol: Math.min(startCol, letterToColIndex(endMatch[1])),
    startRow: Math.min(startRow, parseInt(endMatch[2], 10)),
    endCol: Math.max(startCol, letterToColIndex(endMatch[1])),
    endRow: Math.max(startRow, parseInt(endMatch[2], 10)),
  };
}

export function getCellAddressAt(
  targetRange: string,
  rowOffset: number,
  colOffset: number
): string {
  const bounds = parseA1Bounds(targetRange);
  if (!bounds) {
    return `R${rowOffset + 1}C${colOffset + 1}`;
  }
  return `${colIndexToLetter(bounds.startCol + colOffset)}${bounds.startRow + rowOffset}`;
}

export function formatCellForDisplay(value: CellValue | undefined): string {
  if (value === null || value === undefined || value === '') {
    return '(empty)';
  }
  return String(value);
}

export function normalizeMatrixToShape(
  values: CellValue[][],
  rows: number,
  cols: number
): CellValue[][] {
  const result: CellValue[][] = [];
  for (let r = 0; r < rows; r++) {
    const srcRow = values[r] ?? [];
    const outRow: CellValue[] = [];
    for (let c = 0; c < cols; c++) {
      const cell = srcRow[c];
      outRow.push(cell === undefined ? '' : cell === null ? '' : cell);
    }
    result.push(outRow);
  }
  return result;
}

export function mergeRestoreMatrix(
  beforeValues: CellValue[][],
  beforeFormulas: CellValue[][]
): CellValue[][] {
  return beforeValues.map((row, r) =>
    row.map((val, c) => {
      const formula = beforeFormulas[r]?.[c];
      if (typeof formula === 'string' && formula.startsWith('=')) {
        return formula;
      }
      return val === null || val === undefined ? '' : val;
    })
  );
}
