// ============================================
// Unit Converter - EMU and column width conversions
// ============================================

/**
 * Excel uses EMU (English Metric Units) for positioning.
 * 1 inch = 914400 EMU
 * 1 point = 12700 EMU
 */

export const EMU_PER_POINT = 12700;
export const EMU_PER_INCH = 914400;
export const DEFAULT_COLUMN_WIDTH_CHARS = 10;
export const DEFAULT_ROW_HEIGHT_POINTS = 20;

// ============================================
// Column Width Conversion
// ============================================

/**
 * Convert column width from characters to EMU
 * Formula: width (chars) * 256 + (offset)
 * @param charCount Number of characters
 */
export function columnWidthToEMU(charCount: number): number {
  // Standard calculation: characters * 256 + extra padding
  return Math.round(charCount * 256 + 256);
}

/**
 * Convert EMU to character count (approximate)
 */
export function emuToColumnWidth(emu: number): number {
  return (emu - 256) / 256;
}

// ============================================
// Row Height Conversion
// ============================================

/**
 * Convert row height from points to EMU
 */
export function rowHeightToEMU(points: number): number {
  return Math.round(points * EMU_PER_POINT);
}

/**
 * Convert EMU to points
 */
export function emuToRowHeight(emu: number): number {
  return emu / EMU_PER_POINT;
}

// ============================================
// Cell Position Conversion
// ============================================

/**
 * Convert column letter(s) to 0-based index
 * A = 0, B = 1, Z = 25, AA = 26, etc.
 */
export function columnLetterToIndex(letter: string): number {
  let index = 0;
  for (let i = 0; i < letter.length; i++) {
    index = index * 26 + (letter.charCodeAt(i) - 64);
  }
  return index - 1;
}

/**
 * Convert 0-based column index to letter(s)
 * 0 = A, 1 = B, 25 = Z, 26 = AA, etc.
 */
export function columnIndexToLetter(index: number): string {
  let letter = "";
  let n = index;
  while (n >= 0) {
    letter = String.fromCharCode((n % 26) + 65) + letter;
    n = Math.floor(n / 26) - 1;
  }
  return letter;
}

/**
 * Parse cell address (e.g., "A1", "BC123") to {col, row}
 */
export function parseCellAddress(address: string): {
  col: number;
  row: number;
} {
  const match = address.match(/^([A-Z]+)(\d+)$/);
  if (!match) {
    throw new Error(`Invalid cell address: ${address}`);
  }
  return {
    col: columnLetterToIndex(match[1]),
    row: parseInt(match[2], 10),
  };
}

/**
 * Convert {col, row} to cell address
 */
export function formatCellAddress(col: number, row: number): string {
  return `${columnIndexToLetter(col)}${row}`;
}

// ============================================
// Position Calculations (for charts)
// ============================================

/**
 * Calculate EMU offset within a cell
 * colOff and rowOff in drawing.xml are in EMUs
 */
export function calculateCellOffset(
  cellAddress: string,
  offsetPercentX: number = 0,
  offsetPercentY: number = 0,
): { col: number; colOff: number; row: number; rowOff: number } {
  const { col, row } = parseCellAddress(cellAddress);

  // Standard column width is ~10 chars = ~2560 EMU
  // Standard row height is ~20 points = ~254000 EMU
  const colOff = Math.round(2560 * offsetPercentX);
  const rowOff = Math.round(254000 * offsetPercentY);

  return { col, colOff, row, rowOff };
}

/**
 * Calculate position from two cell addresses (from/to)
 * Used for chart positioning
 */
export function calculateTwoCellAnchor(
  fromCell: string,
  toCell: string,
): {
  from: { col: number; colOff: number; row: number; rowOff: number };
  to: { col: number; colOff: number; row: number; rowOff: number };
} {
  const from = calculateCellOffset(fromCell);
  const { col: toCol, row: toRow } = parseCellAddress(toCell);

  // Estimate "to" position based on cell size
  // This is simplified - real Excel uses exact pixel positions
  const to = {
    col: toCol,
    colOff: 2560, // One character width
    row: toRow,
    rowOff: 254000, // One row height
  };

  return { from, to };
}
